<#
.SYNOPSIS
    Comprueba qué puertos TCP de otras redes internas se ven desde el equipo donde se ejecuta.

.DESCRIPTION
    Sirve para revisar la segregación entre redes, por ejemplo desde la red de usuarios hacia la
    de servidores o entre redes de servidores. Una ventana pide las redes y los puertos.

    Para reducir el tiempo y el tráfico, trabaja en dos pasos:
      1. Detecta los equipos con un ping y, si no responden, con cuatro puertos comunes.
         En el segmento local también consulta la tabla de vecinos (ARP) de Windows.
      2. Prueba la lista completa de puertos solo en los equipos detectados.

    Solo abre y cierra conexiones: no envía datos ni intenta iniciar sesión.

    Estado de cada puerto:
      Abierto        Se estableció la conexión.
      Rechazado      Hubo una respuesta de rechazo. Normalmente la red dejó pasar el tráfico y el
                     puerto está cerrado, aunque algunos firewalls también responden así.
      Sin respuesta  Se agotó el tiempo. Suele indicar que un firewall descartó el tráfico.

    Evaluación:
      Administración visible  Puerto de administración abierto que no se declaró como permitido.
      Abierto por revisar     Otro puerto abierto que no se declaró como permitido.
      Permitido               Puerto abierto que se declaró como permitido.
      Alcanzable sin servicio Puerto rechazado: revise si la red debía filtrarlo.
      Sin acceso              No hubo respuesta.

    Un equipo que ignora el ping y los cuatro puertos comunes puede no detectarse. Use -Exhaustivo
    para probar todos los puertos en todas las direcciones; tarda más y genera más tráfico.

.PARAMETER RedDestino
    Redes que se probarán, separadas por comas: 192.168.10.0/24, 10.0.5.10-50 o 10.0.5.7.
    Si se omite, aparece la ventana de configuración.

.PARAMETER RedOrigen
    Nombre de la red desde donde se ejecuta, por ejemplo "Red de usuarios".

.PARAMETER Excluir
    Direcciones que no se tocarán, con el mismo formato que RedDestino.

.PARAMETER Puerto
    Puertos TCP que se probarán. Si se omite, se usa la lista estándar.

.PARAMETER PuertoPermitido
    Puertos que sí deben verse desde la red de origen, según la política del cliente.

.PARAMETER TiempoEspera
    Milisegundos que se esperan por cada puerto. Por defecto: 2500. Windows puede tardar unos
    2 segundos en informar un rechazo; con menos tiempo aparecería como Sin respuesta.

.PARAMETER Simultaneas
    Conexiones en curso al mismo tiempo. Por defecto: 50. Redúzcalo en redes o equipos delicados.

.PARAMETER Exhaustivo
    Omite la detección y prueba todos los puertos en todas las direcciones.

.PARAMETER PermitirPublicas
    Acepta direcciones que no son privadas. Úselo solo si el cliente las emplea en su red interna.

.PARAMETER RutaSalida
    Carpeta o archivo .xlsx de salida. Si se omite, aparece el cuadro Guardar como.
    Debe estar fuera de cualquier repositorio de Git.

.EXAMPLE
    .\Test-SegregacionRed.ps1

    Pide los datos en una ventana.

.EXAMPLE
    .\Test-SegregacionRed.ps1 -RedOrigen "Red de usuarios" -RedDestino "192.168.10.0/24" -PuertoPermitido 445 -RutaSalida "D:\Evidencias"

    Se ejecuta sin ventanas, para repetir una prueba con las mismas opciones.

.OUTPUTS
    Libro de Excel con las hojas Resumen, Abiertos, Resultados, Equipos y Parámetros, y un
    resumen en pantalla con su hash SHA256.

.NOTES
    Versión:      1.0.0
    Requisitos:   Windows PowerShell 5.1. No necesita Excel.
    Permisos:     Usuario estándar.
    ISO 27001:    Apoya la revisión de los controles A.8.20 (Seguridad de redes) y
                  A.8.22 (Segregación de redes) de ISO/IEC 27001:2022.
    Uso:          Ejecutar solo con autorización documentada del cliente. Un IDS o EDR puede
                  detectar la prueba: acuerde antes la fecha, la hora y la IP de origen con el
                  equipo de seguridad. No intenta ocultarse.
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$RedDestino,

    [Parameter(Mandatory = $false)]
    [string]$RedOrigen,

    [Parameter(Mandatory = $false)]
    [string]$Excluir,

    [Parameter(Mandatory = $false)]
    [ValidateRange(1, 65535)]
    [int[]]$Puerto,

    [Parameter(Mandatory = $false)]
    [ValidateRange(1, 65535)]
    [int[]]$PuertoPermitido = @(),

    [Parameter(Mandatory = $false)]
    [ValidateRange(200, 30000)]
    [int]$TiempoEspera = 2500,

    [Parameter(Mandatory = $false)]
    [ValidateRange(1, 200)]
    [int]$Simultaneas = 50,

    [Parameter(Mandatory = $false)]
    [switch]$Exhaustivo,

    [Parameter(Mandatory = $false)]
    [switch]$PermitirPublicas,

    [Parameter(Mandatory = $false)]
    [string]$RutaSalida
)

$ErrorActionPreference = 'Stop'
$version = '1.0.0'
$maximoDirecciones = 2048

#region Funciones comunes: este bloque es igual en todos los scripts del repositorio

function Test-CarpetaEnGit {
    param([string]$Carpeta)
    while ($Carpeta) {
        if (Test-Path -LiteralPath (Join-Path $Carpeta '.git')) { return $true }
        $Carpeta = [System.IO.Path]::GetDirectoryName($Carpeta)
    }
    return $false
}

function Initialize-Ventana {
    if (-not [Environment]::UserInteractive -or [Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
        throw 'Esta sesión no puede mostrar ventanas. Indique los datos con parámetros; vea Get-Help con la opción -Full.'
    }
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
}

function Get-ArchivoSalida {
    # Devuelve la ruta del archivo .xlsx, o nada si el usuario cancela.
    param([string]$NombreSugerido, [string]$RutaSalida)

    if ($RutaSalida) {
        $ruta = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($RutaSalida)
        if ([System.IO.Path]::GetExtension($ruta) -ne '.xlsx') { $ruta = Join-Path $ruta $NombreSugerido }
        $carpeta = [System.IO.Path]::GetDirectoryName($ruta)
        if (Test-CarpetaEnGit $carpeta) {
            throw "La carpeta de salida está dentro de un repositorio de Git ($carpeta). Elija otra para no publicar evidencias."
        }
        if (-not (Test-Path -LiteralPath $carpeta)) { New-Item -Path $carpeta -ItemType Directory | Out-Null }
        return $ruta
    }

    Initialize-Ventana
    $dialogo = New-Object System.Windows.Forms.SaveFileDialog
    $dialogo.Title = 'Seleccione dónde guardar el resultado'
    $dialogo.Filter = 'Libro de Excel (*.xlsx)|*.xlsx'
    $dialogo.DefaultExt = 'xlsx'
    $dialogo.FileName = $NombreSugerido
    $dialogo.RestoreDirectory = $true
    $duena = New-Object System.Windows.Forms.Form
    $duena.TopMost = $true
    try {
        while ($dialogo.ShowDialog($duena) -eq [System.Windows.Forms.DialogResult]::OK) {
            if (-not (Test-CarpetaEnGit ([System.IO.Path]::GetDirectoryName($dialogo.FileName)))) { return $dialogo.FileName }
            [void][System.Windows.Forms.MessageBox]::Show($duena, 'Esa carpeta está dentro de un repositorio de Git. Elija otra para no publicar evidencias.', 'Carpeta no permitida')
        }
    }
    finally {
        $dialogo.Dispose()
        $duena.Dispose()
    }
}

function Get-DatosEjecucion {
    # Datos para el registro de uso: qué se ejecutó, dónde, cuándo y con qué opciones.
    param([string]$Script, [string]$Version, [System.Collections.IDictionary]$Opciones)

    # Si el código se pegó en la consola o se ejecutó como selección en ISE, no hay archivo que identificar.
    $nombreScript = 'No identificado: se ejecutó sin archivo'
    $hashScript = 'No disponible'
    if ($Script) {
        $nombreScript = [System.IO.Path]::GetFileName($Script)
        $hashScript = (Get-FileHash -LiteralPath $Script -Algorithm SHA256).Hash
    }
    else {
        Write-Warning 'El código no se ejecutó desde su archivo .ps1, así que el resultado no incluirá el hash del script. Para una evidencia completa, ejecute el archivo.'
    }

    $datos = [ordered]@{
        'Script'                = $nombreScript
        'Versión'               = $Version
        'SHA256 del script'     = $hashScript
        'Equipo'                = [Environment]::MachineName
        'Usuario'               = "$([Environment]::UserDomainName)\$([Environment]::UserName)"
        'Fecha de inicio'       = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        'Versión de PowerShell' = $PSVersionTable.PSVersion.ToString()
        'Autorizado por'        = '(completar)'
    }
    foreach ($clave in $Opciones.Keys) { $datos[$clave] = $Opciones[$clave] -join ', ' }
    foreach ($clave in $datos.Keys) { [PSCustomObject]@{ Dato = $clave; Valor = $datos[$clave] } }
}

function Export-LibroExcel {
    # Crea un .xlsx con funciones de Windows; no necesita Excel ni módulos adicionales.
    param([string]$Archivo, [object[]]$Hojas)

    Add-Type -AssemblyName System.IO.Compression
    $cultura = [System.Globalization.CultureInfo]::InvariantCulture
    $utf8 = New-Object System.Text.UTF8Encoding $false
    $ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $nsRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $nsPaq = 'http://schemas.openxmlformats.org/package/2006'
    $tipo = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
    $xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    $maximoFilas = 1048575
    $noValidos = '[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]'

    $flujo = [System.IO.File]::Create($Archivo)
    $zip = New-Object System.IO.Compression.ZipArchive($flujo, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $tipos = ''; $lista = ''; $relaciones = ''
        $numero = 0
        foreach ($hoja in $Hojas) {
            $numero++
            $nombre = $hoja.Nombre -replace '[\[\]:*?/\\]', ' '
            if ($nombre.Length -gt 31) { $nombre = $nombre.Substring(0, 31) }
            $nombre = [System.Security.SecurityElement]::Escape($nombre)
            $tipos += "<Override PartName=`"/xl/worksheets/sheet$numero.xml`" ContentType=`"$tipo.worksheet+xml`"/>"
            $lista += "<sheet name=`"$nombre`" sheetId=`"$numero`" r:id=`"rId$numero`"/>"
            $relaciones += "<Relationship Id=`"rId$numero`" Type=`"$nsRel/worksheet`" Target=`"worksheets/sheet$numero.xml`"/>"

            $filas = @($hoja.Datos | Where-Object { $null -ne $_ })
            if ($filas.Count -eq 0) { $filas = @([PSCustomObject]@{ Resultado = 'Sin datos' }) }
            if ($filas.Count -gt $maximoFilas) {
                Write-Warning "La hoja $($hoja.Nombre) supera el límite de Excel. Solo se guardan las primeras $maximoFilas filas de $($filas.Count)."
                $filas = $filas[0..($maximoFilas - 1)]
            }

            # Letras y ancho de cada columna, según las primeras 200 filas.
            $columnas = @($filas[0].PSObject.Properties | ForEach-Object { $_.Name })
            $letras = @(); $anchos = ''
            for ($c = 0; $c -lt $columnas.Count; $c++) {
                $letra = ''; $resto = $c + 1
                while ($resto -gt 0) {
                    $letra = [string][char](65 + (($resto - 1) % 26)) + $letra
                    $resto = [int][math]::Floor(($resto - 1) / 26)
                }
                $letras += $letra
                $largo = $columnas[$c].Length + 3
                foreach ($fila in ($filas | Select-Object -First 200)) {
                    $medida = "$($fila.($columnas[$c]))".Length
                    if ($medida -gt $largo) { $largo = $medida }
                }
                $anchos += '<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f ($c + 1), ([math]::Min($largo + 2, 70))
            }

            $escritor = New-Object System.IO.StreamWriter($zip.CreateEntry("xl/worksheets/sheet$numero.xml").Open(), $utf8)
            try {
                $escritor.Write("$xml<worksheet xmlns=`"$ns`"><sheetViews><sheetView workbookViewId=`"0`"><pane ySplit=`"1`" topLeftCell=`"A2`" activePane=`"bottomLeft`" state=`"frozen`"/></sheetView></sheetViews><cols>$anchos</cols><sheetData><row r=`"1`">")
                for ($c = 0; $c -lt $columnas.Count; $c++) {
                    $escritor.Write("<c r=`"$($letras[$c])1`" s=`"1`" t=`"inlineStr`"><is><t>$([System.Security.SecurityElement]::Escape($columnas[$c]))</t></is></c>")
                }
                $escritor.Write('</row>')

                $f = 1
                foreach ($fila in $filas) {
                    $f++
                    $escritor.Write("<row r=`"$f`">")
                    for ($c = 0; $c -lt $columnas.Count; $c++) {
                        $valor = $fila.($columnas[$c])
                        if ($null -eq $valor -or "$valor" -eq '') { continue }
                        if ($valor -is [int] -or $valor -is [long] -or $valor -is [double] -or $valor -is [decimal]) {
                            $escritor.Write("<c r=`"$($letras[$c])$f`"><v>$($valor.ToString($cultura))</v></c>")
                            continue
                        }
                        $texto = [regex]::Replace("$valor", $noValidos, '')
                        if ($texto.Length -gt 32767) { $texto = $texto.Substring(0, 32740) + ' [texto recortado]' }
                        $escritor.Write("<c r=`"$($letras[$c])$f`" s=`"2`" t=`"inlineStr`"><is><t xml:space=`"preserve`">$([System.Security.SecurityElement]::Escape($texto))</t></is></c>")
                    }
                    $escritor.Write('</row>')
                }
                $escritor.Write("</sheetData><autoFilter ref=`"A1:$($letras[-1])$f`"/></worksheet>")
            }
            finally { $escritor.Dispose() }
        }

        $partes = [ordered]@{
            '[Content_Types].xml'        = "<Types xmlns=`"$nsPaq/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"xml`" ContentType=`"application/xml`"/><Override PartName=`"/xl/workbook.xml`" ContentType=`"$tipo.sheet.main+xml`"/><Override PartName=`"/xl/styles.xml`" ContentType=`"$tipo.styles+xml`"/>$tipos</Types>"
            '_rels/.rels'                = "<Relationships xmlns=`"$nsPaq/relationships`"><Relationship Id=`"rId1`" Type=`"$nsRel/officeDocument`" Target=`"xl/workbook.xml`"/></Relationships>"
            'xl/workbook.xml'            = "<workbook xmlns=`"$ns`" xmlns:r=`"$nsRel`"><sheets>$lista</sheets></workbook>"
            'xl/_rels/workbook.xml.rels' = "<Relationships xmlns=`"$nsPaq/relationships`">$relaciones<Relationship Id=`"rId$($numero + 1)`" Type=`"$nsRel/styles`" Target=`"styles.xml`"/></Relationships>"
            'xl/styles.xml'              = "<styleSheet xmlns=`"$ns`"><fonts count=`"2`"><font><sz val=`"11`"/><name val=`"Calibri`"/></font><font><b/><sz val=`"11`"/><color rgb=`"FFFFFFFF`"/><name val=`"Calibri`"/></font></fonts><fills count=`"3`"><fill><patternFill patternType=`"none`"/></fill><fill><patternFill patternType=`"gray125`"/></fill><fill><patternFill patternType=`"solid`"><fgColor rgb=`"FF1F4E78`"/><bgColor indexed=`"64`"/></patternFill></fill></fills><borders count=`"1`"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=`"1`"><xf numFmtId=`"0`" fontId=`"0`" fillId=`"0`" borderId=`"0`"/></cellStyleXfs><cellXfs count=`"3`"><xf numFmtId=`"0`" fontId=`"0`" fillId=`"0`" borderId=`"0`" xfId=`"0`"/><xf numFmtId=`"0`" fontId=`"1`" fillId=`"2`" borderId=`"0`" xfId=`"0`" applyFont=`"1`" applyFill=`"1`"/><xf numFmtId=`"49`" fontId=`"0`" fillId=`"0`" borderId=`"0`" xfId=`"0`" applyNumberFormat=`"1`"/></cellXfs><cellStyles count=`"1`"><cellStyle name=`"Normal`" xfId=`"0`" builtinId=`"0`"/></cellStyles></styleSheet>"
        }
        foreach ($parte in $partes.Keys) {
            $escritor = New-Object System.IO.StreamWriter($zip.CreateEntry($parte).Open(), $utf8)
            try { $escritor.Write($xml + $partes[$parte]) } finally { $escritor.Dispose() }
        }
    }
    finally {
        $zip.Dispose()
        $flujo.Dispose()
    }
}

#endregion

$catalogo = @{
    21    = @('FTP', 'Archivos')
    22    = @('SSH', 'Administración')
    23    = @('Telnet', 'Administración')
    111   = @('RPC de Unix', 'Archivos')
    135   = @('RPC de Windows', 'Administración')
    139   = @('NetBIOS', 'Archivos')
    389   = @('LDAP', 'Directorio')
    445   = @('SMB', 'Archivos')
    1433  = @('SQL Server', 'Base de datos')
    1521  = @('Oracle', 'Base de datos')
    2049  = @('NFS', 'Archivos')
    3306  = @('MySQL o MariaDB', 'Base de datos')
    3389  = @('RDP', 'Administración')
    5432  = @('PostgreSQL', 'Base de datos')
    5900  = @('VNC', 'Administración')
    5985  = @('WinRM HTTP', 'Administración')
    5986  = @('WinRM HTTPS', 'Administración')
    6379  = @('Redis', 'Base de datos')
    9090  = @('Consola web de administración', 'Administración')
    10000 = @('Webmin', 'Administración')
    27017 = @('MongoDB', 'Base de datos')
}
if (-not $Puerto) { $Puerto = $catalogo.Keys | Sort-Object }

function ConvertTo-Numero {
    param([string]$Direccion)
    $octetos = $Direccion.Split('.')
    if ($octetos.Count -ne 4 -or @($octetos | Where-Object { $_ -notmatch '^\d{1,3}$' -or [int]$_ -gt 255 }).Count -gt 0) {
        throw "Dirección no válida: $Direccion"
    }
    return ([long]$octetos[0] * 16777216) + ([long]$octetos[1] * 65536) + ([long]$octetos[2] * 256) + [long]$octetos[3]
}

function ConvertTo-Direccion {
    param([long]$Numero)
    return '{0}.{1}.{2}.{3}' -f (($Numero -shr 24) -band 255), (($Numero -shr 16) -band 255), (($Numero -shr 8) -band 255), ($Numero -band 255)
}

function Expand-Red {
    # Convierte "192.168.10.0/24, 10.0.5.10-50" en la lista de direcciones, sin repetir.
    param([string]$Texto, [int]$Maximo)

    $numeros = New-Object 'System.Collections.Generic.SortedSet[long]'
    foreach ($parte in ($Texto -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })) {
        if ($parte -match '^([\d.]+)\s*/\s*(\d{1,2})$') {
            $prefijo = [int]$Matches[2]
            $base = ConvertTo-Numero $Matches[1]
            if ($prefijo -lt 8 -or $prefijo -gt 32) { throw "Máscara no válida: $parte" }
            $cantidad = [long][math]::Pow(2, 32 - $prefijo)
            $desde = $base - ($base % $cantidad)
            $hasta = $desde + $cantidad - 1
            # Se omiten la dirección de red y la de difusión.
            if ($prefijo -le 30) { $desde++; $hasta-- }
        }
        elseif ($parte -match '^([\d.]+)\s*-\s*(\d{1,3})$') {
            $ultimo = [int]$Matches[2]
            $desde = ConvertTo-Numero $Matches[1]
            $hasta = $desde - ($desde % 256) + $ultimo
            if ($ultimo -gt 255 -or $hasta -lt $desde) { throw "Rango no válido: $parte" }
        }
        elseif ($parte -match '^[\d.]+$') {
            $desde = ConvertTo-Numero $parte
            $hasta = $desde
        }
        else {
            throw "No se reconoce la red: $parte. Use 192.168.10.0/24, 192.168.10.5-50 o 192.168.10.7."
        }

        if (($hasta - $desde + 1) -gt $Maximo) { throw "La red $parte tiene más de $Maximo direcciones. Divídala en partes." }
        for ($n = $desde; $n -le $hasta; $n++) { [void]$numeros.Add($n) }
    }
    if ($numeros.Count -gt $Maximo) { throw "Las redes suman más de $Maximo direcciones. Divídalas en varias pruebas." }
    return @($numeros)
}

function ConvertTo-ListaPuertos {
    param([string]$Texto)
    $lista = @()
    foreach ($parte in ($Texto -split '[,;\s]+' | Where-Object { $_ })) {
        if ($parte -notmatch '^\d{1,5}$' -or [int]$parte -lt 1 -or [int]$parte -gt 65535) { throw "Puerto no válido: $parte" }
        $lista += [int]$parte
    }
    return $lista
}

function Resolve-Destino {
    # Valida las redes y devuelve las direcciones que se probarán.
    param([string]$RedDestino, [string]$Excluir, [bool]$PermitirPublicas, [int]$Maximo)

    $destinos = @(Expand-Red -Texto $RedDestino -Maximo $Maximo)
    if ($destinos.Count -eq 0) { throw 'Indique al menos una red de destino.' }

    if (-not $PermitirPublicas) {
        foreach ($numero in $destinos) {
            $direccion = ConvertTo-Direccion $numero
            if ($direccion -notmatch '^(10\.|192\.168\.|172\.(1[6-9]|2\d|3[01])\.|100\.(6[4-9]|[7-9]\d|1[01]\d|12[0-7])\.|127\.)') {
                throw "$direccion no es una dirección privada. Si pertenece a la red interna del cliente, use el parámetro -PermitirPublicas."
            }
        }
    }
    if ($Excluir) {
        $excluidas = @(Expand-Red -Texto $Excluir -Maximo 65536)
        $destinos = @($destinos | Where-Object { $excluidas -notcontains $_ })
        if ($destinos.Count -eq 0) { throw 'Las exclusiones dejan la prueba sin direcciones.' }
    }
    return $destinos
}

function Show-Configuracion {
    # Muestra la ventana de configuración. Devuelve las opciones, o nada si se cancela.
    param([hashtable]$Inicial, [bool]$PermitirPublicas, [int]$Maximo)

    Initialize-Ventana
    $ventana = New-Object System.Windows.Forms.Form
    $ventana.Text = 'Prueba de segregación de red'
    $ventana.ClientSize = New-Object System.Drawing.Size(560, 420)
    $ventana.StartPosition = 'CenterScreen'
    $ventana.FormBorderStyle = 'FixedDialog'
    $ventana.MaximizeBox = $false
    $ventana.MinimizeBox = $false
    $ventana.TopMost = $true

    $campos = @(
        @{ Nombre = 'RedOrigen';       Texto = 'Red de origen *';           Ayuda = 'Desde dónde se ejecuta' }
        @{ Nombre = 'RedDestino';      Texto = 'Redes de destino *';        Ayuda = 'Ej.: 192.168.10.0/24, 10.0.5.10-50' }
        @{ Nombre = 'Excluir';         Texto = 'Direcciones excluidas';     Ayuda = 'Equipos que no se deben tocar' }
        @{ Nombre = 'Puerto';          Texto = 'Puertos *';                 Ayuda = 'Separados por comas' }
        @{ Nombre = 'PuertoPermitido'; Texto = 'Puertos permitidos';        Ayuda = 'Los que sí deben verse, según la política' }
        @{ Nombre = 'TiempoEspera';    Texto = 'Tiempo de espera (ms) *';   Ayuda = 'De 200 a 30000; recomendado: 2500' }
        @{ Nombre = 'Simultaneas';     Texto = 'Conexiones simultáneas *';  Ayuda = 'De 1 a 200; recomendado: 50' }
    )
    $controles = @{}
    $y = 15
    foreach ($campo in $campos) {
        $etiqueta = New-Object System.Windows.Forms.Label
        $etiqueta.Text = $campo.Texto
        $etiqueta.Location = New-Object System.Drawing.Point(15, ($y + 3))
        $etiqueta.Size = New-Object System.Drawing.Size(165, 20)
        $ventana.Controls.Add($etiqueta)

        if ($campo.Nombre -eq 'RedOrigen') {
            $control = New-Object System.Windows.Forms.ComboBox
            [void]$control.Items.Add('Red de usuarios')
            [void]$control.Items.Add('Red de servidores')
        }
        else {
            $control = New-Object System.Windows.Forms.TextBox
        }
        $control.Location = New-Object System.Drawing.Point(185, $y)
        $control.Size = New-Object System.Drawing.Size(355, 23)
        $control.Text = [string]$Inicial[$campo.Nombre]
        $ventana.Controls.Add($control)
        $controles[$campo.Nombre] = $control

        $nota = New-Object System.Windows.Forms.Label
        $nota.Text = $campo.Ayuda
        $nota.ForeColor = [System.Drawing.Color]::DimGray
        $nota.Location = New-Object System.Drawing.Point(185, ($y + 25))
        $nota.Size = New-Object System.Drawing.Size(355, 18)
        $ventana.Controls.Add($nota)
        $y += 50
    }

    $aceptar = New-Object System.Windows.Forms.Button
    $aceptar.Text = 'Continuar'
    $aceptar.Location = New-Object System.Drawing.Point(345, 378)
    $aceptar.Size = New-Object System.Drawing.Size(95, 28)
    $aceptar.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $cancelar = New-Object System.Windows.Forms.Button
    $cancelar.Text = 'Cancelar'
    $cancelar.Location = New-Object System.Drawing.Point(445, 378)
    $cancelar.Size = New-Object System.Drawing.Size(95, 28)
    $cancelar.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $ventana.Controls.Add($aceptar)
    $ventana.Controls.Add($cancelar)
    $ventana.AcceptButton = $aceptar
    $ventana.CancelButton = $cancelar

    try {
        # Si un dato no es válido, se explica y la ventana vuelve a aparecer con lo ya escrito.
        while ($ventana.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            try {
                $opciones = @{
                    RedOrigen       = $controles.RedOrigen.Text.Trim()
                    RedDestino      = $controles.RedDestino.Text.Trim()
                    Excluir         = $controles.Excluir.Text.Trim()
                    Puerto          = @(ConvertTo-ListaPuertos $controles.Puerto.Text)
                    PuertoPermitido = @(ConvertTo-ListaPuertos $controles.PuertoPermitido.Text)
                }
                if (-not $opciones.RedOrigen) { throw 'Indique la red de origen.' }
                if ($opciones.Puerto.Count -eq 0) { throw 'Indique al menos un puerto.' }
                [void](Resolve-Destino -RedDestino $opciones.RedDestino -Excluir $opciones.Excluir -PermitirPublicas $PermitirPublicas -Maximo $Maximo)

                foreach ($limite in @(@('TiempoEspera', 200, 30000), @('Simultaneas', 1, 200))) {
                    $texto = $controles[$limite[0]].Text.Trim()
                    if ($texto -notmatch '^\d{1,5}$' -or [int]$texto -lt $limite[1] -or [int]$texto -gt $limite[2]) {
                        throw "$($limite[0]) debe estar entre $($limite[1]) y $($limite[2])."
                    }
                    $opciones[$limite[0]] = [int]$texto
                }
                return $opciones
            }
            catch {
                [void][System.Windows.Forms.MessageBox]::Show($ventana, $_.Exception.Message, 'Revise los datos')
            }
        }
    }
    finally { $ventana.Dispose() }
}

function Test-Conexion {
    # Prueba conexiones TCP con un máximo de intentos en curso. Devuelve una tabla "IP:puerto" -> estado.
    param([object[]]$Pruebas, [int]$TiempoEspera, [int]$Simultaneas, [string]$Actividad)

    $estados = @{}
    $activas = New-Object System.Collections.ArrayList
    $siguiente = 0
    try {
        while ($siguiente -lt $Pruebas.Count -or $activas.Count -gt 0) {
            while ($activas.Count -lt $Simultaneas -and $siguiente -lt $Pruebas.Count) {
                $prueba = $Pruebas[$siguiente]
                $siguiente++
                $clave = "$($prueba.IP):$($prueba.Puerto)"
                $conexion = New-Object System.Net.Sockets.TcpClient
                try {
                    $intento = $conexion.BeginConnect([System.Net.IPAddress]::Parse($prueba.IP), $prueba.Puerto, $null, $null)
                    [void]$activas.Add(@{ Clave = $clave; Conexion = $conexion; Intento = $intento; Reloj = [System.Diagnostics.Stopwatch]::StartNew() })
                }
                catch {
                    $conexion.Close()
                    $estados[$clave] = 'Sin respuesta'
                }
            }

            for ($i = $activas.Count - 1; $i -ge 0; $i--) {
                $activa = $activas[$i]
                $estado = $null
                if ($activa.Intento.IsCompleted) {
                    try {
                        $activa.Conexion.EndConnect($activa.Intento)
                        $estado = 'Abierto'
                    }
                    catch {
                        $causa = $_.Exception.GetBaseException()
                        $estado = 'Sin respuesta'
                        if ($causa -is [System.Net.Sockets.SocketException] -and $causa.SocketErrorCode -eq 'ConnectionRefused') { $estado = 'Rechazado' }
                    }
                }
                elseif ($activa.Reloj.ElapsedMilliseconds -ge $TiempoEspera) {
                    $estado = 'Sin respuesta'
                }
                if ($estado) {
                    $activa.Conexion.Close()
                    $estados[$activa.Clave] = $estado
                    $activas.RemoveAt($i)
                }
            }
            Write-Progress -Activity $Actividad -Status "$($estados.Count) de $($Pruebas.Count)" -PercentComplete (100 * $estados.Count / $Pruebas.Count)
            Start-Sleep -Milliseconds 15
        }
    }
    finally {
        foreach ($activa in $activas) { $activa.Conexion.Close() }
        Write-Progress -Activity $Actividad -Completed
    }
    return $estados
}

# 1. Pedir los datos en la ventana, salvo que se hayan indicado como parámetros.
if (-not $RedDestino) {
    $opciones = Show-Configuracion -PermitirPublicas $PermitirPublicas.IsPresent -Maximo $maximoDirecciones -Inicial @{
        RedOrigen       = $RedOrigen
        Excluir         = $Excluir
        Puerto          = $Puerto -join ', '
        PuertoPermitido = $PuertoPermitido -join ', '
        TiempoEspera    = $TiempoEspera
        Simultaneas     = $Simultaneas
    }
    if (-not $opciones) {
        Write-Warning 'Operación cancelada. No se probó nada.'
        return
    }
    $RedOrigen = $opciones.RedOrigen
    $RedDestino = $opciones.RedDestino
    $Excluir = $opciones.Excluir
    $Puerto = $opciones.Puerto
    $PuertoPermitido = $opciones.PuertoPermitido
    $TiempoEspera = $opciones.TiempoEspera
    $Simultaneas = $opciones.Simultaneas
}
if (-not $RedOrigen) { throw 'Indique la red desde donde se ejecuta con el parámetro -RedOrigen.' }
$Puerto = @($Puerto | Sort-Object -Unique)
$destinos = @(Resolve-Destino -RedDestino $RedDestino -Excluir $Excluir -PermitirPublicas $PermitirPublicas.IsPresent -Maximo $maximoDirecciones)

$archivo = Get-ArchivoSalida -RutaSalida $RutaSalida -NombreSugerido ('SegregacionRed_{0}_{1}.xlsx' -f [Environment]::MachineName, (Get-Date -Format 'yyyyMMdd_HHmmss'))
if (-not $archivo) {
    Write-Warning 'Operación cancelada. No se probó nada.'
    return
}

# 2. Identificar las redes de este equipo, para registrar el origen y reconocer el segmento local.
$locales = @(foreach ($interfaz in [System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
    if ($interfaz.OperationalStatus -ne 'Up' -or $interfaz.NetworkInterfaceType -eq 'Loopback') { continue }
    foreach ($unidad in $interfaz.GetIPProperties().UnicastAddresses) {
        if ($unidad.Address.AddressFamily -ne 'InterNetwork') { continue }
        $numero = ConvertTo-Numero $unidad.Address.ToString()
        $tamano = [long][math]::Pow(2, 32 - $unidad.PrefixLength)
        @{
            Texto  = "$($unidad.Address)/$($unidad.PrefixLength)"
            Numero = $numero
            Desde  = $numero - ($numero % $tamano)
            Hasta  = $numero - ($numero % $tamano) + $tamano - 1
        }
    }
})

$datos = @(Get-DatosEjecucion -Script $PSCommandPath -Version $version -Opciones ([ordered]@{
    'Red de origen'           = $RedOrigen
    'Direcciones del equipo'  = @($locales | ForEach-Object { $_.Texto })
    'Redes de destino'        = $RedDestino
    'Direcciones excluidas'   = $Excluir
    'Puertos'                 = $Puerto
    'Puertos permitidos'      = $PuertoPermitido
    'Tiempo de espera (ms)'   = $TiempoEspera
    'Conexiones simultáneas'  = $Simultaneas
    'Modo exhaustivo'         = $(if ($Exhaustivo) { 'Sí' } else { 'No' })
}))

$reloj = [System.Diagnostics.Stopwatch]::StartNew()
$equipos = @(foreach ($numero in $destinos) {
    # El propio equipo no se prueba: su resultado no dice nada sobre la red.
    if (@($locales | Where-Object { $_.Numero -eq $numero }).Count -gt 0) { continue }
    [PSCustomObject]@{
        IP            = ConvertTo-Direccion $numero
        Nombre        = ''
        MismoSegmento = $(if (@($locales | Where-Object { $numero -ge $_.Desde -and $numero -le $_.Hasta }).Count -gt 0) { 'Sí' } else { 'No' })
        Deteccion     = 'No detectado'
    }
})
if ($equipos.Count -eq 0) { throw 'La única dirección indicada es la de este equipo.' }

$enSegmento = @($equipos | Where-Object { $_.MismoSegmento -eq 'Sí' })
if ($enSegmento.Count -gt 0) {
    Write-Warning "$($enSegmento.Count) direcciones están en el mismo segmento que este equipo. Muestran exposición entre equipos, pero no prueban la segregación entre redes."
}

# 3. Detectar los equipos, para no gastar tiempo ni tráfico en direcciones vacías.
$estados = @{}
if ($Exhaustivo) {
    foreach ($equipo in $equipos) { $equipo.Deteccion = 'No evaluada' }
}
else {
    for ($i = 0; $i -lt $equipos.Count; $i += $Simultaneas) {
        Write-Progress -Activity 'Detectando equipos' -Status "$i de $($equipos.Count)" -PercentComplete (100 * $i / $equipos.Count)
        $grupo = @($equipos[$i..([math]::Min($i + $Simultaneas, $equipos.Count) - 1)] | ForEach-Object {
            $ping = New-Object System.Net.NetworkInformation.Ping
            @{ Equipo = $_; Ping = $ping; Tarea = $ping.SendPingAsync($_.IP, 1000) }
        })
        foreach ($envio in $grupo) {
            try {
                if ($envio.Tarea.Wait(3000) -and $envio.Tarea.Result.Status -eq 'Success') { $envio.Equipo.Deteccion = 'Ping' }
            }
            catch { Write-Verbose "Ping sin resultado: $($envio.Equipo.IP)" }
            $envio.Ping.Dispose()
        }
    }
    Write-Progress -Activity 'Detectando equipos' -Completed

    # En el segmento local, un equipo que ignora el ping igual aparece en la tabla de vecinos.
    $callados = @($equipos | Where-Object { $_.Deteccion -eq 'No detectado' })
    if (@($callados | Where-Object { $_.MismoSegmento -eq 'Sí' }).Count -gt 0 -and (Get-Command Get-NetNeighbor -ErrorAction SilentlyContinue)) {
        $vecinos = @(Get-NetNeighbor -AddressFamily IPv4 -ErrorAction SilentlyContinue |
            Where-Object { 'Reachable', 'Stale', 'Delay', 'Probe' -contains [string]$_.State } | ForEach-Object { $_.IPAddress })
        foreach ($equipo in $callados) {
            if ($equipo.MismoSegmento -eq 'Sí' -and $vecinos -contains $equipo.IP) { $equipo.Deteccion = 'Tabla ARP' }
        }
    }

    $callados = @($equipos | Where-Object { $_.Deteccion -eq 'No detectado' })
    if ($callados.Count -gt 0) {
        $pruebas = @(foreach ($numero in 445, 3389, 22, 443) { foreach ($equipo in $callados) { @{ IP = $equipo.IP; Puerto = $numero } } })
        $estados = Test-Conexion -Pruebas $pruebas -TiempoEspera $TiempoEspera -Simultaneas $Simultaneas -Actividad 'Detectando equipos que no responden al ping'
        foreach ($equipo in $callados) {
            if (@(445, 3389, 22, 443 | Where-Object { $estados["$($equipo.IP):$_"] -ne 'Sin respuesta' }).Count -gt 0) { $equipo.Deteccion = 'Puerto TCP' }
        }
    }
}
$detectados = @($equipos | Where-Object { $_.Deteccion -ne 'No detectado' })

# 4. Probar los puertos. Se intercalan los equipos para repartir la carga entre ellos.
$pruebas = @(foreach ($numero in $Puerto) {
    foreach ($equipo in $detectados) {
        if (-not $estados.ContainsKey("$($equipo.IP):$numero")) { @{ IP = $equipo.IP; Puerto = $numero } }
    }
})
if ($pruebas.Count -gt 0) {
    $nuevos = Test-Conexion -Pruebas $pruebas -TiempoEspera $TiempoEspera -Simultaneas $Simultaneas -Actividad 'Probando puertos'
    foreach ($clave in $nuevos.Keys) { $estados[$clave] = $nuevos[$clave] }
}

# 5. Buscar los nombres en el DNS, solo de los equipos detectados.
if (-not $Exhaustivo) {
    $busquedas = @(foreach ($equipo in $detectados) { @{ Equipo = $equipo; Tarea = [System.Net.Dns]::GetHostEntryAsync($equipo.IP) } })
    $limite = [System.Diagnostics.Stopwatch]::StartNew()
    foreach ($busqueda in $busquedas) {
        try {
            $resta = [int][math]::Max(0, 15000 - $limite.ElapsedMilliseconds)
            if ($busqueda.Tarea.Wait($resta)) { $busqueda.Equipo.Nombre = $busqueda.Tarea.Result.HostName }
        }
        catch { Write-Verbose "Sin nombre en el DNS: $($busqueda.Equipo.IP)" }
    }
}

# 6. Evaluar cada resultado.
$resultados = @(foreach ($equipo in $detectados) {
    foreach ($numero in $Puerto) {
        $servicio = 'Otro'; $tipoPuerto = 'Otro'
        if ($catalogo.ContainsKey($numero)) { $servicio, $tipoPuerto = $catalogo[$numero] }
        $estado = $estados["$($equipo.IP):$numero"]

        if ($estado -eq 'Rechazado') { $evaluacion = 'Alcanzable sin servicio' }
        elseif ($estado -ne 'Abierto') { $evaluacion = 'Sin acceso' }
        elseif ($PuertoPermitido -contains $numero) { $evaluacion = 'Permitido' }
        elseif ($tipoPuerto -eq 'Administración') { $evaluacion = 'Administración visible' }
        else { $evaluacion = 'Abierto por revisar' }

        [PSCustomObject]@{
            RedOrigen     = $RedOrigen
            IPDestino     = $equipo.IP
            Nombre        = $equipo.Nombre
            MismoSegmento = $equipo.MismoSegmento
            Puerto        = $numero
            Servicio      = $servicio
            Tipo          = $tipoPuerto
            Estado        = $estado
            Evaluacion    = $evaluacion
        }
    }
})
$abiertos = @($resultados | Where-Object { $_.Estado -eq 'Abierto' } | Sort-Object @{ Expression = { $_.Evaluacion -ne 'Administración visible' } }, @{ Expression = { $_.Evaluacion } })
$administracion = @($abiertos | Where-Object { $_.Evaluacion -eq 'Administración visible' })
$reloj.Stop()

if (-not $Exhaustivo -and $detectados.Count -eq 0) {
    Write-Warning 'No se detectó ningún equipo. Puede deberse a una buena segregación o a una red equivocada: confirme el rango con el cliente.'
}

# 7. Guardar el libro y mostrar el resumen.
$resumen = [ordered]@{
    'Red de origen'                              = $RedOrigen
    'Redes de destino'                           = $RedDestino
    'Direcciones evaluadas'                      = $equipos.Count
    'Equipos detectados'                         = $(if ($Exhaustivo) { 'No evaluado (modo exhaustivo)' } else { $detectados.Count })
    'Puertos probados por equipo'                = $Puerto.Count
    'Puertos abiertos'                           = $abiertos.Count
    'Puertos de administración visibles'         = $administracion.Count
    'Equipos con administración visible'         = @($administracion | Select-Object -ExpandProperty IPDestino -Unique).Count
    'Otros puertos abiertos por revisar'         = @($abiertos | Where-Object { $_.Evaluacion -eq 'Abierto por revisar' }).Count
    'Puertos alcanzables sin servicio'           = @($resultados | Where-Object { $_.Estado -eq 'Rechazado' }).Count
    'Direcciones en el mismo segmento'           = $enSegmento.Count
    'Duración (segundos)'                        = [int]$reloj.Elapsed.TotalSeconds
}
Export-LibroExcel -Archivo $archivo -Hojas @(
    @{ Nombre = 'Resumen';    Datos = @($resumen.Keys | ForEach-Object { [PSCustomObject]@{ Indicador = $_; Valor = $resumen[$_] } }) }
    @{ Nombre = 'Abiertos';   Datos = $abiertos }
    @{ Nombre = 'Resultados'; Datos = $resultados }
    @{ Nombre = 'Equipos';    Datos = $equipos }
    @{ Nombre = 'Parámetros'; Datos = $datos }
)

[PSCustomObject]@{
    DireccionesEvaluadas  = $equipos.Count
    EquiposDetectados     = $resumen['Equipos detectados']
    PuertosAbiertos       = $abiertos.Count
    AdministracionVisible = $administracion.Count
    Segundos              = [int]$reloj.Elapsed.TotalSeconds
    Archivo               = $archivo
    SHA256                = (Get-FileHash -LiteralPath $archivo -Algorithm SHA256).Hash
}
