<#
.SYNOPSIS
    Comprueba qué puertos TCP permite la red hacia Internet.

.DESCRIPTION
    Intenta conectarse desde el equipo a varios puertos de un servidor externo que los tenga
    abiertos. Sirve para revisar las reglas de salida del firewall. Solo abre y cierra
    conexiones; no envía datos ni modifica el equipo.

    Resultados posibles:
      Permitido      Se estableció la conexión.
      Rechazado      Alguien respondió que no: el firewall o el propio servidor.
      Sin respuesta  Se agotó el tiempo. Suele indicar un bloqueo, pero debe confirmarse.

    Rechazado y Sin respuesta no prueban por sí solos un bloqueo: el servidor de prueba podría
    no atender ese puerto. Confírmelos con las reglas del firewall o desde otra red.
    Un proxy transparente también puede aceptar conexiones en nombre del servidor.

.PARAMETER RutaSalida
    Carpeta o archivo .xlsx de salida. Si se omite, aparece el cuadro Guardar como.
    Debe estar fuera de cualquier repositorio de Git.

.PARAMETER Servidor
    Servidor externo de prueba. Por defecto, portquiz.net, un servicio público de terceros.
    Lo ideal es usar un servidor propio.

.PARAMETER Puerto
    Puertos TCP que se probarán.

.PARAMETER TiempoEspera
    Milisegundos que se esperan por cada puerto. Por defecto: 3000.

.EXAMPLE
    .\Test-PuertosSalida.ps1

    Pregunta dónde guardar el resultado en una ventana.

.EXAMPLE
    .\Test-PuertosSalida.ps1 -RutaSalida "D:\Evidencias"

.EXAMPLE
    .\Test-PuertosSalida.ps1 -RutaSalida "D:\Evidencias" -Servidor "prueba.ejemplo.com" -Puerto 22, 443, 3389

.OUTPUTS
    Libro de Excel (.xlsx) y un resumen en pantalla con los totales y el hash SHA256.

.NOTES
    Versión:      2.0.0
    Requisitos:   Windows PowerShell 5.1.
    Permisos:     Usuario estándar.
    ISO 27001:    Apoya la revisión del control A.8.20 (Seguridad de redes) de ISO/IEC 27001:2022.
    Uso:          Ejecutar solo con autorización documentada del cliente.
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$RutaSalida,

    [Parameter(Mandatory = $false)]
    [ValidateNotNullOrEmpty()]
    [string]$Servidor = 'portquiz.net',

    [Parameter(Mandatory = $false)]
    [ValidateRange(1, 65535)]
    [int[]]$Puerto = @(21, 22, 23, 25, 53, 80, 110, 143, 443, 445, 1433, 3306, 3389, 8080),

    [Parameter(Mandatory = $false)]
    [ValidateRange(100, 60000)]
    [int]$TiempoEspera = 3000
)

$ErrorActionPreference = 'Stop'
$version = '2.0.0'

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

$archivo = Get-ArchivoSalida -RutaSalida $RutaSalida -NombreSugerido ('PuertosSalida_{0}_{1}.xlsx' -f [Environment]::MachineName, (Get-Date -Format 'yyyyMMdd_HHmmss'))
if (-not $archivo) {
    Write-Warning 'Operación cancelada. No se consultó nada.'
    return
}
$datosEjecucion = @(Get-DatosEjecucion -Script $PSCommandPath -Version $version -Opciones ([ordered]@{
    'Servidor' = $Servidor
    'Puertos' = $Puerto
    'Tiempo de espera (ms)' = $TiempoEspera
}))

$servicios = @{
    21 = 'FTP'; 22 = 'SSH'; 23 = 'Telnet'; 25 = 'SMTP'; 53 = 'DNS'; 80 = 'HTTP'; 110 = 'POP3'
    143 = 'IMAP'; 443 = 'HTTPS'; 445 = 'SMB'; 1433 = 'SQL Server'; 3306 = 'MySQL'; 3389 = 'RDP'; 8080 = 'HTTP alterno'
}

# 1. Resolver el nombre una sola vez, para distinguir un fallo de DNS de un puerto bloqueado.
try {
    $direccion = [System.Net.Dns]::GetHostAddresses($Servidor) |
        Where-Object { $_.AddressFamily -eq 'InterNetwork' } | Select-Object -First 1
}
catch {
    $direccion = $null
}
if (-not $direccion) {
    throw "No se pudo resolver $Servidor. No es posible concluir nada sobre los puertos."
}

# 2. Probar cada puerto.
$resultados = foreach ($numero in ($Puerto | Sort-Object -Unique)) {
    Write-Verbose "Probando el puerto $numero"
    $cliente = New-Object System.Net.Sockets.TcpClient
    $origen = ''
    try {
        $intento = $cliente.BeginConnect($direccion, $numero, $null, $null)
        if ($intento.AsyncWaitHandle.WaitOne($TiempoEspera, $false)) {
            $cliente.EndConnect($intento)
            $origen = $cliente.Client.LocalEndPoint.Address.ToString()
            $estado = 'Permitido'
        }
        else {
            $estado = 'Sin respuesta'
        }
    }
    catch {
        $causa = $_.Exception.GetBaseException()
        if ($causa -is [System.Net.Sockets.SocketException] -and $causa.SocketErrorCode -eq 'ConnectionRefused') {
            $estado = 'Rechazado'
        }
        else {
            $estado = 'Sin respuesta'
        }
    }
    finally {
        $cliente.Close()
    }

    $servicio = 'Otro'
    if ($servicios.ContainsKey($numero)) { $servicio = $servicios[$numero] }

    [PSCustomObject]@{
        Fecha     = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        Equipo    = [System.Net.Dns]::GetHostName()
        IPLocal   = $origen
        Servidor  = $Servidor
        IPDestino = $direccion.ToString()
        Puerto    = $numero
        Servicio  = $servicio
        Resultado = $estado
    }
}

# 3. Si nada respondió, el servidor puede estar caído: el resultado no es concluyente.
$permitidos = @($resultados | Where-Object { $_.Resultado -eq 'Permitido' }).Count
if ($permitidos -eq 0) {
    Write-Warning "Ningún puerto respondió. Puede ser un bloqueo total o que $Servidor no esté disponible. Repita la prueba con otro servidor."
}

# 4. Guardar el libro y mostrar el resumen.
Export-LibroExcel -Archivo $archivo -Hojas @(
    @{ Nombre = 'Puertos'; Datos = @($resultados) }
    @{ Nombre = 'Parámetros'; Datos = $datosEjecucion }
)

[PSCustomObject]@{
    PuertosProbados = @($resultados).Count
    Permitidos      = $permitidos
    Rechazados      = @($resultados | Where-Object { $_.Resultado -eq 'Rechazado' }).Count
    SinRespuesta    = @($resultados | Where-Object { $_.Resultado -eq 'Sin respuesta' }).Count
    Archivo         = $archivo
    SHA256          = (Get-FileHash -LiteralPath $archivo -Algorithm SHA256).Hash
}
