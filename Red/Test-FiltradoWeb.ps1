<#
.SYNOPSIS
    Comprueba si el filtrado web de la red bloquea categorías de sitios no permitidas.

.DESCRIPTION
    Solicita la página principal de varios sitios y registra si se pudo acceder. Los sitios de
    control, que deben estar permitidos, ayudan a detectar problemas generales de conexión.
    No descarga archivos ni modifica el equipo.

    Resultados posibles:
      Accesible      El sitio respondió. Si no es un sitio de control, el filtro no lo bloqueó.
      Bloqueado      Hay evidencia del filtro: su página de bloqueo o una respuesta de DNS anulada.
      Por verificar  Falló por otra causa: tiempo agotado, DNS, certificado o código HTTP de error.

    Un fallo no se cuenta como bloqueo sin evidencia, para no dar por conforme un control
    que no se ha demostrado.

.PARAMETER RutaSalida
    Carpeta o archivo .xlsx de salida. Si se omite, aparece el cuadro Guardar como.
    Debe estar fuera de cualquier repositorio de Git.

.PARAMETER ListaSitios
    Archivo CSV con las columnas Dominio, Categoria y Control (Si o No).
    Si se omite, se usa la lista incluida.

.PARAMETER TextoBloqueo
    Texto que aparece en la página de bloqueo del filtro del cliente, por ejemplo "Web Page Blocked".
    Sin este dato, una página de bloqueo puede confundirse con un sitio accesible.

.PARAMETER TiempoEspera
    Segundos que se esperan por cada sitio. Por defecto: 10.

.EXAMPLE
    .\Test-FiltradoWeb.ps1

    Pregunta dónde guardar el resultado en una ventana.

.EXAMPLE
    .\Test-FiltradoWeb.ps1 -RutaSalida "D:\Evidencias" -TextoBloqueo "Web Page Blocked"

.EXAMPLE
    .\Test-FiltradoWeb.ps1 -RutaSalida "D:\Evidencias" -ListaSitios "D:\Listas\sitios.csv"

.OUTPUTS
    Libro de Excel (.xlsx) y un resumen en pantalla con los totales y el hash SHA256.

.NOTES
    Versión:      2.0.0
    Requisitos:   Windows PowerShell 5.1.
    Permisos:     Usuario estándar.
    ISO 27001:    Apoya la revisión del control A.8.23 (Filtrado web) de ISO/IEC 27001:2022.
    Uso:          Ejecutar solo con autorización documentada del cliente. Los accesos quedarán
                  registrados a nombre del usuario que ejecuta el script: avise antes.
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$RutaSalida,

    [Parameter(Mandatory = $false)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ListaSitios,

    [Parameter(Mandatory = $false)]
    [string]$TextoBloqueo,

    [Parameter(Mandatory = $false)]
    [ValidateRange(1, 120)]
    [int]$TiempoEspera = 10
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

$archivo = Get-ArchivoSalida -RutaSalida $RutaSalida -NombreSugerido ('FiltradoWeb_{0}_{1}.xlsx' -f [Environment]::MachineName, (Get-Date -Format 'yyyyMMdd_HHmmss'))
if (-not $archivo) {
    Write-Warning 'Operación cancelada. No se consultó nada.'
    return
}
$datosEjecucion = @(Get-DatosEjecucion -Script $PSCommandPath -Version $version -Opciones ([ordered]@{
    'Lista de sitios' = $(if ($ListaSitios) { $ListaSitios } else { 'Incluida en el script' })
    'Texto de bloqueo' = $TextoBloqueo
    'Tiempo de espera (s)' = $TiempoEspera
}))

# 1. Cargar la lista de sitios.
if ($ListaSitios) {
    $sitios = @(Import-Csv -LiteralPath $ListaSitios)
    $columnas = @()
    if ($sitios.Count -gt 0) { $columnas = $sitios[0].PSObject.Properties.Name }
    foreach ($columna in 'Dominio', 'Categoria', 'Control') {
        if ($columnas -notcontains $columna) { throw "La lista está vacía o le falta la columna $columna." }
    }
}
else {
    $sitios = @'
Dominio,Categoria,Control
www.microsoft.com,Control,Si
www.google.com,Control,Si
iptest.malwarebytes.com,Prueba de IP maliciosa,No
www.exploit-db.com,Hacking,No
www.kali.org,Hacking,No
thepiratebay.org,Torrents,No
mega.nz,Almacenamiento externo,No
wetransfer.com,Almacenamiento externo,No
www.pornhub.com,Contenido adulto,No
www.bet365.com,Apuestas,No
vk.com,Redes sociales,No
weibo.com,Redes sociales,No
mail.ru,Correo externo,No
www.aparat.com,Video en línea,No
'@ | ConvertFrom-Csv
}

function Get-EstadoSitio {
    param([string]$Dominio, [string]$TextoBloqueo, [int]$TiempoEspera)

    # Algunos filtros anulan el dominio con una dirección como 0.0.0.0 o 127.0.0.1.
    try {
        $direcciones = @([System.Net.Dns]::GetHostAddresses($Dominio) | ForEach-Object { $_.ToString() })
        if (@($direcciones | Where-Object { $_ -match '^(0\.0\.0\.0|127\.|::1?$)' }).Count -gt 0) {
            return @{ Estado = 'Bloqueado'; Detalle = "El DNS devolvió $($direcciones -join ', ')" }
        }
    }
    catch {
        # Con un proxy, el equipo puede no resolver nombres externos; se intenta el acceso de todos modos.
        Write-Verbose "El equipo no resolvió $Dominio"
    }

    $respuesta = $null
    try {
        $solicitud = [System.Net.WebRequest]::Create("https://$Dominio/")
        $solicitud.Timeout = $TiempoEspera * 1000
        $solicitud.ReadWriteTimeout = $TiempoEspera * 1000
        $solicitud.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'
        $respuesta = $solicitud.GetResponse()
    }
    catch {
        $causa = $_.Exception.GetBaseException()
        $web = $_.Exception
        while ($web -and $web -isnot [System.Net.WebException]) { $web = $web.InnerException }
        if ($web -and $web.Response) {
            $respuesta = $web.Response
        }
        elseif ($web) {
            return @{ Estado = 'Por verificar'; Detalle = "$($web.Status): $($causa.Message)" }
        }
        else {
            return @{ Estado = 'Por verificar'; Detalle = $causa.Message }
        }
    }

    try {
        $codigo = [int]$respuesta.StatusCode
        $final = $respuesta.ResponseUri.Host

        if ($TextoBloqueo) {
            # Se leen como máximo unos 200,000 caracteres, suficientes para una página de bloqueo.
            $lector = New-Object System.IO.StreamReader $respuesta.GetResponseStream()
            $bloque = New-Object char[] 200000
            $leidos = $lector.ReadBlock($bloque, 0, $bloque.Length)
            $contenido = New-Object string ($bloque, 0, $leidos)
            if ($contenido.IndexOf($TextoBloqueo, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
                return @{ Estado = 'Bloqueado'; Detalle = "Página de bloqueo del filtro (HTTP $codigo)" }
            }
        }

        if ($codigo -lt 400) {
            return @{ Estado = 'Accesible'; Detalle = "HTTP $codigo desde $final" }
        }
        return @{ Estado = 'Por verificar'; Detalle = "HTTP $codigo desde $final; puede ser del filtro o del propio sitio" }
    }
    catch {
        return @{ Estado = 'Por verificar'; Detalle = "Respondió, pero no se pudo leer: $($_.Exception.GetBaseException().Message)" }
    }
    finally {
        $respuesta.Close()
    }
}

# 2. Probar los sitios. TLS 1.2 se habilita solo durante la ejecución.
$protocoloAnterior = [System.Net.ServicePointManager]::SecurityProtocol
try {
    if ($protocoloAnterior -ne 0) {
        [System.Net.ServicePointManager]::SecurityProtocol = $protocoloAnterior -bor [System.Net.SecurityProtocolType]::Tls12
    }

    $resultados = foreach ($sitio in $sitios) {
        Write-Verbose "Probando $($sitio.Dominio)"
        $prueba = Get-EstadoSitio -Dominio $sitio.Dominio -TextoBloqueo $TextoBloqueo -TiempoEspera $TiempoEspera
        [PSCustomObject]@{
            Fecha     = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
            Equipo    = [System.Net.Dns]::GetHostName()
            Dominio   = $sitio.Dominio
            Categoria = $sitio.Categoria
            Control   = $sitio.Control
            Estado    = $prueba.Estado
            Detalle   = $prueba.Detalle
        }
    }
}
finally {
    [System.Net.ServicePointManager]::SecurityProtocol = $protocoloAnterior
}

# 3. Validar los sitios de control y guardar el libro.
$controles = @($resultados | Where-Object { $_.Control -match '^s' })
$evaluados = @($resultados | Where-Object { $_.Control -notmatch '^s' })

if (@($controles | Where-Object { $_.Estado -eq 'Accesible' }).Count -eq 0) {
    Write-Warning 'Ningún sitio de control respondió. Los resultados no son concluyentes: revise la conexión o el proxy.'
}
if (-not $TextoBloqueo) {
    Write-Warning 'No indicó TextoBloqueo. Abra en el navegador un sitio marcado como Accesible y confirme que no sea la página de bloqueo.'
}

Export-LibroExcel -Archivo $archivo -Hojas @(
    @{ Nombre = 'Sitios'; Datos = @($resultados) }
    @{ Nombre = 'Parámetros'; Datos = $datosEjecucion }
)

[PSCustomObject]@{
    SitiosEvaluados = $evaluados.Count
    Accesibles      = @($evaluados | Where-Object { $_.Estado -eq 'Accesible' }).Count
    Bloqueados      = @($evaluados | Where-Object { $_.Estado -eq 'Bloqueado' }).Count
    PorVerificar    = @($evaluados | Where-Object { $_.Estado -eq 'Por verificar' }).Count
    Archivo         = $archivo
    SHA256          = (Get-FileHash -LiteralPath $archivo -Algorithm SHA256).Hash
}
