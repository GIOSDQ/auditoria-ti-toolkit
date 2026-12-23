<#
.SYNOPSIS
    Convierte a Excel los resultados de las versiones de CMD de las pruebas de red.

.DESCRIPTION
    Lee el archivo de texto que generan Test-SegregacionRed.cmd, Test-PuertosSalida.cmd o
    Test-FiltradoWeb.cmd y crea un libro con una hoja por tabla y la hoja Parámetros.
    No repite la prueba ni modifica el archivo original.

    Para Get-InformacionEquipo.cmd use Get-InformacionEquipo.ps1 -ConvertirTexto.

.PARAMETER ArchivoTexto
    Archivo que se convertirá. Si se omite, se elige en una ventana.

.PARAMETER RutaSalida
    Carpeta o archivo .xlsx de salida. Si se omite, aparece el cuadro Guardar como.
    Debe estar fuera de cualquier repositorio de Git.

.EXAMPLE
    .\ConvertTo-ResultadoExcel.ps1

    Pide el archivo de texto y dónde guardar el libro en ventanas.

.EXAMPLE
    .\ConvertTo-ResultadoExcel.ps1 -ArchivoTexto "D:\Evidencias\PuertosSalida_PC01.txt" -RutaSalida "D:\Evidencias"

.OUTPUTS
    Libro de Excel (.xlsx) y un resumen en pantalla con su hash SHA256.

.NOTES
    Versión:      1.0.0
    Requisitos:   Windows PowerShell 5.1. No necesita Excel.
    Permisos:     Usuario estándar.
    ISO 27001:    No aplica; es una utilidad de apoyo.
    Uso:          Pensado para el equipo del auditor.
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$ArchivoTexto,

    [Parameter(Mandatory = $false)]
    [string]$RutaSalida
)

$ErrorActionPreference = 'Stop'
$version = '1.0.0'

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

function Select-ArchivoTexto {
    # Devuelve el archivo elegido, o nada si el usuario cancela.
    Initialize-Ventana
    $dialogo = New-Object System.Windows.Forms.OpenFileDialog
    $dialogo.Title = 'Seleccione el archivo generado por la versión de CMD'
    $dialogo.Filter = 'Archivo de texto (*.txt)|*.txt'
    $dialogo.RestoreDirectory = $true
    $duena = New-Object System.Windows.Forms.Form
    $duena.TopMost = $true
    try {
        if ($dialogo.ShowDialog($duena) -eq [System.Windows.Forms.DialogResult]::OK) { return $dialogo.FileName }
    }
    finally {
        $dialogo.Dispose()
        $duena.Dispose()
    }
}

# Los .cmd no llevan tildes; aquí se recuperan para que los textos coincidan con las versiones de PowerShell.
$tildes = @{
    'Version'                           = 'Versión'
    'Pagina de codigos'                 = 'Página de códigos'
    'Conexiones simultaneas'            = 'Conexiones simultáneas'
    'Administracion'                    = 'Administración'
    'Administracion visible'            = 'Administración visible'
    'Consola web de administracion'     = 'Consola web de administración'
    'Puertos de administracion visibles' = 'Puertos de administración visibles'
    'Video en linea'                    = 'Video en línea'
    'El DNS no resolvio el nombre'      = 'El DNS no resolvió el nombre'
    'No se encontro el proxy'           = 'No se encontró el proxy'
    'Conexion rechazada o sin ruta'     = 'Conexión rechazada o sin ruta'
    'Conexion segura interrumpida: TLS' = 'Conexión segura interrumpida: TLS'
    'Conexion interrumpida o rechazada por el proxy'        = 'Conexión interrumpida o rechazada por el proxy'
    'Certificado no confiable: puede haber inspeccion TLS' = 'Certificado no confiable: puede haber inspección TLS'
}

function Convert-Texto {
    param([string]$Texto)
    $limpio = $Texto.Trim()
    if ($tildes.ContainsKey($limpio)) { return $tildes[$limpio] }
    if ($limpio -match '^(0|[1-9]\d{0,8})$') { return [int]$limpio }
    return $limpio
}

# 1. Elegir el archivo y comprobar que sea uno de los esperados.
if (-not $ArchivoTexto) { $ArchivoTexto = Select-ArchivoTexto }
if (-not $ArchivoTexto) {
    Write-Warning 'Operación cancelada. No se convirtió nada.'
    return
}
$ArchivoTexto = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ArchivoTexto)

$primeras = @([System.IO.File]::ReadAllLines($ArchivoTexto, [System.Text.Encoding]::ASCII) | Select-Object -First 30)
if ($primeras.Count -eq 0 -or $primeras[0].Trim() -ne '#### RESULTADO DE CMD') {
    throw 'El archivo no fue generado por una de las pruebas de red en versión CMD.'
}
$pagina = $primeras | Where-Object { $_ -match '^Pagina de codigos: (\d+)' } | ForEach-Object { [int]$Matches[1] } | Select-Object -First 1
if ($null -eq $pagina) { throw 'El archivo no indica su página de códigos.' }

# 2. Separar los datos generales y las tablas.
$generales = [ordered]@{}
$tablas = [ordered]@{}
$filas = $null
$columnas = @()
$completo = $false

foreach ($linea in [System.IO.File]::ReadAllLines($ArchivoTexto, [System.Text.Encoding]::GetEncoding($pagina))) {
    if ($linea -match '^#### TABLA: (.+?)\s*$') {
        $filas = New-Object System.Collections.ArrayList
        $tablas[$Matches[1]] = $filas
        $columnas = @()
    }
    elseif ($linea.Trim() -eq '#### FIN') { $completo = $true }
    elseif ($linea.StartsWith('####') -or -not $linea.Trim()) { continue }
    elseif ($linea -match '^(Fecha de fin): (.*)$' -or ($null -eq $filas -and $linea -match '^([^:]+): ?(.*)$')) {
        $clave = $Matches[1]; $valor = $Matches[2].Trim()
        $generales[[string](Convert-Texto $clave)] = $valor
    }
    elseif ($null -eq $filas) { continue }
    elseif ($columnas.Count -eq 0) { $columnas = $linea.Trim().Split(',') }
    else {
        # La última columna conserva las comas que pueda tener.
        $partes = $linea.Split([char[]]',', $columnas.Count)
        $fila = [ordered]@{}
        for ($c = 0; $c -lt $columnas.Count; $c++) {
            $fila[$columnas[$c]] = $(if ($c -lt $partes.Count) { Convert-Texto $partes[$c] } else { '' })
        }
        [void]$filas.Add([PSCustomObject]$fila)
    }
}
if ($tablas.Count -eq 0) { throw 'El archivo no contiene resultados.' }
if (-not $completo) { Write-Warning 'El archivo está incompleto: la prueba se interrumpió antes de terminar. Repítala.' }

# 3. Elegir dónde guardar y crear el libro.
$nombreBase = [System.IO.Path]::GetFileNameWithoutExtension($ArchivoTexto)
$archivo = Get-ArchivoSalida -RutaSalida $RutaSalida -NombreSugerido "$nombreBase.xlsx"
if (-not $archivo) {
    Write-Warning 'Operación cancelada. No se convirtió nada.'
    return
}

$generales['Prueba completa'] = $(if ($completo) { 'Sí' } else { 'No' })
$generales['Convertido con'] = "ConvertTo-ResultadoExcel.ps1 $version"
$generales['Fecha de conversión'] = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
$generales['Archivo original'] = [System.IO.Path]::GetFileName($ArchivoTexto)
$generales['SHA256 del archivo original'] = (Get-FileHash -LiteralPath $ArchivoTexto -Algorithm SHA256).Hash

$hojas = @()
if ($tablas.Contains('Resumen')) { $hojas += @{ Nombre = 'Resumen'; Datos = @($tablas['Resumen']) } }
if ($tablas.Contains('Resultados')) {
    $hojas += @{ Nombre = 'Abiertos'; Datos = @($tablas['Resultados'] | Where-Object { $_.Estado -eq 'Abierto' } | Sort-Object Evaluacion, IPDestino, Puerto) }
}
foreach ($nombre in $tablas.Keys) {
    if ($nombre -ne 'Resumen') { $hojas += @{ Nombre = $nombre; Datos = @($tablas[$nombre]) } }
}
$hojas += @{ Nombre = 'Parámetros'; Datos = @($generales.Keys | ForEach-Object { [PSCustomObject]@{ Dato = $_; Valor = $generales[$_] } }) }
Export-LibroExcel -Archivo $archivo -Hojas $hojas

[PSCustomObject]@{
    Prueba   = $generales['Script']
    Hojas    = @($hojas | ForEach-Object { $_.Nombre }) -join ', '
    Completa = $completo
    Archivo  = $archivo
    SHA256   = (Get-FileHash -LiteralPath $archivo -Algorithm SHA256).Hash
}
