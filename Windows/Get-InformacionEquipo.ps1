<#
.SYNOPSIS
    Recopila información del equipo, sus administradores locales y el dominio en un libro de Excel.

.DESCRIPTION
    Ejecuta comandos incluidos en Windows (whoami, systeminfo, ipconfig, net, netstat y nltest)
    y guarda la respuesta de cada uno en su propia hoja, con la hora y el código de salida en la hoja Resumen.

    No necesita módulos adicionales. Es de solo lectura: no modifica el equipo ni el dominio.
    Los grupos de administradores se buscan por su SID, por lo que funciona con Windows
    en español y en inglés.

    Si PowerShell no está permitido en el equipo y la autorización cubre el uso de CMD,
    Get-InformacionEquipo.cmd hace las mismas consultas y guarda un archivo de texto. Con
    -ConvertirTexto, este script convierte ese archivo al mismo libro de Excel.

.PARAMETER RutaSalida
    Carpeta o archivo .xlsx de salida. Si se omite, aparece el cuadro Guardar como.
    Debe estar fuera de cualquier repositorio de Git.

.PARAMETER OmitirDominio
    No ejecuta las consultas al dominio; recopila solo la información del equipo.

.PARAMETER ConvertirTexto
    No consulta el equipo: convierte a Excel un archivo generado por Get-InformacionEquipo.cmd.
    El archivo se elige en una ventana.

.PARAMETER ArchivoTexto
    Archivo que se convertirá, para no usar la ventana.

.EXAMPLE
    .\Get-InformacionEquipo.ps1

    Pregunta dónde guardar el resultado en una ventana.

.EXAMPLE
    .\Get-InformacionEquipo.ps1 -RutaSalida "D:\Evidencias"

.EXAMPLE
    .\Get-InformacionEquipo.ps1 -RutaSalida "D:\Evidencias" -OmitirDominio

.EXAMPLE
    .\Get-InformacionEquipo.ps1 -ConvertirTexto

    Convierte a Excel el archivo que generó la versión de CMD.

.OUTPUTS
    Libro de Excel (.xlsx) con una hoja por consulta y un resumen en pantalla con su hash SHA256.

.NOTES
    Versión:      2.0.0
    Requisitos:   Windows PowerShell 5.1.
    Permisos:     Usuario estándar. Las consultas al dominio requieren una cuenta del dominio.
    ISO 27001:    Apoya la revisión de los controles A.5.18 (Derechos de acceso),
                  A.8.2 (Derechos de acceso privilegiado) y A.8.9 (Gestión de la configuración)
                  de ISO/IEC 27001:2022.
    Uso:          Ejecutar solo con autorización documentada del cliente. Un EDR puede generar
                  alertas por estas consultas: avise antes al equipo de seguridad.
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$RutaSalida,

    [Parameter(Mandatory = $false)]
    [switch]$OmitirDominio,

    [Parameter(Mandatory = $false)]
    [switch]$ConvertirTexto,

    [Parameter(Mandatory = $false)]
    [string]$ArchivoTexto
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

function Invoke-Consulta {
    param([string]$Titulo, [string]$Programa, [string[]]$Argumentos)

    # Los programas externos escriben avisos en la salida de error; no deben detener el script.
    $ErrorActionPreference = 'Continue'
    $codigo = $null
    try {
        $texto = & $Programa @Argumentos 2>&1 | ForEach-Object { "$_" }
        $codigo = $LASTEXITCODE
    }
    catch {
        $texto = "No se pudo ejecutar: $($_.Exception.Message)"
        $codigo = 'Error'
    }

    [PSCustomObject]@{
        Titulo  = $Titulo
        Comando = ("$Programa $($Argumentos -join ' ')").Trim()
        Hora    = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        Codigo  = $codigo
        Texto   = @($texto)
    }
}

function Select-ArchivoTexto {
    # Devuelve el archivo elegido, o nada si el usuario cancela.
    Initialize-Ventana
    $dialogo = New-Object System.Windows.Forms.OpenFileDialog
    $dialogo.Title = 'Seleccione el archivo generado por Get-InformacionEquipo.cmd'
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

function Import-ResultadoCmd {
    # Lee el archivo de la versión de CMD y devuelve sus datos generales y sus consultas.
    param([string]$Ruta)

    # La página de códigos figura en el encabezado, que no lleva tildes salvo en el nombre del usuario.
    $primeras = [System.IO.File]::ReadAllLines($Ruta, [System.Text.Encoding]::ASCII)
    if ($primeras.Count -eq 0 -or $primeras[0].Trim() -ne '#### INFORMACION DEL EQUIPO') {
        throw 'El archivo no fue generado por Get-InformacionEquipo.cmd.'
    }
    $pagina = $primeras | Select-Object -First 20 | Where-Object { $_ -match '^Pagina de codigos: (\d+)' } | ForEach-Object { [int]$Matches[1] } | Select-Object -First 1
    if (-not $pagina) { throw 'El archivo no indica su página de códigos.' }

    # Los nombres con tildes quedan iguales a los de la versión de PowerShell.
    $tildes = @{
        'Configuracion de red' = 'Configuración de red'
        'Politica de cuentas'  = 'Política de cuentas'
        'Version'              = 'Versión'
        'Pagina de codigos'    = 'Página de códigos'
    }
    $generales = [ordered]@{}
    $consultasLeidas = New-Object System.Collections.ArrayList
    $actual = $null

    foreach ($linea in [System.IO.File]::ReadAllLines($Ruta, [System.Text.Encoding]::GetEncoding($pagina))) {
        if ($linea -match '^#### SECCION: (.+?)\s*$') {
            $titulo = $Matches[1]
            if ($tildes.ContainsKey($titulo)) { $titulo = $tildes[$titulo] }
            $actual = [PSCustomObject]@{ Titulo = $titulo; Comando = ''; Hora = ''; Codigo = 'Incompleta'; Texto = New-Object System.Collections.ArrayList }
            [void]$consultasLeidas.Add($actual)
        }
        elseif ($actual -and $linea -match '^#### CODIGO: (-?\d+)') {
            $actual.Codigo = [int]$Matches[1]
            $actual = $null
        }
        elseif ($actual) {
            if (-not $actual.Comando -and $linea -match '^Comando: (.*)$') { $actual.Comando = $Matches[1].Trim() }
            elseif (-not $actual.Hora -and $linea -match '^Hora: (.*)$') { $actual.Hora = $Matches[1].Trim() }
            else { [void]$actual.Texto.Add($linea) }
        }
        elseif ($consultasLeidas.Count -eq 0 -and $linea -match '^([^:#]+): (.*)$') {
            $clave = $Matches[1]
            if ($tildes.ContainsKey($clave)) { $clave = $tildes[$clave] }
            $generales[$clave] = $Matches[2].Trim()
        }
    }
    if ($consultasLeidas.Count -eq 0) { throw 'El archivo no contiene consultas.' }
    return @{ Generales = $generales; Consultas = @($consultasLeidas) }
}

# 1. Si se pidió convertir un archivo de la versión de CMD, elegirlo y leerlo.
$leido = $null
if ($ConvertirTexto -or $ArchivoTexto) {
    if (-not $ArchivoTexto) { $ArchivoTexto = Select-ArchivoTexto }
    if (-not $ArchivoTexto) {
        Write-Warning 'Operación cancelada. No se convirtió nada.'
        return
    }
    $ArchivoTexto = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ArchivoTexto)
    $leido = Import-ResultadoCmd -Ruta $ArchivoTexto
}

# 2. Elegir dónde guardar el resultado.
$nombreEquipo = [Environment]::MachineName
if ($leido) { $nombreEquipo = $leido.Generales['Equipo'] }
$archivo = Get-ArchivoSalida -RutaSalida $RutaSalida -NombreSugerido ('InformacionEquipo_{0}_{1}.xlsx' -f $nombreEquipo, (Get-Date -Format 'yyyyMMdd_HHmmss'))
if (-not $archivo) {
    Write-Warning 'Operación cancelada. No se consultó nada.'
    return
}

if ($leido) {
    # La hoja Parámetros describe la ejecución en el equipo auditado y, al final, la conversión.
    $resultados = $leido.Consultas
    $leido.Generales['Convertido con'] = "Get-InformacionEquipo.ps1 $version"
    $leido.Generales['Fecha de conversión'] = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $leido.Generales['Archivo original'] = [System.IO.Path]::GetFileName($ArchivoTexto)
    $leido.Generales['SHA256 del archivo original'] = (Get-FileHash -LiteralPath $ArchivoTexto -Algorithm SHA256).Hash
    $datosEjecucion = @($leido.Generales.Keys | ForEach-Object { [PSCustomObject]@{ Dato = $_; Valor = $leido.Generales[$_] } })
}
else {
    $datosEjecucion = @(Get-DatosEjecucion -Script $PSCommandPath -Version $version -Opciones ([ordered]@{
        'Omitir dominio' = $(if ($OmitirDominio) { 'Sí' } else { 'No' })
    }))

    # 3. Obtener el nombre real del grupo local de administradores a partir de su SID.
    $sidLocal = New-Object System.Security.Principal.SecurityIdentifier 'S-1-5-32-544'
    $grupoLocal = $sidLocal.Translate([System.Security.Principal.NTAccount]).Value.Split('\')[-1]

    $consultas = @(
        @{ Titulo = 'Usuario actual';           Programa = 'whoami.exe';     Argumentos = @('/all') }
        @{ Titulo = 'Sistema';                  Programa = 'systeminfo.exe'; Argumentos = @() }
        @{ Titulo = 'Configuración de red';     Programa = 'ipconfig.exe';   Argumentos = @('/all') }
        @{ Titulo = 'Usuarios locales';         Programa = 'net.exe';        Argumentos = @('user') }
        @{ Titulo = 'Administradores locales';  Programa = 'net.exe';        Argumentos = @('localgroup', $grupoLocal) }
        @{ Titulo = 'Carpetas compartidas';     Programa = 'net.exe';        Argumentos = @('share') }
        @{ Titulo = 'Conexiones de red';        Programa = 'netstat.exe';    Argumentos = @('-ano') }
    )

    # 4. Agregar las consultas al dominio, si corresponde.
    if (-not $OmitirDominio) {
        $sistema = Get-CimInstance -ClassName Win32_ComputerSystem
        if ($sistema.PartOfDomain) {
            $consultas += @{ Titulo = 'Política de cuentas'; Programa = 'net.exe';    Argumentos = @('accounts', '/domain') }
            $consultas += @{ Titulo = 'Usuarios del dominio';            Programa = 'net.exe';    Argumentos = @('user', '/domain') }
            $consultas += @{ Titulo = 'Grupos del dominio';              Programa = 'net.exe';    Argumentos = @('group', '/domain') }
            $consultas += @{ Titulo = 'Controladores de dominio';        Programa = 'nltest.exe'; Argumentos = @("/dclist:$($sistema.Domain)") }

            try {
                # El grupo de administradores del dominio siempre termina en 512.
                $sidDominio = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.AccountDomainSid
                $sidAdmins = New-Object System.Security.Principal.SecurityIdentifier "$sidDominio-512"
                $grupoDominio = $sidAdmins.Translate([System.Security.Principal.NTAccount]).Value.Split('\')[-1]
                $consultas += @{ Titulo = 'Administradores del dominio'; Programa = 'net.exe'; Argumentos = @('group', $grupoDominio, '/domain') }
            }
            catch {
                Write-Warning 'No se pudo identificar el grupo de administradores del dominio. Use una cuenta del dominio.'
            }
        }
        else {
            Write-Warning 'El equipo no pertenece a un dominio. Se recopila solo la información local.'
        }
    }

    # 5. Ejecutar las consultas. Cada una ocupa su propia hoja.
    $resultados = @(foreach ($consulta in $consultas) {
        Write-Verbose "Consultando: $($consulta.Titulo)"
        Invoke-Consulta @consulta
    })
}

$hojas = @(
    @{ Nombre = 'Resumen'; Datos = @($resultados | Select-Object @{ n = 'Consulta'; e = { $_.Titulo } }, Comando, Hora, @{ n = 'CodigoSalida'; e = { $_.Codigo } }) }
)
foreach ($resultado in $resultados) {
    $hojas += @{ Nombre = $resultado.Titulo; Datos = @($resultado.Texto | ForEach-Object { [PSCustomObject]@{ Respuesta = $_ } }) }
}
$hojas += @{ Nombre = 'Parámetros'; Datos = $datosEjecucion }

# 6. Guardar el libro y mostrar el resumen.
Export-LibroExcel -Archivo $archivo -Hojas $hojas

[PSCustomObject]@{
    Consultas = $resultados.Count
    ConError  = @($resultados | Where-Object { $_.Codigo -ne 0 }).Count
    Archivo   = $archivo
    SHA256    = (Get-FileHash -LiteralPath $archivo -Algorithm SHA256).Hash
}
