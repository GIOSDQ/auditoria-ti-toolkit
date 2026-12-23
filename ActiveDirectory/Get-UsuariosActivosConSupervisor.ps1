<#
.SYNOPSIS
    Exporta los usuarios activos de Active Directory con su supervisor asignado.

.DESCRIPTION
    Consulta las cuentas habilitadas del dominio y genera un libro de Excel con el nombre,
    la cuenta, el correo, el departamento, el puesto y el supervisor de cada una.
    También indica si la cuenta del supervisor está activa o deshabilitada.

    Es de solo lectura: no modifica Active Directory. Lo único que escribe es el libro de Excel.

.PARAMETER RutaSalida
    Carpeta o archivo .xlsx de salida. Si se omite, aparece el cuadro Guardar como.
    Debe estar fuera de cualquier repositorio de Git.

.PARAMETER Servidor
    Controlador de dominio o dominio que se consultará. Si se omite, se usa el del equipo.

.PARAMETER BaseBusqueda
    Nombre distinguido (DN) de la unidad organizativa que se revisará.
    Si se omite, se revisa todo el dominio.

.EXAMPLE
    .\Get-UsuariosActivosConSupervisor.ps1

    Pregunta dónde guardar el resultado en una ventana.

.EXAMPLE
    .\Get-UsuariosActivosConSupervisor.ps1 -RutaSalida "D:\Evidencias"

    Exporta los usuarios activos de todo el dominio.

.EXAMPLE
    .\Get-UsuariosActivosConSupervisor.ps1 -RutaSalida "D:\Evidencias" -BaseBusqueda "OU=Ventas,DC=ejemplo,DC=local"

    Exporta solo los usuarios activos de una unidad organizativa.

.OUTPUTS
    Libro de Excel (.xlsx) y un resumen en pantalla con los totales y el hash SHA256 del archivo.

.NOTES
    Versión:      2.0.0
    Requisitos:   Windows PowerShell 5.1 y módulo ActiveDirectory (RSAT).
    Permisos:     Usuario del dominio con lectura sobre Active Directory.
    ISO 27001:    Apoya la revisión de los controles A.5.16 (Gestión de identidades)
                  y A.5.18 (Derechos de acceso) de ISO/IEC 27001:2022.
    Uso:          Ejecutar solo con autorización documentada del cliente.
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$RutaSalida,

    [Parameter(Mandatory = $false)]
    [string]$Servidor,

    [Parameter(Mandatory = $false)]
    [string]$BaseBusqueda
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

# 1. Comprobar que el módulo esté disponible. No se instala nada en el equipo.
if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
    throw 'El módulo ActiveDirectory no está instalado. Use un equipo que tenga RSAT o un controlador de dominio.'
}
Import-Module ActiveDirectory

# 2. Elegir dónde guardar el resultado.
$archivo = Get-ArchivoSalida -RutaSalida $RutaSalida -NombreSugerido ('UsuariosActivosConSupervisor_{0}.xlsx' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
if (-not $archivo) {
    Write-Warning 'Operación cancelada. No se consultó nada.'
    return
}
$datosEjecucion = @(Get-DatosEjecucion -Script $PSCommandPath -Version $version -Opciones ([ordered]@{
    'Servidor' = $(if ($Servidor) { $Servidor } else { 'El del equipo' })
    'Base de búsqueda' = $(if ($BaseBusqueda) { $BaseBusqueda } else { 'Todo el dominio' })
}))

# 3. Consultar los usuarios activos.
$conexion = @{}
if ($Servidor) { $conexion['Server'] = $Servidor }

$consulta = @{
    Filter     = 'Enabled -eq $true'
    Properties = 'DisplayName', 'EmailAddress', 'Manager', 'Department', 'Title'
}
if ($BaseBusqueda) { $consulta['SearchBase'] = $BaseBusqueda }

Write-Verbose 'Consultando los usuarios activos.'
$usuarios = @(Get-ADUser @consulta @conexion)

if ($usuarios.Count -eq 0) {
    Write-Warning 'No se encontraron usuarios activos. No se generó ningún archivo.'
    return
}

# 4. Buscar cada supervisor una sola vez y armar el reporte.
$supervisores = @{}

$reporte = foreach ($usuario in $usuarios) {
    $nombreSupervisor = 'Sin supervisor asignado'
    $estadoSupervisor = 'No aplica'

    if ($usuario.Manager) {
        if (-not $supervisores.ContainsKey($usuario.Manager)) {
            try {
                $objeto = Get-ADObject -Identity $usuario.Manager -Properties displayName, userAccountControl @conexion

                $nombre = $objeto.displayName
                if (-not $nombre) { $nombre = $objeto.Name }

                # El bit 2 de userAccountControl indica que la cuenta está deshabilitada.
                $estado = 'Sin cuenta de usuario'
                if ($null -ne $objeto.userAccountControl) {
                    if ($objeto.userAccountControl -band 2) { $estado = 'Deshabilitado' } else { $estado = 'Activo' }
                }
                $supervisores[$usuario.Manager] = @{ Nombre = $nombre; Estado = $estado }
            }
            catch {
                Write-Warning "No se pudo consultar el supervisor de $($usuario.SamAccountName): $($_.Exception.Message)"
                $supervisores[$usuario.Manager] = @{ Nombre = $usuario.Manager; Estado = 'No se pudo consultar' }
            }
        }
        $nombreSupervisor = $supervisores[$usuario.Manager].Nombre
        $estadoSupervisor = $supervisores[$usuario.Manager].Estado
    }

    [PSCustomObject]@{
        Nombre           = $usuario.DisplayName
        Cuenta           = $usuario.SamAccountName
        Correo           = $usuario.EmailAddress
        Departamento     = $usuario.Department
        Puesto           = $usuario.Title
        Supervisor       = $nombreSupervisor
        EstadoSupervisor = $estadoSupervisor
    }
}

# 5. Guardar el libro y mostrar el resumen.
Export-LibroExcel -Archivo $archivo -Hojas @(
    @{ Nombre = 'Usuarios'; Datos = @($reporte | Sort-Object Nombre) }
    @{ Nombre = 'Parámetros'; Datos = $datosEjecucion }
)

[PSCustomObject]@{
    UsuariosActivos           = $usuarios.Count
    SinSupervisor             = @($reporte | Where-Object { $_.EstadoSupervisor -eq 'No aplica' }).Count
    SupervisorDeshabilitado   = @($reporte | Where-Object { $_.EstadoSupervisor -eq 'Deshabilitado' }).Count
    SupervisorSinConsultar    = @($reporte | Where-Object { $_.EstadoSupervisor -eq 'No se pudo consultar' }).Count
    Archivo                   = $archivo
    SHA256                    = (Get-FileHash -LiteralPath $archivo -Algorithm SHA256).Hash
}
