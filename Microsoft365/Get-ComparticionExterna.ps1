<#
.SYNOPSIS
    Exporta los eventos de contenido compartido con externos en SharePoint y OneDrive.

.DESCRIPTION
    Busca en el registro de auditoría unificado de Microsoft 365 las invitaciones a invitados
    y los enlaces anónimos creados en el período indicado.

    Cada búsqueda devuelve 5,000 eventos como máximo. Si un período alcanza ese límite, el script
    lo divide a la mitad y repite la búsqueda, para no perder eventos sin avisar.

    Es de solo lectura: no modifica Microsoft 365.

.PARAMETER RutaSalida
    Carpeta o archivo .xlsx de salida. Si se omite, aparece el cuadro Guardar como.
    Debe estar fuera de cualquier repositorio de Git.

.PARAMETER Dias
    Días hacia atrás que se revisarán. Por defecto: 90. Lo disponible depende de la retención
    del registro de auditoría de la organización.

.PARAMETER Servicio
    Todos, SharePoint u OneDrive. Por defecto: Todos.

.EXAMPLE
    .\Get-ComparticionExterna.ps1

    Pregunta dónde guardar el resultado en una ventana.

.EXAMPLE
    .\Get-ComparticionExterna.ps1 -RutaSalida "D:\Evidencias"

.EXAMPLE
    .\Get-ComparticionExterna.ps1 -RutaSalida "D:\Evidencias" -Dias 30 -Servicio OneDrive

.OUTPUTS
    Libro de Excel (.xlsx) y un resumen en pantalla con los totales y el hash SHA256.

.NOTES
    Versión:      2.0.0
    Requisitos:   Windows PowerShell 5.1 y módulo ExchangeOnlineManagement 3 o posterior.
    Permisos:     Rol View-Only Audit Logs o Audit Logs en Exchange Online.
    ISO 27001:    Apoya la revisión de los controles A.5.14 (Transferencia de información)
                  y A.8.3 (Restricción de acceso a la información) de ISO/IEC 27001:2022.
    Uso:          Ejecutar solo con autorización documentada del cliente.
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$RutaSalida,

    [Parameter(Mandatory = $false)]
    [ValidateRange(1, 365)]
    [int]$Dias = 90,

    [Parameter(Mandatory = $false)]
    [ValidateSet('Todos', 'SharePoint', 'OneDrive')]
    [string]$Servicio = 'Todos'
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

if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    throw 'Falta el módulo ExchangeOnlineManagement. Instálelo con: Install-Module ExchangeOnlineManagement -Scope CurrentUser'
}
Import-Module ExchangeOnlineManagement

$archivo = Get-ArchivoSalida -RutaSalida $RutaSalida -NombreSugerido ('ComparticionExterna_{0}.xlsx' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
if (-not $archivo) {
    Write-Warning 'Operación cancelada. No se consultó nada.'
    return
}
$datosEjecucion = @(Get-DatosEjecucion -Script $PSCommandPath -Version $version -Opciones ([ordered]@{
    'Días' = $Dias
    'Servicio' = $Servicio
}))

$limite = 5000
$operaciones = 'SharingInvitationCreated', 'AnonymousLinkCreated', 'AddedToSecureLink'
$incompletos = New-Object System.Collections.Generic.List[string]

# 1. Usar la conexión existente o abrir una nueva.
$conexionPropia = $false
if (-not (Get-ConnectionInformation | Where-Object { $_.State -eq 'Connected' })) {
    Connect-ExchangeOnline -ShowBanner:$false
    $conexionPropia = $true
}

try {
    if (-not (Get-AdminAuditLogConfig).UnifiedAuditLogIngestionEnabled) {
        Write-Warning 'El registro de auditoría está deshabilitado. La ausencia de eventos no significa que no se haya compartido contenido.'
    }

    # 2. Recorrer el período por días. El registro trabaja en hora UTC.
    $fin = (Get-Date).ToUniversalTime()
    $inicio = $fin.AddDays(-$Dias)

    $pendientes = New-Object System.Collections.Stack
    $corte = $inicio
    while ($corte -lt $fin) {
        $siguiente = $corte.AddDays(1)
        if ($siguiente -gt $fin) { $siguiente = $fin }
        $pendientes.Push(@{ Desde = $corte; Hasta = $siguiente })
        $corte = $siguiente
    }

    $eventos = @{}
    while ($pendientes.Count -gt 0) {
        $tramo = $pendientes.Pop()
        Write-Verbose ('Consultando de {0:s} a {1:s} UTC' -f $tramo.Desde, $tramo.Hasta)
        $lote = @(Search-UnifiedAuditLog -StartDate $tramo.Desde -EndDate $tramo.Hasta -Operations $operaciones -ResultSize $limite)

        if ($lote.Count -ge $limite) {
            $duracion = $tramo.Hasta - $tramo.Desde
            if ($duracion.TotalMinutes -gt 2) {
                $mitad = $tramo.Desde.AddSeconds([math]::Floor($duracion.TotalSeconds / 2))
                $pendientes.Push(@{ Desde = $tramo.Desde; Hasta = $mitad })
                $pendientes.Push(@{ Desde = $mitad; Hasta = $tramo.Hasta })
                continue
            }
            $incompletos.Add(('{0:s} a {1:s} UTC' -f $tramo.Desde, $tramo.Hasta))
        }

        # La identidad evita duplicados en el límite entre dos tramos.
        foreach ($registro in $lote) { $eventos[[string]$registro.Identity] = $registro }
    }
}
finally {
    if ($conexionPropia) { Disconnect-ExchangeOnline -Confirm:$false }
}

# 3. Conservar lo compartido con invitados o mediante enlaces anónimos.
$reporte = @(foreach ($registro in $eventos.Values) {
    $datos = $registro.AuditData | ConvertFrom-Json
    if ($Servicio -ne 'Todos' -and $datos.Workload -ne $Servicio) { continue }

    if ($datos.Operation -eq 'AnonymousLinkCreated') {
        $destinatario = 'Cualquiera con el enlace'
    }
    elseif ($datos.TargetUserOrGroupType -eq 'Guest') {
        $destinatario = $datos.TargetUserOrGroupName
    }
    else {
        continue
    }

    [PSCustomObject]@{
        FechaUTC       = ([datetime]$datos.CreationTime).ToString('yyyy-MM-dd HH:mm:ss')
        CompartidoPor  = $datos.UserId
        CompartidoCon  = $destinatario
        Operacion      = $datos.Operation
        TipoElemento   = $datos.ItemType
        Elemento       = $datos.ObjectId
        Sitio          = $datos.SiteUrl
        Servicio       = $datos.Workload
        DatosOriginales = $registro.AuditData
    }
})

foreach ($tramo in $incompletos) {
    Write-Warning "Puede haber eventos sin incluir en el tramo $tramo."
}
if ($reporte.Count -eq 0) {
    Write-Warning 'No se encontraron eventos. No se generó ningún archivo.'
    return
}

# 4. Guardar el libro y mostrar el resumen.
Export-LibroExcel -Archivo $archivo -Hojas @(
    @{ Nombre = 'Eventos'; Datos = @($reporte | Sort-Object FechaUTC) }
    @{ Nombre = 'Parámetros'; Datos = $datosEjecucion }
)

[PSCustomObject]@{
    DesdeUTC          = $inicio.ToString('yyyy-MM-dd HH:mm')
    HastaUTC          = $fin.ToString('yyyy-MM-dd HH:mm')
    Eventos           = $reporte.Count
    EnlacesAnonimos   = @($reporte | Where-Object { $_.Operacion -eq 'AnonymousLinkCreated' }).Count
    TramosIncompletos = $incompletos.Count
    Archivo           = $archivo
    SHA256            = (Get-FileHash -LiteralPath $archivo -Algorithm SHA256).Hash
}
