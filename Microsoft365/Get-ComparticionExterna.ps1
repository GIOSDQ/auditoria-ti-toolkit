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
    Carpeta donde se guardará el CSV. Debe estar fuera de cualquier repositorio de Git.

.PARAMETER Dias
    Días hacia atrás que se revisarán. Por defecto: 90. Lo disponible depende de la retención
    del registro de auditoría de la organización.

.PARAMETER Servicio
    Todos, SharePoint u OneDrive. Por defecto: Todos.

.EXAMPLE
    .\Get-ComparticionExterna.ps1 -RutaSalida "D:\Evidencias"

.EXAMPLE
    .\Get-ComparticionExterna.ps1 -RutaSalida "D:\Evidencias" -Dias 30 -Servicio OneDrive

.OUTPUTS
    Archivo CSV en UTF-8 y un resumen en pantalla con los totales y el hash SHA256.

.NOTES
    Versión:      1.0.0
    Requisitos:   Windows PowerShell 5.1 y módulo ExchangeOnlineManagement 3 o posterior.
    Permisos:     Rol View-Only Audit Logs o Audit Logs en Exchange Online.
    ISO 27001:    Apoya la revisión de los controles A.5.14 (Transferencia de información)
                  y A.8.3 (Restricción de acceso a la información) de ISO/IEC 27001:2022.
    Uso:          Ejecutar solo con autorización documentada del cliente.
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$RutaSalida,

    [Parameter(Mandatory = $false)]
    [ValidateRange(1, 365)]
    [int]$Dias = 90,

    [Parameter(Mandatory = $false)]
    [ValidateSet('Todos', 'SharePoint', 'OneDrive')]
    [string]$Servicio = 'Todos'
)

$ErrorActionPreference = 'Stop'

if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    throw 'Falta el módulo ExchangeOnlineManagement. Instálelo con: Install-Module ExchangeOnlineManagement -Scope CurrentUser'
}
Import-Module ExchangeOnlineManagement

# Rechazar una carpeta de salida que esté dentro de un repositorio de Git.
$rutaCompleta = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($RutaSalida)
$carpeta = $rutaCompleta
while ($carpeta) {
    if (Test-Path -LiteralPath (Join-Path $carpeta '.git')) {
        throw "La carpeta de salida está dentro de un repositorio de Git ($carpeta). Elija otra para no publicar evidencias."
    }
    $carpeta = [System.IO.Path]::GetDirectoryName($carpeta)
}
if (-not (Test-Path -LiteralPath $rutaCompleta)) {
    New-Item -Path $rutaCompleta -ItemType Directory | Out-Null
}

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

# 4. Exportar el CSV y mostrar el resumen.
$archivo = Join-Path $rutaCompleta ('ComparticionExterna_{0}.csv' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
$reporte | Sort-Object FechaUTC | Export-Csv -LiteralPath $archivo -NoTypeInformation -Encoding UTF8

[PSCustomObject]@{
    DesdeUTC          = $inicio.ToString('yyyy-MM-dd HH:mm')
    HastaUTC          = $fin.ToString('yyyy-MM-dd HH:mm')
    Eventos           = $reporte.Count
    EnlacesAnonimos   = @($reporte | Where-Object { $_.Operacion -eq 'AnonymousLinkCreated' }).Count
    TramosIncompletos = $incompletos.Count
    Archivo           = $archivo
    SHA256            = (Get-FileHash -LiteralPath $archivo -Algorithm SHA256).Hash
}
