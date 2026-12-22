<#
.SYNOPSIS
    Exporta los usuarios activos de Active Directory con su supervisor asignado.

.DESCRIPTION
    Consulta las cuentas habilitadas del dominio y genera un archivo CSV con el nombre,
    la cuenta, el correo, el departamento, el puesto y el supervisor de cada una.
    También indica si la cuenta del supervisor está activa o deshabilitada.

    Es de solo lectura: no modifica Active Directory. Lo único que escribe es el CSV
    y, si no existe, la carpeta de salida.

.PARAMETER RutaSalida
    Carpeta donde se guardará el CSV. Debe estar fuera de cualquier repositorio de Git,
    porque el resultado contiene datos de personas y es evidencia de auditoría.

.PARAMETER Servidor
    Controlador de dominio o dominio que se consultará. Si se omite, se usa el del equipo.

.PARAMETER BaseBusqueda
    Nombre distinguido (DN) de la unidad organizativa que se revisará.
    Si se omite, se revisa todo el dominio.

.EXAMPLE
    .\Get-UsuariosActivosConSupervisor.ps1 -RutaSalida "D:\Evidencias"

    Exporta los usuarios activos de todo el dominio.

.EXAMPLE
    .\Get-UsuariosActivosConSupervisor.ps1 -RutaSalida "D:\Evidencias" -BaseBusqueda "OU=Ventas,DC=ejemplo,DC=local"

    Exporta solo los usuarios activos de una unidad organizativa.

.OUTPUTS
    Archivo CSV en UTF-8 y un resumen en pantalla con los totales y el hash SHA256 del CSV.

.NOTES
    Versión:      1.0.0
    Requisitos:   Windows PowerShell 5.1 y módulo ActiveDirectory (RSAT).
    Permisos:     Usuario del dominio con lectura sobre Active Directory.
    ISO 27001:    Apoya la revisión de los controles A.5.16 (Gestión de identidades)
                  y A.5.18 (Derechos de acceso) de ISO/IEC 27001:2022.
    Uso:          Ejecutar solo con autorización documentada del cliente.
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$RutaSalida,

    [Parameter(Mandatory = $false)]
    [string]$Servidor,

    [Parameter(Mandatory = $false)]
    [string]$BaseBusqueda
)

$ErrorActionPreference = 'Stop'

# 1. Comprobar que el módulo esté disponible. No se instala nada en el equipo.
if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
    throw 'El módulo ActiveDirectory no está instalado. Use un equipo que tenga RSAT o un controlador de dominio.'
}
Import-Module ActiveDirectory

# 2. Rechazar una carpeta de salida que esté dentro de un repositorio de Git.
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

# 5. Exportar el CSV y mostrar el resumen.
$archivo = Join-Path $rutaCompleta ('UsuariosActivosConSupervisor_{0}.csv' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
$reporte | Sort-Object Nombre | Export-Csv -LiteralPath $archivo -NoTypeInformation -Encoding UTF8

[PSCustomObject]@{
    UsuariosActivos           = $usuarios.Count
    SinSupervisor             = @($reporte | Where-Object { $_.EstadoSupervisor -eq 'No aplica' }).Count
    SupervisorDeshabilitado   = @($reporte | Where-Object { $_.EstadoSupervisor -eq 'Deshabilitado' }).Count
    SupervisorSinConsultar    = @($reporte | Where-Object { $_.EstadoSupervisor -eq 'No se pudo consultar' }).Count
    Archivo                   = $archivo
    SHA256                    = (Get-FileHash -LiteralPath $archivo -Algorithm SHA256).Hash
}
