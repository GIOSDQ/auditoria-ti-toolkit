<#
.SYNOPSIS
    Recopila información del equipo, sus administradores locales y el dominio en un archivo de texto.

.DESCRIPTION
    Ejecuta comandos incluidos en Windows (whoami, systeminfo, ipconfig, net, netstat y nltest)
    y guarda sus respuestas en un solo archivo, con la hora y el código de salida de cada uno.

    No necesita módulos adicionales. Es de solo lectura: no modifica el equipo ni el dominio.
    Los grupos de administradores se buscan por su SID, por lo que funciona con Windows
    en español y en inglés.

.PARAMETER RutaSalida
    Carpeta donde se guardará el archivo. Debe estar fuera de cualquier repositorio de Git.

.PARAMETER OmitirDominio
    No ejecuta las consultas al dominio; recopila solo la información del equipo.

.EXAMPLE
    .\Get-InformacionEquipo.ps1 -RutaSalida "D:\Evidencias"

.EXAMPLE
    .\Get-InformacionEquipo.ps1 -RutaSalida "D:\Evidencias" -OmitirDominio

.OUTPUTS
    Archivo de texto en UTF-8 y un resumen en pantalla con su hash SHA256.

.NOTES
    Versión:      1.0.0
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
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$RutaSalida,

    [Parameter(Mandatory = $false)]
    [switch]$OmitirDominio
)

$ErrorActionPreference = 'Stop'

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

# 1. Obtener el nombre real del grupo local de administradores a partir de su SID.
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

# 2. Agregar las consultas al dominio, si corresponde.
if (-not $OmitirDominio) {
    $sistema = Get-CimInstance -ClassName Win32_ComputerSystem
    if ($sistema.PartOfDomain) {
        $consultas += @{ Titulo = 'Política de cuentas del dominio'; Programa = 'net.exe';    Argumentos = @('accounts', '/domain') }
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

# 3. Ejecutar las consultas y armar el reporte.
$resultados = foreach ($consulta in $consultas) {
    Write-Verbose "Consultando: $($consulta.Titulo)"
    Invoke-Consulta @consulta
}

$lineas = @(
    "Equipo:  $env:COMPUTERNAME"
    "Usuario: $env:USERDOMAIN\$env:USERNAME"
    "Fecha:   $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
)
foreach ($resultado in $resultados) {
    $lineas += ''
    $lineas += '=' * 70
    $lineas += $resultado.Titulo
    $lineas += "Comando: $($resultado.Comando)"
    $lineas += "Hora: $($resultado.Hora) | Código de salida: $($resultado.Codigo)"
    $lineas += '=' * 70
    $lineas += $resultado.Texto
}

# 4. Guardar el archivo y mostrar el resumen.
$archivo = Join-Path $rutaCompleta ('InformacionEquipo_{0}_{1}.txt' -f $env:COMPUTERNAME, (Get-Date -Format 'yyyyMMdd_HHmmss'))
$lineas | Out-File -LiteralPath $archivo -Encoding UTF8 -Width 500

[PSCustomObject]@{
    Consultas       = @($resultados).Count
    ConError        = @($resultados | Where-Object { $_.Codigo -ne 0 }).Count
    Archivo         = $archivo
    SHA256          = (Get-FileHash -LiteralPath $archivo -Algorithm SHA256).Hash
}
