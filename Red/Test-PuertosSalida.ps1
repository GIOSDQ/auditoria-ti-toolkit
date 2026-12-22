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
    Carpeta donde se guardará el CSV. Debe estar fuera de cualquier repositorio de Git.

.PARAMETER Servidor
    Servidor externo de prueba. Por defecto, portquiz.net, un servicio público de terceros.
    Lo ideal es usar un servidor propio.

.PARAMETER Puerto
    Puertos TCP que se probarán.

.PARAMETER TiempoEspera
    Milisegundos que se esperan por cada puerto. Por defecto: 3000.

.EXAMPLE
    .\Test-PuertosSalida.ps1 -RutaSalida "D:\Evidencias"

.EXAMPLE
    .\Test-PuertosSalida.ps1 -RutaSalida "D:\Evidencias" -Servidor "prueba.ejemplo.com" -Puerto 22, 443, 3389

.OUTPUTS
    Archivo CSV en UTF-8 y un resumen en pantalla con los totales y el hash SHA256.

.NOTES
    Versión:      1.0.0
    Requisitos:   Windows PowerShell 5.1.
    Permisos:     Usuario estándar.
    ISO 27001:    Apoya la revisión del control A.8.20 (Seguridad de redes) de ISO/IEC 27001:2022.
    Uso:          Ejecutar solo con autorización documentada del cliente.
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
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

# 4. Exportar el CSV y mostrar el resumen.
$archivo = Join-Path $rutaCompleta ('PuertosSalida_{0}_{1}.csv' -f [System.Net.Dns]::GetHostName(), (Get-Date -Format 'yyyyMMdd_HHmmss'))
$resultados | Export-Csv -LiteralPath $archivo -NoTypeInformation -Encoding UTF8

[PSCustomObject]@{
    PuertosProbados = @($resultados).Count
    Permitidos      = $permitidos
    Rechazados      = @($resultados | Where-Object { $_.Resultado -eq 'Rechazado' }).Count
    SinRespuesta    = @($resultados | Where-Object { $_.Resultado -eq 'Sin respuesta' }).Count
    Archivo         = $archivo
    SHA256          = (Get-FileHash -LiteralPath $archivo -Algorithm SHA256).Hash
}
