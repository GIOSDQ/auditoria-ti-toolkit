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
    Carpeta donde se guardará el CSV. Debe estar fuera de cualquier repositorio de Git.

.PARAMETER ListaSitios
    Archivo CSV con las columnas Dominio, Categoria y Control (Si o No).
    Si se omite, se usa la lista incluida.

.PARAMETER TextoBloqueo
    Texto que aparece en la página de bloqueo del filtro del cliente, por ejemplo "Web Page Blocked".
    Sin este dato, una página de bloqueo puede confundirse con un sitio accesible.

.PARAMETER TiempoEspera
    Segundos que se esperan por cada sitio. Por defecto: 10.

.EXAMPLE
    .\Test-FiltradoWeb.ps1 -RutaSalida "D:\Evidencias" -TextoBloqueo "Web Page Blocked"

.EXAMPLE
    .\Test-FiltradoWeb.ps1 -RutaSalida "D:\Evidencias" -ListaSitios "D:\Listas\sitios.csv"

.OUTPUTS
    Archivo CSV en UTF-8 y un resumen en pantalla con los totales y el hash SHA256.

.NOTES
    Versión:      1.0.0
    Requisitos:   Windows PowerShell 5.1.
    Permisos:     Usuario estándar.
    ISO 27001:    Apoya la revisión del control A.8.23 (Filtrado web) de ISO/IEC 27001:2022.
    Uso:          Ejecutar solo con autorización documentada del cliente. Los accesos quedarán
                  registrados a nombre del usuario que ejecuta el script: avise antes.
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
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

# 3. Validar los sitios de control y exportar.
$controles = @($resultados | Where-Object { $_.Control -match '^s' })
$evaluados = @($resultados | Where-Object { $_.Control -notmatch '^s' })

if (@($controles | Where-Object { $_.Estado -eq 'Accesible' }).Count -eq 0) {
    Write-Warning 'Ningún sitio de control respondió. Los resultados no son concluyentes: revise la conexión o el proxy.'
}
if (-not $TextoBloqueo) {
    Write-Warning 'No indicó TextoBloqueo. Abra en el navegador un sitio marcado como Accesible y confirme que no sea la página de bloqueo.'
}

$archivo = Join-Path $rutaCompleta ('FiltradoWeb_{0}_{1}.csv' -f [System.Net.Dns]::GetHostName(), (Get-Date -Format 'yyyyMMdd_HHmmss'))
$resultados | Export-Csv -LiteralPath $archivo -NoTypeInformation -Encoding UTF8

[PSCustomObject]@{
    SitiosEvaluados = $evaluados.Count
    Accesibles      = @($evaluados | Where-Object { $_.Estado -eq 'Accesible' }).Count
    Bloqueados      = @($evaluados | Where-Object { $_.Estado -eq 'Bloqueado' }).Count
    PorVerificar    = @($evaluados | Where-Object { $_.Estado -eq 'Por verificar' }).Count
    Archivo         = $archivo
    SHA256          = (Get-FileHash -LiteralPath $archivo -Algorithm SHA256).Hash
}
