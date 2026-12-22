<#
.SYNOPSIS
    Convierte documentos PDF, Word, Excel o PowerPoint a Markdown.

.DESCRIPTION
    Recorre una carpeta y convierte cada documento con markitdown, una herramienta de Microsoft
    que se ejecuta mediante uvx. No modifica los documentos originales.

    La primera vez, uvx descarga markitdown desde Internet y lo guarda en su caché.

.PARAMETER RutaEntrada
    Carpeta que contiene los documentos.

.PARAMETER RutaSalida
    Carpeta donde se guardarán los archivos Markdown. Debe estar fuera de cualquier
    repositorio de Git, porque el resultado contiene el texto completo de los documentos.

.PARAMETER Extension
    Extensiones que se convertirán. Por defecto: .pdf

.PARAMETER Sobrescribir
    Reemplaza los archivos Markdown que ya existan. Sin esta opción, se omiten.

.EXAMPLE
    .\ConvertTo-MarkdownDocumento.ps1 -RutaEntrada "D:\Documentos" -RutaSalida "D:\Markdown"

.EXAMPLE
    .\ConvertTo-MarkdownDocumento.ps1 -RutaEntrada "D:\Documentos" -RutaSalida "D:\Markdown" -Extension .pdf, .docx, .xlsx

.OUTPUTS
    Un archivo por documento, por ejemplo informe.pdf.md, y el resultado de cada conversión.

.NOTES
    Versión:      1.0.0
    Requisitos:   Windows PowerShell 5.1, uv (incluye uvx) y acceso a Internet la primera vez.
    Permisos:     Usuario estándar.
    ISO 27001:    No aplica; es una utilidad de apoyo.
    Uso:          Pensado para el equipo del auditor. No lo ejecute en equipos de clientes
                  sin autorización, porque descarga software.
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Container })]
    [string]$RutaEntrada,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$RutaSalida,

    [Parameter(Mandatory = $false)]
    [ValidatePattern('^\.[A-Za-z0-9]+$')]
    [string[]]$Extension = @('.pdf'),

    [Parameter(Mandatory = $false)]
    [switch]$Sobrescribir
)

$ErrorActionPreference = 'Stop'

if (-not (Get-Command -Name uvx -ErrorAction SilentlyContinue)) {
    throw 'No se encontró uvx. Instale uv desde https://docs.astral.sh/uv/ y abra una ventana nueva de PowerShell.'
}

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

$documentos = @(Get-ChildItem -LiteralPath $RutaEntrada -File | Where-Object { $Extension -contains $_.Extension })
if ($documentos.Count -eq 0) {
    Write-Warning "No hay documentos con estas extensiones: $($Extension -join ', ')"
    return
}

foreach ($documento in $documentos) {
    # Se conserva la extensión original para que informe.pdf e informe.docx no se reemplacen entre sí.
    $destino = Join-Path $rutaCompleta "$($documento.Name).md"

    if ((Test-Path -LiteralPath $destino) -and -not $Sobrescribir) {
        $estado = 'Omitido: ya existe'
    }
    else {
        Write-Verbose "Convirtiendo $($documento.Name)"

        # uvx muestra su avance por la salida de error; no debe detener el script.
        $ErrorActionPreference = 'Continue'
        & uvx --from 'markitdown[all]' markitdown $documento.FullName -o $destino
        $codigo = $LASTEXITCODE
        $ErrorActionPreference = 'Stop'

        if ($codigo -ne 0) {
            $estado = "Error: código $codigo"
        }
        elseif (-not (Test-Path -LiteralPath $destino) -or (Get-Item -LiteralPath $destino).Length -eq 0) {
            $estado = 'Sin texto: puede ser un documento escaneado'
        }
        else {
            $estado = 'Convertido'
        }
    }

    [PSCustomObject]@{
        Documento = $documento.Name
        Estado    = $estado
        Destino   = $destino
    }
}
