# Lanzador del instalador de Office LTSC 2024.
# Uso: irm https://raw.githubusercontent.com/yammbocom/office-ltsc-2024-installer/main/get.ps1 | iex
$ErrorActionPreference = 'Stop'

try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch { }

$base = 'https://raw.githubusercontent.com/yammbocom/office-ltsc-2024-installer/main'
$dir  = Join-Path $env:ProgramData 'OfficeLTSC'
$file = Join-Path $dir 'Instalar.ps1'

Write-Host ''
Write-Host '  Office LTSC 2024 - instalador automatico' -ForegroundColor Cyan
Write-Host ''

try {
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    Invoke-WebRequest -Uri "$base/Instalar.ps1" -OutFile $file -UseBasicParsing
    Unblock-File -LiteralPath $file -ErrorAction SilentlyContinue
} catch {
    $file = $null
}

if (-not $file -or -not (Test-Path -LiteralPath $file)) {
    Write-Host 'No se pudo descargar el instalador. Revisa la conexion o el antivirus.' -ForegroundColor Red
    Write-Host "Descarga manual: $base/Instalar.ps1" -ForegroundColor Yellow
    return
}

& $file @args
