<#
  Install-Office.ps1
  --------------------------------------------------------------------------
  Despliega Office LTSC 2024 (ProPlus + Visio + Project, es-es, 64-bit) con el
  Office Deployment Tool, replicando exactamente la instalacion original.

  Coloca este script en la MISMA carpeta que 'setup.exe' y 'Configuration.xml'.

  USO
    - Instalar (doble clic):        Install-Office.bat
    - Instalar (consola):           powershell -ExecutionPolicy Bypass -File Install-Office.ps1

    - Pre-descargar para USB offline (una sola vez, con internet):
                                    Install-Office.ps1 -Download
      Copia luego TODA la carpeta (incluida .\Office\Data) al USB.
      En la otra PC, al ejecutar sin -Download, instalara desde local sin bajar nada.

    - Instalar + activar por KMS:   Install-Office.ps1 -KmsHost kms.midominio.local
    - Instalar + activar por MAK:   Install-Office.ps1 -Mak "AAAAA-BBBBB-CCCCC-DDDDD-EEEEE"
      (varias MAK, una por producto, separadas por coma):
                                    Install-Office.ps1 -Mak "KEY-PROPLUS","KEY-VISIO","KEY-PROJECT"
  --------------------------------------------------------------------------
#>
[CmdletBinding()]
param(
    [string]  $KmsHost,
    [string[]]$Mak,
    [switch]  $Download
)

$ErrorActionPreference = 'Stop'
$ScriptPath = $MyInvocation.MyCommand.Path
$Root       = Split-Path -Parent $ScriptPath

# ---------------------------------------------------------------- Auto-elevacion
$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
$isAdmin   = $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    Write-Host "Solicitando permisos de administrador..." -ForegroundColor Yellow
    $argList = @('-NoProfile','-ExecutionPolicy','Bypass','-File', ('"{0}"' -f $ScriptPath))
    if ($KmsHost)  { $argList += @('-KmsHost', $KmsHost) }
    if ($Mak)      { $argList += @('-Mak', ($Mak -join ',')) }
    if ($Download) { $argList += '-Download' }
    Start-Process powershell.exe -Verb RunAs -ArgumentList $argList
    return
}

# ---------------------------------------------------------------- Log
$LogFile = Join-Path $Root ('Install-Office_{0}.log' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
function Log($msg, $color = 'Gray') {
    $line = ('[{0}] {1}' -f (Get-Date -Format 'HH:mm:ss'), $msg)
    Write-Host $line -ForegroundColor $color
    Add-Content -Path $LogFile -Value $line -Encoding UTF8
}

Log "===== Despliegue de Office iniciado =====" 'Cyan'
Log ("Carpeta: {0}" -f $Root)

# ---------------------------------------------------------------- Requisitos
$Setup  = Join-Path $Root 'setup.exe'
$Config = Join-Path $Root 'Configuration.xml'

foreach ($f in @($Setup, $Config)) {
    if (-not (Test-Path $f)) {
        Log ("FALTA el archivo requerido: {0}" -f $f) 'Red'
        Log "Coloca Install-Office.ps1 junto a setup.exe y Configuration.xml." 'Red'
        Read-Host "Enter para salir"; exit 1
    }
}
Log "setup.exe y Configuration.xml encontrados." 'Green'

# ---------------------------------------------------------------- Modo descarga (offline)
if ($Download) {
    Log "Descargando binarios de Office a .\Office\Data (para uso offline)..." 'Yellow'
    $p = Start-Process -FilePath $Setup -ArgumentList @('/download', ('"{0}"' -f $Config)) -Wait -PassThru
    if ($p.ExitCode -ne 0) { Log ("La descarga devolvio codigo {0}" -f $p.ExitCode) 'Red'; exit $p.ExitCode }
    Log "Descarga completa. Copia TODA esta carpeta (incluida Office\Data) al USB." 'Green'
    Read-Host "Enter para salir"; exit 0
}

# ---------------------------------------------------------------- Instalacion
if (Test-Path (Join-Path $Root 'Office\Data')) {
    Log "Detectada carpeta local Office\Data -> instalacion OFFLINE (sin descargar)." 'Green'
} else {
    Log "Sin Office\Data local -> se descargara de Microsoft (~3-4 GB)." 'Yellow'
}

Log "Ejecutando: setup.exe /configure Configuration.xml (desatendido)..." 'Yellow'
$proc = Start-Process -FilePath $Setup -ArgumentList @('/configure', ('"{0}"' -f $Config)) -Wait -PassThru
if ($proc.ExitCode -ne 0) {
    Log ("setup.exe termino con codigo {0}. Revisa el log de ODT en %temp%." -f $proc.ExitCode) 'Red'
    Read-Host "Enter para salir"; exit $proc.ExitCode
}
Log "Instalacion finalizada por el instalador." 'Green'

# ---------------------------------------------------------------- Localizar ospp.vbs
$osppCandidates = @(
    (Join-Path $env:ProgramFiles       'Microsoft Office\root\Office16\ospp.vbs'),
    (Join-Path $env:ProgramFiles       'Microsoft Office\Office16\ospp.vbs'),
    (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\root\Office16\ospp.vbs'),
    (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\Office16\ospp.vbs')
)
$Ospp = $osppCandidates | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1

# ---------------------------------------------------------------- Licencia desde archivo
# Si no se paso -KmsHost/-Mak, intenta leer 'licencia.txt' (junto al script).
# Formato: una clave MAK por linea (5x5), o una linea  KMS:host.  '#' = comentario.
$licFile = Join-Path $Root 'licencia.txt'
if (-not $KmsHost -and -not $Mak -and (Test-Path $licFile)) {
    Log "Leyendo claves desde licencia.txt..." 'Yellow'
    $makList = @()
    foreach ($raw in Get-Content $licFile) {
        $line = $raw.Trim()
        if (-not $line -or $line.StartsWith('#')) { continue }
        if ($line -match '^KMS[:=]\s*(.+)$') { $KmsHost = $Matches[1].Trim(); continue }
        if ($line -match '^[A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5}$') {
            # Ignora claves de ejemplo/placeholder (AAAAA-BBBBB..., XXXXX..., KEY-...)
            if ($line.ToUpper() -match 'AAAAA|BBBBB|CCCCC|DDDDD|EEEEE|XXXXX|KEY-') {
                Log ("  (ignorada clave de ejemplo: {0})" -f $line) 'DarkYellow'
                continue
            }
            $makList += $line
        }
    }
    if ($makList.Count -gt 0) { $Mak = $makList }
    else { Log "  licencia.txt sin claves reales -> se instalara SIN activar." 'Yellow' }
}

# ---------------------------------------------------------------- Activacion (opcional)
if ($Ospp) {
    if ($KmsHost) {
        Log ("Configurando host KMS: {0}" -f $KmsHost) 'Yellow'
        & cscript //nologo $Ospp ('/sethst:{0}' -f $KmsHost) | Tee-Object -FilePath $LogFile -Append
        & cscript //nologo $Ospp '/act'                      | Tee-Object -FilePath $LogFile -Append
    }
    elseif ($Mak) {
        foreach ($key in $Mak) {
            $key = $key.Trim()
            if ($key) {
                Log ("Instalando MAK ...{0}" -f $key.Substring([Math]::Max(0,$key.Length-5))) 'Yellow'
                & cscript //nologo $Ospp ('/inpkey:{0}' -f $key) | Tee-Object -FilePath $LogFile -Append
            }
        }
        & cscript //nologo $Ospp '/act' | Tee-Object -FilePath $LogFile -Append
    }
    else {
        Log "Sin -KmsHost ni -Mak: se instalo sin activar (quedara en periodo de gracia)." 'Yellow'
    }

    # ---------------------------------------------------------------- Estado final
    Log "----- Estado de licencia (ospp.vbs /dstatus) -----" 'Cyan'
    $ds = & cscript //nologo $Ospp '/dstatus' 2>&1
    $ds | Tee-Object -FilePath $LogFile -Append | Out-Host
    $licCount   = ($ds | Select-String -SimpleMatch 'LICENSED').Count
    $graceCount = ($ds | Select-String -SimpleMatch 'OOB_GRACE').Count
    $invalid    = ($ds | Select-String -SimpleMatch '0xC004C004').Count
    Log "----- RESUMEN -----" 'Cyan'
    if ($licCount -gt 0 -and $graceCount -eq 0) {
        Log ("ACTIVADO: {0} producto(s) LICENSED. Todo en regla." -f $licCount) 'Green'
    } elseif ($graceCount -gt 0) {
        Log ("NO ACTIVADO: {0} producto(s) en periodo de gracia (29 dias)." -f $graceCount) 'Red'
        if ($invalid -gt 0) {
            Log "Causa: 0xC004C004 = el servidor de Microsoft RECHAZA la(s) clave(s) por invalidas." 'Red'
            Log "La instalacion es correcta; necesitas una clave MAK legitima (o KMS) para que active." 'Red'
        }
    }
} else {
    Log "No se encontro ospp.vbs; omito activacion/estado." 'Yellow'
}

Log "===== Proceso completado =====" 'Cyan'
Log ("Log guardado en: {0}" -f $LogFile) 'Gray'
Read-Host "Enter para salir"
