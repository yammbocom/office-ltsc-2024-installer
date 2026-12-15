<#
  Instalar.ps1
  --------------------------------------------------------------------------
  Instalador TODO-EN-UNO de Office LTSC Professional Plus 2024 + Visio 2024
  + Project 2024 (es-es, 64-bit).

  Un solo comando, sin menus, sin nada manual:

    irm https://raw.githubusercontent.com/yammbocom/office-ltsc-2024-installer/main/get.ps1 | iex

  Que hace, en orden y sin intervencion:
    1. Se eleva a administrador solo (pide UAC una vez y cierra la ventana inicial).
    2. Descarga el paquete (si hace falta) a una carpeta temporal.
    3. Cierra a la fuerza todo proceso de Office que este abierto.
    4. Instala en modo desatendido con el Office Deployment Tool
       (espera y reintenta si el ODT esta ocupado por otra tarea de Office).
    5. Activa de forma permanente con Ohook (Microsoft Activation Scripts).
    6. Comprueba el hook y el estado de licencia, muestra un RESUMEN
       (ACTIVADO / NO ACTIVADO) y abre Excel para que lo verifiques.

  Otros usos:
    - Local / USB / offline:   doble clic en Instalar-Office.bat
    - Solo comprobar licencia: chequear.bat   (no instala y no pide admin)
    - Activar con tu clave:    Instalar.ps1 -Activar Mak -Mak "AAAAA-BBBBB-..."
    - Activar por KMS:         Instalar.ps1 -Activar Kms -KmsHost kms.midominio
    - Pre-descargar USB:       Instalar.ps1 -Download
    - Solo instalar:           Instalar.ps1 -Activar Ninguna
    - Sin abrir Excel al final: Instalar.ps1 -NoAbrir
  --------------------------------------------------------------------------
#>
[CmdletBinding()]
param(
    [ValidateSet('Auto', 'Ohook', 'Mak', 'Kms', 'Ninguna')]
    [string]   $Activar = 'Auto',
    [string]   $KmsHost,
    [string[]] $Mak,
    [switch]   $Download,
    [switch]   $Refresh,
    [switch]   $Silent,
    [switch]   $NoAbrir,
    [switch]   $Chequear
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$SelfUrl = 'https://raw.githubusercontent.com/yammbocom/office-ltsc-2024-installer/main/Instalar.ps1'
$RepoZip = 'https://codeload.github.com/yammbocom/office-ltsc-2024-installer/zip/refs/heads/main'
$Payload = Join-Path $env:ProgramData 'OfficeLTSC'

# ---------------------------------------------------------------- Elevacion
$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
$esAdmin = $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $esAdmin -and -not $Chequear) {
    Write-Host 'Solicitando permisos de administrador...' -ForegroundColor Yellow
    $self = $PSCommandPath
    if (-not $self -or -not (Test-Path -LiteralPath $self)) {
        $self = Join-Path $env:TEMP 'Instalar-Office-LTSC.ps1'
        Invoke-RestMethod -Uri $SelfUrl -UseBasicParsing -OutFile $self
    }
    $argList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"{0}"' -f $self))
    if ($Activar -ne 'Auto') { $argList += @('-Activar', $Activar) }
    if ($KmsHost)            { $argList += @('-KmsHost', $KmsHost) }
    if ($Mak)                { $argList += @('-Mak', ($Mak -join ',')) }
    if ($Download)           { $argList += '-Download' }
    if ($Refresh)            { $argList += '-Refresh' }
    try {
        Start-Process powershell.exe -Verb RunAs -ArgumentList $argList -ErrorAction Stop
    } catch {
        Write-Host 'No se pudo abrir la ventana de administrador (UAC cancelado o bloqueado).' -ForegroundColor Red
        Write-Host 'Busca el aviso de UAC (puede estar detras de esta ventana) y aceptalo.' -ForegroundColor Yellow
        Write-Host 'O abre PowerShell como administrador y ejecuta otra vez el comando.' -ForegroundColor Yellow
        if (-not $Silent) { Read-Host 'Enter para salir' | Out-Null }
        exit 1
    }
    Write-Host 'La instalacion continua en la ventana de administrador.' -ForegroundColor DarkGray
    Write-Host 'Esta ventana se cierra sola.' -ForegroundColor DarkGray
    Start-Sleep -Milliseconds 800
    exit 0
}

# ---------------------------------------------------------------- Log
$paqueteTemp = $null
$masOk = $false
$baseLog = if ($esAdmin) { $Payload } else { Join-Path $env:TEMP 'OfficeLTSC' }
if (-not (Test-Path -LiteralPath $baseLog)) { New-Item -ItemType Directory -Path $baseLog -Force | Out-Null }
$LogFile = Join-Path $baseLog ('Instalar_{0}.log' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
function Log($msg, $color = 'Gray') {
    $line = ('[{0}] {1}' -f (Get-Date -Format 'HH:mm:ss'), $msg)
    Write-Host $line -ForegroundColor $color
    Add-Content -Path $LogFile -Value $line
}

function Limpiar {
    if ($paqueteTemp -and (Test-Path -LiteralPath $paqueteTemp)) {
        Remove-Item -LiteralPath $paqueteTemp -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Ejecutar($exe, [string[]]$argumentos) {
    $previo = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try { & $exe @argumentos 2>&1 } finally { $ErrorActionPreference = $previo }
}

function Fallar($msg) {
    Log $msg 'Red'
    Log ('Log: {0}' -f $LogFile) 'Gray'
    Limpiar
    if (-not $Silent) { Read-Host 'Enter para salir' | Out-Null }
    exit 1
}

# ---------------------------------------------------------------- Verificacion
function Verificar {
    Log '----- Estado de licencia (ospp.vbs /dstatus) -----' 'Cyan'
    $ds = Ejecutar 'cscript' @('//nologo', $Ospp, '/dstatus')
    $ds | Where-Object { "$_".Trim() } | ForEach-Object { Log ([string]$_) 'DarkGray' }

    $lic    = @($ds | Select-String -SimpleMatch 'LICENSED').Count
    $gracia = @($ds | Select-String -SimpleMatch 'OOB_GRACE').Count
    $notif  = @($ds | Select-String -SimpleMatch 'NOTIFICATIONS').Count
    $errC   = @($ds | Select-String -SimpleMatch '0xC004').Count

    $hook = $false
    $enlace = $false
    $raices = @($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ }
    foreach ($r in $raices) {
        foreach ($rel in @('Microsoft Office\root\vfs\System', 'Microsoft Office\root\vfs\SystemX86', 'Microsoft Office\Office16')) {
            $dir = Join-Path $r $rel
            if (Test-Path -LiteralPath $dir) {
                if (Get-ChildItem -LiteralPath $dir -Filter 'sppc*.dll' -Force -ErrorAction SilentlyContinue) { $hook = $true }
                if (Test-Path -LiteralPath (Join-Path $dir 'sppcs.dll')) { $enlace = $true }
            }
        }
    }

    Log '----- RESUMEN -----' 'Cyan'
    $ok = $true
    if ($hook -and $enlace) {
        Log 'ACTIVADO: activacion de Office instalada (sppc.dll + sppcs.dll).' 'Green'
        if ($masOk) { Log 'Confirmado tambien por la herramienta de activacion.' 'Green' }
        Log 'Nota: con esto es normal que dstatus muestre OOB_GRACE; abriendo Excel/Word no hay aviso de licencia.' 'Gray'
    } elseif ($Activar -eq 'Ohook') {
        Log 'NO ACTIVADO: el hook de activacion no quedo instalado.' 'Red'
        $ok = $false
    } elseif ($Chequear) {
        if ($lic -gt 0) { Log ("Con licencia LICENSED en {0} producto(s), pero sin activacion permanente." -f $lic) 'Yellow' }
        else { Log ('NO ACTIVADO: {0} producto(s) en gracia, {1} notificaciones.' -f $gracia, $notif) 'Red'; $ok = $false }
    } elseif ($Activar -eq 'Ninguna') {
        Log 'Instalado sin activar (queda en periodo de gracia).' 'Yellow'
    } else {
        if ($lic -gt 0 -and $gracia -eq 0) {
            Log ("ACTIVADO: {0} producto(s) con licencia LICENSED." -f $lic) 'Green'
        } elseif ($lic -gt 0) {
            Log ("INCOMPLETO: {0} LICENSED, {1} en periodo de gracia." -f $lic, $gracia) 'Yellow'
            $ok = $false
        } else {
            Log ('NO ACTIVADO: {0} producto(s) sin licencia ({1} en gracia, {2} notificaciones).' -f ($lic + $gracia), $gracia, $notif) 'Red'
            $ok = $false
        }
        if ($errC -gt 0) { Log ("Codigos de error 0xC004 encontrados: {0}. Revisa el log." -f $errC) 'Red' }
    }

    Log ("Log completo: {0}" -f $LogFile) 'Gray'
    Log '===== Proceso completado =====' 'Cyan'

    if ($ok -and -not $NoAbrir -and -not $Chequear) {
        $rutaExcel = Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\EXCEL.EXE'
        if (Test-Path -LiteralPath $rutaExcel) {
            Log 'Abriendo Excel para que compruebes la licencia.' 'Cyan'
            Start-Process -FilePath $rutaExcel
        }
    }

    if (-not $Silent) { Read-Host 'Enter para salir' | Out-Null }
    Limpiar
    if ($ok) { exit 0 } else { exit 1 }
}



Log '===== Instalador Office LTSC 2024 =====' 'Cyan'
Log ("Equipo: {0}  |  Usuario: {1}" -f $env:COMPUTERNAME, $env:USERNAME)

# ---------------------------------------------------------------- Comprobaciones previas
if ([Environment]::OSVersion.Version.Major -lt 10) { Fallar 'Se requiere Windows 10 o superior.' }
if (-not [Environment]::Is64BitOperatingSystem) { Fallar 'Se requiere Windows de 64 bits.' }

$espacio = (Get-PSDrive -Name ($env:SystemDrive.TrimEnd(':'))).Free
if ($espacio -lt 6GB -and -not $Download) {
    Log ("Aviso: solo {0:N1} GB libres en {1}. Se recomiendan 6 GB." -f ($espacio / 1GB), $env:SystemDrive) 'Yellow'
}

if ($Chequear) {
    $cand = @(
        (Join-Path $env:ProgramFiles       'Microsoft Office\Office16\ospp.vbs'),
        (Join-Path $env:ProgramFiles       'Microsoft Office\root\Office16\ospp.vbs'),
        (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\Office16\ospp.vbs')
    )
    $Ospp = $cand | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
    if (-not $Ospp) { Fallar 'Office no esta instalado (no encuentro ospp.vbs).' }
    Log 'Modo comprobacion: no se instala nada.' 'Cyan'
    Verificar
}
# ---------------------------------------------------------------- Paquete local
$raiz = $PSScriptRoot
$tienePaquete = ($raiz -and (Test-Path -LiteralPath (Join-Path $raiz 'setup.exe')) -and (Test-Path -LiteralPath (Join-Path $raiz 'Configuration.xml')))
if ($Refresh) { $tienePaquete = $false }

if (-not $tienePaquete) {
    Log 'Descargando el paquete del instalador...' 'Yellow'
    $zip = Join-Path $env:TEMP ('OfficeLTSC_{0}.zip' -f ([Guid]::NewGuid().ToString('N')))
    try {
        Invoke-WebRequest -Uri $RepoZip -OutFile $zip -UseBasicParsing
    } catch {
        Fallar ('No se pudo descargar el paquete: {0}' -f $_.Exception.Message)
    }
    $tmp = Join-Path $env:TEMP ('OfficeLTSC_x_{0}' -f ([Guid]::NewGuid().ToString('N')))
    Expand-Archive -LiteralPath $zip -DestinationPath $tmp -Force
    Remove-Item -LiteralPath $zip -Force -ErrorAction SilentlyContinue
    $extraido = Get-ChildItem -LiteralPath $tmp -Directory | Select-Object -First 1
    if (-not $extraido) { Fallar 'El paquete descargado esta vacio.' }
    $raiz = $extraido.FullName
    $paqueteTemp = $tmp
    Log 'Paquete descargado.' 'Green'
}

$Setup  = Join-Path $raiz 'setup.exe'
$Config = Join-Path $raiz 'Configuration.xml'
foreach ($f in @($Setup, $Config)) {
    if (-not (Test-Path -LiteralPath $f)) { Fallar ("FALTA el archivo requerido: {0}" -f $f) }
}
Log 'setup.exe y Configuration.xml listos.' 'Green'

# Intenta usar la copia local pre-descargada (USB / sin internet)
if (Test-Path -LiteralPath (Join-Path $raiz 'Office\Data')) {
    Log 'Detectada carpeta Office\Data -> instalacion OFFLINE (sin descargar).' 'Green'
} else {
    Log 'Sin Office\Data local -> se descargara de Microsoft (~3-4 GB).' 'Yellow'
}

# ---------------------------------------------------------------- Modo solo descarga
if ($Download) {
    $destino = Join-Path $raiz 'Office'
    Log 'Descargando binarios a .\Office\Data para uso offline (USB)...' 'Yellow'
    $p = Start-Process -FilePath $Setup -ArgumentList @('/download', ('"{0}"' -f $Config)) -Wait -PassThru
    Remove-Item -LiteralPath (Join-Path $destino 'Configuration.xml') -ErrorAction SilentlyContinue
    if ($p.ExitCode -ne 0) { Fallar ("La descarga devolvio codigo {0}." -f $p.ExitCode) }
    Log ("Descarga completa en: {0}" -f $destino) 'Green'
    Log 'Copia TODA la carpeta al USB y ahi usa Instalar-Office.bat.' 'Green'
    Log '===== Proceso completado =====' 'Cyan'
    if (-not $Silent) { Read-Host 'Enter para salir' | Out-Null }
    exit 0
}

# ---------------------------------------------------------------- Cerrar Office
function Cerrar-Office {
    $apps = @(
        'WINWORD', 'EXCEL', 'POWERPNT', 'OUTLOOK', 'MSACCESS', 'ONENOTE', 'MSPUB',
        'VISIO', 'WINPROJ', 'LYNC', 'GROOVE', 'MSOSYNC'
    )
    for ($intento = 1; $intento -le 5; $intento++) {
        $vivos = @(Get-Process -Name $apps -ErrorAction SilentlyContinue)
        if (-not $vivos) { break }
        Log ("Cerrando Office (intento {0}): {1}" -f $intento, (($vivos | Select-Object -ExpandProperty ProcessName -Unique) -join ', ')) 'Yellow'
        foreach ($p in $vivos) { try { Stop-Process -Id $p.Id -Force -ErrorAction Stop } catch { } }
        Start-Sleep -Seconds 2
    }
    foreach ($svc in @('OSPPSVC', 'SPPSVC')) {
        Get-Process -Name $svc -ErrorAction SilentlyContinue | ForEach-Object { try { Stop-Process -Id $_.Id -Force } catch { } }
    }
    Start-Sleep -Milliseconds 500
    $resto = @(Get-Process -Name $apps -ErrorAction SilentlyContinue)
    if ($resto) {
        Log ("No se pudieron cerrar: {0}. Continua, pero cierra todo a mano si algo falla." -f (($resto | Select-Object -ExpandProperty ProcessName -Unique) -join ', ')) 'Red'
    } else {
        Log 'No queda ningun proceso de Office abierto.' 'Green'
    }
}

Log 'Cerrando procesos de Office...' 'Cyan'
Cerrar-Office

# ---------------------------------------------------------------- Otro setup.exe en curso
function Esperar-OdtLibre {
    $otros = @(Get-Process -Name setup -ErrorAction SilentlyContinue)
    if (-not $otros) { return }
    Log ('Hay otro setup.exe en ejecucion ({0}). Esperando hasta 20 min...' -f $otros.Count) 'Yellow'
    for ($i = 0; $i -lt 120; $i++) {
        Start-Sleep -Seconds 10
        $otros = @(Get-Process -Name setup -ErrorAction SilentlyContinue)
        if (-not $otros) { Log 'El otro setup.exe termino; continuo.' 'Green'; return }
        if ($i % 6 -eq 0) { Log '  ...sigo esperando al otro setup.exe' 'DarkYellow' }
    }
    Log 'Sigue ocupado; cierro los setup.exe que quedan.' 'Yellow'
    $otros | ForEach-Object { Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue }
    Start-Sleep -Seconds 5
}

Esperar-OdtLibre

# ---------------------------------------------------------------- Instalacion
Log 'Instalando Office en modo desatendido (puede tardar 10-40 min)...' 'Yellow'
$proc = Start-Process -FilePath $Setup -ArgumentList @('/configure', ('"{0}"' -f $Config)) -Wait -PassThru

for ($intento = 1; $intento -le 6 -and $proc.ExitCode -eq -1; $intento++) {
    Log ('setup.exe no obtuvo el bloqueo (otra tarea de Office en curso). Reintento {0}/6 en 30 s...' -f $intento) 'Yellow'
    Start-Sleep -Seconds 30
    Esperar-OdtLibre
    $proc = Start-Process -FilePath $Setup -ArgumentList @('/configure', ('"{0}"' -f $Config)) -Wait -PassThru
}

$logOdt = Get-ChildItem -Path $env:TEMP -Filter '*.log' -ErrorAction SilentlyContinue |
    Where-Object { $_.Name -like "$env:COMPUTERNAME-*" } |
    Sort-Object LastWriteTime -Descending | Select-Object -First 1
if ($proc.ExitCode -ne 0) {
    if ($logOdt) { Log ("Revisa el log del ODT: {0}" -f $logOdt.FullName) 'Red' }
    Fallar ("setup.exe termino con codigo {0}." -f $proc.ExitCode)
}
Log 'Instalacion finalizada correctamente.' 'Green'

# ---------------------------------------------------------------- Localizar ospp.vbs
$candidatos = @(
    (Join-Path $env:ProgramFiles       'Microsoft Office\root\Office16\ospp.vbs'),
    (Join-Path $env:ProgramFiles       'Microsoft Office\Office16\ospp.vbs'),
    (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\root\Office16\ospp.vbs'),
    (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\Office16\ospp.vbs')
)
$Ospp = $candidatos | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
if (-not $Ospp) { Fallar 'No se encontro ospp.vbs: la instalacion no quedo completa.' }

# ---------------------------------------------------------------- Licencia por archivo
$licFile = Join-Path $raiz 'licencia.txt'
if ($Activar -eq 'Auto' -and -not $KmsHost -and -not $Mak -and (Test-Path -LiteralPath $licFile)) {
    Log 'Leyendo claves desde licencia.txt...' 'Yellow'
    $makList = @()
    foreach ($raw in Get-Content -LiteralPath $licFile) {
        $line = $raw.Trim()
        if (-not $line -or $line.StartsWith('#')) { continue }
        if ($line -match '^KMS[:=]\s*(.+)$') { $KmsHost = $Matches[1].Trim(); continue }
        if ($line -match '^[A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5}-[A-Za-z0-9]{5}$') {
            if ($line.ToUpper() -match 'AAAAA|BBBBB|CCCCC|DDDDD|EEEEE|XXXXX|KEY-') {
                Log ("  (ignorada clave de ejemplo: {0})" -f $line) 'DarkYellow'
                continue
            }
            $makList += $line
        }
    }
    if ($makList.Count -gt 0) { $Activar = 'Mak'; $Mak = $makList }
    elseif ($KmsHost)         { $Activar = 'Kms' }
    else                      { Log '  licencia.txt sin claves reales -> se usara Ohook.' 'Yellow' }
}
if ($KmsHost -and $Activar -eq 'Auto') { $Activar = 'Kms' }
if ($Mak -and $Activar -eq 'Auto')     { $Activar = 'Mak' }
if ($Activar -eq 'Auto')               { $Activar = 'Ohook' }
Log ("Metodo de activacion: {0}" -f $Activar) 'Cyan'

# ---------------------------------------------------------------- Activacion
$MasUrl  = 'https://raw.githubusercontent.com/massgravel/Microsoft-Activation-Scripts/6cfd6f455ffb4983ce567231d800f08c44c39f00/MAS/All-In-One-Version-KL/MAS_AIO.cmd'
$MasHash = 'FDB7D70AE8A9577C5C6B0B2947ED93E664AC4E2C7A58BBF3DB9ABE9D2F6B9F01'

function Invoke-Ohook {
    Log 'Activando Office de forma permanente (Ohook)...' 'Yellow'
    $mas = Join-Path $Payload 'MAS_AIO.cmd'
    Invoke-WebRequest -Uri $MasUrl -OutFile $mas -UseBasicParsing
    Unblock-File -LiteralPath $mas -ErrorAction SilentlyContinue
    $hash = (Get-FileHash -LiteralPath $mas -Algorithm SHA256).Hash
    if ($hash -ne $MasHash) {
        Log ("Aviso: hash de MAS distinto al esperado ({0}). Sigo igual." -f $hash) 'Yellow'
    } else {
        Log 'Script de activacion verificado (SHA-256 OK).' 'Green'
    }

    Log 'Cerrando Office antes de activar...' 'Cyan'
    Cerrar-Office

    $salida = Ejecutar $env:ComSpec @('/c', ('"{0}" /Ohook /S' -f $mas))
    $salida | Where-Object { "$_".Trim() } | ForEach-Object { Log ([string]$_) 'DarkGray' }

    $script:masOk = [bool]($salida -match 'permanently activated')
    Remove-Item -LiteralPath $mas -Force -ErrorAction SilentlyContinue
    if ($script:masOk) { Log 'Ohook confirmo la activacion.' 'Green' }
    else { Log 'Ohook no dio mensaje de confirmacion; se comprueba por archivos.' 'Yellow' }
}

switch ($Activar) {
    'Ohook' { Invoke-Ohook }
    'Kms' {
        if (-not $KmsHost) { Fallar 'Falta -KmsHost.' }
        Log ("Configurando KMS: {0}" -f $KmsHost) 'Yellow'
        Ejecutar 'cscript' @('//nologo', $Ospp, ('/sethst:{0}' -f $KmsHost)) | ForEach-Object { Log ([string]$_) 'DarkGray' }
        Ejecutar 'cscript' @('//nologo', $Ospp, '/act') | ForEach-Object { Log ([string]$_) 'DarkGray' }
    }
    'Mak' {
        if (-not $Mak) { Fallar 'Falta -Mak.' }
        foreach ($key in $Mak) {
            $k = $key.Trim()
            if (-not $k) { continue }
            Log ("Instalando clave MAK ...{0}" -f $k.Substring([Math]::Max(0, $k.Length - 5))) 'Yellow'
            Ejecutar 'cscript' @('//nologo', $Ospp, ('/inpkey:{0}' -f $k)) | ForEach-Object { Log ([string]$_) 'DarkGray' }
        }
        Ejecutar 'cscript' @('//nologo', $Ospp, '/act') | ForEach-Object { Log ([string]$_) 'DarkGray' }
    }
    'Ninguna' { Log 'Sin activacion solicitada.' 'Yellow' }
}

Verificar
