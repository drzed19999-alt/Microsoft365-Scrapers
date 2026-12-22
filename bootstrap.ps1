<#
    M365 Lake - bare-machine bootstrap.

    For a FRESH Windows box (e.g. a new RDP) that has NO git and NO Python.
    Run it as Administrator:

        cd $env:USERPROFILE
        curl.exe --ssl-no-revoke -fL -o bootstrap.ps1 https://raw.githubusercontent.com/drzed19999-alt/Microsoft365-Scrapers/main/bootstrap.ps1
        powershell -ExecutionPolicy Bypass -File .\bootstrap.ps1

    It installs Python 3.12 if needed, downloads the project (no git required),
    and runs setup.ps1. Idempotent - safe to re-run. It does NOT sign you in;
    do that afterwards with `m365-lake login` (setup.ps1 prints the steps).
#>
[CmdletBinding()]
param(
    [string]$Dest          = (Join-Path $env:USERPROFILE 'Microsoft365-Scrapers'),
    [string]$ZipUrl        = 'https://github.com/drzed19999-alt/Microsoft365-Scrapers/archive/refs/heads/main.zip',
    [string]$Proxy         = '',
    [switch]$NoProxyPrompt
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

function Write-Step($m) { Write-Host "`n==> $m" -ForegroundColor Cyan }

function Set-UnsafeHeaderParsing {
    # Relax .NET's strict HTTP response parser - the source of
    # "The server committed a protocol violation. Section=ResponseStatusLine".
    try {
        $asm = [System.Reflection.Assembly]::GetAssembly([System.Net.Configuration.SettingsSection])
        $type = $asm.GetType('System.Net.Configuration.SettingsSectionInternal')
        $bindStatic = [System.Reflection.BindingFlags]'Static,GetProperty,NonPublic'
        $section = $type.InvokeMember('Section', $bindStatic, $null, $null, @())
        $bindInst = [System.Reflection.BindingFlags]'NonPublic,Instance'
        $type.GetField('useUnsafeHeaderParsing', $bindInst).SetValue($section, $true)
    } catch { }
}

function Get-Url($url, $outFile) {
    # Prefer curl.exe (ships with Windows 10 / Server 2019+): it tolerates the
    # proxy/middlebox responses that make Invoke-WebRequest throw a protocol
    # violation, follows redirects (-L), and retries transient failures.
    $curl = Get-Command curl.exe -ErrorAction SilentlyContinue
    if ($curl) {
        # --ssl-no-revoke: locked-down networks often block the cert revocation
        # server, which otherwise fails the TLS handshake (CRYPT_E_REVOCATION_OFFLINE).
        & $curl.Source --ssl-no-revoke -fL --retry 3 --connect-timeout 30 -o $outFile $url
        if ($LASTEXITCODE -eq 0 -and (Test-Path $outFile)) { return }
        Write-Host "    curl download failed (exit $LASTEXITCODE); trying PowerShell..." -ForegroundColor Yellow
    }
    Set-UnsafeHeaderParsing
    Invoke-WebRequest -UseBasicParsing -Uri $url -OutFile $outFile
}

function Test-Python311 {
    foreach ($c in @(@('py','-3'), @('python'), @('python3'))) {
        $exe = $c[0]
        if (Get-Command $exe -ErrorAction SilentlyContinue) {
            $a = @(); if ($c.Count -gt 1) { $a += $c[1..($c.Count-1)] }
            $a += @('--version')
            try { $v = (& $exe @a 2>&1) -join ' ' } catch { continue }
            if ($v -match 'Python\s+(\d+)\.(\d+)' -and [int]$Matches[1] -eq 3 -and [int]$Matches[2] -ge 11) {
                return $true
            }
        }
    }
    return $false
}

function Update-SessionPath {
    $env:Path = [Environment]::GetEnvironmentVariable('Path','Machine') + ';' +
                [Environment]::GetEnvironmentVariable('Path','User')
    foreach ($dir in @(
        'C:\Program Files\Python312',
        'C:\Program Files\Python312\Scripts',
        (Join-Path $env:LOCALAPPDATA 'Programs\Python\Python312'),
        (Join-Path $env:LOCALAPPDATA 'Programs\Python\Python312\Scripts')
    )) {
        if ((Test-Path $dir) -and ($env:Path -notlike "*$dir*")) {
            $env:Path = "$dir;$env:Path"
        }
    }
}

function Install-Python {
    Write-Step 'Installing Python 3.12'
    if (Get-Command winget -ErrorAction SilentlyContinue) {
        winget install --id Python.Python.3.12 -e --source winget `
            --accept-source-agreements --accept-package-agreements
    } else {
        $url = 'https://www.python.org/ftp/python/3.12.7/python-3.12.7-amd64.exe'
        $out = Join-Path $env:TEMP 'python-3.12.7-amd64.exe'
        Write-Host "    winget not found; downloading $url"
        Get-Url $url $out
        Write-Host '    running silent install (all users, add to PATH)'
        $proc = Start-Process -FilePath $out -Wait -PassThru -ArgumentList `
            '/quiet','InstallAllUsers=1','PrependPath=1','Include_pip=1','Include_launcher=1'
        if ($proc.ExitCode -ne 0) {
            $log = Get-ChildItem -Path $env:TEMP -Filter 'Python*.log' -ErrorAction SilentlyContinue |
                   Sort-Object LastWriteTime -Descending | Select-Object -First 1
            $hint = if ($log) { " See log: $($log.FullName)" } else { '' }
            throw "Python installer failed with exit code $($proc.ExitCode).$hint"
        }
    }
    Update-SessionPath
}

# --- 1. Python ------------------------------------------------------------
Write-Step 'Checking for Python 3.11+'
Update-SessionPath
if (Test-Python311) {
    Write-Host '    Python 3.11+ already present' -ForegroundColor Green
} else {
    Install-Python
    if (-not (Test-Python311)) {
        throw 'Python installed but not on PATH yet. Close this window, open a NEW PowerShell, and re-run this script.'
    }
}

# --- 2. Download the project (no git needed) ------------------------------
Write-Step "Downloading project to $Dest"
$zip = Join-Path $env:TEMP 'm365lake.zip'
Get-Url $ZipUrl $zip
$tmp = Join-Path $env:TEMP ('m365lake_' + [guid]::NewGuid().ToString('N'))
Expand-Archive -Path $zip -DestinationPath $tmp -Force
$inner = Get-ChildItem -Path $tmp -Directory | Select-Object -First 1
New-Item -ItemType Directory -Force -Path $Dest | Out-Null
Copy-Item -Path (Join-Path $inner.FullName '*') -Destination $Dest -Recurse -Force
Remove-Item $tmp -Recurse -Force
Remove-Item $zip -Force
Write-Host "    extracted into $Dest" -ForegroundColor Green

# --- 3. Hand off to setup.ps1 ---------------------------------------------
Write-Step 'Running setup.ps1'
$setupArgs = @('-ExecutionPolicy', 'Bypass', '-File', (Join-Path $Dest 'setup.ps1'))
if ($Proxy) { $setupArgs += @('-Proxy', $Proxy) }
if ($NoProxyPrompt) { $setupArgs += '-NoProxyPrompt' }
& powershell @setupArgs

Write-Host "`nBootstrap finished. Project is in: $Dest" -ForegroundColor Green
