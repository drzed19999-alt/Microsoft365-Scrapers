<#
    M365 Lake - one-click updater.

    Double-click update.bat to pull the latest code from GitHub. Works whether
    the project was cloned with git OR downloaded as a ZIP by bootstrap.ps1.
    Your saved sign-ins and scraped data (in ~/.m365-lake) are NOT touched.
#>
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
Set-Location -Path $PSScriptRoot
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

function Write-Step($m) { Write-Host "`n==> $m" -ForegroundColor Cyan }

function Set-UnsafeHeaderParsing {
    # Relax .NET's strict HTTP response parser - the source of
    # "The server committed a protocol violation. Section=ResponseStatusLine"
    # when a proxy or middlebox returns a slightly non-conformant status line.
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

$ZipUrl = 'https://github.com/drzed19999-alt/Microsoft365-Scrapers/archive/refs/heads/main.zip'

$haveGit = (Test-Path (Join-Path $PSScriptRoot '.git')) -and
           [bool](Get-Command git -ErrorAction SilentlyContinue)

if ($haveGit) {
    Write-Step 'Pulling latest with git'
    git pull --ff-only
} else {
    Write-Step 'Downloading latest from GitHub'
    $zip = Join-Path $env:TEMP 'm365lake_update.zip'
    Get-Url $ZipUrl $zip
    $tmp = Join-Path $env:TEMP ('m365lake_up_' + [guid]::NewGuid().ToString('N'))
    Expand-Archive -Path $zip -DestinationPath $tmp -Force
    $inner = Get-ChildItem -Path $tmp -Directory | Select-Object -First 1
    # Overwrite code files in place. The .venv and the data lake (~/.m365-lake)
    # are outside the archive, so they are left untouched.
    Copy-Item -Path (Join-Path $inner.FullName '*') -Destination $PSScriptRoot -Recurse -Force
    Remove-Item $tmp -Recurse -Force
    Remove-Item $zip -Force
    Write-Host '    code refreshed' -ForegroundColor Green
}

# Pick up any new dependencies. The editable install means code changes are
# already live; this is a fast no-op when nothing changed.
$vpy = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
if (Test-Path $vpy) {
    # The editable install means the source we just copied is ALREADY live; this
    # pip step only matters when dependencies changed. On a proxy-walled box PyPI
    # may be unreachable (407), so never let it fail or noisy-up the update.
    Write-Step 'Refreshing dependencies (optional - code is already live)'
    $prevEAP = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'   # pip stderr must not terminate the script
    & $vpy -m pip install -e . --quiet --retries 1 2>&1 | Out-Null
    $pipCode = $LASTEXITCODE
    if ($pipCode -ne 0) {
        # The Windows proxy may refuse pip (407) while a direct connection - the
        # one curl.exe used above - works: NO_PROXY=* makes Python skip it.
        $prevNoProxy = $env:NO_PROXY
        $env:NO_PROXY = '*'
        & $vpy -m pip install -e . --quiet 2>&1 | Out-Null
        $pipCode = $LASTEXITCODE
        $env:NO_PROXY = $prevNoProxy
    }
    # Microsoft Edge (preinstalled) is the default browser now, so a Chromium
    # refresh is only a fallback - also best-effort.
    & $vpy -m playwright install chromium 2>&1 | Out-Null
    $ErrorActionPreference = $prevEAP
    $global:LASTEXITCODE = 0
    if ($pipCode -ne 0) {
        Write-Host '    dependency sync skipped (PyPI unreachable, via the proxy or direct); code is still updated.' -ForegroundColor Yellow
    }
} else {
    Write-Step 'No .venv found - running full setup'
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'setup.ps1')
}

Write-Host "`nUpdate complete - you are on the latest version." -ForegroundColor Green
