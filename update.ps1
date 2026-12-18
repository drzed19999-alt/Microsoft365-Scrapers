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

$ZipUrl = 'https://github.com/drzed19999-alt/Microsoft365-Scrapers/archive/refs/heads/main.zip'

$haveGit = (Test-Path (Join-Path $PSScriptRoot '.git')) -and
           [bool](Get-Command git -ErrorAction SilentlyContinue)

if ($haveGit) {
    Write-Step 'Pulling latest with git'
    git pull --ff-only
} else {
    Write-Step 'Downloading latest from GitHub'
    $zip = Join-Path $env:TEMP 'm365lake_update.zip'
    Invoke-WebRequest -UseBasicParsing -Uri $ZipUrl -OutFile $zip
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
    Write-Step 'Syncing dependencies'
    & $vpy -m pip install -e . --quiet
    & $vpy -m playwright install chromium | Out-Null
} else {
    Write-Step 'No .venv found - running full setup'
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'setup.ps1')
}

Write-Host "`nUpdate complete - you are on the latest version." -ForegroundColor Green
