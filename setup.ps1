<#
    M365 Lake - one-shot setup for a fresh Windows machine (e.g. an RDP box).

    Run it from the project root:

        powershell -ExecutionPolicy Bypass -File .\setup.ps1

    It is idempotent - safe to re-run to repair or update the environment.
    It creates a local .venv, installs the package, and downloads the
    Chromium browser Playwright needs. It does NOT sign you in: do that
    interactively afterwards with `m365-lake login` (see the printed steps).
#>
[CmdletBinding()]
param(
    [switch]$Dev,           # also install the dev/test extras (pytest)
    [string]$Proxy = "",    # optional proxy to save (http://user:pass@host:port or host:port:user:pass)
    [switch]$NoProxyPrompt  # skip the interactive proxy prompt at the end of setup
)

$ErrorActionPreference = "Stop"
Set-Location -Path $PSScriptRoot

function Write-Step($msg) { Write-Host "`n==> $msg" -ForegroundColor Cyan }

# --- 1. locate a Python >= 3.11 -------------------------------------------
Write-Step "Looking for Python 3.11+"
$py = $null
foreach ($cand in @(@("py","-3"), @("python"), @("python3"))) {
    $exe = $cand[0]
    if (Get-Command $exe -ErrorAction SilentlyContinue) {
        $verArgs = @()
        if ($cand.Count -gt 1) { $verArgs += $cand[1..($cand.Count-1)] }
        $verArgs += @("-c", "import sys;print('%d.%d'%sys.version_info[:2])")
        try { $v = & $exe @verArgs } catch { continue }
        if ($v -match '^\s*(\d+)\.(\d+)') {
            $maj = [int]$Matches[1]; $min = [int]$Matches[2]
            if ($maj -eq 3 -and $min -ge 11) {
                $py = $cand
                Write-Host "    found Python $v ($exe)" -ForegroundColor Green
                break
            }
        }
    }
}
if (-not $py) {
    Write-Host "`nNo Python 3.11+ found. Install it, then re-run this script:" -ForegroundColor Yellow
    Write-Host "    winget install --id Python.Python.3.12 -e --source winget" -ForegroundColor Yellow
    Write-Host "  (close and reopen PowerShell afterwards so PATH refreshes)" -ForegroundColor Yellow
    exit 1
}

# --- 2. create the virtual environment ------------------------------------
Write-Step "Creating .venv"
$needVenv = -not (Test-Path ".\.venv\Scripts\python.exe")
if (-not $needVenv -and (Test-Path ".\.venv\Scripts\activate.bat")) {
    # Detect a moved/copied .venv whose hardcoded VIRTUAL_ENV path no longer matches $PSScriptRoot.
    $actText = Get-Content -Raw ".\.venv\Scripts\activate.bat" -ErrorAction SilentlyContinue
    $expectedVenv = Join-Path $PSScriptRoot ".venv"
    if ($actText -and ($actText -notlike "*$expectedVenv*")) {
        Write-Host "    .venv was moved from another path - recreating in place" -ForegroundColor Yellow
        Remove-Item ".\.venv" -Recurse -Force
        $needVenv = $true
    }
}
if ($needVenv) {
    & $py[0] @($py[1..($py.Count-1)]) -m venv .venv
} else {
    Write-Host "    .venv already exists - reusing" -ForegroundColor Green
}
$vpy = ".\.venv\Scripts\python.exe"

# --- 3. install the package + browser -------------------------------------
# pip, like all of Python, goes through the proxy set in Windows' Internet
# Options. On some boxes that proxy wants a password and refuses (407), while
# curl.exe - which brought this project here - ignores it and connects direct.
# So when pip fails, it tries again the same way: NO_PROXY=* makes Python skip
# every proxy, for this one command only.
function Invoke-Pip([string[]]$PipArgs) {
    & $vpy -m pip @PipArgs --retries 1 | Out-Host
    if ($LASTEXITCODE -eq 0) { return $true }
    Write-Host "    PyPI refused through the Windows proxy - trying a direct connection" -ForegroundColor Yellow
    $prev = $env:NO_PROXY
    $env:NO_PROXY = '*'
    try { & $vpy -m pip @PipArgs | Out-Host } finally { $env:NO_PROXY = $prev }
    return ($LASTEXITCODE -eq 0)
}

Write-Step "Upgrading pip"
$null = Invoke-Pip @('install', '--upgrade', 'pip', '--quiet')   # an old pip still works

Write-Step "Installing m365-lake (editable)"
$target = if ($Dev) { '.[dev]' } else { '.' }
if (-not (Invoke-Pip @('install', '-e', $target))) {
    Write-Host "`nSetup stopped: the packages could not be installed (see the pip errors above)." -ForegroundColor Red
    Write-Host "PyPI was not reachable, neither through the Windows proxy nor directly." -ForegroundColor Red
    Write-Host "Fix the connection, then run this again - it is safe to re-run." -ForegroundColor Red
    exit 1
}

Write-Step "Browser: Microsoft Edge (preinstalled) is used by default"
Write-Host "    installing bundled Chromium as a fallback (non-fatal if it fails)" -ForegroundColor Gray
try {
    & $vpy -m playwright install chromium
    if ($LASTEXITCODE -ne 0) {
        Write-Host "    Chromium fallback download didn't complete - Edge will still be used." -ForegroundColor Yellow
    }
} catch {
    Write-Host "    Chromium fallback download skipped ($_) - Edge will still be used." -ForegroundColor Yellow
}

# --- 4. optional M365 browser proxy (saved after downloads so 0 proxy GB used) ---
if ($Proxy) {
    Write-Step "Configuring M365 browser proxy"
    & $vpy -m m365_lake proxy $Proxy --check
} elseif (-not $NoProxyPrompt -and [Environment]::UserInteractive) {
    Write-Step "Optional M365 browser proxy (only browser login/scrape uses it)"
    & $vpy -m m365_lake proxy
    $entered = Read-Host "Proxy for M365 browser (user:pass:host:port, host:port:user:pass, or http://user:pass@host:port; 'clear' to remove; Enter to skip/keep)"
    if ($entered -and $entered.Trim()) {
        $val = $entered.Trim()
        if ($val.ToLower() -eq "clear") {
            & $vpy -m m365_lake proxy --clear
        } else {
            & $vpy -m m365_lake proxy $val --check
            if ($LASTEXITCODE -ne 0) {
                Write-Host "    Proxy save/check had an issue - you can update it anytime with: m365-lake proxy <proxy> --check" -ForegroundColor Yellow
            }
        }
    }
}

# --- 5. create Desktop launcher -------------------------------------------
try {
    $desktopDir = [Environment]::GetFolderPath("Desktop")
    if ($desktopDir -and (Test-Path $desktopDir)) {
        $launcherPath = Join-Path $desktopDir "M365-Scraper.bat"
        $runBatPath   = Join-Path $PSScriptRoot "run.bat"
        $launcherBody = "@echo off`r`ncd /d `"$PSScriptRoot`"`r`ncall `"$runBatPath`"`r`n"
        Set-Content -Path $launcherPath -Value $launcherBody -Encoding ASCII
        Write-Host "`n    Desktop launcher created: $launcherPath" -ForegroundColor Green
    }
} catch {
    Write-Host "    (could not create Desktop launcher: $_)" -ForegroundColor Yellow
}

# --- 6. done --------------------------------------------------------------
Write-Host "`n==================================================" -ForegroundColor Green
Write-Host " Setup complete." -ForegroundColor Green
Write-Host "==================================================" -ForegroundColor Green
Write-Host @"

Next steps:

  Easiest - just double-click  M365-Scraper.bat  on your Desktop!
  (Or double-click  run.bat  inside this folder.)

  Or via CLI inside this folder:

  1. Activate the environment:
       .\.venv\Scripts\Activate.ps1

  2. Sign in to your Microsoft account (opens a browser - do it yourself):
       m365-lake login acme --personal

  3. Pull your data:
       m365-lake scrape acme --full

  4. Browse it:
       m365-lake viewer

  5. Change/check/clear proxy anytime:
       m365-lake proxy http://user:pass@host:port --check
       m365-lake proxy --clear

The data lake is stored in:  $env:USERPROFILE\.m365-lake
To put it elsewhere, set M365_LAKE_HOME before running any command.

"@ -ForegroundColor Gray
