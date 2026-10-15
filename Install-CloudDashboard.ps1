#Requires -Version 5.1
<#
================================================================================
 Install-CloudDashboard.ps1
 One-time dependency installer for the Azure TAM "Cloud Cost Dashboard" web app.

 Pairs with "dependency Install.bat" (the double-click wrapper). Installs,
 idempotently:
   * Python 3.12+                     (runs the report wizard)
   * Azure CLI                        (optional: 'Pull from Azure' sign-in)
   * The app's Python packages        (report-app\requirements.txt)

 Approach: prefers winget (Windows Package Manager), so we never hand-download
 installers or touch the Microsoft Store (blocked at CDW). If winget - or any
 single install - is unavailable or blocked, the script skips it and prints the
 exact vendor link + step so you (or IT) can finish by hand instead of failing.

 It also disables the Store 'python'/'python3' app-execution aliases so they
 can't hijack the real Python, and verifies everything is on PATH at the end.

 Windows only. Machine-wide installs need admin (the .bat elevates via UAC).
================================================================================
#>
[CmdletBinding()]
param(
    # Folder that contains report-app\requirements.txt. Auto-detected from the
    # script's own location when not supplied (keep it next to the app files).
    [string]$AppRoot
)

# $PSScriptRoot can arrive empty in a param default depending on how the script
# is launched (e.g. from the .bat wrapper), so resolve the script's own folder
# here with reliable fallbacks.
if (-not $AppRoot) {
    if     ($PSScriptRoot)                { $AppRoot = $PSScriptRoot }
    elseif ($PSCommandPath)               { $AppRoot = Split-Path -Parent $PSCommandPath }
    elseif ($MyInvocation.MyCommand.Path) { $AppRoot = Split-Path -Parent $MyInvocation.MyCommand.Path }
    else                                  { $AppRoot = (Get-Location).Path }
}

# Report per step instead of aborting on the first error.
$ErrorActionPreference = 'Continue'
$script:Problems = @()

function Line    { Write-Host ("-" * 72) -ForegroundColor DarkGray }
function Step($m){ Write-Host "`n=== $m ===" -ForegroundColor Cyan }
function OK($m)  { Write-Host "   [OK]  $m" -ForegroundColor Green }
function Note($m){ Write-Host "   [i]   $m" -ForegroundColor Gray }
function Warn($m){ Write-Host "   [!]   $m" -ForegroundColor Yellow }
function Fail($m){ Write-Host "   [X]   $m" -ForegroundColor Red; $script:Problems += $m }

function Test-Cmd([string]$name){ [bool](Get-Command $name -ErrorAction SilentlyContinue) }

function Refresh-Path {
    # Reload PATH from the registry so tools installed this run are found now.
    $machine = [Environment]::GetEnvironmentVariable('Path','Machine')
    $user    = [Environment]::GetEnvironmentVariable('Path','User')
    $env:Path = (@($machine, $user) | Where-Object { $_ }) -join ';'
}

function Invoke-Winget([string]$id, [string]$label){
    Note "Installing $label via winget ($id)..."
    try {
        winget install --id $id -e `
            --accept-package-agreements --accept-source-agreements | Out-Host
        return ($LASTEXITCODE -eq 0)
    } catch {
        return $false
    }
}

Line
Write-Host "  Cloud Cost Dashboard - One-Time Dependency Installer" -ForegroundColor White
Line

# --- environment ------------------------------------------------------------
$isAdmin = ([Security.Principal.WindowsPrincipal] `
        [Security.Principal.WindowsIdentity]::GetCurrent()
    ).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    Warn "Not running as administrator - some machine-wide installs may fail."
    Warn "If they do, launch this via 'dependency Install.bat' and approve the UAC prompt."
}
$haveWinget = Test-Cmd 'winget'
if ($haveWinget) { Note "winget found - using it for installs." }
else { Warn "winget not found - the script will point you to vendor downloads where needed." }

# --- 1) neutralize the Store 'python' aliases -------------------------------
Step "Disabling the Microsoft Store 'python' shortcuts"
$windowsApps = Join-Path $env:LOCALAPPDATA 'Microsoft\WindowsApps'
foreach ($stub in @('python.exe','python3.exe')) {
    $p = Join-Path $windowsApps $stub
    if (Test-Path $p) {
        try {
            # The Store alias stubs are 0-byte reparse points; real Python lives elsewhere.
            if ((Get-Item $p).Length -eq 0) {
                Remove-Item $p -Force -ErrorAction Stop
                OK "Removed Store stub: $stub"
            }
        } catch {
            Warn "Couldn't remove $stub automatically."
            Warn "Turn it off: Settings > Apps > Advanced app settings > App execution aliases."
        }
    }
}

# --- 2) Python --------------------------------------------------------------
Step "Python 3.12+"
if ((Test-Cmd 'py') -or (Test-Cmd 'python')) {
    OK "Python already installed."
} elseif ($haveWinget -and (Invoke-Winget 'Python.Python.3.12' 'Python 3.12')) {
    Refresh-Path; OK "Python installed."
} else {
    Fail "Python not installed."
    Note "Install from https://www.python.org/downloads/  (CHECK 'Add python.exe to PATH')."
}
Refresh-Path

# --- 3) Window support (Tk) for the wizard ----------------------------------
Step "Python window support (Tk)"
if ((Test-Cmd 'py') -or (Test-Cmd 'python')) {
    $py = if (Test-Cmd 'py') { 'py' } else { 'python' }
    & $py -c "import tkinter" 2>$null
    if ($LASTEXITCODE -eq 0) { OK "Tk is available." }
    else {
        Fail "This Python has no Tk support, so the wizard window can't open."
        Note "Re-run the Python installer, choose Modify, and tick 'tcl/tk and IDLE'."
    }
}

# --- 4) Azure CLI (optional: only for 'Pull from Azure') --------------------
Step "Azure CLI (optional)"
if (Test-Cmd 'az') {
    OK "Azure CLI already installed."
} elseif ($haveWinget -and (Invoke-Winget 'Microsoft.AzureCLI' 'Azure CLI')) {
    Refresh-Path; OK "Azure CLI installed."
} else {
    Warn "Azure CLI not installed. Only needed to pull costs straight from a customer tenant."
    Note "Install from https://aka.ms/installazurecliwindows if you need that."
}
Refresh-Path

# --- 5) App Python packages -------------------------------------------------
Step "App Python packages (openpyxl, pandas)"
$launcher = @(
    (Join-Path $AppRoot 'report-app\launch.py'),
    (Join-Path $AppRoot 'launch.py')
) | Where-Object { Test-Path $_ } | Select-Object -First 1

if (-not $launcher) {
    Warn "launch.py not found under '$AppRoot'."
    Warn "Keep this installer next to the report-app folder (or run it from inside it)."
} elseif (-not ((Test-Cmd 'py') -or (Test-Cmd 'python'))) {
    Fail "Skipping packages - Python isn't available yet."
} else {
    # Same per-user environment the START HERE launcher uses
    # (%LOCALAPPDATA%\CloudTAMReport\venv), so the first launch is instant.
    $py = if (Test-Cmd 'py') { 'py' } else { 'python' }
    & $py "$launcher" --setup-only | Out-Host
    if ($LASTEXITCODE -eq 0) { OK "Packages ready." }
    else { Fail "Setting up the packages failed (see the messages above)." }
}

# --- 6) Verify --------------------------------------------------------------
Step "Verifying everything is on PATH"
Refresh-Path
function Show-Ver([string]$cmd, [string]$verArg){
    if (Test-Cmd $cmd) {
        $v = (& $cmd $verArg 2>&1 | Select-Object -First 1)
        OK "$cmd  ->  $v"
    } else {
        Fail "$cmd not found on PATH"
    }
}
Show-Ver 'py'   '--version'

# --- summary ----------------------------------------------------------------
Line
if ($script:Problems.Count -eq 0) {
    Write-Host "  All set! You can now double-click 'START HERE - Cloud Dashboard.bat'." -ForegroundColor Green
} else {
    Write-Host "  Finished, but $($script:Problems.Count) item(s) need attention:" -ForegroundColor Yellow
    $script:Problems | ForEach-Object { Write-Host "     - $_" -ForegroundColor Yellow }
    Write-Host ""
    Write-Host "  Fix the flagged tools (see the User Guide's First-Time Setup), or ask IT" -ForegroundColor Yellow
    Write-Host "  to install them. If a machine is fully locked down, the Cowork skill needs" -ForegroundColor Yellow
    Write-Host "  no local install at all." -ForegroundColor Yellow
}
Line
Read-Host "Press Enter to close"
