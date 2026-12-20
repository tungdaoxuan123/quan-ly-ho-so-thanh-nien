<#
.SYNOPSIS
    Build the Windows production EXE (PyInstaller) and NSIS Setup Installer.
    Automatically installs NSIS via winget if missing and cleans up temporary
    build artifacts after producing the installer.
.EXAMPLE
    .\scripts\build_installer.ps1
    .\scripts\build_installer.ps1 -SkipNsis
    .\scripts\build_installer.ps1 -KeepBuildFiles
#>
[CmdletBinding()]
param(
    [switch]$SkipNsis,
    [switch]$KeepBuildFiles
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
Set-Location $RepoRoot

function Find-MakeNsis {
    $cmd = Get-Command makensis.exe -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Source
    if ($cmd) { return $cmd }
    foreach ($candidate in @(
        "C:\Program Files (x86)\NSIS\makensis.exe",
        "C:\Program Files\NSIS\makensis.exe",
        (Join-Path $env:LOCALAPPDATA "Programs\NSIS\makensis.exe")
    )) {
        if ($candidate -and (Test-Path $candidate)) {
            return $candidate
        }
    }
    return $null
}

$VenvPython = Join-Path $RepoRoot ".venv\Scripts\python.exe"
if (-not (Test-Path $VenvPython)) {
    Write-Host "Creating virtual environment in .venv..." -ForegroundColor Cyan
    py -3 -m venv .venv
}

Write-Host "Installing dependencies and PyInstaller..." -ForegroundColor Cyan
& $VenvPython -m pip install -U pip
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
& $VenvPython -m pip install -r requirements.txt
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
& $VenvPython -m pip install pyinstaller
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

$AppVersion = (& $VenvPython -c "import sys; sys.path.insert(0, 'src'); from quan_ly_ho_so.version import APP_VERSION; print(APP_VERSION)").Trim()
if (-not $AppVersion) {
    throw "Could not read APP_VERSION from src/quan_ly_ho_so/version.py"
}
Write-Host "Building version $AppVersion..." -ForegroundColor Green

$VersionInfoFile = Join-Path $RepoRoot "build\version_info.txt"
& $VenvPython (Join-Path $RepoRoot "packaging\generate_version_info.py") $VersionInfoFile
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

$IconFile = Join-Path $RepoRoot "src\quan_ly_ho_so\static\img\favicon.ico"

Write-Host "Running PyInstaller..." -ForegroundColor Cyan
& $VenvPython -m PyInstaller `
    --noconfirm `
    --clean `
    --onedir `
    --console `
    --contents-directory . `
    --name QuanLyHoSoThanhNien `
    --icon $IconFile `
    --version-file $VersionInfoFile `
    --paths src `
    --add-data "resources;resources" `
    --add-data "src/quan_ly_ho_so/templates;quan_ly_ho_so/templates" `
    --add-data "src/quan_ly_ho_so/static;quan_ly_ho_so/static" `
    run.py
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "Built executable at dist\QuanLyHoSoThanhNien\QuanLyHoSoThanhNien.exe" -ForegroundColor Green

if ($SkipNsis) {
    if (-not $KeepBuildFiles) {
        Write-Host "Cleaning up intermediate build files..." -ForegroundColor Cyan
        Remove-Item -Path (Join-Path $RepoRoot "build") -Recurse -Force -ErrorAction SilentlyContinue
        Remove-Item -Path (Join-Path $RepoRoot "QuanLyHoSoThanhNien.spec") -Force -ErrorAction SilentlyContinue
    }
    Write-Host "Skipping NSIS installer build (-SkipNsis specified)." -ForegroundColor Yellow
    exit 0
}

$MakeNsis = Find-MakeNsis
if (-not $MakeNsis) {
    Write-Host "NSIS (makensis.exe) not found. Installing NSIS.NSIS via winget..." -ForegroundColor Yellow
    $Winget = Get-Command winget.exe -ErrorAction SilentlyContinue
    if (-not $Winget) {
        throw "makensis.exe not found and winget.exe is unavailable. Install NSIS 3.x manually from https://nsis.sourceforge.io/."
    }
    & winget install --id NSIS.NSIS -e --accept-source-agreements --accept-package-agreements
    if ($LASTEXITCODE -ne 0) {
        throw "Failed to install NSIS.NSIS via winget (exit code $LASTEXITCODE)."
    }
    $MakeNsis = Find-MakeNsis
    if (-not $MakeNsis) {
        throw "NSIS.NSIS was installed, but makensis.exe could not be located. Please reopen PowerShell and re-run this script."
    }
}

$InstallerOut = Join-Path $RepoRoot "dist\QuanLyHoSoThanhNien-Setup-$AppVersion.exe"
$RunningSetup = Get-Process -Name "QuanLyHoSoThanhNien-Setup*" -ErrorAction SilentlyContinue
if ($RunningSetup) {
    Write-Host "Stopping running installer process so output file can be overwritten..." -ForegroundColor Yellow
    $RunningSetup | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 500
}
if (Test-Path $InstallerOut) {
    try {
        Remove-Item -Path $InstallerOut -Force
    } catch {
        throw "Cannot overwrite $InstallerOut because it is locked by another process. Close it and re-run."
    }
}

$NsiScript = Join-Path $RepoRoot "packaging\installer.nsi"
Write-Host "Compiling NSIS installer with $MakeNsis..." -ForegroundColor Cyan
& $MakeNsis "/INPUTCHARSET" "UTF8" "/DAPP_VERSION=$AppVersion" $NsiScript
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

if (-not (Test-Path $InstallerOut)) {
    throw "Expected installer not found at $InstallerOut"
}

if (-not $KeepBuildFiles) {
    Write-Host "Cleaning up intermediate build artifacts..." -ForegroundColor Cyan
    Remove-Item -Path (Join-Path $RepoRoot "build") -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item -Path (Join-Path $RepoRoot "QuanLyHoSoThanhNien.spec") -Force -ErrorAction SilentlyContinue
    Remove-Item -Path (Join-Path $RepoRoot "dist\QuanLyHoSoThanhNien") -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item -Path (Join-Path $RepoRoot "dist\QuanLyHoSo-Windows-Offline.zip") -Force -ErrorAction SilentlyContinue
}

Write-Host "Built NSIS installer: $InstallerOut" -ForegroundColor Green
