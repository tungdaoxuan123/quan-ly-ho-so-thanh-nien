<#
.SYNOPSIS
    Build the Windows portable executable and NSIS Setup.
.DESCRIPTION
    Build intermediates use a fresh directory under build. Existing releases are never overwritten.
    A test installer uses its own HKCU registration and disables firewall and shortcut changes.
#>
[CmdletBinding()]
param(
    [switch]$SkipNsis,
    [switch]$SkipDependencyInstall,
    [switch]$KeepBuildFiles,
    [string]$PythonPath,
    [string]$MakeNsisPath,
    [string]$OutputDirectory = "dist",
    [string]$TestRoot
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$RepoRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot "..")).Path

function Invoke-BuildTool([string]$Executable, [string[]]$Arguments) {
    & $Executable @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "$Executable failed with exit code $LASTEXITCODE."
    }
}

function Find-MakeNsis {
    $cmd = Get-Command makensis.exe -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($cmd) { return $cmd.Source }
    $locations = @(
        "C:\Program Files (x86)\NSIS\makensis.exe",
        "C:\Program Files\NSIS\makensis.exe",
        (Join-Path $env:LOCALAPPDATA "Programs\NSIS\makensis.exe")
    )
    foreach ($candidate in $locations) {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) { return $candidate }
    }
    throw "Install NSIS 3.12 or newer, or pass makensis.exe with -MakeNsisPath."
}

Push-Location -LiteralPath $RepoRoot
try {
    if (-not $PythonPath) {
        $PythonPath = Join-Path $RepoRoot ".venv\Scripts\python.exe"
        if (-not (Test-Path -LiteralPath $PythonPath -PathType Leaf)) {
            Invoke-BuildTool "py" @("-3", "-m", "venv", ".venv")
        }
    }
    $PythonPath = (Resolve-Path -LiteralPath $PythonPath).Path
    if (-not $SkipNsis) {
        if (-not $MakeNsisPath) { $MakeNsisPath = Find-MakeNsis }
        $MakeNsisPath = (Resolve-Path -LiteralPath $MakeNsisPath).Path
        $NsisVersion = (& $MakeNsisPath /VERSION | Out-String).Trim()
        if ($LASTEXITCODE -ne 0 -or $NsisVersion -notmatch '^v?(\d+)\.(\d+)' -or
            [version]::new([int]$Matches[1], [int]$Matches[2]) -lt [version]"3.12") {
            throw "Use NSIS 3.12 or newer to build the installer."
        }
    }
    if (-not $SkipDependencyInstall) {
        Invoke-BuildTool $PythonPath @("-m", "pip", "install", "-r", "requirements.txt", "pyinstaller")
    }

    $AppVersion = (& $PythonPath -c "import runpy; print(runpy.run_path('src/quan_ly_ho_so/version.py')['APP_VERSION'])").Trim()
    if ($LASTEXITCODE -ne 0 -or $AppVersion -notmatch '^\d+(\.\d+){2,3}$') {
        throw "Could not read a numeric APP_VERSION."
    }

    if ($TestRoot) {
        if ($SkipNsis) { throw "-TestRoot applies only to a test installer." }
        if (-not [IO.Path]::IsPathRooted($TestRoot)) { $TestRoot = Join-Path $RepoRoot $TestRoot }
        $TestRoot = [IO.Path]::GetFullPath($TestRoot)
        $TestId = Split-Path -Leaf $TestRoot
        $tempRoot = [IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd("\") + "\"
        if (-not $TestRoot.StartsWith($tempRoot, [StringComparison]::OrdinalIgnoreCase) -or
            $TestRoot -match '[\x00-\x1f"$]' -or $TestId -notmatch '^[a-zA-Z0-9-]+$') {
            throw "-TestRoot must be a dedicated directory below the system temporary directory."
        }
    }

    if (-not [IO.Path]::IsPathRooted($OutputDirectory)) {
        $OutputDirectory = Join-Path $RepoRoot $OutputDirectory
    }
    $OutputDirectory = [IO.Path]::GetFullPath($OutputDirectory)
    $AppOut = Join-Path $OutputDirectory "QuanLyHoSoThanhNien"
    $installerSuffix = if ($TestRoot) { "-test" } else { "" }
    $InstallerOut = Join-Path $OutputDirectory "QuanLyHoSoThanhNien-Setup-$AppVersion$installerSuffix.exe"
    if ((Test-Path -LiteralPath $AppOut) -or (-not $SkipNsis -and (Test-Path -LiteralPath $InstallerOut))) {
        throw "Build output already exists. Select a fresh directory with -OutputDirectory."
    }

    $BuildRoot = Join-Path $RepoRoot ("build\installer-" + [Guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $BuildRoot | Out-Null
    $VersionInfoFile = Join-Path $BuildRoot "version_info.txt"
    $PayloadDist = Join-Path $BuildRoot "payload"
    $HelperDist = Join-Path $BuildRoot "helper"
    $StagedApp = Join-Path $PayloadDist "QuanLyHoSoThanhNien"
    $HelperDirectory = Join-Path $HelperDist "deploy-program"
    $StagedSetup = Join-Path $BuildRoot (Split-Path -Leaf $InstallerOut)
    $PackageSource = Join-Path $RepoRoot "src\quan_ly_ho_so"
    $IconFile = Join-Path $PackageSource "static\img\favicon.ico"
    $Resources = Join-Path $RepoRoot "resources"
    $Templates = Join-Path $PackageSource "templates"
    $Static = Join-Path $PackageSource "static"
    try {
        Invoke-BuildTool $PythonPath @("packaging\generate_version_info.py", $VersionInfoFile)
        Invoke-BuildTool $PythonPath @(
            "-m", "PyInstaller", "--noconfirm", "--onedir", "--console",
            "--contents-directory", ".", "--name", "QuanLyHoSoThanhNien",
            "--distpath", $PayloadDist, "--workpath", (Join-Path $BuildRoot "app-work"), "--specpath", $BuildRoot,
            "--icon", $IconFile, "--version-file", $VersionInfoFile,
            "--paths", (Join-Path $RepoRoot "src"), "--add-data", "$Resources;resources",
            "--add-data", "$Templates;quan_ly_ho_so/templates",
            "--add-data", "$Static;quan_ly_ho_so/static", (Join-Path $RepoRoot "run.py")
        )
        if (-not $SkipNsis) {
            Invoke-BuildTool $PythonPath @(
                "-m", "PyInstaller", "--noconfirm", "--onedir", "--console", "--contents-directory", ".",
                "--name", "deploy-program",
                "--distpath", $HelperDist, "--workpath", (Join-Path $BuildRoot "helper-work"),
                "--specpath", $BuildRoot, (Join-Path $PackageSource "deployment.py")
            )
            $defines = @(
                "/INPUTCHARSET", "UTF8", "/DAPP_VERSION=$AppVersion",
                "/DDIST_DIR=$StagedApp", "/DDEPLOY_HELPER_DIR=$HelperDirectory", "/DOUT_FILE=$StagedSetup"
            )
            if ($TestRoot) { $defines += @("/DQLHS_TEST_ROOT=$TestRoot", "/DQLHS_TEST_ID=$TestId") }
            Invoke-BuildTool $MakeNsisPath ($defines + @((Join-Path $RepoRoot "packaging\installer.nsi")))
        }
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
        if ([IO.Path]::GetPathRoot($StagedApp) -eq [IO.Path]::GetPathRoot($AppOut)) {
            [IO.Directory]::Move($StagedApp, $AppOut)
        } else {
            $outputStage = Join-Path $OutputDirectory (".qlhs-portable-" + [Guid]::NewGuid().ToString("N"))
            Copy-Item -LiteralPath $StagedApp -Destination $outputStage -Recurse
            [IO.Directory]::Move($outputStage, $AppOut)
        }
        Write-Host "Built portable executable at $AppOut."
        if (-not $SkipNsis) {
            [IO.File]::Move($StagedSetup, $InstallerOut)
            Write-Host "Built NSIS installer at $InstallerOut."
        }
    }
    finally {
        if ($KeepBuildFiles) {
            Write-Host "Build intermediates are in $BuildRoot."
        } else {
            $resolvedBuild = (Resolve-Path -LiteralPath $BuildRoot).Path
            $expectedParent = (Resolve-Path -LiteralPath (Join-Path $RepoRoot "build")).Path
            if ((Split-Path -Parent $resolvedBuild) -ne $expectedParent -or
                (Split-Path -Leaf $resolvedBuild) -notmatch '^installer-[0-9a-f]{32}$' -or
                ((Get-Item -LiteralPath $resolvedBuild -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) {
                throw "Refusing to clean a path outside the installer build directory."
            }
            $reparse = Get-ChildItem -LiteralPath $resolvedBuild -Recurse -Force |
                Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint } |
                Select-Object -First 1
            if ($reparse) { throw "Refusing to clean build files containing a link." }
            Remove-Item -LiteralPath $resolvedBuild -Recurse -Force
        }
    }
}
finally {
    Pop-Location
}
