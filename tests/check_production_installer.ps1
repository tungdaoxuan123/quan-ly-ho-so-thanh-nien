[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string]$InstallerPath
)

$ErrorActionPreference = 'Stop'
if ($env:CI -ne 'true' -or $env:GITHUB_ACTIONS -ne 'true' -or
    $env:RUNNER_ENVIRONMENT -ne 'github-hosted' -or $env:RUNNER_OS -ne 'Windows' -or
    -not [Environment]::Is64BitProcess) {
    throw 'Run this production installer test only on a GitHub-hosted Windows runner.'
}

$identity = [Security.Principal.WindowsIdentity]::GetCurrent()
$principal = [Security.Principal.WindowsPrincipal]::new($identity)
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw 'The hosted runner must be an administrator.'
}

$installer = Get-Item -LiteralPath $InstallerPath
if ($installer.Name -notmatch '^QuanLyHoSoThanhNien-Setup-(\d+(?:\.\d+){2,3})\.exe$') {
    throw 'Select a production setup executable.'
}
$version = $Matches[1]
$appName = 'QuanLyHoSoThanhNien'
$appExe = "$appName.exe"
$programRoot = Join-Path $env:ProgramFiles $appName
$dataRoot = Join-Path ([Environment]::GetFolderPath('CommonApplicationData')) $appName
$uninstaller = Join-Path $programRoot "Uninstall-$appName.exe"
$registry = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\$appName"
$firewallName = 'Quan Ly Ho So Thanh Nien LAN'
$accountSid = $identity.User.Value

function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

function Get-FirewallRule {
    Get-NetFirewallRule -DisplayName $firewallName -PolicyStore PersistentStore -ErrorAction SilentlyContinue
}

function Invoke-Installer([string]$Executable, [string[]]$Arguments) {
    $process = Start-Process -FilePath $Executable -ArgumentList $Arguments `
        -WorkingDirectory $env:RUNNER_TEMP -WindowStyle Hidden -PassThru -Wait
    Assert-True ($process.ExitCode -eq 0) "$Executable exited with code $($process.ExitCode)."
}

function Assert-DataAccess {
    $acl = Get-Acl -LiteralPath $dataRoot
    Assert-True $acl.AreAccessRulesProtected 'ProgramData ACL still inherits permissions.'
    $allow = @($acl.GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier]) |
        Where-Object { $_.AccessControlType -eq 'Allow' })
    $modify = [Security.AccessControl.FileSystemRights]::Modify
    $account = @($allow | Where-Object {
        $_.IdentityReference.Value -eq $accountSid -and ($_.FileSystemRights -band $modify) -eq $modify
    })
    Assert-True ($account.Count -eq 1) 'The requested account did not receive Modify access.'
    $shared = @($allow | Where-Object { $_.IdentityReference.Value -in 'S-1-5-32-545', 'S-1-5-11', 'S-1-1-0' })
    Assert-True ($shared.Count -eq 0) 'ProgramData ACL grants access to a broad user group.'
}

function Install-Product {
    Invoke-Installer $installer.FullName @('/S', "/APPUSER=$accountSid")

    $registration = Get-ItemProperty -LiteralPath $registry
    Assert-True ($registration.DisplayVersion -eq $version) 'Incorrect version in the 64-bit HKLM registration.'
    Assert-True ($registration.InstallLocation -eq $programRoot) 'Incorrect registered install root.'
    Assert-True ((Split-Path -Parent $registration.ProgramDir) -eq $programRoot) 'Incorrect registered program path.'
    $executable = Join-Path $registration.ProgramDir $appExe
    Assert-True (Test-Path -LiteralPath $executable -PathType Leaf) 'The registered executable is missing.'
    Assert-True (Test-Path -LiteralPath $uninstaller -PathType Leaf) 'The uninstaller is missing.'
    Assert-DataAccess

    $rules = @(Get-FirewallRule)
    Assert-True ($rules.Count -eq 1) 'Expected one production firewall rule.'
    $rule = $rules[0]
    $profiles = ([string]$rule.Profile) -split '\s*,\s*'
    Assert-True ($rule.Direction -eq 'Inbound' -and $rule.Action -eq 'Allow' -and $rule.Enabled -eq 'True') 'Incorrect firewall action.'
    Assert-True ($profiles.Count -eq 2 -and 'Domain' -in $profiles -and 'Private' -in $profiles) 'Incorrect firewall profiles.'
    $ports = $rule | Get-NetFirewallPortFilter
    Assert-True ($ports.Protocol -eq 'TCP' -and $ports.LocalPort -eq '3000') 'Incorrect firewall protocol or port.'
    $filter = $rule | Get-NetFirewallApplicationFilter
    Assert-True ($filter.Program -eq $executable) 'The firewall rule targets a different executable.'
    $addresses = $rule | Get-NetFirewallAddressFilter
    Assert-True (($addresses.RemoteAddress -join ',') -eq 'LocalSubnet') 'The firewall rule is not limited to the local subnet.'
    $registration
}

function Uninstall-Product {
    Invoke-Installer $uninstaller @('/S')
    $deadline = (Get-Date).AddSeconds(30)
    while ((Test-Path -LiteralPath $uninstaller) -and (Get-Date) -lt $deadline) {
        Start-Sleep -Milliseconds 200
    }
    Assert-True (-not (Test-Path -LiteralPath $uninstaller)) 'The uninstaller was not removed.'
    Assert-True (-not (Test-Path -LiteralPath $registry)) 'The 64-bit HKLM registration was not removed.'
    Assert-True (@(Get-FirewallRule).Count -eq 0) 'The production firewall rule was not removed.'
}

function Assert-SyntheticData([string]$Root) {
    $settings = Get-Content -LiteralPath (Join-Path $Root 'data\settings.json') -Raw | ConvertFrom-Json
    Assert-True ($settings.workbook -eq $workbook -and $settings.flask_secret_key -eq $marker) 'Synthetic settings changed.'
    $copy = Join-Path $Root 'uploads\synthetic.xlsx'
    Assert-True ((Get-FileHash -LiteralPath $copy).Hash -eq $workbookHash) 'Synthetic workbook changed.'
}

Assert-True ((Get-Service -Name MpsSvc).Status -eq 'Running') 'Windows Firewall is not running.'
if ((Test-Path -LiteralPath $programRoot) -or (Test-Path -LiteralPath $dataRoot) -or
    (Test-Path -LiteralPath $registry) -or @(Get-FirewallRule).Count -ne 0) {
    throw 'Use a fresh hosted runner without an existing installation or runtime data.'
}

$first = Install-Product
Assert-True (-not (Test-Path -LiteralPath (Join-Path $dataRoot 'data\users.db'))) 'Fresh setup created a runtime account database.'
Write-Host 'Fresh production install verified in Program Files, ProgramData, HKLM, and Windows Firewall.'

$configFolder = Join-Path $dataRoot 'data'
$uploads = Join-Path $dataRoot 'uploads'
New-Item -ItemType Directory -Path $configFolder, $uploads -Force | Out-Null
$workbook = Join-Path $uploads 'synthetic.xlsx'
Copy-Item -LiteralPath (Join-Path $PSScriptRoot '..\resources\Mau_Danh_Sach_Thanh_Nien.xlsx') -Destination $workbook
$workbookHash = (Get-FileHash -LiteralPath $workbook).Hash
$marker = [Guid]::NewGuid().ToString('N')
@{workbook = $workbook; flask_secret_key = $marker} | ConvertTo-Json |
    Set-Content -LiteralPath (Join-Path $configFolder 'settings.json') -Encoding utf8

$upgrade = Install-Product
Assert-True ($upgrade.ProgramDir -ne $first.ProgramDir -and $upgrade.PreviousProgramDir -eq $first.ProgramDir) 'Upgrade did not switch the registered program generation.'
Assert-True (Test-Path -LiteralPath (Join-Path $first.ProgramDir $appExe) -PathType Leaf) 'Upgrade did not retain its prior executable.'
Assert-SyntheticData $dataRoot
$snapshots = @(Get-ChildItem -LiteralPath (Join-Path $dataRoot 'backups') -Directory)
Assert-True ($snapshots.Count -eq 1) 'Upgrade did not create one data snapshot.'
Assert-SyntheticData $snapshots[0].FullName
Write-Host 'Production upgrade switched program generations and preserved and backed up synthetic data.'

Uninstall-Product
Assert-True (-not (Test-Path -LiteralPath (Join-Path $first.ProgramDir $appExe))) 'The previous executable survived uninstall.'
Assert-True (-not (Test-Path -LiteralPath (Join-Path $upgrade.ProgramDir $appExe))) 'The active executable survived uninstall.'
Assert-SyntheticData $dataRoot
$reinstalled = Install-Product
Assert-SyntheticData $dataRoot
Uninstall-Product
Assert-True (-not (Test-Path -LiteralPath (Join-Path $reinstalled.ProgramDir $appExe))) 'The reinstalled executable survived uninstall.'
Assert-SyntheticData $dataRoot
Write-Host 'Production uninstall and reinstall preserved synthetic data and removed the program, registration, and firewall rule.'
