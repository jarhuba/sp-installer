<#
.SYNOPSIS
    Graphical (WinForms) and console (CLI) SharePoint Farm Configuration Wizard
    (1:1 psconfigui.exe parity + Live Execution & PSCDiagnostics Analyzer + Stage-2 Farm Config + CU Upgrade & Repair).

.DESCRIPTION
    3-tab wide multi-column configuration & maintenance suite for SharePoint 2010 / 2013 / 2016 / 2019 / Subscription Edition:
      Tab 1 - Unified Farm, Accounts, Services & Site Configuration:
        - Existing Farm detection (Upgrade/Repair vs Disconnect), New Farm, Join Existing Farm, Stand-alone
        - Unified SQL DB Prefix synced live to Config DB, Admin Content DB, Service Apps, and Content DB (WSS_Content_Root)
        - MinRole Server Role selection (Hive 16: SP2016/2019/SE), Host Central Admin toggle, custom/random CA port, NTLM/Kerberos
        - All Farm & Managed Accounts (Farm, AppPool, Services, Search, Crawler) + Passphrase + optional per-account passwords in one place
        - Service Applications (clean DB names, zero GUIDs) & First Web Application / Root Site Collection (HTTP/HTTPS, Claims NTLM/Kerberos)
      Tab 2 - Pre-Flight Status, PSConfig Preview, Live Execution & PSCDiagnostics Analyzer:
        - Pre-Flight Status summary, masked PSConfig CLI command preview, Copy CLI & LOGS folder access
        - Step-by-step live execution of psconfig.exe with progress bar, streaming console output, and Stop button
        - Automatic and on-demand PSCDiagnostics_*.log error analysis with 12+ SharePoint root-cause signatures and remediation tips
      Tab 3 - Repair, CU/PU Upgrade & SQL Cleanup:
        - Live Farm/Build/Product/Database status scan & post-CU B2B upgrade pipeline (PSConfig B2B + Upgrade-SPContentDatabase + Upgrade-SPFarm)
        - Selective orphaned SQL database cleanup with active ConfigDB protection
        - 1-click maintenance tools (Clear Config Cache, Repair Distributed Cache, Repair Services/Proxies, Reset psconfig.done, Disconnect)

.PARAMETER InstallMode
    Installation mode: "1" (Complete / Farm), "2" (Stand-alone), "3" (Single-Server Farm). Default: "1".

.PARAMETER DefaultServer
    Default SQL Server host, instance, or alias.

.PARAMETER DefaultDatabase
    Default farm configuration database name. Default: "SharePoint_Config".

.PARAMETER DefaultAdminDb
    Default Central Administration content database name. Default: "SharePoint_AdminContent".

.PARAMETER DefaultUser
    Default farm service / database access account. Default: '.\Administrator'.

.PARAMETER DefaultPass
    Default password for the farm service account. Default: 'q1!'.

.PARAMETER DefaultPassphrase
    Default farm security passphrase. Default: 'Pa$$w0rd'.

.PARAMETER DefaultAuth
    Default authentication provider for Central Administration: "NTLM" or "Negotiate". Default: "NTLM".

.PARAMETER DefaultPort
    Default Central Administration web application port. Default: 8080.

.PARAMETER DefaultDataLocation
    Default SharePoint Data / Search Index Location folder path.

.PARAMETER SaveConfigPath
    Optional file path where the farm configuration will be exported as JSON.

.PARAMETER UiLanguage
    Optional UI culture code (e.g., "pl-PL", "en-US").

.PARAMETER EditionCode
    Optional SharePoint edition code (SPF2010, SPS2010, SPF2013, SPS2013, SPS2016, SPS2019, SPSSE).

.PARAMETER DefaultServerRole
    Optional default MinRole server role for SharePoint 2016 / 2019 / SE.

.PARAMETER ExistingFarmDetected
    Optional override indicating whether the server is already connected to a SharePoint farm.

.PARAMETER LogDir
    Optional installer log directory inspected by the PSCDiagnostics / PSConfig log analyzer.

.NOTES
    File Name: Show-SPConfigWizard.ps1
    Requires:  PowerShell 5.1+, .NET Framework 4.8
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding()]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', 'DefaultPassphrase')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingUsernameAndPasswordParams', '')]
param(
    [ValidateSet("1", "2", "3")]
    [string]$InstallMode = "1",
    [string]$DefaultServer = "",
    [string]$DefaultDatabase = "SharePoint_Config",
    [string]$DefaultAdminDb = "SharePoint_AdminContent",
    [string]$DefaultUser = '.\Administrator',
    [string]$DefaultPass = 'q1!',
    [string]$DefaultPassphrase = 'Pa$$w0rd',
    [string]$DefaultAuth = "NTLM",
    [int]$DefaultPort = 8080,
    [string]$DefaultDataLocation = "",
    [string]$SaveConfigPath = "",
    [Alias("Lang", "Language")]
    [string]$UiLanguage = "",
    [string]$EditionCode = "",
    [string]$DefaultServerRole = "",
    [Nullable[bool]]$ExistingFarmDetected = $null,
    [string]$LogDir = "",
    [switch]$PreConfigMode
)

$callerBoundParams = @{}
foreach ($bk in $PSBoundParameters.Keys) {
    $callerBoundParams[$bk] = $true
}

# --- DEFENSIVE PATH-IN-PASSWORD & PASSPHRASE HELPERS ---
# ConvertFrom-SPPlainTextValue is provided by scripts/modules/SPInstaller.Shell.ps1

function Test-SPLooksLikeFilePath {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $false }
    $v = $Value.Trim()
    if ($v -match '^[A-Za-z]:[\\/]' -or $v -match '^\\\\[^\\]+\\[^\\]+' -or $v -match '^(?i)Microsoft\.PowerShell\.Core\\FileSystem::' -or $v -match '(?i)^@\{value=|PSPath=|PSParentPath=|PSChildName=') {
        return $true
    }
    return $false
}

function Test-SPPassphraseComplexity {
    param([string]$Passphrase)
    $len = if ($null -ne $Passphrase) { $Passphrase.Length } else { 0 }
    $hasUpper = ($Passphrase -cmatch '[A-Z]')
    $hasLower = ($Passphrase -cmatch '[a-z]')
    $hasDigit = ($Passphrase -match '[0-9]')
    $hasSym   = ($Passphrase -match '[^A-Za-z0-9]')
    $classes  = ([int]$hasUpper) + ([int]$hasLower) + ([int]$hasDigit) + ([int]$hasSym)
    $isPath   = Test-SPLooksLikeFilePath -Value $Passphrase
    return [PSCustomObject]@{
        IsValid    = ($len -ge 8 -and $classes -ge 3 -and (-not $isPath))
        LengthOk   = ($len -ge 8)
        Length     = $len
        ClassCount = $classes
        IsPath     = $isPath
    }
}

# --- MODULES & STATE RESOLUTION ---
$parentDir = if ($PSScriptRoot) { Split-Path -Parent $PSScriptRoot } else { (Get-Location).Path }
$scriptsRootDir = if ($PSScriptRoot) { $PSScriptRoot } else { Join-Path $parentDir "scripts" }
foreach ($_modName in @("SPInstaller.Core.ps1", "SPInstaller.Catalog.ps1", "SPInstaller.ConfigWizard.ps1")) {
    $_modPath = Join-Path $scriptsRootDir "modules\$_modName"
    if (Test-Path -LiteralPath $_modPath) {
        . $_modPath
    }
}

$stateDir = if (Get-Command Resolve-SPStateDirectory -ErrorAction SilentlyContinue) {
    Resolve-SPStateDirectory -ProjectRoot $parentDir -UserHint $DefaultUser
} else {
    $st = Join-Path $parentDir "config\state"
    if (-not (Test-Path $st) -and (Test-Path (Join-Path $parentDir ".state"))) {
        $st = Join-Path $parentDir ".state"
    }
    $st
}
$script:CurrentWizardLang = if (Get-Command Resolve-SPUiLanguage -ErrorAction SilentlyContinue) {
    Resolve-SPUiLanguage -ExplicitLanguage $UiLanguage -StateDir $stateDir -DefaultCulture "en-US"
} else {
    $langFile = Join-Path $stateDir "install_language.txt"
    if (-not $UiLanguage -and (Test-Path $langFile)) {
        try { $UiLanguage = (Get-Content $langFile -Raw -Encoding UTF8).Trim() } catch {}
    }
    if (-not $UiLanguage) { $UiLanguage = "en-US" }
    if (Get-Command Resolve-SPLanguageCulture -ErrorAction SilentlyContinue) {
        Resolve-SPLanguageCulture -Code $UiLanguage -DefaultCulture "en-US"
    } else {
        $UiLanguage
    }
}

# --- LOAD SAVED STATE (settings.json + install_mode.txt + sp_accounts_config.json) ---
$script:SanitizedPathWarning = ""
$DefaultUser = ConvertFrom-SPPlainTextValue -RawValue $DefaultUser
$DefaultPass = ConvertFrom-SPPlainTextValue -RawValue $DefaultPass
$DefaultPassphrase = ConvertFrom-SPPlainTextValue -RawValue $DefaultPassphrase

$savedSettingsWiz = $null
if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
    try { $savedSettingsWiz = Get-SPInstallerSettings -StateDir $stateDir } catch { $savedSettingsWiz = $null }
}
$savedModeLinesWiz = @()
$modeTxtWiz = Join-Path $stateDir "install_mode.txt"
if (Test-Path -LiteralPath $modeTxtWiz) {
    try { $savedModeLinesWiz = [System.IO.File]::ReadAllLines($modeTxtWiz, [System.Text.Encoding]::UTF8) } catch {}
}

if (-not $callerBoundParams.ContainsKey("InstallMode")) {
    $candMode = ""
    if ($savedSettingsWiz -and -not [string]::IsNullOrWhiteSpace((ConvertFrom-SPPlainTextValue -RawValue $savedSettingsWiz.InstallMode))) {
        $candMode = (ConvertFrom-SPPlainTextValue -RawValue $savedSettingsWiz.InstallMode).Trim()
    } elseif ($savedModeLinesWiz.Count -ge 1 -and -not [string]::IsNullOrWhiteSpace($savedModeLinesWiz[0])) {
        $candMode = (ConvertFrom-SPPlainTextValue -RawValue $savedModeLinesWiz[0]).Trim()
    }
    if ($candMode -in @("1", "2", "3")) { $InstallMode = $candMode }
}

if (-not $callerBoundParams.ContainsKey("DefaultServer") -or [string]::IsNullOrWhiteSpace($DefaultServer)) {
    if ($savedSettingsWiz -and -not [string]::IsNullOrWhiteSpace((ConvertFrom-SPPlainTextValue -RawValue $savedSettingsWiz.SqlServer))) {
        $DefaultServer = (ConvertFrom-SPPlainTextValue -RawValue $savedSettingsWiz.SqlServer).Trim()
    } elseif ($savedModeLinesWiz.Count -ge 2 -and -not [string]::IsNullOrWhiteSpace($savedModeLinesWiz[1])) {
        $DefaultServer = (ConvertFrom-SPPlainTextValue -RawValue $savedModeLinesWiz[1]).Trim()
    }
}

if (-not $callerBoundParams.ContainsKey("DefaultUser") -or [string]::IsNullOrWhiteSpace($DefaultUser) -or $DefaultUser -eq '.\Administrator') {
    $candUsr = ""
    if ($savedSettingsWiz -and -not [string]::IsNullOrWhiteSpace((ConvertFrom-SPPlainTextValue -RawValue $savedSettingsWiz.FarmUser))) {
        $candUsr = (ConvertFrom-SPPlainTextValue -RawValue $savedSettingsWiz.FarmUser).Trim()
    } elseif ($savedModeLinesWiz.Count -ge 3 -and -not [string]::IsNullOrWhiteSpace($savedModeLinesWiz[2])) {
        $candUsr = (ConvertFrom-SPPlainTextValue -RawValue $savedModeLinesWiz[2]).Trim()
    }
    if (-not [string]::IsNullOrWhiteSpace($candUsr) -and -not (Test-SPLooksLikeFilePath -Value $candUsr)) {
        $DefaultUser = $candUsr
    }
}

if (-not $callerBoundParams.ContainsKey("DefaultPass") -or [string]::IsNullOrWhiteSpace($DefaultPass) -or $DefaultPass -eq 'q1!') {
    $candPass = ""
    if ($savedSettingsWiz -and -not [string]::IsNullOrWhiteSpace((ConvertFrom-SPPlainTextValue -RawValue $savedSettingsWiz.FarmPassword))) {
        $candPass = ConvertFrom-SPPlainTextValue -RawValue $savedSettingsWiz.FarmPassword
    } elseif ($savedModeLinesWiz.Count -ge 4 -and -not [string]::IsNullOrWhiteSpace($savedModeLinesWiz[3])) {
        $candPass = ConvertFrom-SPPlainTextValue -RawValue $savedModeLinesWiz[3]
    }
    if (-not [string]::IsNullOrWhiteSpace($candPass)) {
        if (Test-SPLooksLikeFilePath -Value $candPass) { $script:SanitizedPathWarning = $candPass } else { $DefaultPass = $candPass }
    }
}

if (-not $callerBoundParams.ContainsKey("DefaultPassphrase") -or [string]::IsNullOrWhiteSpace($DefaultPassphrase) -or $DefaultPassphrase -eq 'Pa$$w0rd') {
    $candPhrase = ""
    if ($savedSettingsWiz -and -not [string]::IsNullOrWhiteSpace((ConvertFrom-SPPlainTextValue -RawValue $savedSettingsWiz.FarmPassphrase))) {
        $candPhrase = ConvertFrom-SPPlainTextValue -RawValue $savedSettingsWiz.FarmPassphrase
    } elseif ($savedModeLinesWiz.Count -ge 5 -and -not [string]::IsNullOrWhiteSpace($savedModeLinesWiz[4])) {
        $candPhrase = ConvertFrom-SPPlainTextValue -RawValue $savedModeLinesWiz[4]
    }
    if (-not [string]::IsNullOrWhiteSpace($candPhrase)) {
        if (Test-SPLooksLikeFilePath -Value $candPhrase) { $script:SanitizedPathWarning = $candPhrase } else { $DefaultPassphrase = $candPhrase }
    }
}

if (-not $callerBoundParams.ContainsKey("DefaultDataLocation") -or [string]::IsNullOrWhiteSpace($DefaultDataLocation)) {
    if ($savedSettingsWiz -and -not [string]::IsNullOrWhiteSpace((ConvertFrom-SPPlainTextValue -RawValue $savedSettingsWiz.DataLocation))) {
        $DefaultDataLocation = (ConvertFrom-SPPlainTextValue -RawValue $savedSettingsWiz.DataLocation).Trim()
    }
}

# --- DETECT EDITION, DOMAIN & HIVE ---
$activeEdCodeWiz = if (-not [string]::IsNullOrWhiteSpace($EditionCode)) { $EditionCode.Trim().ToUpperInvariant() } else { "" }
if ([string]::IsNullOrWhiteSpace($activeEdCodeWiz) -and $savedSettingsWiz -and -not [string]::IsNullOrWhiteSpace([string]$savedSettingsWiz.SpEdition)) {
    $activeEdCodeWiz = ([string]$savedSettingsWiz.SpEdition).Trim().ToUpperInvariant()
}
if ([string]::IsNullOrWhiteSpace($activeEdCodeWiz)) {
    foreach ($edCandWiz in @((Join-Path $stateDir "selected_sp_edition.txt"), (Join-Path $stateDir "sp_edition.txt"))) {
        if (Test-Path -LiteralPath $edCandWiz) {
            try {
                $rawEdWiz = (Get-Content -LiteralPath $edCandWiz -Raw -Encoding UTF8).Trim()
                if ($rawEdWiz) { $activeEdCodeWiz = $rawEdWiz.ToUpperInvariant(); break }
            } catch {}
        }
    }
}
if ([string]::IsNullOrWhiteSpace($activeEdCodeWiz)) { $activeEdCodeWiz = "SPF2013" }
$isFoundationEd = ($activeEdCodeWiz -in @("SPF2010", "SPF2013"))

$isWizDc = $false
$isWizDomainJoined = $false
$wizDomNetBios = ""
$wizDomFqdn = ""
try {
    $csWiz = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue
    if (-not $csWiz) { $csWiz = Get-WmiObject Win32_ComputerSystem -ErrorAction SilentlyContinue }
    if ($csWiz) {
        $isWizDomainJoined = [bool]$csWiz.PartOfDomain
        $isWizDc = ([int]$csWiz.DomainRole -ge 4)
        if ($csWiz.PartOfDomain -and $csWiz.Domain) {
            $wizDomFqdn = [string]$csWiz.Domain
            $candEnvDomWiz = [string]$env:USERDOMAIN
            $wizDomNetBios = if ($candEnvDomWiz -and ($candEnvDomWiz -ine $env:COMPUTERNAME) -and ($candEnvDomWiz -notin @("NT AUTHORITY", "BUILTIN", "WORKGROUP", ".", "IIS APPPOOL", "NT SERVICE"))) {
                $candEnvDomWiz
            } else {
                ([string]$csWiz.Domain).Split('.')[0].ToUpperInvariant()
            }
        }
    }
} catch {}

if ($InstallMode -eq "2" -and ($isWizDc -or $activeEdCodeWiz -in @("SPS2016", "SPS2019", "SPSSE"))) {
    $InstallMode = "3"
    if ($DefaultServer -eq "localhost\SHAREPOINT" -or [string]::IsNullOrWhiteSpace($DefaultServer)) {
        $DefaultServer = "sql-server (localhost\SHAREPOINT)"
    }
}

$savedAccCfg = $null
$accCfgFile = Join-Path $stateDir "sp_accounts_config.json"
if (Test-Path -LiteralPath $accCfgFile) {
    try {
        $savedAccCfg = Get-Content -LiteralPath $accCfgFile -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($savedAccCfg) {
            $accHealDirty = $false
            foreach ($apName in @("FarmAccount", "AppPoolAccount", "ServicesAccount", "SearchAccount", "CrawlAccount", "AccountPassword", "InstallPassword", "AppPoolPassword", "ServicesPassword", "SearchPassword", "CrawlPassword", "SafeModePassword", "FarmPassphrase", "SpAuthMode", "SqlServerInstance")) {
                if ($savedAccCfg.PSObject.Properties[$apName] -and $null -ne $savedAccCfg.$apName) {
                    $rawAp = $savedAccCfg.$apName
                    $cleanAp = ConvertFrom-SPPlainTextValue -RawValue $rawAp
                    if (($rawAp -isnot [string]) -or ($cleanAp -cne [string]$rawAp)) {
                        $savedAccCfg.$apName = $cleanAp
                        $accHealDirty = $true
                    }
                }
            }
            if ($accHealDirty) {
                try {
                    $healedJson = $savedAccCfg | ConvertTo-Json -Depth 6
                    [System.IO.File]::WriteAllText($accCfgFile, $healedJson, (New-Object System.Text.UTF8Encoding($true)))
                } catch {}
            }
        }
    } catch { $savedAccCfg = $null }
}
if ($InstallMode -ne "2" -and $savedAccCfg) {
    $isLocalOrBuiltinUsr = ($DefaultUser -eq '.\Administrator' -or $DefaultUser -eq 'NT AUTHORITY\NetworkService' -or [string]::IsNullOrWhiteSpace($DefaultUser) -or ($isWizDc -and $DefaultUser -match '^(?:\.|' + [regex]::Escape([string]$env:COMPUTERNAME) + ')\\'))
    $accFarmUsr = ConvertFrom-SPPlainTextValue -RawValue $savedAccCfg.FarmAccount
    if ($isLocalOrBuiltinUsr -and -not [string]::IsNullOrWhiteSpace($accFarmUsr) -and -not (Test-SPLooksLikeFilePath -Value $accFarmUsr)) {
        $DefaultUser = $accFarmUsr
    }
    $accPwVal = ConvertFrom-SPPlainTextValue -RawValue $savedAccCfg.AccountPassword
    if (($DefaultPass -eq 'q1!' -or [string]::IsNullOrWhiteSpace($DefaultPass)) -and -not [string]::IsNullOrWhiteSpace($accPwVal)) {
        if (Test-SPLooksLikeFilePath -Value $accPwVal) { $script:SanitizedPathWarning = $accPwVal } else { $DefaultPass = $accPwVal }
    }
    $accPhrVal = ConvertFrom-SPPlainTextValue -RawValue $savedAccCfg.FarmPassphrase
    if (($DefaultPassphrase -eq 'Pa$$w0rd' -or [string]::IsNullOrWhiteSpace($DefaultPassphrase)) -and -not [string]::IsNullOrWhiteSpace($accPhrVal)) {
        if (Test-SPLooksLikeFilePath -Value $accPhrVal) { $script:SanitizedPathWarning = $accPhrVal } else { $DefaultPassphrase = $accPhrVal }
    }
    if (-not $callerBoundParams.ContainsKey("DefaultAuth") -and -not [string]::IsNullOrWhiteSpace($savedAccCfg.SpAuthMode)) {
        if ($savedAccCfg.SpAuthMode -match 'Kerberos|Negotiate') {
            $accAppWiz = ConvertFrom-SPPlainTextValue -RawValue $savedAccCfg.AppPoolAccount
            $accHostWiz = if ($savedAccCfg.PSObject.Properties['SpWebHost']) { (ConvertFrom-SPPlainTextValue -RawValue $savedAccCfg.SpWebHost).Trim() } else { "" }
            $spnSharesCaHostWiz = [string]::IsNullOrWhiteSpace($accHostWiz) -or (($accHostWiz -split '\.')[0] -ieq $env:COMPUTERNAME)
            if (-not [string]::IsNullOrWhiteSpace($accAppWiz) -and -not [string]::IsNullOrWhiteSpace($accFarmUsr) -and ($accAppWiz.Trim() -ine $accFarmUsr.Trim()) -and $spnSharesCaHostWiz) {
                $DefaultAuth = "NTLM"
            } else {
                $DefaultAuth = "Negotiate (Kerberos)"
            }
        } else {
            $DefaultAuth = "NTLM"
        }
    }
    if ([string]::IsNullOrWhiteSpace($DefaultServer) -and -not [string]::IsNullOrWhiteSpace($savedAccCfg.SqlServerInstance)) {
        $DefaultServer = ConvertFrom-SPPlainTextValue -RawValue $savedAccCfg.SqlServerInstance
    }
}

if (Test-SPLooksLikeFilePath -Value $DefaultPass) {
    $script:SanitizedPathWarning = $DefaultPass
    $DefaultPass = ""
}
if (Test-SPLooksLikeFilePath -Value $DefaultPassphrase) {
    $script:SanitizedPathWarning = $DefaultPassphrase
    $DefaultPassphrase = 'Pa$$w0rd'
}

if ($InstallMode -ne "2" -and $isWizDc -and $wizDomNetBios -and ($DefaultUser -eq '.\Administrator' -or $DefaultUser -eq 'NT AUTHORITY\NetworkService' -or $DefaultUser -match '^(?:\.|' + [regex]::Escape([string]$env:COMPUTERNAME) + ')\\')) {
    $shortWizU = if ($DefaultUser -match '^[^\\]+\\(.+)$' -and $DefaultUser -ne 'NT AUTHORITY\NetworkService') { $matches[1] } else { "sp-farm" }
    $DefaultUser = "$wizDomNetBios\$shortWizU"
}

$defaultAppPoolAcct = if ($savedAccCfg -and -not [string]::IsNullOrWhiteSpace($savedAccCfg.AppPoolAccount)) {
    [string]$savedAccCfg.AppPoolAccount
} elseif ($wizDomNetBios) { "$wizDomNetBios\sp-apppool" } else { $DefaultUser }

$defaultServicesAcct = if ($savedAccCfg -and -not [string]::IsNullOrWhiteSpace($savedAccCfg.ServicesAccount)) {
    [string]$savedAccCfg.ServicesAccount
} elseif ($wizDomNetBios) { "$wizDomNetBios\sp-services" } else { $DefaultUser }

$defaultSearchAcct = if ($savedAccCfg -and -not [string]::IsNullOrWhiteSpace($savedAccCfg.SearchAccount)) {
    [string]$savedAccCfg.SearchAccount
} elseif ($wizDomNetBios) { "$wizDomNetBios\sp-search" } else { $defaultServicesAcct }

$defaultCrawlAcct = if ($savedAccCfg -and -not [string]::IsNullOrWhiteSpace($savedAccCfg.CrawlAccount)) {
    [string]$savedAccCfg.CrawlAccount
} elseif ($wizDomNetBios) { "$wizDomNetBios\sp-crawl" } else { "" }

$currentWinUser = try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "" }
if ([string]::IsNullOrWhiteSpace($currentWinUser)) {
    $envDomFallback = if (-not [string]::IsNullOrWhiteSpace($env:USERDOMAIN)) { $env:USERDOMAIN } else { $env:COMPUTERNAME }
    if (-not [string]::IsNullOrWhiteSpace($env:USERNAME)) {
        $currentWinUser = if (-not [string]::IsNullOrWhiteSpace($envDomFallback)) { "$envDomFallback\$($env:USERNAME)" } else { $env:USERNAME }
    } else {
        $currentWinUser = $DefaultUser
    }
}
$installerLaunchUser = ""
if ($savedSettingsWiz -and $savedSettingsWiz.PSObject.Properties['OriginalUser']) {
    $candOrigWiz = (ConvertFrom-SPPlainTextValue -RawValue $savedSettingsWiz.OriginalUser).Trim()
    if (-not [string]::IsNullOrWhiteSpace($candOrigWiz) -and ($candOrigWiz -notlike "-*") -and ($candOrigWiz -notmatch '(?i)^NT AUTHORITY\\') -and (-not (Test-SPLooksLikeFilePath -Value $candOrigWiz))) {
        $installerLaunchUser = $candOrigWiz
    }
}
if ([string]::IsNullOrWhiteSpace($installerLaunchUser)) {
    $origUsrFileWiz = Join-Path $stateDir "original_user.txt"
    if (Test-Path -LiteralPath $origUsrFileWiz) {
        try {
            $candOrigTxt = ([System.IO.File]::ReadAllText($origUsrFileWiz, [System.Text.Encoding]::UTF8)).Trim()
            if (-not [string]::IsNullOrWhiteSpace($candOrigTxt) -and ($candOrigTxt -notlike "-*") -and ($candOrigTxt -notmatch '(?i)^NT AUTHORITY\\') -and (-not (Test-SPLooksLikeFilePath -Value $candOrigTxt))) {
                $installerLaunchUser = $candOrigTxt
            }
        } catch {}
    }
}
if ([string]::IsNullOrWhiteSpace($installerLaunchUser)) {
    if (-not [string]::IsNullOrWhiteSpace($currentWinUser) -and ($currentWinUser -notmatch '(?i)^NT AUTHORITY\\')) {
        $installerLaunchUser = $currentWinUser
    } elseif (-not [string]::IsNullOrWhiteSpace($env:USERNAME)) {
        $domOrCompWiz = if (-not [string]::IsNullOrWhiteSpace($env:USERDOMAIN)) { $env:USERDOMAIN } else { $env:COMPUTERNAME }
        $installerLaunchUser = if (-not [string]::IsNullOrWhiteSpace($domOrCompWiz)) { "$domOrCompWiz\$($env:USERNAME)" } else { $env:USERNAME }
    } else {
        $installerLaunchUser = $currentWinUser
    }
}

# --- HIVE, MINROLE & EXISTING FARM DETECTION ---
$hiveVer = if ($activeEdCodeWiz -in @("SPF2010", "SPS2010")) { "14.0" } elseif ($activeEdCodeWiz -in @("SPS2016", "SPS2019", "SPSSE")) { "16.0" } else { "15.0" }
if (Get-Command Get-SPInstalledHiveInfo -ErrorAction SilentlyContinue) {
    $detHive = Get-SPInstalledHiveInfo
    if ($detHive -and $detHive.Version -and [string]::IsNullOrWhiteSpace($EditionCode)) {
        $hiveVer = "$($detHive.Version).0"
    }
}
$hiveShort = ($hiveVer -split '\.')[0]
$supportsMinRole = ($hiveShort -eq "16" -or $activeEdCodeWiz -in @("SPS2016", "SPS2019", "SPSSE"))
$psConfigLogDir = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$hiveShort\LOGS"

function Get-SPExistingFarmConfigInfo {
    param([string]$HiveVersionFull = "15.0")
    $res = [PSCustomObject]@{ IsConnected = $false; Dsn = ""; Server = ""; Database = "" }
    $regKey = "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$HiveVersionFull\Secure\ConfigDB"
    try {
        if (Test-Path -LiteralPath $regKey) {
            $props = Get-ItemProperty -LiteralPath $regKey -ErrorAction SilentlyContinue
            if ($props -and -not [string]::IsNullOrWhiteSpace([string]$props.dsn)) {
                $dsnStr = [string]$props.dsn
                $res.IsConnected = $true
                $res.Dsn = $dsnStr
                if ($dsnStr -match '(?i)(?:Data Source|Server)\s*=\s*([^;]+)') { $res.Server = $matches[1].Trim() }
                if ($dsnStr -match '(?i)(?:Initial Catalog|Database)\s*=\s*([^;]+)') { $res.Database = $matches[1].Trim() }
            }
        }
    } catch {}
    return $res
}

$existingFarmInfo = Get-SPExistingFarmConfigInfo -HiveVersionFull $hiveVer
$isExistingFarm = if ($null -ne $ExistingFarmDetected) { [bool]$ExistingFarmDetected } else { [bool]$existingFarmInfo.IsConnected }
if ($isExistingFarm -and [string]::IsNullOrWhiteSpace($DefaultServer) -and -not [string]::IsNullOrWhiteSpace($existingFarmInfo.Server)) {
    $DefaultServer = $existingFarmInfo.Server
}
if ($isExistingFarm -and (-not $callerBoundParams.ContainsKey("DefaultDatabase")) -and -not [string]::IsNullOrWhiteSpace($existingFarmInfo.Database)) {
    $DefaultDatabase = $existingFarmInfo.Database
}

# --- DATA LOCATION RESOLUTION ---
$regSearchGatherPath = "HKLM:\SOFTWARE\Microsoft\Office Server\$hiveVer\Search\Global\Gathering Manager"
$regSearchSetupPath  = "HKLM:\SOFTWARE\Microsoft\Office Server\$hiveVer\Search\Setup"
$detectedSearchDataPath = ""
try {
    if (Test-Path -LiteralPath $regSearchGatherPath) {
        $gpVal = (Get-ItemProperty -LiteralPath $regSearchGatherPath -Name "DefaultApplicationsPath" -ErrorAction SilentlyContinue).DefaultApplicationsPath
        if (-not [string]::IsNullOrWhiteSpace($gpVal)) { $detectedSearchDataPath = [string]$gpVal }
    }
    if ([string]::IsNullOrWhiteSpace($detectedSearchDataPath) -and (Test-Path -LiteralPath $regSearchSetupPath)) {
        $ddVal = (Get-ItemProperty -LiteralPath $regSearchSetupPath -Name "DataDirectory" -ErrorAction SilentlyContinue).DataDirectory
        if (-not [string]::IsNullOrWhiteSpace($ddVal)) { $detectedSearchDataPath = Join-Path ($ddVal.TrimEnd('\')) "Applications" }
    }
} catch {}

$fallbackWssData = if ($hiveVer -eq "14.0") {
    "C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\14\Data\Applications"
} else {
    "C:\Program Files\Windows SharePoint Services\$hiveVer\Data\Applications"
}
$canonicalDefaultDataLocation = if ($activeEdCodeWiz -like "SPS*") {
    "C:\Program Files\Microsoft Office Servers\$hiveVer\Data"
} else {
    $fallbackWssData
}
if ([string]::IsNullOrWhiteSpace($DefaultDataLocation)) {
    $DefaultDataLocation = if (-not [string]::IsNullOrWhiteSpace($detectedSearchDataPath)) { $detectedSearchDataPath } else { $canonicalDefaultDataLocation }
}
if ([string]::IsNullOrWhiteSpace($DefaultServer)) {
    $DefaultServer = if ($InstallMode -eq "3") { "sql-server (localhost\SHAREPOINT)" } elseif ($InstallMode -eq "1") { "sql-server (localhost\SHAREPOINT)" } else { "localhost\SHAREPOINT" }
}
if ($DefaultPort -lt 1 -or $DefaultPort -gt 65535) { $DefaultPort = 8080 }

$validMinRoles = @(
    @{ Code = "SingleServerFarm";                LabelEn = "Single-Server Farm (SingleServerFarm)";                           LabelPl = "Farma pojedynczego serwera (SingleServerFarm)" },
    @{ Code = "Application";                     LabelEn = "Application (Application)";                                       LabelPl = "Aplikacja (Application)" },
    @{ Code = "ApplicationWithSearch";           LabelEn = "Application with Search (ApplicationWithSearch)";                 LabelPl = "Aplikacja z wyszukiwaniem (ApplicationWithSearch)" },
    @{ Code = "WebFrontEnd";                     LabelEn = "Front-end (WebFrontEnd)";                                         LabelPl = "Front-end (WebFrontEnd)" },
    @{ Code = "WebFrontEndWithDistributedCache"; LabelEn = "Front-end with Distributed Cache (WebFrontEndWithDistributedCache)"; LabelPl = "Front-end z pami$([char]0x0119)ci$([char]0x0105) podr$([char]0x0119)czn$([char]0x0105) (WebFrontEndWithDistributedCache)" },
    @{ Code = "Search";                          LabelEn = "Search (Search)";                                                 LabelPl = "Wyszukiwanie (Search)" },
    @{ Code = "DistributedCache";                LabelEn = "Distributed Cache (DistributedCache)";                            LabelPl = "Pami$([char]0x0119)$([char]0x0107) rozproszona (DistributedCache)" },
    @{ Code = "Custom";                          LabelEn = "Custom (Custom)";                                                 LabelPl = "Niestandardowa (Custom)" }
)
$resolvedDefaultRole = if (-not [string]::IsNullOrWhiteSpace($DefaultServerRole)) {
    $DefaultServerRole.Trim()
} elseif ($InstallMode -eq "3") { "SingleServerFarm" } else { "Application" }

# --- SQL CLIENT ALIAS & PRE-FLIGHT HELPERS ---
# Set-SqlAliasRegistry, Get-SqlAliasRegistry, Resolve-SqlAliasAndTarget, Get-FormattedSqlAliasText,
# and Test-SPWindowsCredentials are provided by scripts/modules/SPInstaller.Shell.ps1

function Test-SPWizardPortAvailable {
    param([int]$Port)
    if ($Port -lt 1 -or $Port -gt 65535) { return $false }
    try {
        foreach ($ep in [System.Net.NetworkInformation.IPGlobalProperties]::GetIPGlobalProperties().GetActiveTcpListeners()) {
            if ($ep.Port -eq $Port) { return $false }
        }
        return $true
    } catch { return $true }
}

function Test-SPWizardCredentials {
    param([string]$Account, [string]$Password)
    return (Test-SPWindowsCredentials -Account $Account -Password $Password -LogonType 3)
}

function Test-SPWizardSqlPreflight {
    param([string]$TargetServer, [string]$ConfigDbName, [string]$AdminDbName)
    $res = [PSCustomObject]@{ Connected = $false; SqlVersion = ""; HasDbCreator = $false; HasSecAdmin = $false; IsSysAdmin = $false; ConfigDbExists = $false; AdminDbExists = $false; ErrorMessage = "" }
    if ([string]::IsNullOrWhiteSpace($TargetServer)) { $res.ErrorMessage = "SQL Server target is empty."; return $res }
    $conn = $null
    try {
        $cs = "Server=$TargetServer;Initial Catalog=master;Integrated Security=True;Encrypt=False;TrustServerCertificate=True;Connection Timeout=5;"
        $conn = New-Object System.Data.SqlClient.SqlConnection($cs)
        $conn.Open()
        $res.Connected = $true
        $cmd = $conn.CreateCommand()
        $cmd.CommandTimeout = 5
        $cmd.CommandText = @"
SELECT
    CAST(SERVERPROPERTY('ProductVersion') AS NVARCHAR(64)) AS Ver,
    ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) AS IsSys,
    ISNULL(IS_SRVROLEMEMBER('dbcreator'), 0) AS IsDbCr,
    ISNULL(IS_SRVROLEMEMBER('securityadmin'), 0) AS IsSec,
    CASE WHEN DB_ID(@cfgDb) IS NOT NULL THEN 1 ELSE 0 END AS HasCfg,
    CASE WHEN DB_ID(@admDb) IS NOT NULL THEN 1 ELSE 0 END AS HasAdm
"@
        $null = $cmd.Parameters.AddWithValue("@cfgDb", $(if ($ConfigDbName) { $ConfigDbName } else { "" }))
        $null = $cmd.Parameters.AddWithValue("@admDb", $(if ($AdminDbName) { $AdminDbName } else { "" }))
        $rdr = $cmd.ExecuteReader()
        if ($rdr.Read()) {
            $res.SqlVersion     = [string]$rdr["Ver"]
            $res.IsSysAdmin     = ([int]$rdr["IsSys"] -eq 1)
            $res.HasDbCreator   = ([int]$rdr["IsDbCr"] -eq 1) -or $res.IsSysAdmin
            $res.HasSecAdmin    = ([int]$rdr["IsSec"] -eq 1) -or $res.IsSysAdmin
            $res.ConfigDbExists = ([int]$rdr["HasCfg"] -eq 1)
            $res.AdminDbExists  = ([int]$rdr["HasAdm"] -eq 1)
        }
        $rdr.Close()
    } catch {
        $res.ErrorMessage = $_.Exception.Message
    } finally {
        if ($conn) {
            try { if ($conn.State -ne [System.Data.ConnectionState]::Closed) { $conn.Close() } } catch {}
            try { $conn.Dispose() } catch {}
        }
    }
    return $res
}

function Build-SPPsConfigPreviewLines {
    param(
        [string]$FarmOperation, [string]$ServerAlias, [string]$ConfigDb, [string]$AdminDb,
        [string]$User, [string]$AuthProvider, [int]$Port, [bool]$HostCentralAdmin,
        [bool]$UseMinRole, [string]$ServerRole, [bool]$SkipHelpCollections, [string]$EditionCode = "",
        [bool]$SkipRegisterAsDistributedCacheHost = $false
    )
    if (Get-Command Build-SPPsConfigStepSequence -ErrorAction SilentlyContinue) {
        $seq = Build-SPPsConfigStepSequence -Config @{
            EditionCode                        = $EditionCode
            FarmOperation                      = $FarmOperation
            InstallMode                        = if ($FarmOperation -eq "Standalone") { "2" } else { "1" }
            IsNewFarm                          = ($FarmOperation -eq "Create")
            Server                             = $ServerAlias
            Database                           = $ConfigDb
            AdminContentDb                     = $AdminDb
            User                               = $User
            Password                           = "********"
            Passphrase                         = "********"
            AuthMode                           = $AuthProvider
            Port                               = $Port
            HostCentralAdmin                   = $HostCentralAdmin
            ServerRole                         = $ServerRole
            SkipHelpCollections                = $SkipHelpCollections
            SkipRegisterAsDistributedCacheHost = $SkipRegisterAsDistributedCacheHost
        } -UseMinRole $UseMinRole
        return (($seq | ForEach-Object { "psconfig.exe $($_.MaskedArgs)" }) -join [Environment]::NewLine)
    }
    return "psconfig.exe -cmd configdb"
}

function Save-SPWizardConfigJson {
    param([hashtable]$ConfigResult, [string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path) -or -not $ConfigResult) { return }
    try {
        $dir = Split-Path -Parent $Path
        if ($dir -and -not (Test-Path -LiteralPath $dir)) { $null = New-Item -ItemType Directory -Path $dir -Force -ErrorAction SilentlyContinue }
        $s2 = if ($ConfigResult.ContainsKey('PostFarmConfig') -and $ConfigResult.PostFarmConfig) { $ConfigResult.PostFarmConfig } else { $null }
        $stage2Export = if ($s2) {
            [ordered]@{
                RunAfterPsConfig        = [bool]$s2.RunAfterPsConfig
                AppPoolAccount          = [string]$s2.AppPoolAccount
                ServicesAccount         = [string]$s2.ServicesAccount
                SearchAccount           = [string]$s2.SearchAccount
                CrawlAccount            = [string]$s2.CrawlAccount
                RegisterAppPoolAccount  = [bool]$s2.RegisterAppPoolAccount
                RegisterServicesAccount = [bool]$s2.RegisterServicesAccount
                RegisterSearchAccount   = [bool]$s2.RegisterSearchAccount
                RegisterFarmAccount     = [bool]$s2.RegisterFarmAccount
                UseSinglePassword       = $(if ($s2.ContainsKey('UseSinglePassword')) { [bool]$s2.UseSinglePassword } else { (-not [bool]$s2.UseSeparatePasswords) })
                UseSeparatePasswords    = [bool]$s2.UseSeparatePasswords
                DbPrefix                = $(if ($s2.ContainsKey('DbPrefix')) { [string]$s2.DbPrefix } else { "" })
                RawPrefix               = $(if ($s2.ContainsKey('RawPrefix')) { [string]$s2.RawPrefix } else { "" })
                ServiceAppPoolName      = [string]$s2.ServiceAppPoolName
                SvcState                = [bool]$s2.SvcState
                SvcUsage                = [bool]$s2.SvcUsage
                SvcManagedMetadata      = [bool]$s2.SvcManagedMetadata
                SvcSecureStore          = [bool]$s2.SvcSecureStore
                SvcBdc                  = [bool]$s2.SvcBdc
                SvcUserProfile          = [bool]$s2.SvcUserProfile
                SvcAppManagement                   = [bool]$s2.SvcAppManagement
                SvcSearch                          = [bool]$s2.SvcSearch
                SkipRegisterAsDistributedCacheHost = $(if ($s2.ContainsKey('SkipRegisterAsDistributedCacheHost')) { [bool]$s2.SkipRegisterAsDistributedCacheHost } else { $false })
                ConfigureUlsLimits                 = $(if ($s2.ContainsKey('ConfigureUlsLimits')) { [bool]$s2.ConfigureUlsLimits } else { $true })
                UlsDaysToKeep                      = $(if ($s2.ContainsKey('UlsDaysToKeep')) { [int]$s2.UlsDaysToKeep } else { 7 })
                UlsMaxDiskGB                       = $(if ($s2.ContainsKey('UlsMaxDiskGB')) { [int]$s2.UlsMaxDiskGB } else { 5 })
                UsageMaxDiskGB                     = $(if ($s2.ContainsKey('UsageMaxDiskGB')) { [int]$s2.UsageMaxDiskGB } else { 5 })
                ConfigureDistributedCacheSize      = $(if ($s2.ContainsKey('ConfigureDistributedCacheSize')) { [bool]$s2.ConfigureDistributedCacheSize } else { $true })
                DistributedCacheSizeMB             = $(if ($s2.ContainsKey('DistributedCacheSizeMB')) { [int]$s2.DistributedCacheSizeMB } else { 512 })
                ConfigureSearchSchedule            = $(if ($s2.ContainsKey('ConfigureSearchSchedule')) { [bool]$s2.ConfigureSearchSchedule } else { $true })
                SearchIncIntervalMinutes           = $(if ($s2.ContainsKey('SearchIncIntervalMinutes')) { [int]$s2.SearchIncIntervalMinutes } else { 30 })
                SearchFullDayOfWeek                = $(if ($s2.ContainsKey('SearchFullDayOfWeek') -and -not [string]::IsNullOrWhiteSpace([string]$s2.SearchFullDayOfWeek)) { [string]$s2.SearchFullDayOfWeek } else { "Sunday" })
                SearchFullHour                     = $(if ($s2.ContainsKey('SearchFullHour')) { [int]$s2.SearchFullHour } else { 2 })
                ConfigureAppDomain                 = $(if ($s2.ContainsKey('ConfigureAppDomain')) { [bool]$s2.ConfigureAppDomain } else { $true })
                AppDomain                          = $(if ($s2.ContainsKey('AppDomain')) { [string]$s2.AppDomain } else { "" })
                AppPrefix                          = $(if ($s2.ContainsKey('AppPrefix') -and -not [string]::IsNullOrWhiteSpace([string]$s2.AppPrefix)) { [string]$s2.AppPrefix } else { "app" })
                SmtpServer                         = $(if ($s2.ContainsKey('SmtpServer')) { [string]$s2.SmtpServer } else { "" })
                SmtpFromAddress                    = $(if ($s2.ContainsKey('SmtpFromAddress')) { [string]$s2.SmtpFromAddress } else { "" })
                SmtpReplyToAddress                 = $(if ($s2.ContainsKey('SmtpReplyToAddress')) { [string]$s2.SmtpReplyToAddress } else { "" })
                InstallAdminExtensionsWsp          = $(if ($s2.ContainsKey('InstallAdminExtensionsWsp')) { [bool]$s2.InstallAdminExtensionsWsp } else { $true })
                CreateWebApp                       = [bool]$s2.CreateWebApp
                WebAppName              = [string]$s2.WebAppName
                WebAppPoolName          = $(if ($s2.ContainsKey('WebAppPoolName') -and -not [string]::IsNullOrWhiteSpace([string]$s2.WebAppPoolName)) { [string]$s2.WebAppPoolName } else { [string]$s2.WebAppName })
                WebAppPort              = [int]$s2.WebAppPort
                WebAppUseHttps          = [bool]$s2.WebAppUseHttps
                WebAppHostHeader        = [string]$s2.WebAppHostHeader
                WebAppAuth              = [string]$s2.WebAppAuth
                WebAppContentDb         = [string]$s2.WebAppContentDb
                SiteTitle               = [string]$s2.SiteTitle
                SitePrimaryAdmin        = [string]$s2.SitePrimaryAdmin
                SiteSecondaryAdmin      = [string]$s2.SiteSecondaryAdmin
                SiteTemplate            = [string]$s2.SiteTemplate
                SiteLcid                = [int]$s2.SiteLcid
            }
        } else { $null }
        $exportObj = [ordered]@{
            SavedAtUtc          = (Get-Date).ToUniversalTime().ToString("o")
            EditionCode         = $ConfigResult.EditionCode
            InstallMode         = $ConfigResult.InstallMode
            FarmOperation       = $ConfigResult.FarmOperation
            IsNewFarm           = [bool]$ConfigResult.IsNewFarm
            Server              = $ConfigResult.Server
            TargetServer        = $ConfigResult.TargetServer
            Database            = $ConfigResult.Database
            AdminContentDb      = $ConfigResult.AdminContentDb
            DbPrefix               = $(if ($s2 -and $s2.RawPrefix) { [string]$s2.RawPrefix } elseif ($s2 -and $s2.DbPrefix) { [string]$s2.DbPrefix } else { "" })
            InstallAccount         = $(if ($ConfigResult.ContainsKey('InstallAccount')) { [string]$ConfigResult.InstallAccount } else { "" })
            User                   = $ConfigResult.User
            DomainFqdn             = $(if ($ConfigResult.ContainsKey('DomainFqdn')) { [string]$ConfigResult.DomainFqdn } else { "" })
            DomainNetBios          = $(if ($ConfigResult.ContainsKey('DomainNetBios')) { [string]$ConfigResult.DomainNetBios } else { "" })
            SharePointAdOu         = $(if ($ConfigResult.ContainsKey('SharePointAdOu')) { [string]$ConfigResult.SharePointAdOu } else { "" })
            SqlAdOu                = $(if ($ConfigResult.ContainsKey('SqlAdOu')) { [string]$ConfigResult.SqlAdOu } else { "" })
            PromoteToDcInMode3     = $(if ($ConfigResult.ContainsKey('PromoteToDcInMode3')) { [bool]$ConfigResult.PromoteToDcInMode3 } else { $false })
            RelaxLabPasswordPolicy = $(if ($ConfigResult.ContainsKey('RelaxLabPasswordPolicy')) { [bool]$ConfigResult.RelaxLabPasswordPolicy } else { $false })
            SqlEngineAccount       = $(if ($ConfigResult.ContainsKey('SqlEngineAccount')) { [string]$ConfigResult.SqlEngineAccount } else { "" })
            SqlAgentAccount        = $(if ($ConfigResult.ContainsKey('SqlAgentAccount')) { [string]$ConfigResult.SqlAgentAccount } else { "" })
            UseSqlGmsa             = $(if ($ConfigResult.ContainsKey('UseSqlGmsa')) { [bool]$ConfigResult.UseSqlGmsa } else { $false })
            SqlAuthMode            = $(if ($ConfigResult.ContainsKey('SqlAuthMode')) { [string]$ConfigResult.SqlAuthMode } else { "NTLM" })
            AuthMode               = $ConfigResult.AuthMode
            Port                = [int]$ConfigResult.Port
            HostCentralAdmin    = [bool]$ConfigResult.HostCentralAdmin
            ServerRole          = $ConfigResult.ServerRole
            DataLocation                       = $ConfigResult.DataLocation
            SkipHelpCollections                = [bool]$ConfigResult.SkipHelpCollections
            SkipRegisterAsDistributedCacheHost = $(if ($ConfigResult.ContainsKey('SkipRegisterAsDistributedCacheHost')) { [bool]$ConfigResult.SkipRegisterAsDistributedCacheHost } else { $false })
            Stage2                             = $stage2Export
        }
        $json = $exportObj | ConvertTo-Json -Depth 5
        [System.IO.File]::WriteAllText($Path, $json, (New-Object System.Text.UTF8Encoding($true)))
    } catch {}
}

if ($InstallMode -ne "2" -and (-not $isExistingFarm)) {
    $parsedDefaultSrv = Resolve-SqlAliasAndTarget -InputText $DefaultServer -CurrentMode $InstallMode
    $seedAliasName = if ($parsedDefaultSrv -and (-not [string]::IsNullOrWhiteSpace($parsedDefaultSrv.Alias))) { $parsedDefaultSrv.Alias } else { "sql-server" }
    $existingUnified = Get-SqlAliasRegistry -AliasName $seedAliasName
    if ([string]::IsNullOrWhiteSpace($existingUnified)) {
        $seededTarget = ""
        if ($seedAliasName -ieq "sql-server") {
            foreach ($legA in @("sql-complete", "sql-single-server-farm")) {
                $legT = Get-SqlAliasRegistry -AliasName $legA
                if (-not [string]::IsNullOrWhiteSpace($legT) -and ($legT -notin @("sql-server", "sql-complete", "sql-single-server-farm"))) {
                    $seededTarget = $legT
                    break
                }
            }
        }
        $initialSqlTarget = if (-not [string]::IsNullOrWhiteSpace($seededTarget)) {
            $seededTarget
        } elseif ($parsedDefaultSrv -and (-not [string]::IsNullOrWhiteSpace($parsedDefaultSrv.Target)) -and ($seedAliasName -ine "sql-server")) {
            $parsedDefaultSrv.Target
        } elseif ($InstallMode -eq "3") {
            "localhost\SHAREPOINT"
        } elseif (-not [string]::IsNullOrWhiteSpace($DefaultServer)) {
            $parsedDefaultSrv.Target
        } else {
            "localhost\SHAREPOINT"
        }
        # Only seed the SQL alias on fresh farms when missing; never overwrite or add stray aliases on an existing live farm!
        Set-SqlAliasRegistry -AliasName $seedAliasName -TargetServer $initialSqlTarget
    }
}

# --- HEADLESS CLI FALLBACK (Server Core / WinRM / Non-Interactive) ---
$canUseWinForms = [Environment]::UserInteractive
if ($canUseWinForms) {
    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
        Add-Type -AssemblyName System.Drawing -ErrorAction Stop
    } catch { $canUseWinForms = $false }
}
if (-not $canUseWinForms) {
    Write-Host "=== SharePoint Farm Configuration Wizard (CLI Fallback) ===" -ForegroundColor Cyan
    $parsedSrvCli = Resolve-SqlAliasAndTarget -InputText $DefaultServer -CurrentMode $InstallMode
    $farmOpCli = if ($InstallMode -eq "2") { "Standalone" } elseif ($isExistingFarm) { "UpgradeRepair" } else { "Create" }
    $authCli = if ($DefaultAuth -match 'Kerberos|Negotiate') { "Negotiate" } else { "NTLM" }
    $cliRes = @{
        Action              = "RunCliConfig"
        EditionCode         = $activeEdCodeWiz
        InstallMode         = $InstallMode
        FarmOperation       = $farmOpCli
        IsNewFarm           = ($farmOpCli -eq "Create")
        Server              = if ($InstallMode -eq "2") { "localhost\SHAREPOINT" } else { $parsedSrvCli.Alias }
        TargetServer        = $parsedSrvCli.Target
        Database            = $DefaultDatabase
        AdminContentDb      = $DefaultAdminDb
        User                = $DefaultUser
        Password            = $DefaultPass
        Passphrase          = $DefaultPassphrase
        AuthMode            = $authCli
        Port                = $DefaultPort
        HostCentralAdmin    = ($farmOpCli -eq "Create")
        ServerRole          = if ($supportsMinRole) { $resolvedDefaultRole } else { "" }
        DataLocation        = $DefaultDataLocation
        SkipHelpCollections = $false
        SaveConfigPath      = $SaveConfigPath
        Stage2Executed      = $false
        PostFarmConfig      = $null
    }
    if (-not [string]::IsNullOrWhiteSpace($SaveConfigPath)) {
        Save-SPWizardConfigJson -ConfigResult $cliRes -Path $SaveConfigPath
    }
    return $cliRes
}

# Start-DesktopShell is provided by scripts/modules/SPInstaller.Shell.ps1
Start-DesktopShell

try {
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $edInfoWiz = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) { Get-SPEditionInfo -EditionCode $activeEdCodeWiz } else { $null }
    $edShortWiz = if ($edInfoWiz -and $edInfoWiz.ShortTitle) { [string]$edInfoWiz.ShortTitle } else { "SharePoint 2013" }

    $script:WizLangStrings = $null
    $WStr = {
        param([string]$Key, [string]$DefEn, [string]$DefPl = "")
        if ($script:WizLangStrings -and $script:WizLangStrings.PSObject.Properties[$Key]) {
            $v = [string]$script:WizLangStrings.$Key
            if (-not [string]::IsNullOrWhiteSpace($v)) { return $v }
        }
        if ($script:CurrentWizardLang -like "pl*" -and -not [string]::IsNullOrWhiteSpace($DefPl)) { return $DefPl }
        return $DefEn
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = "SharePoint Products Configuration Wizard"
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Dpi
    $form.AutoScaleDimensions = New-Object System.Drawing.SizeF(96.0, 96.0)
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $form.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::Sizable
    $form.MaximizeBox = $true
    $form.MinimizeBox = $false

    $workArea = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $initW = [math]::Min(1260, [math]::Max(1080, $workArea.Width - 36))
    $targetPrefH = if ($InstallMode -eq "3") { 910 } else { 784 }
    $initH = [math]::Min($targetPrefH, [math]::Max(640, $workArea.Height - 28))
    $form.ClientSize = New-Object System.Drawing.Size($initW, $initH)
    $form.MinimumSize = New-Object System.Drawing.Size([math]::Min(1040, $workArea.Width - 20), [math]::Min(620, $workArea.Height - 20))

    $canJoin = ($InstallMode -ne "2")
    $toolTip = if (Get-Command New-SPFieldToolTip -ErrorAction SilentlyContinue) {
        New-SPFieldToolTip
    } else {
        $ttWiz = New-Object System.Windows.Forms.ToolTip
        $ttWiz.AutoPopDelay = 30000; $ttWiz.InitialDelay = 350; $ttWiz.ReshowDelay = 120; $ttWiz.ShowAlways = $true
        $ttWiz
    }

    $script:WizardActionTag = "Cancel"
    $script:WizardExecutedLiveSuccess = $false
    $script:WizardStage2Executed = $false
    $script:WizardCancelState = @{ Requested = $false }
    $script:WizardIsBusy = $false
    $script:LastDiagnosticLogPath = ""

    # ==========================================================================
    # HEADER BANNER
    # ==========================================================================
    $pnlHeader = New-Object System.Windows.Forms.Panel
    $pnlHeader.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlHeader.Height = 72
    $pnlHeader.BackColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $form.Controls.Add($pnlHeader)

    $lblHeader = New-Object System.Windows.Forms.Label
    $lblHeader.Text = "$edShortWiz - Farm Configuration"
    $lblHeader.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 12, [System.Drawing.FontStyle]::Bold)
    $lblHeader.ForeColor = [System.Drawing.Color]::White
    $lblHeader.Location = New-Object System.Drawing.Point(16, 7)
    $lblHeader.Size = New-Object System.Drawing.Size(($initW - 235), 24)
    $lblHeader.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $pnlHeader.Controls.Add($lblHeader)

    $lblSubHeader = New-Object System.Windows.Forms.Label
    $lblSubHeader.Text = ""
    $lblSubHeader.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblSubHeader.ForeColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $lblSubHeader.Location = New-Object System.Drawing.Point(16, 33)
    $lblSubHeader.Size = New-Object System.Drawing.Size(($initW - 395), 34)
    $lblSubHeader.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $pnlHeader.Controls.Add($lblSubHeader)

    $btnLangSwitch = New-Object System.Windows.Forms.Button
    $btnLangSwitch.Text = "$([char]::ConvertFromUtf32(0x1F310)) Language $([char]::ConvertFromUtf32(0x25BE))"
    $btnLangSwitch.Location = New-Object System.Drawing.Point(($initW - 204), 10)
    $btnLangSwitch.Size = New-Object System.Drawing.Size(188, 28)
    $btnLangSwitch.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnLangSwitch.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $btnLangSwitch.BackColor = [System.Drawing.Color]::White
    $btnLangSwitch.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $btnLangSwitch.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnLangSwitch.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlHeader.Controls.Add($btnLangSwitch)

    $lblEditionBadge = New-Object System.Windows.Forms.Label
    $lblEditionBadge.Text = "Hive $hiveVer | $activeEdCodeWiz | Mode $InstallMode"
    $lblEditionBadge.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8, [System.Drawing.FontStyle]::Bold)
    $lblEditionBadge.ForeColor = [System.Drawing.Color]::FromArgb(125, 211, 252)
    $lblEditionBadge.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    $lblEditionBadge.Location = New-Object System.Drawing.Point(($initW - 386), 44)
    $lblEditionBadge.Size = New-Object System.Drawing.Size(370, 20)
    $lblEditionBadge.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $pnlHeader.Controls.Add($lblEditionBadge)

    $cmsLangs = New-Object System.Windows.Forms.ContextMenuStrip

    # ==========================================================================
    # FOOTER ACTION BAR
    # ==========================================================================
    $pnlFooter = New-Object System.Windows.Forms.Panel
    $pnlFooter.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlFooter.Height = 54
    $pnlFooter.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $form.Controls.Add($pnlFooter)

    $pnlFooterSep = New-Object System.Windows.Forms.Panel
    $pnlFooterSep.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlFooterSep.Height = 1
    $pnlFooterSep.BackColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $pnlFooter.Controls.Add($pnlFooterSep)

    $btnLaunchUi = New-Object System.Windows.Forms.Button
    $btnLaunchUi.Text = "GUI Wizard (psconfigui.exe)"
    $btnLaunchUi.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $btnLaunchUi.Location = New-Object System.Drawing.Point(14, 9)
    $btnLaunchUi.Size = New-Object System.Drawing.Size(228, 36)
    $btnLaunchUi.Anchor = ([System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left)
    $btnLaunchUi.BackColor = [System.Drawing.Color]::White
    $btnLaunchUi.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $btnLaunchUi.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnLaunchUi.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnLaunchUi.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlFooter.Controls.Add($btnLaunchUi)

    $chkRunInWizard = New-Object System.Windows.Forms.CheckBox
    $chkRunInWizard.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkRunInWizard.Text = "Execute live in this window"
    $chkRunInWizard.Checked = $true
    $chkRunInWizard.Location = New-Object System.Drawing.Point(252, 16)
    $chkRunInWizard.Size = New-Object System.Drawing.Size(218, 22)
    $chkRunInWizard.Anchor = ([System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left)
    $pnlFooter.Controls.Add($chkRunInWizard)

    $btnRunCli = New-Object System.Windows.Forms.Button
    $btnRunCli.UseMnemonic = $false
    $btnRunCli.Text = "Next (Run PSConfig)"
    $btnRunCli.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9.25, [System.Drawing.FontStyle]::Bold)
    $btnRunCli.Location = New-Object System.Drawing.Point(476, 9)
    $btnRunCli.Size = New-Object System.Drawing.Size(($initW - 594), 36)
    $btnRunCli.Anchor = ([System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnRunCli.BackColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
    $btnRunCli.ForeColor = [System.Drawing.Color]::White
    $btnRunCli.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnRunCli.FlatAppearance.BorderSize = 0
    $btnRunCli.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlFooter.Controls.Add($btnRunCli)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = "Cancel"
    $btnCancel.Location = New-Object System.Drawing.Point(($initW - 110), 9)
    $btnCancel.Size = New-Object System.Drawing.Size(96, 36)
    $btnCancel.Anchor = ([System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnCancel.BackColor = [System.Drawing.Color]::White
    $btnCancel.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
    $btnCancel.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCancel.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnCancel.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnCancel.add_Click({
        $script:WizardCancelState.Requested = $true
        if (-not $script:WizardExecutedLiveSuccess) { $script:WizardActionTag = "Cancel" }
    })
    $pnlFooter.Controls.Add($btnCancel)

    # ==========================================================================
    # MAIN 3-TAB CONTAINER (Unified Farm/Accounts/Services/Site + Execution/Preview + Repair)
    # ==========================================================================
    $form.SuspendLayout()
    $tabMain = New-Object System.Windows.Forms.TabControl
    $tabMain.SuspendLayout()
    $tabMain.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tabMain.Size = New-Object System.Drawing.Size($initW, ($initH - 126))
    $tabMain.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $tabMain.Padding = New-Object System.Drawing.Point(10, 5)
    $form.Controls.Add($tabMain)
    $tabMain.BringToFront()

    $tabInitW = $initW - 8
    $tabInitH = $initH - 154

    $tabConfig = New-Object System.Windows.Forms.TabPage
    $tabConfig.SuspendLayout()
    $tabConfig.Size = New-Object System.Drawing.Size($tabInitW, $tabInitH)
    $tabConfig.Text = "1. Farm, Accounts, Services & Site"
    $tabConfig.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $tabConfig.AutoScroll = $true
    $tabConfig.AutoScrollMargin = New-Object System.Drawing.Size(0, 10)
    $tabConfig.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $tabExec = New-Object System.Windows.Forms.TabPage
    $tabExec.SuspendLayout()
    $tabExec.Size = New-Object System.Drawing.Size($tabInitW, $tabInitH)
    $tabExec.Text = "2. Execution, Preview & Logs"
    $tabExec.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $tabExec.AutoScroll = $true
    $tabExec.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $tabMaint = New-Object System.Windows.Forms.TabPage
    $tabMaint.SuspendLayout()
    $tabMaint.Size = New-Object System.Drawing.Size($tabInitW, $tabInitH)
    $tabMaint.Text = "3. Repair, CU Upgrade & Cleanup"
    $tabMaint.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $tabMaint.AutoScroll = $true
    $tabMaint.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $tabMain.TabPages.Add($tabConfig)
    $tabMain.TabPages.Add($tabExec)
    $tabMain.TabPages.Add($tabMaint)

    $grpW = $tabInitW - 26

    # Derive unified initial SQL DB & Account prefix:
    # - Mode 2 (Stand-alone): empty prefix by default ("") -> SharePoint_Config, SharePoint_AdminContent, WSS_Content_Root, SharePoint
    # - Mode 1 / Mode 3: default SP- -> SQL uses '_' (SP_Config, SP_AdminContent, SP_WSS_Content_Root),
    #   AD accounts use automatic lowercase (DOMAIN\sp-farm, DOMAIN\sp-apppool, ...), Mode 3 OU = OU=SP,OU=SharePoint,OU=ServiceAccounts,
    #   Web App = SP-SharePoint, Site Title = SP-SharePoint Intranet.
    $initialRawPrefix = if ($InstallMode -eq "2") { "" } else { "SP-" }
    if ($InstallMode -ne "2") {
        if ($isExistingFarm -and (-not [string]::IsNullOrWhiteSpace($existingFarmInfo.Database)) -and ($existingFarmInfo.Database.Trim() -match '^([A-Za-z0-9]+)[_-]Config$')) {
            $initialRawPrefix = "$($matches[1])-"
        } elseif (-not [string]::IsNullOrWhiteSpace($DefaultDatabase) -and ($DefaultDatabase -ine "SharePoint_Config") -and ($DefaultDatabase.Trim() -match '^([A-Za-z0-9]+)[_-]Config$')) {
            $initialRawPrefix = "$($matches[1])-"
        } elseif ($savedAccCfg) {
            foreach ($candAccProp in @("AppPoolAccount", "FarmAccount")) {
                if ($savedAccCfg.PSObject.Properties[$candAccProp] -and -not [string]::IsNullOrWhiteSpace([string]$savedAccCfg.$candAccProp)) {
                    $candAccStr = ([string]$savedAccCfg.$candAccProp).Trim()
                    if ($candAccStr -match '^[^\\]+\\([A-Za-z0-9]+-)(?:apppool|farm)$' -and ($matches[1] -ine "sp-")) {
                        $initialRawPrefix = $matches[1].ToUpperInvariant()
                        break
                    }
                }
            }
        }
    }
    $initSqlPrefix  = ($initialRawPrefix -replace '-', '_')
    $initAcctPrefix = if ([string]::IsNullOrEmpty($initialRawPrefix)) { "sp-" } else { $initialRawPrefix.ToLowerInvariant() }
    $initWebPrefix  = $initialRawPrefix

    $initialCfgDb = if ($isExistingFarm -and (-not [string]::IsNullOrWhiteSpace($existingFarmInfo.Database))) {
        $existingFarmInfo.Database.Trim()
    } elseif (-not [string]::IsNullOrWhiteSpace($DefaultDatabase) -and ($DefaultDatabase -ine "SharePoint_Config")) {
        $DefaultDatabase.Trim()
    } elseif ([string]::IsNullOrEmpty($initSqlPrefix)) {
        "SharePoint_Config"
    } else {
        "${initSqlPrefix}Config"
    }
    $initialAdmDb = if (-not [string]::IsNullOrWhiteSpace($DefaultAdminDb) -and ($DefaultAdminDb -ine "SharePoint_AdminContent")) {
        $DefaultAdminDb.Trim()
    } elseif ([string]::IsNullOrEmpty($initSqlPrefix)) {
        "SharePoint_AdminContent"
    } else {
        "${initSqlPrefix}AdminContent"
    }
    $initialWaDb       = if ([string]::IsNullOrEmpty($initSqlPrefix)) { "WSS_Content_Root" } else { "${initSqlPrefix}WSS_Content_Root" }
    $initialSvcAppPool = if ([string]::IsNullOrEmpty($initWebPrefix)) { "SharePoint Web Services Default" } else { "${initWebPrefix}SharePoint Web Services Default" }
    $initialWaName     = if ([string]::IsNullOrEmpty($initWebPrefix)) { "SharePoint" } else { "${initWebPrefix}SharePoint" }
    $initialSiteTitle  = if ([string]::IsNullOrEmpty($initWebPrefix)) { "SharePoint Intranet" } else { "${initWebPrefix}SharePoint Intranet" }

    # Resolve AD / OU / SQL accounts defaults from SPInstaller.Accounts.ps1 (for Mode 1 & Mode 3)
    $accCfgDefaults = if (Get-Command Get-SPAccountsConfiguration -ErrorAction SilentlyContinue) {
        try { Get-SPAccountsConfiguration -RootPath $parentDir -Mode $InstallMode } catch { $null }
    } else { $null }
    $initDomFqdn    = if ($isWizDomainJoined -and $wizDomFqdn) { $wizDomFqdn } elseif ($accCfgDefaults -and $accCfgDefaults.DomainFqdn) { [string]$accCfgDefaults.DomainFqdn } else { "spfarm.local" }
    $initDomNetBios = if ($isWizDomainJoined -and $wizDomNetBios) { $wizDomNetBios } elseif ($accCfgDefaults -and $accCfgDefaults.DomainNetBios) { [string]$accCfgDefaults.DomainNetBios } else { ($initDomFqdn.Split('.')[0]).ToUpperInvariant() }
    $GetOuTagFromPrefix = {
        param([string]$PrefixVal)
        if ([string]::IsNullOrWhiteSpace($PrefixVal)) { return "" }
        return (($PrefixVal.Trim().TrimEnd('-', '_') -replace '[,=+<>#;"\\]', '').Trim())
    }
    $initOuTag = & $GetOuTagFromPrefix $initialRawPrefix
    $defaultPrefixedSpOu = if (-not [string]::IsNullOrWhiteSpace($initOuTag)) {
        "OU=$initOuTag,OU=SharePoint,OU=ServiceAccounts"
    } else {
        "OU=SharePoint,OU=ServiceAccounts"
    }
    $savedSpOuRaw = if ($accCfgDefaults -and $accCfgDefaults.SharePointAdOu) { ([string]$accCfgDefaults.SharePointAdOu).Trim() } else { "" }
    $initSpOu = if ([string]::IsNullOrWhiteSpace($savedSpOuRaw) -or ($savedSpOuRaw -ieq "OU=SharePoint,OU=ServiceAccounts") -or ($savedSpOuRaw -ieq "OU=SP,OU=SharePoint,OU=ServiceAccounts")) {
        $defaultPrefixedSpOu
    } else {
        $savedSpOuRaw
    }
    $initSqlOu      = if ($accCfgDefaults -and $accCfgDefaults.SqlAdOu) { [string]$accCfgDefaults.SqlAdOu } else { "OU=SQL,OU=ServiceAccounts" }
    $initPromoteDc  = if ($InstallMode -eq "3" -and (-not $isWizDomainJoined)) { if ($accCfgDefaults -and $null -ne $accCfgDefaults.PromoteToDcInMode3) { [bool]$accCfgDefaults.PromoteToDcInMode3 } else { $true } } else { $false }
    $initSafePass   = if ($accCfgDefaults -and $accCfgDefaults.SafeModePassword) { [string]$accCfgDefaults.SafeModePassword } else { 'Pa$$w0rd' }
    $initRelaxPwd   = ($InstallMode -eq "3") -and ($accCfgDefaults -and $accCfgDefaults.PSObject.Properties['RelaxLabPasswordPolicy'] -and [bool]$accCfgDefaults.RelaxLabPasswordPolicy)
    $initUseSqlGmsa = ($InstallMode -ne "2") -and ($accCfgDefaults -and [bool]$accCfgDefaults.UseSqlGmsa)
    $initSqlEngine  = if ($accCfgDefaults -and $accCfgDefaults.SqlEngineAccount) { [string]$accCfgDefaults.SqlEngineAccount } else { "$initDomNetBios\sql-engine" }
    $initSqlAgent   = if ($accCfgDefaults -and $accCfgDefaults.SqlAgentAccount) { [string]$accCfgDefaults.SqlAgentAccount } else { "$initDomNetBios\sql-agent" }
    $initSqlAuth    = if ($accCfgDefaults -and $accCfgDefaults.SqlAuthMode -match 'Kerberos') { "Kerberos" } else { "NTLM" }
    $activeSetupAccount = if (-not [string]::IsNullOrWhiteSpace($currentWinUser) -and ($currentWinUser -notmatch '(?i)^NT AUTHORITY\\')) { $currentWinUser } else { $installerLaunchUser }
    $defaultInstallAcct = if ($InstallMode -eq "3") { "$initDomNetBios\sp-installer" } else { $activeSetupAccount }

    # Apply unified lowercase account prefix to Setup (Mode 3 only), Farm & Service accounts (Mode 1/3; Mode 2 Stand-alone keeps NetworkService)
    if ($InstallMode -ne "2") {
        $acctDomPart = if (-not [string]::IsNullOrWhiteSpace($wizDomNetBios)) {
            $wizDomNetBios
        } elseif ($DefaultUser -match '^([^\\]+)\\' -and $matches[1] -ne '.' -and $matches[1] -ine 'NT AUTHORITY') {
            $matches[1]
        } elseif (-not [string]::IsNullOrWhiteSpace($initDomNetBios)) {
            $initDomNetBios
        } else {
            ""
        }
        $domSlash = if (-not [string]::IsNullOrWhiteSpace($acctDomPart)) { "$acctDomPart\" } else { ".\" }
        if ($InstallMode -eq "3") {
            $hasExplicitSavedInstall = ($savedAccCfg -and $savedAccCfg.PSObject.Properties['InstallAccount'] -and (-not [string]::IsNullOrWhiteSpace([string]$savedAccCfg.InstallAccount)) -and (([string]$savedAccCfg.InstallAccount) -notmatch '(?i)\\sp-install(?:er)?$'))
            if ($hasExplicitSavedInstall) {
                $defaultInstallAcct = ([string]$savedAccCfg.InstallAccount).Trim()
            } else {
                $defaultInstallAcct = "${domSlash}${initAcctPrefix}installer"
            }
        }
        $hasExplicitSavedFarm = ($savedAccCfg -and $savedAccCfg.PSObject.Properties['FarmAccount'] -and (-not [string]::IsNullOrWhiteSpace([string]$savedAccCfg.FarmAccount)) -and (([string]$savedAccCfg.FarmAccount) -notmatch '(?i)(?:^|\\)(?:Administrator|NetworkService|sp-farm)$'))
        $isStockFarmUser = ([string]::IsNullOrWhiteSpace($DefaultUser) -or ($DefaultUser -eq '.\Administrator') -or ($DefaultUser -eq 'NT AUTHORITY\NetworkService') -or ($DefaultUser -ieq $currentWinUser) -or ($DefaultUser -match '(?i)\\(?:Administrator|sp-farm)$'))
        if ((-not $hasExplicitSavedFarm) -and $isStockFarmUser -and (-not [string]::IsNullOrWhiteSpace($acctDomPart))) {
            $DefaultUser = "${domSlash}${initAcctPrefix}farm"
        }
        if (-not ($savedAccCfg -and $savedAccCfg.PSObject.Properties['AppPoolAccount'] -and (-not [string]::IsNullOrWhiteSpace([string]$savedAccCfg.AppPoolAccount)) -and (([string]$savedAccCfg.AppPoolAccount) -notmatch '(?i)\\sp-apppool$'))) {
            $defaultAppPoolAcct = "${domSlash}${initAcctPrefix}apppool"
        }
        if (-not ($savedAccCfg -and $savedAccCfg.PSObject.Properties['ServicesAccount'] -and (-not [string]::IsNullOrWhiteSpace([string]$savedAccCfg.ServicesAccount)) -and (([string]$savedAccCfg.ServicesAccount) -notmatch '(?i)\\sp-services$'))) {
            $defaultServicesAcct = "${domSlash}${initAcctPrefix}services"
        }
        if (-not ($savedAccCfg -and $savedAccCfg.PSObject.Properties['SearchAccount'] -and (-not [string]::IsNullOrWhiteSpace([string]$savedAccCfg.SearchAccount)) -and (([string]$savedAccCfg.SearchAccount) -notmatch '(?i)\\sp-search$'))) {
            $defaultSearchAcct = "${domSlash}${initAcctPrefix}search"
        }
        if (-not ($savedAccCfg -and $savedAccCfg.PSObject.Properties['CrawlAccount'] -and (-not [string]::IsNullOrWhiteSpace([string]$savedAccCfg.CrawlAccount)) -and (([string]$savedAccCfg.CrawlAccount) -notmatch '(?i)\\sp-crawl$'))) {
            $defaultCrawlAcct = "${domSlash}${initAcctPrefix}crawl"
        }
    }
    $script:LastAutoDbPrefix = $initialRawPrefix
    $script:SuppressDbPrefixSync = $false

    # ==========================================================================
    # TAB 1: UNIFIED FARM CONFIGURATION, ACCOUNTS, PASSWORDS, SERVICES & SITE
    # ==========================================================================
    # Band 0: Server Farm Operation Type (compact full-width 2-column strip)
    $grpFarmType = New-Object System.Windows.Forms.GroupBox
    $grpFarmType.Text = "Server Farm Operation Type"
    $grpFarmType.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpFarmType.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpFarmType.Location = New-Object System.Drawing.Point(12, 6)
    $grpFarmType.Size = New-Object System.Drawing.Size($grpW, 56)

    $rbNewFarm = New-Object System.Windows.Forms.RadioButton
    $rbNewFarm.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $rbNewFarm.Location = New-Object System.Drawing.Point(14, 16)
    $rbNewFarm.Size = New-Object System.Drawing.Size(560, 20)
    $rbNewFarm.Checked = (-not $isExistingFarm)
    $grpFarmType.Controls.Add($rbNewFarm)

    $rbJoinFarm = New-Object System.Windows.Forms.RadioButton
    $rbJoinFarm.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $rbJoinFarm.Location = New-Object System.Drawing.Point(584, 16)
    $rbJoinFarm.Size = New-Object System.Drawing.Size(560, 20)
    if (-not $canJoin) { $rbJoinFarm.Enabled = $false }
    $grpFarmType.Controls.Add($rbJoinFarm)

    $rbUpgradeFarm = New-Object System.Windows.Forms.RadioButton
    $rbUpgradeFarm.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $rbUpgradeFarm.Location = New-Object System.Drawing.Point(14, 16)
    $rbUpgradeFarm.Size = New-Object System.Drawing.Size(560, 20)
    $rbUpgradeFarm.Visible = $isExistingFarm
    $rbUpgradeFarm.Checked = $isExistingFarm
    $grpFarmType.Controls.Add($rbUpgradeFarm)

    $rbDisconnectFarm = New-Object System.Windows.Forms.RadioButton
    $rbDisconnectFarm.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $rbDisconnectFarm.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $rbDisconnectFarm.Location = New-Object System.Drawing.Point(584, 16)
    $rbDisconnectFarm.Size = New-Object System.Drawing.Size(560, 20)
    $rbDisconnectFarm.Visible = $isExistingFarm
    $grpFarmType.Controls.Add($rbDisconnectFarm)

    if ($isExistingFarm) { $rbNewFarm.Visible = $false; $rbJoinFarm.Visible = $false }

    $lblFarmStateInfo = New-Object System.Windows.Forms.Label
    $lblFarmStateInfo.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $lblFarmStateInfo.ForeColor = if ($isExistingFarm) { [System.Drawing.Color]::FromArgb(22, 101, 52) } else { [System.Drawing.Color]::FromArgb(71, 85, 105) }
    $lblFarmStateInfo.AutoEllipsis = $true
    $lblFarmStateInfo.Location = New-Object System.Drawing.Point(14, 37)
    $lblFarmStateInfo.Size = New-Object System.Drawing.Size(($grpW - 28), 16)
    $grpFarmType.Controls.Add($lblFarmStateInfo)
    $tabConfig.Controls.Add($grpFarmType)

    # Row 1 Left: Database Settings & Unified SQL DB Prefix
    $grpDb = New-Object System.Windows.Forms.GroupBox
    $grpDb.Text = "1. Database Settings & SQL Prefix"
    $grpDb.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpDb.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpDb.Location = New-Object System.Drawing.Point(12, 66)
    $grpDb.Size = New-Object System.Drawing.Size(600, 130)

    $lblServer = New-Object System.Windows.Forms.Label
    $lblServer.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblServer.Location = New-Object System.Drawing.Point(14, 21)
    $lblServer.Size = New-Object System.Drawing.Size(110, 20)
    $grpDb.Controls.Add($lblServer)

    $txtServer = New-Object System.Windows.Forms.TextBox
    $txtServer.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtServer.Text = Get-FormattedSqlAliasText -Mode $InstallMode -CustomInput $DefaultServer
    $txtServer.Location = New-Object System.Drawing.Point(126, 18)
    $txtServer.Size = New-Object System.Drawing.Size(280, 22)
    $grpDb.Controls.Add($txtServer)

    $btnCliConfig = New-Object System.Windows.Forms.Button
    $btnCliConfig.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnCliConfig.Text = "cliconfg..."
    $btnCliConfig.Location = New-Object System.Drawing.Point(412, 17)
    $btnCliConfig.Size = New-Object System.Drawing.Size(78, 24)
    $btnCliConfig.BackColor = [System.Drawing.Color]::White
    $btnCliConfig.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCliConfig.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnCliConfig.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpDb.Controls.Add($btnCliConfig)

    $btnTestPreflight = New-Object System.Windows.Forms.Button
    $btnTestPreflight.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnTestPreflight.Text = "Pre-Flight Check"
    $btnTestPreflight.Location = New-Object System.Drawing.Point(494, 17)
    $btnTestPreflight.Size = New-Object System.Drawing.Size(96, 24)
    $btnTestPreflight.BackColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
    $btnTestPreflight.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnTestPreflight.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnTestPreflight.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(56, 189, 248)
    $btnTestPreflight.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpDb.Controls.Add($btnTestPreflight)

    $LaunchCliconfgWizard = {
        param([string]$Arch = "64")
        $srvVal = $txtServer.Text.Trim()
        $activeAlias = "sql-server"
        if ($InstallMode -ne "2" -and -not [string]::IsNullOrWhiteSpace($srvVal)) {
            $parsed = Resolve-SqlAliasAndTarget -InputText $srvVal -CurrentMode $InstallMode
            $activeAlias = if (-not [string]::IsNullOrWhiteSpace($parsed.Alias)) { $parsed.Alias } else { "sql-server" }
            Set-SqlAliasRegistry -AliasName $activeAlias -TargetServer $parsed.Target
        }
        $connPath = if ($Arch -eq "32") { "HKLM:\SOFTWARE\WOW6432Node\Microsoft\MSSQLServer\Client\ConnectTo" } else { "HKLM:\SOFTWARE\Microsoft\MSSQLServer\Client\ConnectTo" }
        $aliasesBefore = @()
        try {
            if (Test-Path -LiteralPath $connPath) {
                $aliasesBefore = @((Get-Item -LiteralPath $connPath -ErrorAction SilentlyContinue).GetValueNames())
            }
        } catch {}
        $p = if ($Arch -eq "32") { "$env:windir\SysWOW64\cliconfg.exe" } else { "$env:windir\System32\cliconfg.exe" }
        if (-not (Test-Path $p)) { $p = "cliconfg.exe" }
        try {
            Start-Process -FilePath $p -Wait
            if ($InstallMode -ne "2") {
                $aliasesAfter = @()
                try {
                    if (Test-Path -LiteralPath $connPath) {
                        $aliasesAfter = @((Get-Item -LiteralPath $connPath -ErrorAction SilentlyContinue).GetValueNames())
                    }
                } catch {}
                $newlyAdded = @($aliasesAfter | Where-Object { -not [string]::IsNullOrWhiteSpace($_) -and ($aliasesBefore -notcontains $_) })
                $chosenAlias = if ($newlyAdded.Count -gt 0) { [string]$newlyAdded[0] } else { $activeAlias }
                $freshTarget = Get-SqlAliasRegistry -AliasName $chosenAlias
                if ([string]::IsNullOrWhiteSpace($freshTarget) -and ($chosenAlias -ine "sql-server")) {
                    $chosenAlias = "sql-server"
                    $freshTarget = Get-SqlAliasRegistry -AliasName $chosenAlias
                }
                if (-not [string]::IsNullOrWhiteSpace($freshTarget)) { $txtServer.Text = "$chosenAlias ($freshTarget)" }
            }
        } catch {
            $errFmt = & $WStr "CliconfgLaunchErrorFmt" "Failed to launch cliconfg.exe: {0}"
            [System.Windows.Forms.MessageBox]::Show($form, [string]::Format($errFmt, $_.Exception.Message), "cliconfg.exe", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        }
    }
    $cmsCliConfig = New-Object System.Windows.Forms.ContextMenuStrip
    $mi64 = $cmsCliConfig.Items.Add("cliconfg (64-bit - System32)"); $mi64.add_Click({ & $LaunchCliconfgWizard "64" })
    $mi32 = $cmsCliConfig.Items.Add("cliconfg (32-bit - SysWOW64)"); $mi32.add_Click({ & $LaunchCliconfgWizard "32" })
    $btnCliConfig.ContextMenuStrip = $cmsCliConfig
    $btnCliConfig.add_Click({ & $LaunchCliconfgWizard "64" })

    $lblDbPrefix = New-Object System.Windows.Forms.Label
    $lblDbPrefix.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblDbPrefix.Location = New-Object System.Drawing.Point(14, 49)
    $lblDbPrefix.Size = New-Object System.Drawing.Size(110, 20)
    $grpDb.Controls.Add($lblDbPrefix)

    $txtDbPrefix = New-Object System.Windows.Forms.TextBox
    $txtDbPrefix.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $txtDbPrefix.Text = $initialRawPrefix
    $txtDbPrefix.Location = New-Object System.Drawing.Point(126, 46)
    $txtDbPrefix.Size = New-Object System.Drawing.Size(88, 22)
    $grpDb.Controls.Add($txtDbPrefix)

    $lblDb = New-Object System.Windows.Forms.Label
    $lblDb.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblDb.Location = New-Object System.Drawing.Point(222, 49)
    $lblDb.Size = New-Object System.Drawing.Size(108, 20)
    $grpDb.Controls.Add($lblDb)

    $txtDb = New-Object System.Windows.Forms.TextBox
    $txtDb.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtDb.Text = $initialCfgDb
    $txtDb.Location = New-Object System.Drawing.Point(332, 46)
    $txtDb.Size = New-Object System.Drawing.Size(256, 22)
    $grpDb.Controls.Add($txtDb)

    $lblAdminDb = New-Object System.Windows.Forms.Label
    $lblAdminDb.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblAdminDb.Location = New-Object System.Drawing.Point(14, 77)
    $lblAdminDb.Size = New-Object System.Drawing.Size(110, 20)
    $grpDb.Controls.Add($lblAdminDb)

    $txtAdminDb = New-Object System.Windows.Forms.TextBox
    $txtAdminDb.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtAdminDb.Text = $initialAdmDb
    $txtAdminDb.Location = New-Object System.Drawing.Point(126, 74)
    $txtAdminDb.Size = New-Object System.Drawing.Size(462, 22)
    $grpDb.Controls.Add($txtAdminDb)

    $lblDbPrefixHint = New-Object System.Windows.Forms.Label
    $lblDbPrefixHint.Font = New-Object System.Drawing.Font("Segoe UI", 7.8)
    $lblDbPrefixHint.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
    $lblDbPrefixHint.AutoEllipsis = $true
    $lblDbPrefixHint.Location = New-Object System.Drawing.Point(14, 103)
    $lblDbPrefixHint.Size = New-Object System.Drawing.Size(574, 18)
    $grpDb.Controls.Add($lblDbPrefixHint)
    $tabConfig.Controls.Add($grpDb)

    # Row 1 Right: Server Role, Central Administration & Data Location
    $grpOpts = New-Object System.Windows.Forms.GroupBox
    $grpOpts.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpOpts.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpOpts.Location = New-Object System.Drawing.Point(622, 66)
    $grpOpts.Size = New-Object System.Drawing.Size(600, 130)

    $lblServerRole = New-Object System.Windows.Forms.Label
    $lblServerRole.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblServerRole.Location = New-Object System.Drawing.Point(14, 21)
    $lblServerRole.Size = New-Object System.Drawing.Size(102, 20)
    $grpOpts.Controls.Add($lblServerRole)

    $cmbServerRole = New-Object System.Windows.Forms.ComboBox
    $cmbServerRole.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $cmbServerRole.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmbServerRole.Location = New-Object System.Drawing.Point(118, 18)
    $cmbServerRole.Size = New-Object System.Drawing.Size(200, 22)
    $grpOpts.Controls.Add($cmbServerRole)

    $chkHostCa = New-Object System.Windows.Forms.CheckBox
    $chkHostCa.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkHostCa.Checked = (-not $isExistingFarm)
    $chkHostCa.Location = New-Object System.Drawing.Point(324, 20)
    $chkHostCa.Size = New-Object System.Drawing.Size(264, 20)
    $grpOpts.Controls.Add($chkHostCa)

    $lblAuth = New-Object System.Windows.Forms.Label
    $lblAuth.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblAuth.Location = New-Object System.Drawing.Point(14, 49)
    $lblAuth.Size = New-Object System.Drawing.Size(102, 20)
    $grpOpts.Controls.Add($lblAuth)

    $cmbAuth = New-Object System.Windows.Forms.ComboBox
    $cmbAuth.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $cmbAuth.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $null = $cmbAuth.Items.Add("NTLM")
    $null = $cmbAuth.Items.Add("Negotiate (Kerberos)")
    $cmbAuth.SelectedIndex = if ($DefaultAuth -match "Kerberos|Negotiate") { 1 } else { 0 }
    $cmbAuth.Location = New-Object System.Drawing.Point(118, 46)
    $cmbAuth.Size = New-Object System.Drawing.Size(156, 22)
    $grpOpts.Controls.Add($cmbAuth)

    $lblPort = New-Object System.Windows.Forms.Label
    $lblPort.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblPort.Location = New-Object System.Drawing.Point(282, 49)
    $lblPort.Size = New-Object System.Drawing.Size(54, 20)
    $grpOpts.Controls.Add($lblPort)

    $txtPort = New-Object System.Windows.Forms.TextBox
    $txtPort.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtPort.Text = "$DefaultPort"
    $txtPort.Location = New-Object System.Drawing.Point(338, 46)
    $txtPort.Size = New-Object System.Drawing.Size(150, 22)
    $grpOpts.Controls.Add($txtPort)

    $btnRandPort = New-Object System.Windows.Forms.Button
    $btnRandPort.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnRandPort.Location = New-Object System.Drawing.Point(494, 45)
    $btnRandPort.Size = New-Object System.Drawing.Size(94, 24)
    $btnRandPort.BackColor = [System.Drawing.Color]::White
    $btnRandPort.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnRandPort.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnRandPort.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnRandPort.add_Click({
        $rng = New-Object System.Random
        for ($i = 0; $i -lt 20; $i++) {
            $candP = $rng.Next(10000, 32767)
            if (Test-SPWizardPortAvailable -Port $candP) { $txtPort.Text = "$candP"; break }
        }
    })
    $grpOpts.Controls.Add($btnRandPort)

    $lblData = New-Object System.Windows.Forms.Label
    $lblData.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblData.Location = New-Object System.Drawing.Point(14, 77)
    $lblData.Size = New-Object System.Drawing.Size(102, 20)
    $grpOpts.Controls.Add($lblData)

    $txtData = New-Object System.Windows.Forms.TextBox
    $txtData.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtData.Text = $DefaultDataLocation
    $txtData.Location = New-Object System.Drawing.Point(118, 74)
    $txtData.Size = New-Object System.Drawing.Size(296, 22)
    $grpOpts.Controls.Add($txtData)

    $btnBrowseData = New-Object System.Windows.Forms.Button
    $btnBrowseData.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnBrowseData.Text = "..."
    $btnBrowseData.Location = New-Object System.Drawing.Point(420, 73)
    $btnBrowseData.Size = New-Object System.Drawing.Size(32, 24)
    $btnBrowseData.BackColor = [System.Drawing.Color]::White
    $btnBrowseData.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnBrowseData.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnBrowseData.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnBrowseData.add_Click({
        $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
        try {
            $fbd.Description = $lblData.Text.TrimEnd(':')
            $fbd.ShowNewFolderButton = $true
            if (-not [string]::IsNullOrWhiteSpace($txtData.Text) -and (Test-Path -LiteralPath $txtData.Text -ErrorAction SilentlyContinue)) { $fbd.SelectedPath = $txtData.Text }
            if ($fbd.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK -and -not [string]::IsNullOrWhiteSpace($fbd.SelectedPath)) { $txtData.Text = $fbd.SelectedPath }
        } finally { $fbd.Dispose() }
    })
    $grpOpts.Controls.Add($btnBrowseData)

    $btnOpenData = New-Object System.Windows.Forms.Button
    $btnOpenData.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnOpenData.Text = "Explorer"
    $btnOpenData.Location = New-Object System.Drawing.Point(456, 73)
    $btnOpenData.Size = New-Object System.Drawing.Size(62, 24)
    $btnOpenData.BackColor = [System.Drawing.Color]::FromArgb(240, 249, 255)
    $btnOpenData.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnOpenData.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOpenData.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(125, 211, 252)
    $btnOpenData.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnOpenData.add_Click({
        $pOpen = $txtData.Text.Trim()
        while ($pOpen -and -not (Test-Path -LiteralPath $pOpen -ErrorAction SilentlyContinue)) {
            $parentP = Split-Path -Parent $pOpen; if ($parentP -eq $pOpen) { break }; $pOpen = $parentP
        }
        if ($pOpen -and (Test-Path -LiteralPath $pOpen -ErrorAction SilentlyContinue)) { try { Start-Process "explorer.exe" -ArgumentList "`"$pOpen`"" } catch {} }
    })
    $grpOpts.Controls.Add($btnOpenData)

    $btnResetData = New-Object System.Windows.Forms.Button
    $btnResetData.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnResetData.Location = New-Object System.Drawing.Point(522, 73)
    $btnResetData.Size = New-Object System.Drawing.Size(66, 24)
    $btnResetData.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $btnResetData.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $btnResetData.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnResetData.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $btnResetData.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnResetData.add_Click({ $txtData.Text = $canonicalDefaultDataLocation })
    $grpOpts.Controls.Add($btnResetData)

    $chkSkipHelp = New-Object System.Windows.Forms.CheckBox
    $chkSkipHelp.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $chkSkipHelp.Location = New-Object System.Drawing.Point(14, 102)
    $chkSkipHelp.Size = New-Object System.Drawing.Size(218, 20)
    $grpOpts.Controls.Add($chkSkipHelp)

    $chkSaveJson = New-Object System.Windows.Forms.CheckBox
    $chkSaveJson.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $chkSaveJson.Checked = (-not [string]::IsNullOrWhiteSpace($SaveConfigPath))
    $chkSaveJson.Location = New-Object System.Drawing.Point(236, 102)
    $chkSaveJson.Size = New-Object System.Drawing.Size(242, 20)
    $grpOpts.Controls.Add($chkSaveJson)

    $btnLoadJson = New-Object System.Windows.Forms.Button
    $btnLoadJson.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnLoadJson.Location = New-Object System.Drawing.Point(484, 100)
    $btnLoadJson.Size = New-Object System.Drawing.Size(104, 24)
    $btnLoadJson.BackColor = [System.Drawing.Color]::White
    $btnLoadJson.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnLoadJson.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnLoadJson.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpOpts.Controls.Add($btnLoadJson)
    $tabConfig.Controls.Add($grpOpts)

    # Row 2 Full-Width: Unified SharePoint Accounts (all 6 grouped together with individual passwords) + Single Common Password Toggle + Farm Passphrase
    $grpCreds = New-Object System.Windows.Forms.GroupBox
    $grpCreds.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpCreds.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpCreds.Location = New-Object System.Drawing.Point(12, 200)
    $grpCreds.Size = New-Object System.Drawing.Size($grpW, 178)

    $initOtherAcctPass = if ($InstallMode -eq "3") { $DefaultPass } else { "" }
    $GetSavedAccPass = {
        param([string]$PropName, [string]$FallbackVal)
        if ($InstallMode -ne "2" -and $savedAccCfg -and $savedAccCfg.PSObject.Properties[$PropName] -and -not [string]::IsNullOrEmpty([string]$savedAccCfg.$PropName)) {
            $vPwSaved = ConvertFrom-SPPlainTextValue -RawValue $savedAccCfg.$PropName
            if (-not [string]::IsNullOrEmpty($vPwSaved) -and -not (Test-SPLooksLikeFilePath -Value $vPwSaved)) { return $vPwSaved }
        }
        return $FallbackVal
    }
    $initInstallPass  = if ($InstallMode -eq "3") { & $GetSavedAccPass "InstallPassword" $initOtherAcctPass } else { "" }
    $initAppPoolPass  = & $GetSavedAccPass "AppPoolPassword"  $initOtherAcctPass
    $initServicesPass = & $GetSavedAccPass "ServicesPassword" $initOtherAcctPass
    $initSearchPass   = & $GetSavedAccPass "SearchPassword"   $initOtherAcctPass
    $initCrawlPass    = & $GetSavedAccPass "CrawlPassword"    $initOtherAcctPass
    $initSinglePass   = ($InstallMode -ne "2" -and $savedAccCfg -and $savedAccCfg.PSObject.Properties['UseSinglePassword'] -and [bool]$savedAccCfg.UseSinglePassword)

    # --- Top 2-column x 3-row block: ALL 6 SharePoint Accounts TOGETHER ---
    # Left Row 1: Farm Account + Password
    $lblUser = New-Object System.Windows.Forms.Label
    $lblUser.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblUser.Location = New-Object System.Drawing.Point(14, 21)
    $lblUser.Size = New-Object System.Drawing.Size(116, 20)
    $grpCreds.Controls.Add($lblUser)

    $txtUser = New-Object System.Windows.Forms.TextBox
    $txtUser.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtUser.Text = $DefaultUser
    $txtUser.Location = New-Object System.Drawing.Point(132, 18)
    $txtUser.Size = New-Object System.Drawing.Size(210, 22)
    $grpCreds.Controls.Add($txtUser)

    $lblPass = New-Object System.Windows.Forms.Label
    $lblPass.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $lblPass.Location = New-Object System.Drawing.Point(350, 21)
    $lblPass.Size = New-Object System.Drawing.Size(46, 20)
    $grpCreds.Controls.Add($lblPass)

    $txtPass = New-Object System.Windows.Forms.TextBox
    $txtPass.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtPass.Text = $DefaultPass
    $txtPass.UseSystemPasswordChar = $true
    $txtPass.Location = New-Object System.Drawing.Point(398, 18)
    $txtPass.Size = New-Object System.Drawing.Size(184, 22)
    $grpCreds.Controls.Add($txtPass)

    # Left Row 2: Setup / Installer Account + Password
    $lblMaInstall = New-Object System.Windows.Forms.Label
    $lblMaInstall.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblMaInstall.Location = New-Object System.Drawing.Point(14, 47)
    $lblMaInstall.Size = New-Object System.Drawing.Size(116, 20)
    $grpCreds.Controls.Add($lblMaInstall)

    $txtMaInstall = New-Object System.Windows.Forms.TextBox
    $txtMaInstall.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtMaInstall.Text = $defaultInstallAcct
    $txtMaInstall.Enabled = ($InstallMode -eq "3")
    $txtMaInstall.Location = New-Object System.Drawing.Point(132, 44)
    $txtMaInstall.Size = New-Object System.Drawing.Size(210, 22)
    $grpCreds.Controls.Add($txtMaInstall)

    $lblPassInstall = New-Object System.Windows.Forms.Label
    $lblPassInstall.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $lblPassInstall.Location = New-Object System.Drawing.Point(350, 47)
    $lblPassInstall.Size = New-Object System.Drawing.Size(46, 20)
    $grpCreds.Controls.Add($lblPassInstall)

    $txtPassInstall = New-Object System.Windows.Forms.TextBox
    $txtPassInstall.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtPassInstall.Text = $initInstallPass
    $txtPassInstall.Enabled = ($InstallMode -eq "3")
    $txtPassInstall.UseSystemPasswordChar = $true
    $txtPassInstall.Location = New-Object System.Drawing.Point(398, 44)
    $txtPassInstall.Size = New-Object System.Drawing.Size(184, 22)
    $grpCreds.Controls.Add($txtPassInstall)

    # Left Row 3: Crawler (AD) Account + Password
    $lblMaCrawl = New-Object System.Windows.Forms.Label
    $lblMaCrawl.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblMaCrawl.Location = New-Object System.Drawing.Point(14, 73)
    $lblMaCrawl.Size = New-Object System.Drawing.Size(116, 20)
    $grpCreds.Controls.Add($lblMaCrawl)

    $txtMaCrawl = New-Object System.Windows.Forms.TextBox
    $txtMaCrawl.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtMaCrawl.Text = $defaultCrawlAcct
    $txtMaCrawl.Location = New-Object System.Drawing.Point(132, 70)
    $txtMaCrawl.Size = New-Object System.Drawing.Size(210, 22)
    $grpCreds.Controls.Add($txtMaCrawl)

    $lblPassCrawl = New-Object System.Windows.Forms.Label
    $lblPassCrawl.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $lblPassCrawl.Location = New-Object System.Drawing.Point(350, 73)
    $lblPassCrawl.Size = New-Object System.Drawing.Size(46, 20)
    $grpCreds.Controls.Add($lblPassCrawl)

    $txtPassCrawl = New-Object System.Windows.Forms.TextBox
    $txtPassCrawl.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtPassCrawl.Text = $initCrawlPass
    $txtPassCrawl.UseSystemPasswordChar = $true
    $txtPassCrawl.Location = New-Object System.Drawing.Point(398, 70)
    $txtPassCrawl.Size = New-Object System.Drawing.Size(184, 22)
    $grpCreds.Controls.Add($txtPassCrawl)

    $pnlCredsSep = New-Object System.Windows.Forms.Panel
    $pnlCredsSep.BackColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $pnlCredsSep.Location = New-Object System.Drawing.Point(604, 18)
    $pnlCredsSep.Size = New-Object System.Drawing.Size(1, 74)
    $grpCreds.Controls.Add($pnlCredsSep)

    # Right Row 1: Web AppPool Account + Password
    $chkRegAppPool = New-Object System.Windows.Forms.CheckBox
    $chkRegAppPool.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkRegAppPool.Checked = ($InstallMode -ne "2")
    $chkRegAppPool.Location = New-Object System.Drawing.Point(616, 19)
    $chkRegAppPool.Size = New-Object System.Drawing.Size(124, 21)
    $grpCreds.Controls.Add($chkRegAppPool)

    $txtMaAppPool = New-Object System.Windows.Forms.TextBox
    $txtMaAppPool.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtMaAppPool.Text = $defaultAppPoolAcct
    $txtMaAppPool.Location = New-Object System.Drawing.Point(742, 18)
    $txtMaAppPool.Size = New-Object System.Drawing.Size(210, 22)
    $grpCreds.Controls.Add($txtMaAppPool)

    $lblPassAppPool = New-Object System.Windows.Forms.Label
    $lblPassAppPool.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $lblPassAppPool.Location = New-Object System.Drawing.Point(960, 21)
    $lblPassAppPool.Size = New-Object System.Drawing.Size(46, 20)
    $grpCreds.Controls.Add($lblPassAppPool)

    $txtPassAppPool = New-Object System.Windows.Forms.TextBox
    $txtPassAppPool.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtPassAppPool.Text = $initAppPoolPass
    $txtPassAppPool.UseSystemPasswordChar = $true
    $txtPassAppPool.Location = New-Object System.Drawing.Point(1008, 18)
    $txtPassAppPool.Size = New-Object System.Drawing.Size(184, 22)
    $grpCreds.Controls.Add($txtPassAppPool)

    # Right Row 2: Services Account + Password
    $chkRegServices = New-Object System.Windows.Forms.CheckBox
    $chkRegServices.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkRegServices.Checked = ($InstallMode -ne "2")
    $chkRegServices.Location = New-Object System.Drawing.Point(616, 45)
    $chkRegServices.Size = New-Object System.Drawing.Size(124, 21)
    $grpCreds.Controls.Add($chkRegServices)

    $txtMaServices = New-Object System.Windows.Forms.TextBox
    $txtMaServices.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtMaServices.Text = $defaultServicesAcct
    $txtMaServices.Location = New-Object System.Drawing.Point(742, 44)
    $txtMaServices.Size = New-Object System.Drawing.Size(210, 22)
    $grpCreds.Controls.Add($txtMaServices)

    $lblPassServices = New-Object System.Windows.Forms.Label
    $lblPassServices.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $lblPassServices.Location = New-Object System.Drawing.Point(960, 47)
    $lblPassServices.Size = New-Object System.Drawing.Size(46, 20)
    $grpCreds.Controls.Add($lblPassServices)

    $txtPassServices = New-Object System.Windows.Forms.TextBox
    $txtPassServices.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtPassServices.Text = $initServicesPass
    $txtPassServices.UseSystemPasswordChar = $true
    $txtPassServices.Location = New-Object System.Drawing.Point(1008, 44)
    $txtPassServices.Size = New-Object System.Drawing.Size(184, 22)
    $grpCreds.Controls.Add($txtPassServices)

    # Right Row 3: Search Account + Password
    $chkRegSearch = New-Object System.Windows.Forms.CheckBox
    $chkRegSearch.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkRegSearch.Checked = ($InstallMode -ne "2")
    $chkRegSearch.Location = New-Object System.Drawing.Point(616, 71)
    $chkRegSearch.Size = New-Object System.Drawing.Size(124, 21)
    $grpCreds.Controls.Add($chkRegSearch)

    $txtMaSearch = New-Object System.Windows.Forms.TextBox
    $txtMaSearch.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtMaSearch.Text = $defaultSearchAcct
    $txtMaSearch.Location = New-Object System.Drawing.Point(742, 70)
    $txtMaSearch.Size = New-Object System.Drawing.Size(210, 22)
    $grpCreds.Controls.Add($txtMaSearch)

    $lblPassSearch = New-Object System.Windows.Forms.Label
    $lblPassSearch.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $lblPassSearch.Location = New-Object System.Drawing.Point(960, 73)
    $lblPassSearch.Size = New-Object System.Drawing.Size(46, 20)
    $grpCreds.Controls.Add($lblPassSearch)

    $txtPassSearch = New-Object System.Windows.Forms.TextBox
    $txtPassSearch.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtPassSearch.Text = $initSearchPass
    $txtPassSearch.UseSystemPasswordChar = $true
    $txtPassSearch.Location = New-Object System.Drawing.Point(1008, 70)
    $txtPassSearch.Size = New-Object System.Drawing.Size(184, 22)
    $grpCreds.Controls.Add($txtPassSearch)

    # Horizontal divider separating the 6-account grid from Single Password & Farm Passphrase controls
    $pnlCredsHorizSep = New-Object System.Windows.Forms.Panel
    $pnlCredsHorizSep.BackColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $pnlCredsHorizSep.Location = New-Object System.Drawing.Point(14, 98)
    $pnlCredsHorizSep.Size = New-Object System.Drawing.Size(($grpW - 28), 1)
    $grpCreds.Controls.Add($pnlCredsHorizSep)

    # Row 4: Optional Single Common Password for ALL accounts (including Farm) + Show Passwords + Register Farm MA
    $chkSinglePassword = New-Object System.Windows.Forms.CheckBox
    $chkSinglePassword.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.35, [System.Drawing.FontStyle]::Bold)
    $chkSinglePassword.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $chkSinglePassword.Checked = $initSinglePass
    $chkSinglePassword.Location = New-Object System.Drawing.Point(14, 105)
    $chkSinglePassword.Size = New-Object System.Drawing.Size(268, 21)
    $grpCreds.Controls.Add($chkSinglePassword)

    $txtCommonPass = New-Object System.Windows.Forms.TextBox
    $txtCommonPass.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtCommonPass.Text = $DefaultPass
    $txtCommonPass.UseSystemPasswordChar = $true
    $txtCommonPass.Enabled = $false
    $txtCommonPass.Location = New-Object System.Drawing.Point(286, 104)
    $txtCommonPass.Size = New-Object System.Drawing.Size(220, 22)
    $grpCreds.Controls.Add($txtCommonPass)

    $chkShowPass = New-Object System.Windows.Forms.CheckBox
    $chkShowPass.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkShowPass.Location = New-Object System.Drawing.Point(520, 105)
    $chkShowPass.Size = New-Object System.Drawing.Size(130, 21)
    $grpCreds.Controls.Add($chkShowPass)

    $chkRegFarm = New-Object System.Windows.Forms.CheckBox
    $chkRegFarm.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkRegFarm.Checked = $false
    $chkRegFarm.Location = New-Object System.Drawing.Point(660, 105)
    $chkRegFarm.Size = New-Object System.Drawing.Size(340, 21)
    $grpCreds.Controls.Add($chkRegFarm)

    # Row 5: Farm Passphrase + Confirm Passphrase (full width)
    $lblPassphrase = New-Object System.Windows.Forms.Label
    $lblPassphrase.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblPassphrase.Location = New-Object System.Drawing.Point(14, 134)
    $lblPassphrase.Size = New-Object System.Drawing.Size(116, 20)
    $grpCreds.Controls.Add($lblPassphrase)

    $txtPassphrase = New-Object System.Windows.Forms.TextBox
    $txtPassphrase.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtPassphrase.Text = $DefaultPassphrase
    $txtPassphrase.UseSystemPasswordChar = $true
    $txtPassphrase.Location = New-Object System.Drawing.Point(132, 131)
    $txtPassphrase.Size = New-Object System.Drawing.Size(210, 22)
    $grpCreds.Controls.Add($txtPassphrase)

    $lblPhraseStatus = New-Object System.Windows.Forms.Label
    $lblPhraseStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.15, [System.Drawing.FontStyle]::Bold)
    $lblPhraseStatus.Location = New-Object System.Drawing.Point(348, 134)
    $lblPhraseStatus.Size = New-Object System.Drawing.Size(236, 20)
    $grpCreds.Controls.Add($lblPhraseStatus)

    $lblPassphraseConfirm = New-Object System.Windows.Forms.Label
    $lblPassphraseConfirm.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblPassphraseConfirm.Location = New-Object System.Drawing.Point(616, 134)
    $lblPassphraseConfirm.Size = New-Object System.Drawing.Size(124, 20)
    $grpCreds.Controls.Add($lblPassphraseConfirm)

    $txtPassphraseConfirm = New-Object System.Windows.Forms.TextBox
    $txtPassphraseConfirm.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtPassphraseConfirm.Text = $DefaultPassphrase
    $txtPassphraseConfirm.UseSystemPasswordChar = $true
    $txtPassphraseConfirm.Location = New-Object System.Drawing.Point(742, 131)
    $txtPassphraseConfirm.Size = New-Object System.Drawing.Size(210, 22)
    $grpCreds.Controls.Add($txtPassphraseConfirm)

    $lblPhraseMatch = New-Object System.Windows.Forms.Label
    $lblPhraseMatch.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.15, [System.Drawing.FontStyle]::Bold)
    $lblPhraseMatch.Location = New-Object System.Drawing.Point(960, 134)
    $lblPhraseMatch.Size = New-Object System.Drawing.Size(228, 20)
    $grpCreds.Controls.Add($lblPhraseMatch)

    # Row 6: Compact status/password hint
    $lblHintPass = New-Object System.Windows.Forms.Label
    $lblHintPass.Font = New-Object System.Drawing.Font("Segoe UI", 7.8)
    $lblHintPass.AutoEllipsis = $true
    $lblHintPass.Location = New-Object System.Drawing.Point(14, 157)
    $lblHintPass.Size = New-Object System.Drawing.Size(($grpW - 28), 18)
    $lblHintPass.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
    $grpCreds.Controls.Add($lblHintPass)

    $chkShowPass.add_CheckedChanged({
        $hide = (-not $chkShowPass.Checked)
        foreach ($pwBoxAll in @($txtCommonPass, $txtPass, $txtPassInstall, $txtPassAppPool, $txtPassServices, $txtPassSearch, $txtPassCrawl, $txtPassphrase, $txtPassphraseConfirm, $txtAdSafePass)) {
            if ($pwBoxAll) { $pwBoxAll.UseSystemPasswordChar = $hide }
        }
    })
    $tabConfig.Controls.Add($grpCreds)

    # Row 2b Full-Width (Mode 3 Single-Server Farm ONLY; hidden in Mode 1 Complete & Mode 2 Stand-alone):
    # Active Directory, OU, DC Promotion & SQL Accounts / gMSA / Auth
    $grpAdSql = New-Object System.Windows.Forms.GroupBox
    $grpAdSql.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpAdSql.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpAdSql.Location = New-Object System.Drawing.Point(12, 382)
    $grpAdSql.Size = New-Object System.Drawing.Size($grpW, 124)
    $grpAdSql.Visible = ($InstallMode -eq "3")

    $lblAdDomFqdn = New-Object System.Windows.Forms.Label; $lblAdDomFqdn.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblAdDomFqdn.Location = New-Object System.Drawing.Point(14, 21); $lblAdDomFqdn.Size = New-Object System.Drawing.Size(102, 20); $grpAdSql.Controls.Add($lblAdDomFqdn)
    $txtAdDomFqdn = New-Object System.Windows.Forms.TextBox; $txtAdDomFqdn.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtAdDomFqdn.Text = $initDomFqdn; $txtAdDomFqdn.ReadOnly = $isWizDomainJoined; $txtAdDomFqdn.Location = New-Object System.Drawing.Point(118, 18); $txtAdDomFqdn.Size = New-Object System.Drawing.Size(176, 22); $grpAdSql.Controls.Add($txtAdDomFqdn)

    $lblAdDomNetBios = New-Object System.Windows.Forms.Label; $lblAdDomNetBios.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblAdDomNetBios.Location = New-Object System.Drawing.Point(302, 21); $lblAdDomNetBios.Size = New-Object System.Drawing.Size(66, 20); $grpAdSql.Controls.Add($lblAdDomNetBios)
    $txtAdDomNetBios = New-Object System.Windows.Forms.TextBox; $txtAdDomNetBios.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtAdDomNetBios.Text = $initDomNetBios; $txtAdDomNetBios.ReadOnly = $isWizDomainJoined; $txtAdDomNetBios.Location = New-Object System.Drawing.Point(370, 18); $txtAdDomNetBios.Size = New-Object System.Drawing.Size(222, 22); $grpAdSql.Controls.Add($txtAdDomNetBios)

    $lblAdSpOu = New-Object System.Windows.Forms.Label; $lblAdSpOu.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblAdSpOu.Location = New-Object System.Drawing.Point(14, 49); $lblAdSpOu.Size = New-Object System.Drawing.Size(102, 20); $grpAdSql.Controls.Add($lblAdSpOu)
    $txtAdSpOu = New-Object System.Windows.Forms.TextBox; $txtAdSpOu.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtAdSpOu.Text = $initSpOu; $txtAdSpOu.Location = New-Object System.Drawing.Point(118, 46); $txtAdSpOu.Size = New-Object System.Drawing.Size(176, 22); $grpAdSql.Controls.Add($txtAdSpOu)

    $lblAdSqlOu = New-Object System.Windows.Forms.Label; $lblAdSqlOu.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblAdSqlOu.Location = New-Object System.Drawing.Point(302, 49); $lblAdSqlOu.Size = New-Object System.Drawing.Size(66, 20); $grpAdSql.Controls.Add($lblAdSqlOu)
    $txtAdSqlOu = New-Object System.Windows.Forms.TextBox; $txtAdSqlOu.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtAdSqlOu.Text = $initSqlOu; $txtAdSqlOu.Location = New-Object System.Drawing.Point(370, 46); $txtAdSqlOu.Size = New-Object System.Drawing.Size(222, 22); $grpAdSql.Controls.Add($txtAdSqlOu)

    $chkAdPromoteDc = New-Object System.Windows.Forms.CheckBox; $chkAdPromoteDc.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $chkAdPromoteDc.Checked = $initPromoteDc; $chkAdPromoteDc.Enabled = ($InstallMode -eq "3" -and (-not $isWizDomainJoined)); $chkAdPromoteDc.Visible = ($InstallMode -eq "3"); $chkAdPromoteDc.Location = New-Object System.Drawing.Point(14, 75); $chkAdPromoteDc.Size = New-Object System.Drawing.Size(320, 20); $grpAdSql.Controls.Add($chkAdPromoteDc)
    $lblAdSafePass = New-Object System.Windows.Forms.Label; $lblAdSafePass.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblAdSafePass.Visible = ($InstallMode -eq "3"); $lblAdSafePass.Location = New-Object System.Drawing.Point(340, 76); $lblAdSafePass.Size = New-Object System.Drawing.Size(88, 20); $grpAdSql.Controls.Add($lblAdSafePass)
    $txtAdSafePass = New-Object System.Windows.Forms.TextBox; $txtAdSafePass.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtAdSafePass.Text = $initSafePass; $txtAdSafePass.UseSystemPasswordChar = $true; $txtAdSafePass.Visible = ($InstallMode -eq "3"); $txtAdSafePass.Enabled = ($InstallMode -eq "3" -and (-not $isWizDomainJoined)); $txtAdSafePass.Location = New-Object System.Drawing.Point(432, 73); $txtAdSafePass.Size = New-Object System.Drawing.Size(160, 22); $grpAdSql.Controls.Add($txtAdSafePass)

    $chkAdRelaxPwd = New-Object System.Windows.Forms.CheckBox; $chkAdRelaxPwd.Font = New-Object System.Drawing.Font("Segoe UI", 8.0); $chkAdRelaxPwd.Checked = $initRelaxPwd; $chkAdRelaxPwd.Visible = ($InstallMode -eq "3"); $chkAdRelaxPwd.Enabled = ($InstallMode -eq "3"); $chkAdRelaxPwd.Location = New-Object System.Drawing.Point(14, 99); $chkAdRelaxPwd.Size = New-Object System.Drawing.Size(578, 20); $grpAdSql.Controls.Add($chkAdRelaxPwd)

    $pnlAdSqlSep = New-Object System.Windows.Forms.Panel
    $pnlAdSqlSep.BackColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $pnlAdSqlSep.Location = New-Object System.Drawing.Point(604, 18)
    $pnlAdSqlSep.Size = New-Object System.Drawing.Size(1, $(if ($InstallMode -eq "3") { 98 } else { 78 }))
    $grpAdSql.Controls.Add($pnlAdSqlSep)

    $lblSqlEngine = New-Object System.Windows.Forms.Label; $lblSqlEngine.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblSqlEngine.Location = New-Object System.Drawing.Point(616, 21); $lblSqlEngine.Size = New-Object System.Drawing.Size(78, 20); $grpAdSql.Controls.Add($lblSqlEngine)
    $txtSqlEngine = New-Object System.Windows.Forms.TextBox; $txtSqlEngine.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtSqlEngine.Text = $initSqlEngine; $txtSqlEngine.Location = New-Object System.Drawing.Point(696, 18); $txtSqlEngine.Size = New-Object System.Drawing.Size(196, 22); $grpAdSql.Controls.Add($txtSqlEngine)

    $lblSqlAgent = New-Object System.Windows.Forms.Label; $lblSqlAgent.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblSqlAgent.Location = New-Object System.Drawing.Point(900, 21); $lblSqlAgent.Size = New-Object System.Drawing.Size(76, 20); $grpAdSql.Controls.Add($lblSqlAgent)
    $txtSqlAgent = New-Object System.Windows.Forms.TextBox; $txtSqlAgent.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtSqlAgent.Text = $initSqlAgent; $txtSqlAgent.Location = New-Object System.Drawing.Point(978, 18); $txtSqlAgent.Size = New-Object System.Drawing.Size(214, 22); $grpAdSql.Controls.Add($txtSqlAgent)

    $chkSqlUseGmsa = New-Object System.Windows.Forms.CheckBox; $chkSqlUseGmsa.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $chkSqlUseGmsa.Checked = $initUseSqlGmsa; $chkSqlUseGmsa.Location = New-Object System.Drawing.Point(616, 48); $chkSqlUseGmsa.Size = New-Object System.Drawing.Size(346, 20); $grpAdSql.Controls.Add($chkSqlUseGmsa)
    $lblSqlAuthMode = New-Object System.Windows.Forms.Label; $lblSqlAuthMode.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblSqlAuthMode.Location = New-Object System.Drawing.Point(968, 49); $lblSqlAuthMode.Size = New-Object System.Drawing.Size(72, 20); $grpAdSql.Controls.Add($lblSqlAuthMode)
    $cmbSqlAuthMode = New-Object System.Windows.Forms.ComboBox; $cmbSqlAuthMode.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $cmbSqlAuthMode.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $null = $cmbSqlAuthMode.Items.Add("NTLM")
    $null = $cmbSqlAuthMode.Items.Add("Kerberos")
    $cmbSqlAuthMode.SelectedIndex = if ($initSqlAuth -eq "Kerberos") { 1 } else { 0 }
    $cmbSqlAuthMode.Location = New-Object System.Drawing.Point(1044, 46); $cmbSqlAuthMode.Size = New-Object System.Drawing.Size(148, 22); $grpAdSql.Controls.Add($cmbSqlAuthMode)

    $btnAdVerify = New-Object System.Windows.Forms.Button
    $btnAdVerify.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnAdVerify.BackColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
    $btnAdVerify.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnAdVerify.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnAdVerify.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(56, 189, 248)
    $btnAdVerify.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnAdVerify.Location = New-Object System.Drawing.Point(616, 76)
    $btnAdVerify.Size = New-Object System.Drawing.Size(276, 26)
    $grpAdSql.Controls.Add($btnAdVerify)

    $btnAdProvision = New-Object System.Windows.Forms.Button
    $btnAdProvision.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnAdProvision.BackColor = [System.Drawing.Color]::FromArgb(220, 252, 231)
    $btnAdProvision.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
    $btnAdProvision.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnAdProvision.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(74, 222, 128)
    $btnAdProvision.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnAdProvision.Location = New-Object System.Drawing.Point(900, 76)
    $btnAdProvision.Size = New-Object System.Drawing.Size(292, 26)
    $grpAdSql.Controls.Add($btnAdProvision)
    $tabConfig.Controls.Add($grpAdSql)

    # Auto-sync Domain FQDN -> NetBIOS -> Account domain prefixes (for Mode 3 WORKGROUP) & SQL gMSA '$' suffix
    $script:SyncingWizAdFields = $false
    $ComputeWizNetBios = {
        param([string]$Fqdn)
        $ft = if ($Fqdn) { $Fqdn.Trim() } else { "" }
        if ([string]::IsNullOrWhiteSpace($ft)) { return "" }
        $f1 = ($ft.Split('.')[0] -replace '[^A-Za-z0-9\-]', '').ToUpperInvariant()
        if ($f1.Length -gt 15) { $f1 = $f1.Substring(0, 15) }
        return $f1
    }
    $ApplyWizNetBiosToAccounts = {
        param([string]$NetBios)
        $nb = if ($NetBios) { $NetBios.Trim() } else { "" }
        if ([string]::IsNullOrWhiteSpace($nb) -or $InstallMode -eq "2") { return }
        foreach ($tbA in @($txtMaInstall, $txtUser, $txtMaAppPool, $txtMaServices, $txtMaSearch, $txtMaCrawl, $txtSqlEngine, $txtSqlAgent)) {
            if (-not $tbA) { continue }
            $curA = $tbA.Text.Trim()
            if ([string]::IsNullOrWhiteSpace($curA) -or ($curA -match '(?i)^NT AUTHORITY\\')) { continue }
            $shortA = if ($curA -match '^[^\\]+\\(.*)$') { $matches[1] } else { $curA }
            $newA = "$nb\$shortA"
            if ($tbA.Text -cne $newA) { $tbA.Text = $newA }
        }
    }
    $initDerivedWizNb = & $ComputeWizNetBios $txtAdDomFqdn.Text
    $script:LastAutoWizNetBios = if ($txtAdDomNetBios.Text.Trim() -ieq $initDerivedWizNb) { $initDerivedWizNb } else { "__CUSTOM__" }
    $txtAdDomFqdn.add_TextChanged({
        if ($script:SyncingWizAdFields -or $txtAdDomFqdn.ReadOnly) { return }
        $script:SyncingWizAdFields = $true
        try {
            $drv = & $ComputeWizNetBios $txtAdDomFqdn.Text
            $curNb = $txtAdDomNetBios.Text.Trim()
            if ([string]::IsNullOrWhiteSpace($curNb) -or $curNb -ieq $script:LastAutoWizNetBios) {
                $script:LastAutoWizNetBios = $drv
                if ($txtAdDomNetBios.Text -cne $drv) { $txtAdDomNetBios.Text = $drv }
                & $ApplyWizNetBiosToAccounts $drv
            }
            if ($script:WizardExtraOpts -and (-not $script:AppDomainUserEdited) -and (-not [string]::IsNullOrWhiteSpace($txtAdDomFqdn.Text))) {
                $script:WizardExtraOpts.AppDomain = "apps." + $txtAdDomFqdn.Text.Trim().ToLowerInvariant()
                if ($UpdateExtraOptsSummary) { & $UpdateExtraOptsSummary }
            }
        } finally { $script:SyncingWizAdFields = $false }
    })
    $txtAdDomNetBios.add_TextChanged({
        if ($script:SyncingWizAdFields -or $txtAdDomNetBios.ReadOnly) { return }
        $script:SyncingWizAdFields = $true
        try {
            $curNb = $txtAdDomNetBios.Text.Trim()
            $drv = & $ComputeWizNetBios $txtAdDomFqdn.Text
            $script:LastAutoWizNetBios = if ([string]::IsNullOrWhiteSpace($curNb) -or $curNb -ieq $drv) { $drv } else { "__CUSTOM__" }
            & $ApplyWizNetBiosToAccounts $curNb
        } finally { $script:SyncingWizAdFields = $false }
    })
    $chkSqlUseGmsa.add_CheckedChanged({
        if ($InstallMode -eq "2" -or $script:SyncingWizAdFields) { return }
        $nb = $txtAdDomNetBios.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($nb)) { $nb = & $ComputeWizNetBios $txtAdDomFqdn.Text }
        if ($chkSqlUseGmsa.Checked) {
            $engS = if ($txtSqlEngine.Text.Trim() -match '^[^\\]+\\(.+)$') { $matches[1] } else { $txtSqlEngine.Text.Trim() }
            $agtS = if ($txtSqlAgent.Text.Trim() -match '^[^\\]+\\(.+)$') { $matches[1] } else { $txtSqlAgent.Text.Trim() }
            if ([string]::IsNullOrWhiteSpace($engS)) { $engS = "sql-engine" }
            if ([string]::IsNullOrWhiteSpace($agtS)) { $agtS = "sql-agent" }
            if (-not $engS.EndsWith('$')) { $engS += '$' }
            if (-not $agtS.EndsWith('$')) { $agtS += '$' }
            $txtSqlEngine.Text = if ($nb) { "$nb\$engS" } else { $engS }
            $txtSqlAgent.Text  = if ($nb) { "$nb\$agtS" } else { $agtS }
        } else {
            $txtSqlEngine.Text = $txtSqlEngine.Text.TrimEnd('$')
            $txtSqlAgent.Text  = $txtSqlAgent.Text.TrimEnd('$')
        }
    })

    # Row 3 Left: Service Applications (2 sub-columns, clean SQL DB names)
    $grpSvcApps = New-Object System.Windows.Forms.GroupBox
    $grpSvcApps.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpSvcApps.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpSvcApps.Location = New-Object System.Drawing.Point(12, 366)
    $grpSvcApps.Size = New-Object System.Drawing.Size(600, 200)

    $lblSvcAppPool = New-Object System.Windows.Forms.Label
    $lblSvcAppPool.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblSvcAppPool.Location = New-Object System.Drawing.Point(14, 21)
    $lblSvcAppPool.Size = New-Object System.Drawing.Size(128, 20)
    $grpSvcApps.Controls.Add($lblSvcAppPool)

    $txtSvcAppPool = New-Object System.Windows.Forms.TextBox
    $txtSvcAppPool.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtSvcAppPool.Text = $initialSvcAppPool
    $txtSvcAppPool.Location = New-Object System.Drawing.Point(144, 18)
    $txtSvcAppPool.Size = New-Object System.Drawing.Size(444, 22)
    $grpSvcApps.Controls.Add($txtSvcAppPool)

    $supportsStateAndSecure = ((-not $isFoundationEd) -or ($hiveShort -ne "14"))

    $chkSvcState = New-Object System.Windows.Forms.CheckBox
    $chkSvcState.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $chkSvcState.AutoEllipsis = $true
    $chkSvcState.Text = "State Service (SP_StateService)"
    $chkSvcState.Checked = $supportsStateAndSecure
    $chkSvcState.Enabled = $supportsStateAndSecure
    $chkSvcState.Location = New-Object System.Drawing.Point(14, 48)
    $chkSvcState.Size = New-Object System.Drawing.Size(284, 21)
    $grpSvcApps.Controls.Add($chkSvcState)

    $chkSvcUsage = New-Object System.Windows.Forms.CheckBox
    $chkSvcUsage.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $chkSvcUsage.AutoEllipsis = $true
    $chkSvcUsage.UseMnemonic = $false
    $chkSvcUsage.Text = "Usage & Health (SP_UsageAndHealth)"
    $chkSvcUsage.Checked = $true
    $chkSvcUsage.Location = New-Object System.Drawing.Point(304, 48)
    $chkSvcUsage.Size = New-Object System.Drawing.Size(284, 21)
    $grpSvcApps.Controls.Add($chkSvcUsage)

    $chkSvcMeta = New-Object System.Windows.Forms.CheckBox
    $chkSvcMeta.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $chkSvcMeta.AutoEllipsis = $true
    $chkSvcMeta.Text = "Managed Metadata (SP_ManagedMetadata)"
    $chkSvcMeta.Checked = (-not $isFoundationEd)
    $chkSvcMeta.Enabled = (-not $isFoundationEd)
    $chkSvcMeta.Location = New-Object System.Drawing.Point(14, 74)
    $chkSvcMeta.Size = New-Object System.Drawing.Size(284, 21)
    $grpSvcApps.Controls.Add($chkSvcMeta)

    $chkSvcSecure = New-Object System.Windows.Forms.CheckBox
    $chkSvcSecure.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $chkSvcSecure.AutoEllipsis = $true
    $chkSvcSecure.Text = "Secure Store (SP_SecureStore)"
    $chkSvcSecure.Checked = $supportsStateAndSecure
    $chkSvcSecure.Enabled = $supportsStateAndSecure
    $chkSvcSecure.Location = New-Object System.Drawing.Point(304, 74)
    $chkSvcSecure.Size = New-Object System.Drawing.Size(284, 21)
    $grpSvcApps.Controls.Add($chkSvcSecure)

    $chkSvcBdc = New-Object System.Windows.Forms.CheckBox
    $chkSvcBdc.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $chkSvcBdc.AutoEllipsis = $true
    $chkSvcBdc.Text = "BDC (SP_BDC)"
    $chkSvcBdc.Checked = $true
    $chkSvcBdc.Location = New-Object System.Drawing.Point(14, 100)
    $chkSvcBdc.Size = New-Object System.Drawing.Size(284, 21)
    $grpSvcApps.Controls.Add($chkSvcBdc)

    $chkSvcUps = New-Object System.Windows.Forms.CheckBox
    $chkSvcUps.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $chkSvcUps.AutoEllipsis = $true
    $chkSvcUps.Text = "User Profile (SP_Profile/Sync/Social)"
    $chkSvcUps.Checked = (-not $isFoundationEd)
    $chkSvcUps.Enabled = (-not $isFoundationEd)
    $chkSvcUps.Location = New-Object System.Drawing.Point(304, 100)
    $chkSvcUps.Size = New-Object System.Drawing.Size(284, 21)
    $grpSvcApps.Controls.Add($chkSvcUps)

    $chkSvcAppMgmt = New-Object System.Windows.Forms.CheckBox
    $chkSvcAppMgmt.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $chkSvcAppMgmt.AutoEllipsis = $true
    $chkSvcAppMgmt.UseMnemonic = $false
    $chkSvcAppMgmt.Text = "App Mgmt & Sub. (SP_AppManagement)"
    $chkSvcAppMgmt.Checked = ($hiveShort -ne "14")
    $chkSvcAppMgmt.Enabled = ($hiveShort -ne "14")
    $chkSvcAppMgmt.Location = New-Object System.Drawing.Point(14, 126)
    $chkSvcAppMgmt.Size = New-Object System.Drawing.Size(284, 21)
    $grpSvcApps.Controls.Add($chkSvcAppMgmt)

    $chkSvcSearch = New-Object System.Windows.Forms.CheckBox
    $chkSvcSearch.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $chkSvcSearch.AutoEllipsis = $true
    $chkSvcSearch.Text = "Search Service (SP_Search)"
    $chkSvcSearch.Checked = $true
    $chkSvcSearch.Location = New-Object System.Drawing.Point(304, 126)
    $chkSvcSearch.Size = New-Object System.Drawing.Size(284, 21)
    $grpSvcApps.Controls.Add($chkSvcSearch)

    $defaultHostRamGbWiz = try { [int][Math]::Round((Get-WmiObject Win32_ComputerSystem -ErrorAction SilentlyContinue).TotalPhysicalMemory / 1GB) } catch { 8 }
    $defaultDcMbWiz = if ($defaultHostRamGbWiz -ge 16) { 1024 } else { 512 }
    $defaultAppDomWiz = if ($txtAdDomFqdn -and -not [string]::IsNullOrWhiteSpace($txtAdDomFqdn.Text)) {
        "apps." + $txtAdDomFqdn.Text.Trim().ToLowerInvariant()
    } else {
        "apps.sharepoint.local"
    }
    $script:AppDomainUserEdited = $false
    $script:WizardExtraOpts = @{
        SkipRegisterAsDistributedCacheHost = $false
        ConfigureUlsLimits                 = $true
        UlsDaysToKeep                      = 7
        UlsMaxDiskGB                       = 5
        UsageMaxDiskGB                     = 5
        ConfigureDistributedCacheSize      = ($hiveShort -ne "14")
        DistributedCacheSizeMB             = $defaultDcMbWiz
        ConfigureSearchSchedule            = ($hiveShort -ne "14")
        SearchIncIntervalMinutes           = 30
        SearchFullDayOfWeek                = "Sunday"
        SearchFullHour                     = 2
        ConfigureAppDomain                 = ($hiveShort -ne "14")
        AppDomain                          = $defaultAppDomWiz
        AppPrefix                          = "app"
        SmtpServer                         = ""
        SmtpFromAddress                    = ""
        SmtpReplyToAddress                 = ""
        InstallAdminExtensionsWsp          = ($hiveShort -ne "14")
    }

    $chkSkipDistCache = New-Object System.Windows.Forms.CheckBox
    $chkSkipDistCache.Font = New-Object System.Drawing.Font("Segoe UI", 8.0)
    $chkSkipDistCache.AutoEllipsis = $true
    $chkSkipDistCache.Checked = $false
    $chkSkipDistCache.Visible = $false
    $chkSkipDistCache.Location = New-Object System.Drawing.Point(14, 158)
    $chkSkipDistCache.Size = New-Object System.Drawing.Size(346, 22)
    $grpSvcApps.Controls.Add($chkSkipDistCache)

    $lblSvcAppsNote = New-Object System.Windows.Forms.Label
    $lblSvcAppsNote.Font = New-Object System.Drawing.Font("Segoe UI", 7.8)
    $lblSvcAppsNote.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblSvcAppsNote.AutoEllipsis = $true
    $lblSvcAppsNote.Location = New-Object System.Drawing.Point(14, 156)
    $lblSvcAppsNote.Size = New-Object System.Drawing.Size(348, 34)
    $grpSvcApps.Controls.Add($lblSvcAppsNote)

    $btnAdvFarmOpts = New-Object System.Windows.Forms.Button
    $btnAdvFarmOpts.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.0, [System.Drawing.FontStyle]::Bold)
    $btnAdvFarmOpts.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $btnAdvFarmOpts.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $btnAdvFarmOpts.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnAdvFarmOpts.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnAdvFarmOpts.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnAdvFarmOpts.Location = New-Object System.Drawing.Point(368, 158)
    $btnAdvFarmOpts.Size = New-Object System.Drawing.Size(220, 26)
    $grpSvcApps.Controls.Add($btnAdvFarmOpts)
    $tabConfig.Controls.Add($grpSvcApps)

    # Row 3 Right: First Web Application & Root Site Collection
    $grpWebApp = New-Object System.Windows.Forms.GroupBox
    $grpWebApp.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpWebApp.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpWebApp.Location = New-Object System.Drawing.Point(622, 366)
    $grpWebApp.Size = New-Object System.Drawing.Size(600, 200)

    $chkCreateWebApp = New-Object System.Windows.Forms.CheckBox
    $chkCreateWebApp.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $chkCreateWebApp.Checked = $true
    $chkCreateWebApp.Location = New-Object System.Drawing.Point(14, 18)
    $chkCreateWebApp.Size = New-Object System.Drawing.Size(574, 21)
    $grpWebApp.Controls.Add($chkCreateWebApp)

    $lblWaName = New-Object System.Windows.Forms.Label; $lblWaName.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblWaName.Location = New-Object System.Drawing.Point(14, 47); $lblWaName.Size = New-Object System.Drawing.Size(104, 20); $grpWebApp.Controls.Add($lblWaName)
    $txtWaName = New-Object System.Windows.Forms.TextBox; $txtWaName.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtWaName.Text = $initialWaName; $txtWaName.Location = New-Object System.Drawing.Point(120, 44); $txtWaName.Size = New-Object System.Drawing.Size(186, 22); $grpWebApp.Controls.Add($txtWaName)

    $lblWaPort = New-Object System.Windows.Forms.Label; $lblWaPort.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblWaPort.Location = New-Object System.Drawing.Point(316, 47); $lblWaPort.Size = New-Object System.Drawing.Size(36, 20); $grpWebApp.Controls.Add($lblWaPort)
    $txtWaPort = New-Object System.Windows.Forms.TextBox; $txtWaPort.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtWaPort.Text = "80"; $txtWaPort.Location = New-Object System.Drawing.Point(354, 44); $txtWaPort.Size = New-Object System.Drawing.Size(54, 22); $grpWebApp.Controls.Add($txtWaPort)

    $chkWaHttps = New-Object System.Windows.Forms.CheckBox; $chkWaHttps.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $chkWaHttps.Text = "HTTPS (SSL)"; $chkWaHttps.Location = New-Object System.Drawing.Point(416, 45); $chkWaHttps.Size = New-Object System.Drawing.Size(120, 21); $grpWebApp.Controls.Add($chkWaHttps)
    $chkWaHttps.add_CheckedChanged({ if ($chkWaHttps.Checked -and $txtWaPort.Text -eq "80") { $txtWaPort.Text = "443" } elseif (-not $chkWaHttps.Checked -and $txtWaPort.Text -eq "443") { $txtWaPort.Text = "80" } })

    $lblWaHost = New-Object System.Windows.Forms.Label; $lblWaHost.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblWaHost.Location = New-Object System.Drawing.Point(14, 74); $lblWaHost.Size = New-Object System.Drawing.Size(104, 20); $grpWebApp.Controls.Add($lblWaHost)
    $txtWaHost = New-Object System.Windows.Forms.TextBox; $txtWaHost.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtWaHost.Text = ""; $txtWaHost.Location = New-Object System.Drawing.Point(120, 71); $txtWaHost.Size = New-Object System.Drawing.Size(186, 22); $grpWebApp.Controls.Add($txtWaHost)

    $lblWaAuth = New-Object System.Windows.Forms.Label; $lblWaAuth.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblWaAuth.Location = New-Object System.Drawing.Point(316, 74); $lblWaAuth.Size = New-Object System.Drawing.Size(56, 20); $grpWebApp.Controls.Add($lblWaAuth)
    $cmbWaAuth = New-Object System.Windows.Forms.ComboBox; $cmbWaAuth.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $cmbWaAuth.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $null = $cmbWaAuth.Items.Add("Claims NTLM"); $null = $cmbWaAuth.Items.Add("Claims Kerberos (Negotiate)"); $null = $cmbWaAuth.Items.Add("Classic NTLM (SP2010)")
    $waPrefKerberos = ($DefaultAuth -match "Kerberos|Negotiate") -or ($savedAccCfg -and ([string]$savedAccCfg.SpAuthMode -match "Kerberos|Negotiate"))
    $cmbWaAuth.SelectedIndex = if ($waPrefKerberos) { 1 } else { 0 }
    $cmbWaAuth.Location = New-Object System.Drawing.Point(376, 71); $cmbWaAuth.Size = New-Object System.Drawing.Size(212, 22)
    $grpWebApp.Controls.Add($cmbWaAuth)

    $lblWaDb = New-Object System.Windows.Forms.Label; $lblWaDb.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblWaDb.Location = New-Object System.Drawing.Point(14, 101); $lblWaDb.Size = New-Object System.Drawing.Size(104, 20); $grpWebApp.Controls.Add($lblWaDb)
    $txtWaDb = New-Object System.Windows.Forms.TextBox; $txtWaDb.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtWaDb.Text = $initialWaDb; $txtWaDb.Location = New-Object System.Drawing.Point(120, 98); $txtWaDb.Size = New-Object System.Drawing.Size(186, 22); $grpWebApp.Controls.Add($txtWaDb)

    $lblSiteTitle = New-Object System.Windows.Forms.Label; $lblSiteTitle.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblSiteTitle.Location = New-Object System.Drawing.Point(316, 101); $lblSiteTitle.Size = New-Object System.Drawing.Size(56, 20); $grpWebApp.Controls.Add($lblSiteTitle)
    $txtSiteTitle = New-Object System.Windows.Forms.TextBox; $txtSiteTitle.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtSiteTitle.Text = $initialSiteTitle; $txtSiteTitle.Location = New-Object System.Drawing.Point(376, 98); $txtSiteTitle.Size = New-Object System.Drawing.Size(212, 22); $grpWebApp.Controls.Add($txtSiteTitle)

    $lblSiteAdmin1 = New-Object System.Windows.Forms.Label; $lblSiteAdmin1.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblSiteAdmin1.Location = New-Object System.Drawing.Point(14, 128); $lblSiteAdmin1.Size = New-Object System.Drawing.Size(104, 20); $grpWebApp.Controls.Add($lblSiteAdmin1)
    $txtSiteAdmin1 = New-Object System.Windows.Forms.TextBox; $txtSiteAdmin1.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtSiteAdmin1.Text = $installerLaunchUser; $txtSiteAdmin1.Location = New-Object System.Drawing.Point(120, 125); $txtSiteAdmin1.Size = New-Object System.Drawing.Size(186, 22); $grpWebApp.Controls.Add($txtSiteAdmin1)

    $lblSiteAdmin2 = New-Object System.Windows.Forms.Label; $lblSiteAdmin2.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblSiteAdmin2.Location = New-Object System.Drawing.Point(316, 128); $lblSiteAdmin2.Size = New-Object System.Drawing.Size(56, 20); $grpWebApp.Controls.Add($lblSiteAdmin2)
    $txtSiteAdmin2 = New-Object System.Windows.Forms.TextBox; $txtSiteAdmin2.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $txtSiteAdmin2.Text = ""; $txtSiteAdmin2.Location = New-Object System.Drawing.Point(376, 125); $txtSiteAdmin2.Size = New-Object System.Drawing.Size(212, 22); $grpWebApp.Controls.Add($txtSiteAdmin2)

    $lblSiteTpl = New-Object System.Windows.Forms.Label; $lblSiteTpl.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblSiteTpl.Location = New-Object System.Drawing.Point(14, 155); $lblSiteTpl.Size = New-Object System.Drawing.Size(104, 20); $grpWebApp.Controls.Add($lblSiteTpl)
    $siteTemplates = @(
        @{ Code = "STS#0";                Label = "STS#0 - Team Site (Classic)" },
        @{ Code = "STS#3";                Label = "STS#3 - Team Site (Modern - SP2019/SE)" },
        @{ Code = "SITEPAGEPUBLISHING#0"; Label = "SITEPAGEPUBLISHING#0 - Communication Site (SP2019/SE)" },
        @{ Code = "BLANKINTERNET#0";      Label = "BLANKINTERNET#0 - Publishing Portal (SPS)" },
        @{ Code = "DEV#0";                Label = "DEV#0 - Developer Site" },
        @{ Code = "BDR#0";                Label = "BDR#0 - Document Center" },
        @{ Code = "ENTERWIKI#0";          Label = "ENTERWIKI#0 - Enterprise Wiki" },
        @{ Code = "SRCHCEN#0";            Label = "SRCHCEN#0 - Enterprise Search Center" }
    )
    $cmbSiteTpl = New-Object System.Windows.Forms.ComboBox; $cmbSiteTpl.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $cmbSiteTpl.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    foreach ($tpl in $siteTemplates) { $null = $cmbSiteTpl.Items.Add($tpl.Label) }
    $cmbSiteTpl.SelectedIndex = if ($activeEdCodeWiz -in @("SPS2019", "SPSSE")) { 1 } else { 0 }
    $cmbSiteTpl.Location = New-Object System.Drawing.Point(120, 152); $cmbSiteTpl.Size = New-Object System.Drawing.Size(186, 22); $grpWebApp.Controls.Add($cmbSiteTpl)

    $lblSiteLang = New-Object System.Windows.Forms.Label; $lblSiteLang.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblSiteLang.Location = New-Object System.Drawing.Point(316, 155); $lblSiteLang.Size = New-Object System.Drawing.Size(56, 20); $grpWebApp.Controls.Add($lblSiteLang)
    $siteLangsList = New-Object System.Collections.Generic.List[hashtable]
    $siteLangCat = if (Get-Command Get-SPLanguagesCatalog -ErrorAction SilentlyContinue) { Get-SPLanguagesCatalog } else { $null }
    if ($siteLangCat -and $siteLangCat.SortedLanguages -and $siteLangCat.SortedLanguages.Count -gt 0) {
        foreach ($loSite in $siteLangCat.SortedLanguages) {
            if ($loSite.lcid -and $loSite.culture) {
                $effLcidSite = if (Get-Command Get-SPEditionCultureLcid -ErrorAction SilentlyContinue) {
                    Get-SPEditionCultureLcid -Culture ([string]$loSite.culture) -EditionCode $activeEdCodeWiz -DefaultLcid ([int]$loSite.lcid)
                } else {
                    [int]$loSite.lcid
                }
                $lblTextSite = "$effLcidSite - $($loSite.nativeName) ($($loSite.culture))"
                $siteLangsList.Add(@{ Lcid = $effLcidSite; Culture = [string]$loSite.culture; Label = $lblTextSite })
            }
        }
    }
    if ($siteLangsList.Count -eq 0) {
        $siteLangsList.Add(@{ Lcid = 1033; Culture = "en-US"; Label = "1033 - English (en-US)" })
        $siteLangsList.Add(@{ Lcid = 1045; Culture = "pl-PL"; Label = "1045 - Polski (pl-PL)" })
        $siteLangsList.Add(@{ Lcid = 1031; Culture = "de-DE"; Label = "1031 - Deutsch (de-DE)" })
        $siteLangsList.Add(@{ Lcid = 1029; Culture = "cs-CZ"; Label = "1029 - Cestina (cs-CZ)" })
        $siteLangsList.Add(@{ Lcid = 1036; Culture = "fr-FR"; Label = "1036 - Francais (fr-FR)" })
    }
    $siteLangs = $siteLangsList.ToArray()
    # Default site collection language matches the language selected in sp-installer ($script:CurrentWizardLang), falling back to BaseSpLanguage -> en-US
    $prefSiteLangCult = if (-not [string]::IsNullOrWhiteSpace($script:CurrentWizardLang)) { $script:CurrentWizardLang.Trim() } else { "" }
    $baseSpFallbackCult = ""
    if ($savedSettingsWiz -and $savedSettingsWiz.PSObject.Properties['BaseSpLanguage'] -and -not [string]::IsNullOrWhiteSpace([string]$savedSettingsWiz.BaseSpLanguage)) {
        $baseSpFallbackCult = ([string]$savedSettingsWiz.BaseSpLanguage).Trim()
    }
    if ([string]::IsNullOrWhiteSpace($baseSpFallbackCult)) {
        $baseLangWizFile = Join-Path $stateDir "base_sp_language.txt"
        if (Test-Path -LiteralPath $baseLangWizFile) {
            try { $baseSpFallbackCult = ([System.IO.File]::ReadAllText($baseLangWizFile, [System.Text.Encoding]::UTF8)).Trim() } catch {}
        }
    }
    $cmbSiteLang = New-Object System.Windows.Forms.ComboBox; $cmbSiteLang.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $cmbSiteLang.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $selSiteLangIdx = -1
    $baseSiteLangIdx = -1
    $enSiteLangIdx = 0
    for ($sli = 0; $sli -lt $siteLangs.Count; $sli++) {
        $null = $cmbSiteLang.Items.Add($siteLangs[$sli].Label)
        if ($siteLangs[$sli].Culture -ieq "en-US" -or $siteLangs[$sli].Lcid -eq 1033) { $enSiteLangIdx = $sli }
        if ((-not [string]::IsNullOrWhiteSpace($baseSpFallbackCult)) -and ($siteLangs[$sli].Culture -ieq $baseSpFallbackCult)) { $baseSiteLangIdx = $sli }
        if ((-not [string]::IsNullOrWhiteSpace($prefSiteLangCult)) -and ($siteLangs[$sli].Culture -ieq $prefSiteLangCult)) { $selSiteLangIdx = $sli }
    }
    if ($selSiteLangIdx -lt 0) {
        $selSiteLangIdx = if ($baseSiteLangIdx -ge 0) { $baseSiteLangIdx } else { $enSiteLangIdx }
    }
    $script:SiteLangUserEdited = $false
    $script:SuppressSiteLangTrack = $true
    $cmbSiteLang.SelectedIndex = $selSiteLangIdx
    $script:SuppressSiteLangTrack = $false
    $cmbSiteLang.add_SelectedIndexChanged({ if (-not $script:SuppressSiteLangTrack) { $script:SiteLangUserEdited = $true } })
    $cmbSiteLang.Location = New-Object System.Drawing.Point(376, 152); $cmbSiteLang.Size = New-Object System.Drawing.Size(212, 22)
    $grpWebApp.Controls.Add($cmbSiteLang)

    $lblWaNote = New-Object System.Windows.Forms.Label
    $lblWaNote.Font = New-Object System.Drawing.Font("Segoe UI", 7.8)
    $lblWaNote.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblWaNote.AutoEllipsis = $true
    $lblWaNote.Location = New-Object System.Drawing.Point(14, 178)
    $lblWaNote.Size = New-Object System.Drawing.Size(574, 18)
    $grpWebApp.Controls.Add($lblWaNote)
    $tabConfig.Controls.Add($grpWebApp)

    $chkCreateWebApp.add_CheckedChanged({
        $enW = $chkCreateWebApp.Checked
        foreach ($ctrl in @($txtWaName, $txtWaPort, $chkWaHttps, $txtWaHost, $cmbWaAuth, $txtWaDb, $txtSiteTitle, $txtSiteAdmin1, $txtSiteAdmin2, $cmbSiteTpl, $cmbSiteLang)) {
            $ctrl.Enabled = $enW
        }
    })

    # Bottom Stage-2 Action Bar on Tab 1
    $chkRunFarmAfterPsConfig = New-Object System.Windows.Forms.CheckBox
    $chkRunFarmAfterPsConfig.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $chkRunFarmAfterPsConfig.Checked = ((-not $isExistingFarm) -and ($InstallMode -ne "2"))
    $chkRunFarmAfterPsConfig.Location = New-Object System.Drawing.Point(14, 577)
    $chkRunFarmAfterPsConfig.Size = New-Object System.Drawing.Size(560, 22)
    $tabConfig.Controls.Add($chkRunFarmAfterPsConfig)

    $btnPreviewFarmPs = New-Object System.Windows.Forms.Button
    $btnPreviewFarmPs.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $btnPreviewFarmPs.Location = New-Object System.Drawing.Point(790, 572)
    $btnPreviewFarmPs.Size = New-Object System.Drawing.Size(164, 32)
    $btnPreviewFarmPs.BackColor = [System.Drawing.Color]::White
    $btnPreviewFarmPs.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnPreviewFarmPs.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnPreviewFarmPs.Cursor = [System.Windows.Forms.Cursors]::Hand
    $tabConfig.Controls.Add($btnPreviewFarmPs)

    $btnRunFarmCfgNow = New-Object System.Windows.Forms.Button
    $btnRunFarmCfgNow.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnRunFarmCfgNow.Location = New-Object System.Drawing.Point(962, 572)
    $btnRunFarmCfgNow.Size = New-Object System.Drawing.Size(242, 32)
    $btnRunFarmCfgNow.BackColor = [System.Drawing.Color]::FromArgb(16, 185, 129)
    $btnRunFarmCfgNow.ForeColor = [System.Drawing.Color]::White
    $btnRunFarmCfgNow.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnRunFarmCfgNow.FlatAppearance.BorderSize = 0
    $btnRunFarmCfgNow.Cursor = [System.Windows.Forms.Cursors]::Hand
    $tabConfig.Controls.Add($btnRunFarmCfgNow)

    # Smart unified Prefix synchronization:
    # - SQL DBs (Config, AdminContent, Service Apps, WSS_Content_Root): '-' normalized to '_' (SP- -> SP_Config)
    # - AD Accounts (Farm, AppPool, Services, Search, Crawl): automatically lowercased (SP- -> DOMAIN\sp-apppool)
    # - SharePoint AD OU (Mode 3): leading OU=<prefix> (SP- -> OU=SP,OU=SharePoint,OU=ServiceAccounts)
    # - Web App Name & Root Site Title: raw prefix (SP- -> SP-SharePoint / SP-SharePoint Intranet)
    $SwapDbPrefixValue = {
        param([string]$CurrentVal, [string]$OldPrefix, [string]$NewPrefix, [string]$DefaultNoPrefix, [string]$DefaultWithPrefixSuffix)
        $cur = if ($null -ne $CurrentVal) { $CurrentVal.Trim() } else { "" }
        $oldAuto = if ([string]::IsNullOrEmpty($OldPrefix)) { $DefaultNoPrefix } else { "$OldPrefix$DefaultWithPrefixSuffix" }
        $newAuto = if ([string]::IsNullOrEmpty($NewPrefix)) { $DefaultNoPrefix } else { "$NewPrefix$DefaultWithPrefixSuffix" }
        if ([string]::IsNullOrEmpty($cur) -or ($cur -ieq $oldAuto)) {
            return $newAuto
        }
        if (-not [string]::IsNullOrEmpty($OldPrefix) -and $cur.StartsWith($OldPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
            return "$NewPrefix$($cur.Substring($OldPrefix.Length))"
        }
        if ([string]::IsNullOrEmpty($OldPrefix) -and (-not [string]::IsNullOrEmpty($NewPrefix))) {
            return "$NewPrefix$cur"
        }
        return $cur
    }

    $SwapAccountPrefixValue = {
        param([string]$CurrentVal, [string]$OldAcctPrefix, [string]$NewAcctPrefix, [string]$RoleSuffix)
        $cur = if ($null -ne $CurrentVal) { $CurrentVal.Trim() } else { "" }
        if ([string]::IsNullOrEmpty($cur) -or ($cur -match '(?i)^NT AUTHORITY\\')) { return $cur }
        $domPart = ""
        $userPart = $cur
        if ($cur -match '^([^\\]+)\\(.+)$') {
            $domPart  = $matches[1] + "\"
            $userPart = $matches[2]
        }
        $oldAutoUser = "$OldAcctPrefix$RoleSuffix"
        $newAutoUser = "$NewAcctPrefix$RoleSuffix"
        if (($userPart -ieq $oldAutoUser) -or ($userPart -ieq "sp-$RoleSuffix") -or ($RoleSuffix -eq "installer" -and ($userPart -ieq "sp-install" -or $userPart -ieq "${OldAcctPrefix}install"))) {
            return "$domPart$newAutoUser"
        }
        if (-not [string]::IsNullOrEmpty($OldAcctPrefix) -and $userPart.StartsWith($OldAcctPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
            return "$domPart$NewAcctPrefix$($userPart.Substring($OldAcctPrefix.Length))"
        }
        return $cur
    }

    $SwapSpOuPrefixValue = {
        param([string]$CurrentOu, [string]$OldRawPrefix, [string]$NewRawPrefix)
        $cur = if ($null -ne $CurrentOu) { $CurrentOu.Trim() } else { "" }
        $oldTag = & $GetOuTagFromPrefix $OldRawPrefix
        $newTag = & $GetOuTagFromPrefix $NewRawPrefix
        if ($oldTag -ceq $newTag) { return $cur }
        $baseSpOu = "OU=SharePoint,OU=ServiceAccounts"
        $oldAutoOu = if ([string]::IsNullOrWhiteSpace($oldTag)) { $baseSpOu } else { "OU=$oldTag,$baseSpOu" }
        $newAutoOu = if ([string]::IsNullOrWhiteSpace($newTag)) { $baseSpOu } else { "OU=$newTag,$baseSpOu" }
        if ([string]::IsNullOrWhiteSpace($cur) -or ($cur -ieq $oldAutoOu)) {
            return $newAutoOu
        }
        if (-not [string]::IsNullOrWhiteSpace($oldTag) -and $cur.StartsWith("OU=$oldTag,", [System.StringComparison]::OrdinalIgnoreCase)) {
            $restOu = $cur.Substring(("OU=$oldTag,").Length)
            return $(if ([string]::IsNullOrWhiteSpace($newTag)) { $restOu } else { "OU=$newTag,$restOu" })
        }
        if ([string]::IsNullOrWhiteSpace($oldTag) -and (-not [string]::IsNullOrWhiteSpace($newTag)) -and ($cur -ieq $baseSpOu)) {
            return $newAutoOu
        }
        return $cur
    }

    $UpdateSvcDbPrefixLabels = {
        $pRaw = if ($txtDbPrefix) { $txtDbPrefix.Text.Trim() } else { $(if ($InstallMode -eq "2") { "" } else { "SP-" }) }
        $pSql = ($pRaw -replace '-', '_')
        $pEff = $pSql
        $chkSvcState.Text   = "State Service (${pEff}StateService)"
        $chkSvcUsage.Text   = "Usage & Health (${pEff}UsageAndHealth)"
        $chkSvcMeta.Text    = "Managed Metadata (${pEff}ManagedMetadata)"
        $chkSvcSecure.Text  = "Secure Store (${pEff}SecureStore)"
        $chkSvcBdc.Text     = "BDC (${pEff}BDC)"
        $chkSvcUps.Text     = "User Profile (${pEff}Profile/Sync/Social)"
        $chkSvcAppMgmt.Text = "App Mgmt & Sub. (${pEff}AppManagement / Sub)"
        $chkSvcSearch.Text  = if ($isFoundationEd -and $hiveShort -eq "14") { "Foundation Search (${pEff}Search)" } else { "Search Service (${pEff}Search)" }
    }

    $ApplyDbPrefixToAllDbs = {
        if ($script:SuppressDbPrefixSync) { return }
        $newRaw = if ($txtDbPrefix) { $txtDbPrefix.Text.Trim() } else { "" }
        $oldRaw = [string]$script:LastAutoDbPrefix
        $oldSqlP  = ($oldRaw -replace '-', '_')
        $newSqlP  = ($newRaw -replace '-', '_')
        $oldAcctP = if ([string]::IsNullOrEmpty($oldRaw)) { "sp-" } else { $oldRaw.ToLowerInvariant() }
        $newAcctP = if ([string]::IsNullOrEmpty($newRaw)) { "sp-" } else { $newRaw.ToLowerInvariant() }
        $script:SuppressDbPrefixSync = $true
        try {
            $isCreateOp = (-not $isExistingFarm) -and $rbNewFarm.Checked -and ($InstallMode -ne "2")
            if ($isCreateOp -or ($InstallMode -eq "2")) {
                $txtDb.Text      = & $SwapDbPrefixValue $txtDb.Text $oldSqlP $newSqlP "SharePoint_Config" "Config"
                $txtAdminDb.Text = & $SwapDbPrefixValue $txtAdminDb.Text $oldSqlP $newSqlP "SharePoint_AdminContent" "AdminContent"
            }
            $txtWaDb.Text       = & $SwapDbPrefixValue $txtWaDb.Text $oldSqlP $newSqlP "WSS_Content_Root" "WSS_Content_Root"
            $txtSvcAppPool.Text = & $SwapDbPrefixValue $txtSvcAppPool.Text $oldRaw $newRaw "SharePoint Web Services Default" "SharePoint Web Services Default"
            $txtWaName.Text     = & $SwapDbPrefixValue $txtWaName.Text $oldRaw $newRaw "SharePoint" "SharePoint"
            $txtSiteTitle.Text  = & $SwapDbPrefixValue $txtSiteTitle.Text $oldRaw $newRaw "SharePoint Intranet" "SharePoint Intranet"
            if ($InstallMode -ne "2") {
                if ($InstallMode -eq "3") {
                    $txtMaInstall.Text  = & $SwapAccountPrefixValue $txtMaInstall.Text $oldAcctP $newAcctP "installer"
                    if ($txtAdSpOu) { $txtAdSpOu.Text = & $SwapSpOuPrefixValue $txtAdSpOu.Text $oldRaw $newRaw }
                }
                $txtUser.Text       = & $SwapAccountPrefixValue $txtUser.Text $oldAcctP $newAcctP "farm"
                $txtMaAppPool.Text  = & $SwapAccountPrefixValue $txtMaAppPool.Text $oldAcctP $newAcctP "apppool"
                $txtMaServices.Text = & $SwapAccountPrefixValue $txtMaServices.Text $oldAcctP $newAcctP "services"
                $txtMaSearch.Text   = & $SwapAccountPrefixValue $txtMaSearch.Text $oldAcctP $newAcctP "search"
                $txtMaCrawl.Text    = & $SwapAccountPrefixValue $txtMaCrawl.Text $oldAcctP $newAcctP "crawl"
            }
            $script:LastAutoDbPrefix = $newRaw
            & $UpdateSvcDbPrefixLabels
        } finally {
            $script:SuppressDbPrefixSync = $false
        }
        if ($RefreshPreview) { & $RefreshPreview }
    }
    $txtDbPrefix.add_TextChanged({ & $ApplyDbPrefixToAllDbs })
    & $UpdateSvcDbPrefixLabels

    $script:SyncingCommonPassword = $false
    $MirrorCommonPasswordToAccounts = {
        if (-not $chkSinglePassword.Checked -or $script:SyncingCommonPassword) { return }
        $script:SyncingCommonPassword = $true
        try {
            $cp = $txtCommonPass.Text
            $mirrorTargets = if ($InstallMode -eq "3") {
                @($txtPass, $txtPassInstall, $txtPassAppPool, $txtPassServices, $txtPassSearch, $txtPassCrawl)
            } else {
                @($txtPass, $txtPassAppPool, $txtPassServices, $txtPassSearch, $txtPassCrawl)
            }
            foreach ($pwCtrlM in $mirrorTargets) {
                if ($pwCtrlM -and ($pwCtrlM.Text -cne $cp)) { $pwCtrlM.Text = $cp }
            }
        } finally { $script:SyncingCommonPassword = $false }
    }

    $SyncMaPasswordLayout = {
        $opNowPw = if ($GetSelectedFarmOp) { & $GetSelectedFarmOp } else { if ($InstallMode -eq "2") { "Standalone" } else { "Create" } }
        $isStndPw = ($InstallMode -eq "2") -or ($opNowPw -eq "Standalone")
        $canEditFarmPw = ($opNowPw -in @("Create", "Connect"))
        $useSingle = ([bool]$chkSinglePassword.Checked) -and (-not $isStndPw)
        $chkSinglePassword.Enabled = (-not $isStndPw)
        $txtCommonPass.Enabled = $useSingle
        if ($useSingle) {
            if ([string]::IsNullOrEmpty($txtCommonPass.Text) -and (-not [string]::IsNullOrEmpty($txtPass.Text))) {
                $script:SyncingCommonPassword = $true
                try { $txtCommonPass.Text = $txtPass.Text } finally { $script:SyncingCommonPassword = $false }
            }
            & $MirrorCommonPasswordToAccounts
        }
        $txtPass.Enabled = ((-not $isStndPw) -and (-not $useSingle) -and $canEditFarmPw)
        $txtPassInstall.Enabled = (($InstallMode -eq "3") -and (-not $useSingle))
        if ($InstallMode -ne "3") { $txtPassInstall.Text = "" }
        foreach ($pwCtrl in @($txtPassAppPool, $txtPassServices, $txtPassSearch, $txtPassCrawl)) {
            $pwCtrl.Enabled = ((-not $isStndPw) -and (-not $useSingle))
        }
        $lblHintPass.Text = if ($isStndPw) {
            & $WStr "WizardHintStandalone" "NT AUTHORITY\NetworkService (Stand-alone mode does not require AD account passwords or Farm Passphrase)" "NT AUTHORITY\NetworkService (tryb Stand-alone nie wymaga hase$([char]0x0142) kont AD ani Passphrase farmy)"
        } elseif ($useSingle) {
            & $WStr "WizardHintSinglePassMode" "Single-password mode active: the common password applies to ALL accounts (including Farm Account). Passphrase: min. 8 chars, 3/4 classes." "Tryb jednego has$([char]0x0142)a: wsp$([char]0x00F3)lne has$([char]0x0142)o dotyczy WSZYSTKICH kont (w tym konta farmy). Passphrase: min. 8 zn., 3 z 4 klas."
        } else {
            & $WStr "WizardHintIndividualPassMode" "Individual passwords mode (default): enter each account's password above, or check 'Single password for all accounts'. Passphrase: min. 8 chars, 3/4 classes." "Tryb indywidualnych hase$([char]0x0142) (domy$([char]0x015B)lny): wpisz has$([char]0x0142)o dla ka$([char]0x017C)dego konta osobno lub zaznacz 'Jedno has$([char]0x0142)o dla wszystkich kont'. Passphrase: min. 8 zn., 3 z 4 klas."
        }
    }
    $chkSinglePassword.add_CheckedChanged({ & $SyncMaPasswordLayout })
    $txtCommonPass.add_TextChanged({ & $MirrorCommonPasswordToAccounts })

    # Disabled-control tooltip support for common/individual password boxes inside Section 3 ($grpCreds)
    $script:MaDisabledTipMap = @{}
    $script:LastMaDisabledTipCtrl = $null
    $grpCreds.add_MouseMove({
        param($srcObj, $eArgs)
        $child = $grpCreds.GetChildAtPoint($eArgs.Location)
        if ($null -ne $child -and (-not $child.Enabled) -and $script:MaDisabledTipMap.ContainsKey($child)) {
            if ($script:LastMaDisabledTipCtrl -ne $child) {
                $script:LastMaDisabledTipCtrl = $child
                $toolTip.Show([string]$script:MaDisabledTipMap[$child], $grpCreds, ($eArgs.X + 12), ($eArgs.Y + 18), 20000)
            }
        } else {
            if ($null -ne $script:LastMaDisabledTipCtrl) {
                $script:LastMaDisabledTipCtrl = $null
                $toolTip.Hide($grpCreds)
            }
        }
    })
    $grpCreds.add_MouseLeave({
        if ($null -ne $script:LastMaDisabledTipCtrl) {
            $script:LastMaDisabledTipCtrl = $null
            $toolTip.Hide($grpCreds)
        }
    })

    # Responsive multi-column layout for Tab 1 (fits on one desktop screen without vertical scrolling)
    $LayoutTab1Columns = {
        $availW = [Math]::Max(980, $tabConfig.ClientSize.Width - 24)
        $gapX   = 10
        $leftW  = [int][Math]::Floor(($availW - $gapX) / 2)
        $rightX = 12 + $leftW + $gapX
        $rightW = $availW - $leftW - $gapX

        # Band 0: Operation Type
        $grpFarmType.SetBounds(12, 6, $availW, 56)
        $halfOpW = [int][Math]::Floor(($availW - 36) / 2)
        $rbNewFarm.SetBounds(14, 16, $halfOpW, 20)
        $rbJoinFarm.SetBounds(22 + $halfOpW, 16, ($availW - $halfOpW - 34), 20)
        $rbUpgradeFarm.SetBounds(14, 16, $halfOpW, 20)
        $rbDisconnectFarm.SetBounds(22 + $halfOpW, 16, ($availW - $halfOpW - 34), 20)
        $lblFarmStateInfo.SetBounds(14, 37, ($availW - 28), 16)

        # Row 1 Left: SQL Server & Prefix
        $grpDb.SetBounds(12, 66, $leftW, 130)
        $dbInW = $grpDb.ClientSize.Width
        $btnTestPreflight.SetBounds($dbInW - 106, 17, 94, 24)
        $btnCliConfig.SetBounds($btnTestPreflight.Left - 82, 17, 78, 24)
        $txtServer.SetBounds(124, 18, [Math]::Max(110, $btnCliConfig.Left - 130), 22)
        $txtDbPrefix.SetBounds(124, 46, 86, 22)
        $lblDb.SetBounds(218, 49, 108, 20)
        $txtDb.SetBounds(328, 46, [Math]::Max(100, $dbInW - 340), 22)
        $txtAdminDb.SetBounds(124, 74, [Math]::Max(140, $dbInW - 136), 22)
        $lblDbPrefixHint.SetBounds(14, 103, [Math]::Max(180, $dbInW - 28), 18)

        # Row 1 Right: Server Role, CA & Data
        $grpOpts.SetBounds($rightX, 66, $rightW, 130)
        $optInW = $grpOpts.ClientSize.Width
        $cmbServerRole.SetBounds(114, 18, 198, 22)
        $chkHostCa.SetBounds(318, 20, [Math]::Max(110, $optInW - 330), 20)
        $cmbAuth.SetBounds(114, 46, 152, 22)
        $lblPort.SetBounds(272, 49, 54, 20)
        $btnRandPort.SetBounds($optInW - 96, 45, 84, 24)
        $txtPort.SetBounds(328, 46, [Math]::Max(48, $btnRandPort.Left - 334), 22)
        $btnResetData.SetBounds($optInW - 76, 73, 64, 24)
        $btnOpenData.SetBounds($btnResetData.Left - 66, 73, 62, 24)
        $btnBrowseData.SetBounds($btnOpenData.Left - 36, 73, 32, 24)
        $txtData.SetBounds(114, 74, [Math]::Max(110, $btnBrowseData.Left - 120), 22)
        $btnLoadJson.SetBounds($optInW - 114, 100, 102, 24)
        $chkSkipHelp.SetBounds(14, 102, 214, 20)
        $chkSaveJson.SetBounds(232, 102, [Math]::Max(90, $btnLoadJson.Left - 238), 20)

        # Row 2 Full-Width: Unified Accounts (all 6 grouped together) + Single Password Toggle + Farm Passphrase
        $grpCreds.SetBounds(12, 200, $availW, 178)
        $crInW = $grpCreds.ClientSize.Width
        $midX = [int][Math]::Floor($crInW / 2)
        $leftEnd = $midX - 10
        $rightStart = $midX + 10

        $lW = $leftEnd - 14
        $lLblW = 118
        $lAcctW = [Math]::Max(135, [int][Math]::Floor(($lW - $lLblW - 54) * 0.54))
        $lPwdLblX = 14 + $lLblW + $lAcctW + 8
        $lPwdTxtX = $lPwdLblX + 44
        $lPwdTxtW = [Math]::Max(86, $leftEnd - $lPwdTxtX)

        $lblUser.SetBounds(14, 21, $lLblW, 20)
        $txtUser.SetBounds(14 + $lLblW, 18, $lAcctW, 22)
        $lblPass.SetBounds($lPwdLblX, 21, 42, 20)
        $txtPass.SetBounds($lPwdTxtX, 18, $lPwdTxtW, 22)

        $lblMaInstall.SetBounds(14, 47, $lLblW, 20)
        $txtMaInstall.SetBounds(14 + $lLblW, 44, $lAcctW, 22)
        $lblPassInstall.SetBounds($lPwdLblX, 47, 42, 20)
        $txtPassInstall.SetBounds($lPwdTxtX, 44, $lPwdTxtW, 22)

        $lblMaCrawl.SetBounds(14, 73, $lLblW, 20)
        $txtMaCrawl.SetBounds(14 + $lLblW, 70, $lAcctW, 22)
        $lblPassCrawl.SetBounds($lPwdLblX, 73, 42, 20)
        $txtPassCrawl.SetBounds($lPwdTxtX, 70, $lPwdTxtW, 22)

        $pnlCredsSep.SetBounds($midX - 1, 18, 1, 74)

        $rW = $crInW - $rightStart - 12
        $maLblW = 122
        $maAcctW = [Math]::Max(135, [int][Math]::Floor(($rW - $maLblW - 54) * 0.54))
        $maPwdLblX = $rightStart + $maLblW + $maAcctW + 8
        $maPwdTxtX = $maPwdLblX + 44
        $maPwdTxtW = [Math]::Max(86, ($crInW - 12) - $maPwdTxtX)

        $chkRegAppPool.SetBounds($rightStart, 19, $maLblW, 21)
        $txtMaAppPool.SetBounds($rightStart + $maLblW, 18, $maAcctW, 22)
        $lblPassAppPool.SetBounds($maPwdLblX, 21, 42, 20)
        $txtPassAppPool.SetBounds($maPwdTxtX, 18, $maPwdTxtW, 22)

        $chkRegServices.SetBounds($rightStart, 45, $maLblW, 21)
        $txtMaServices.SetBounds($rightStart + $maLblW, 44, $maAcctW, 22)
        $lblPassServices.SetBounds($maPwdLblX, 47, 42, 20)
        $txtPassServices.SetBounds($maPwdTxtX, 44, $maPwdTxtW, 22)

        $chkRegSearch.SetBounds($rightStart, 71, $maLblW, 21)
        $txtMaSearch.SetBounds($rightStart + $maLblW, 70, $maAcctW, 22)
        $lblPassSearch.SetBounds($maPwdLblX, 73, 42, 20)
        $txtPassSearch.SetBounds($maPwdTxtX, 70, $maPwdTxtW, 22)

        # Horizontal divider + Row 4 (Single Password Toggle, Show Passwords, Register Farm MA)
        $pnlCredsHorizSep.SetBounds(14, 98, ($crInW - 28), 1)
        $spChkW = 266
        $chkSinglePassword.SetBounds(14, 105, $spChkW, 21)
        $txtCommonPass.SetBounds(14 + $spChkW + 4, 104, [Math]::Max(140, $leftEnd - (14 + $spChkW + 4)), 22)
        $chkShowPass.SetBounds($rightStart, 105, 134, 21)
        $chkRegFarm.SetBounds($rightStart + 142, 105, [Math]::Max(180, ($crInW - 12) - ($rightStart + 142)), 21)

        # Row 5: Farm Passphrase + Confirm Passphrase
        $lblPassphrase.SetBounds(14, 134, $lLblW, 20)
        $txtPassphrase.SetBounds(14 + $lLblW, 131, $lAcctW, 22)
        $lblPhraseStatus.SetBounds($txtPassphrase.Right + 8, 134, [Math]::Max(90, $leftEnd - ($txtPassphrase.Right + 8)), 20)

        $lblPassphraseConfirm.SetBounds($rightStart, 134, $maLblW, 20)
        $txtPassphraseConfirm.SetBounds($rightStart + $maLblW, 131, $maAcctW, 22)
        $lblPhraseMatch.SetBounds($txtPassphraseConfirm.Right + 8, 134, [Math]::Max(90, ($crInW - 12) - ($txtPassphraseConfirm.Right + 8)), 20)

        # Row 6: Hint line
        $lblHintPass.SetBounds(14, 157, ($crInW - 28), 18)

        # Row 2b Full-Width (Mode 3 Single-Server Farm ONLY): Active Directory, OU, DC Promotion & SQL Accounts / gMSA
        $rowSvcY = $grpCreds.Bottom + 4
        if ($grpAdSql -and $grpAdSql.Visible) {
            $adH = 124
            $grpAdSql.SetBounds(12, $rowSvcY, $availW, $adH)
            $adInW = $grpAdSql.ClientSize.Width
            $adMid = [int][Math]::Floor($adInW / 2)
            $adLEnd = $adMid - 10
            $adRStart = $adMid + 10
            $adLW1 = 98
            $adTW1 = [Math]::Max(120, [int][Math]::Floor(($adLEnd - $adLW1 - 80) * 0.52))
            $adL2X = 14 + $adLW1 + $adTW1 + 8
            $adLW2 = 62
            $adT2X = $adL2X + $adLW2 + 4
            $adTW2 = [Math]::Max(100, $adLEnd - $adT2X)

            $lblAdDomFqdn.SetBounds(14, 21, $adLW1, 20)
            $txtAdDomFqdn.SetBounds(14 + $adLW1, 18, $adTW1, 22)
            $lblAdDomNetBios.SetBounds($adL2X, 21, $adLW2, 20)
            $txtAdDomNetBios.SetBounds($adT2X, 18, $adTW2, 22)

            $lblAdSpOu.SetBounds(14, 49, $adLW1, 20)
            $txtAdSpOu.SetBounds(14 + $adLW1, 46, $adTW1, 22)
            $lblAdSqlOu.SetBounds($adL2X, 49, $adLW2, 20)
            $txtAdSqlOu.SetBounds($adT2X, 46, $adTW2, 22)

            if ($InstallMode -eq "3") {
                $dsrmLblW = 84
                $dsrmTxtW = [Math]::Max(100, [int][Math]::Floor(($adLEnd - 14) * 0.27))
                $dsrmTxtX = $adLEnd - $dsrmTxtW
                $dsrmLblX = $dsrmTxtX - $dsrmLblW - 4
                $chkAdPromoteDc.SetBounds(14, 74, [Math]::Max(180, $dsrmLblX - 20), 20)
                $lblAdSafePass.SetBounds($dsrmLblX, 76, $dsrmLblW, 20)
                $txtAdSafePass.SetBounds($dsrmTxtX, 73, $dsrmTxtW, 22)
                $chkAdRelaxPwd.SetBounds(14, 98, [Math]::Max(220, $adLEnd - 14), 20)
            }

            $pnlAdSqlSep.SetBounds($adMid - 1, 18, 1, ($adH - 26))

            $adRW = $adInW - $adRStart - 12
            $sqLW1 = 76
            $sqTW1 = [Math]::Max(110, [int][Math]::Floor(($adRW - $sqLW1 - 80) * 0.50))
            $sqL2X = $adRStart + $sqLW1 + $sqTW1 + 8
            $sqLW2 = 72
            $sqT2X = $sqL2X + $sqLW2 + 4
            $sqTW2 = [Math]::Max(100, ($adInW - 12) - $sqT2X)

            $lblSqlEngine.SetBounds($adRStart, 21, $sqLW1, 20)
            $txtSqlEngine.SetBounds($adRStart + $sqLW1, 18, $sqTW1, 22)
            $lblSqlAgent.SetBounds($sqL2X, 21, $sqLW2, 20)
            $txtSqlAgent.SetBounds($sqT2X, 18, $sqTW2, 22)

            $authCmbW = 128
            $authLblW = 68
            $authCmbX = ($adInW - 12) - $authCmbW
            $authLblX = $authCmbX - $authLblW - 4
            $chkSqlUseGmsa.SetBounds($adRStart, 47, [Math]::Max(180, $authLblX - $adRStart - 6), 20)
            $lblSqlAuthMode.SetBounds($authLblX, 49, $authLblW, 20)
            $cmbSqlAuthMode.SetBounds($authCmbX, 46, $authCmbW, 22)

            $adBtnGap = 8
            $adBtnW = [int][Math]::Floor(($adRW - $adBtnGap) / 2)
            $adBtnY = if ($InstallMode -eq "3") { 82 } else { 73 }
            $btnAdVerify.SetBounds($adRStart, $adBtnY, $adBtnW, 26)
            $btnAdProvision.SetBounds($adRStart + $adBtnW + $adBtnGap, $adBtnY, ($adRW - $adBtnW - $adBtnGap), 26)

            $rowSvcY = $grpAdSql.Bottom + 4
        }

        # Row 3 Left: Service Applications
        $grpSvcApps.SetBounds(12, $rowSvcY, $leftW, 198)
        $svcInW = $grpSvcApps.ClientSize.Width
        $txtSvcAppPool.SetBounds(142, 18, [Math]::Max(120, $svcInW - 154), 22)
        $svcColW = [int][Math]::Floor(($svcInW - 30) / 2)
        $svcCol2X = 18 + $svcColW
        $svcCol2W = $svcInW - $svcCol2X - 10
        $chkSvcState.SetBounds(14, 48, $svcColW, 21)
        $chkSvcUsage.SetBounds($svcCol2X, 48, $svcCol2W, 21)
        $chkSvcMeta.SetBounds(14, 74, $svcColW, 21)
        $chkSvcSecure.SetBounds($svcCol2X, 74, $svcCol2W, 21)
        $chkSvcBdc.SetBounds(14, 100, $svcColW, 21)
        $chkSvcUps.SetBounds($svcCol2X, 100, $svcCol2W, 21)
        $chkSvcAppMgmt.SetBounds(14, 126, $svcColW, 21)
        $chkSvcSearch.SetBounds($svcCol2X, 126, $svcCol2W, 21)
        $advBtnW = 216
        $btnAdvFarmOpts.SetBounds(($svcInW - $advBtnW - 12), 158, $advBtnW, 26)
        $leftStripW = [Math]::Max(150, $btnAdvFarmOpts.Left - 20)
        $chkSkipDistCache.SetBounds(14, 159, $leftStripW, 24)
        $lblSvcAppsNote.SetBounds(14, 155, $leftStripW, 34)

        # Row 3 Right: First Web Application & Root Site Collection
        $grpWebApp.SetBounds($rightX, $rowSvcY, $rightW, 198)
        $waInW = $grpWebApp.ClientSize.Width
        $chkCreateWebApp.SetBounds(14, 18, [Math]::Max(180, $waInW - 28), 21)
        $waL1X = 14; $waL1W = 104
        $waT1X = 120; $waT1W = [Math]::Max(120, [int][Math]::Floor(($waInW - 186) * 0.45))
        $waL2X = $waT1X + $waT1W + 10; $waL2W = 56
        $waT2X = $waL2X + $waL2W + 4; $waT2W = [Math]::Max(105, ($waInW - 12) - $waT2X)

        $lblWaName.SetBounds($waL1X, 47, $waL1W, 20)
        $txtWaName.SetBounds($waT1X, 44, $waT1W, 22)
        $lblWaPort.SetBounds($waL2X, 47, 36, 20)
        $txtWaPort.SetBounds($waL2X + 38, 44, 54, 22)
        $chkWaHttps.SetBounds($waL2X + 98, 45, [Math]::Max(86, ($waInW - 12) - ($waL2X + 98)), 21)

        $lblWaHost.SetBounds($waL1X, 74, $waL1W, 20)
        $txtWaHost.SetBounds($waT1X, 71, $waT1W, 22)
        $lblWaAuth.SetBounds($waL2X, 74, $waL2W, 20)
        $cmbWaAuth.SetBounds($waT2X, 71, $waT2W, 22)

        $lblWaDb.SetBounds($waL1X, 101, $waL1W, 20)
        $txtWaDb.SetBounds($waT1X, 98, $waT1W, 22)
        $lblSiteTitle.SetBounds($waL2X, 101, $waL2W, 20)
        $txtSiteTitle.SetBounds($waT2X, 98, $waT2W, 22)

        $lblSiteAdmin1.SetBounds($waL1X, 128, $waL1W, 20)
        $txtSiteAdmin1.SetBounds($waT1X, 125, $waT1W, 22)
        $lblSiteAdmin2.SetBounds($waL2X, 128, $waL2W, 20)
        $txtSiteAdmin2.SetBounds($waT2X, 125, $waT2W, 22)

        $lblSiteTpl.SetBounds($waL1X, 155, $waL1W, 20)
        $cmbSiteTpl.SetBounds($waT1X, 152, $waT1W, 22)
        $lblSiteLang.SetBounds($waL2X, 155, $waL2W, 20)
        $cmbSiteLang.SetBounds($waT2X, 152, $waT2W, 22)

        $lblWaNote.SetBounds(14, 176, [Math]::Max(180, $waInW - 28), 18)

        # Row 4: Stage-2 Action Bar
        $rowBarY = $grpSvcApps.Bottom + 6
        $btnRunFarmCfgNow.SetBounds(12 + $availW - 242, $rowBarY, 242, 32)
        $btnPreviewFarmPs.SetBounds($btnRunFarmCfgNow.Left - 172, $rowBarY, 164, 32)
        $chkRunFarmAfterPsConfig.SetBounds(14, ($rowBarY + 5), [Math]::Max(240, $btnPreviewFarmPs.Left - 22), 22)
    }
    $tabConfig.add_Resize($LayoutTab1Columns)

    # ==========================================================================
    # TAB 2: PRE-FLIGHT STATUS, PSCONFIG PREVIEW, LIVE EXECUTION & LOG ANALYZER
    # ==========================================================================
    # Card 1: Pre-Flight Status & Full-Width PSConfig Command Preview
    $grpPreview = New-Object System.Windows.Forms.GroupBox
    $grpPreview.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpPreview.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpPreview.Location = New-Object System.Drawing.Point(12, 6)
    $grpPreview.Size = New-Object System.Drawing.Size($grpW, 160)

    $lblDiagStatus = New-Object System.Windows.Forms.Label
    $lblDiagStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblDiagStatus.AutoEllipsis = $true
    $lblDiagStatus.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblDiagStatus.Location = New-Object System.Drawing.Point(14, 17)
    $lblDiagStatus.Size = New-Object System.Drawing.Size(($grpW - 264), 24)
    $grpPreview.Controls.Add($lblDiagStatus)

    $btnCopyCmd = New-Object System.Windows.Forms.Button
    $btnCopyCmd.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnCopyCmd.Location = New-Object System.Drawing.Point(($grpW - 242), 17)
    $btnCopyCmd.Size = New-Object System.Drawing.Size(104, 24)
    $btnCopyCmd.BackColor = [System.Drawing.Color]::White
    $btnCopyCmd.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCopyCmd.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnCopyCmd.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnCopyCmd.add_Click({
        try {
            if (-not [string]::IsNullOrWhiteSpace($txtCmdPreview.Text)) {
                [System.Windows.Forms.Clipboard]::SetText($txtCmdPreview.Text)
                $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                $lblDiagStatus.Text = & $WStr "WizardCopiedCli" "PSConfig commands copied to clipboard (passwords masked)." "Polecenia PSConfig skopiowane do schowka (has$([char]0x0142)a zamaskowane)."
            }
        } catch {}
    })
    $grpPreview.Controls.Add($btnCopyCmd)

    $btnOpenLogDir = New-Object System.Windows.Forms.Button
    $btnOpenLogDir.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnOpenLogDir.Text = "LOGS..."
    $btnOpenLogDir.Location = New-Object System.Drawing.Point(($grpW - 132), 17)
    $btnOpenLogDir.Size = New-Object System.Drawing.Size(118, 24)
    $btnOpenLogDir.BackColor = [System.Drawing.Color]::White
    $btnOpenLogDir.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOpenLogDir.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnOpenLogDir.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnOpenLogDir.add_Click({
        if (Test-Path -LiteralPath $psConfigLogDir -ErrorAction SilentlyContinue) {
            try { Start-Process "explorer.exe" -ArgumentList "`"$psConfigLogDir`"" } catch {}
        } else {
            $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9)
            $lblDiagStatus.Text = "LOGS: $psConfigLogDir (not created yet)"
        }
    })
    $grpPreview.Controls.Add($btnOpenLogDir)

    $txtCmdPreview = New-Object System.Windows.Forms.TextBox
    $txtCmdPreview.Multiline = $true; $txtCmdPreview.ReadOnly = $true; $txtCmdPreview.WordWrap = $false
    $txtCmdPreview.ScrollBars = [System.Windows.Forms.ScrollBars]::Both
    $txtCmdPreview.Font = New-Object System.Drawing.Font("Consolas", 8.5)
    $txtCmdPreview.BackColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $txtCmdPreview.ForeColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $txtCmdPreview.Location = New-Object System.Drawing.Point(14, 46)
    $txtCmdPreview.Size = New-Object System.Drawing.Size(($grpW - 28), 104)
    $grpPreview.Controls.Add($txtCmdPreview)
    $tabExec.Controls.Add($grpPreview)

    # Card 2: Live PSConfig / PowerShell / AD Execution Console
    $grpExecLive = New-Object System.Windows.Forms.GroupBox
    $grpExecLive.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpExecLive.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpExecLive.Location = New-Object System.Drawing.Point(12, 174)
    $grpExecLive.Size = New-Object System.Drawing.Size($grpW, 240)

    $btnExecRunNow = New-Object System.Windows.Forms.Button
    $btnExecRunNow.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnExecRunNow.Location = New-Object System.Drawing.Point(14, 20)
    $btnExecRunNow.Size = New-Object System.Drawing.Size(198, 28)
    $btnExecRunNow.BackColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
    $btnExecRunNow.ForeColor = [System.Drawing.Color]::White
    $btnExecRunNow.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnExecRunNow.FlatAppearance.BorderSize = 0
    $btnExecRunNow.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpExecLive.Controls.Add($btnExecRunNow)

    $btnExecStop = New-Object System.Windows.Forms.Button
    $btnExecStop.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnExecStop.Location = New-Object System.Drawing.Point(218, 20)
    $btnExecStop.Size = New-Object System.Drawing.Size(96, 28)
    $btnExecStop.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $btnExecStop.ForeColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnExecStop.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnExecStop.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $btnExecStop.Enabled = $false
    $btnExecStop.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnExecStop.add_Click({ $script:WizardCancelState.Requested = $true })
    $grpExecLive.Controls.Add($btnExecStop)

    $lblExecStatus = New-Object System.Windows.Forms.Label
    $lblExecStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $lblExecStatus.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
    $lblExecStatus.AutoEllipsis = $true
    $lblExecStatus.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblExecStatus.Location = New-Object System.Drawing.Point(324, 21)
    $lblExecStatus.Size = New-Object System.Drawing.Size(($grpW - 456), 26)
    $grpExecLive.Controls.Add($lblExecStatus)

    $btnClearExecLog = New-Object System.Windows.Forms.Button
    $btnClearExecLog.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnClearExecLog.Location = New-Object System.Drawing.Point(($grpW - 122), 20)
    $btnClearExecLog.Size = New-Object System.Drawing.Size(108, 28)
    $btnClearExecLog.BackColor = [System.Drawing.Color]::White
    $btnClearExecLog.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnClearExecLog.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnClearExecLog.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpExecLive.Controls.Add($btnClearExecLog)

    $pbExec = New-Object System.Windows.Forms.ProgressBar
    $pbExec.Location = New-Object System.Drawing.Point(14, 53)
    $pbExec.Size = New-Object System.Drawing.Size(($grpW - 28), 12)
    $pbExec.Minimum = 0; $pbExec.Maximum = 1000; $pbExec.Value = 0
    $grpExecLive.Controls.Add($pbExec)

    $rtbExecLog = New-Object System.Windows.Forms.RichTextBox
    $rtbExecLog.ReadOnly = $true
    $rtbExecLog.WordWrap = $false
    $rtbExecLog.ScrollBars = [System.Windows.Forms.RichTextBoxScrollBars]::Both
    $rtbExecLog.Font = New-Object System.Drawing.Font("Consolas", 8.5)
    $rtbExecLog.BackColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $rtbExecLog.ForeColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $rtbExecLog.Location = New-Object System.Drawing.Point(14, 71)
    $rtbExecLog.Size = New-Object System.Drawing.Size(($grpW - 28), 159)
    $grpExecLive.Controls.Add($rtbExecLog)
    $tabExec.Controls.Add($grpExecLive)

    # Card 3: PSCDiagnostics Error Analyzer (Dedicated Diagnostics Bar + Report)
    $grpDiagReport = New-Object System.Windows.Forms.GroupBox
    $grpDiagReport.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpDiagReport.ForeColor = [System.Drawing.Color]::FromArgb(146, 64, 14)
    $grpDiagReport.Location = New-Object System.Drawing.Point(12, 422)
    $grpDiagReport.Size = New-Object System.Drawing.Size($grpW, 180)

    $btnAnalyzeErr = New-Object System.Windows.Forms.Button
    $btnAnalyzeErr.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnAnalyzeErr.Location = New-Object System.Drawing.Point(14, 20)
    $btnAnalyzeErr.Size = New-Object System.Drawing.Size(236, 26)
    $btnAnalyzeErr.BackColor = [System.Drawing.Color]::FromArgb(254, 243, 199)
    $btnAnalyzeErr.ForeColor = [System.Drawing.Color]::FromArgb(146, 64, 14)
    $btnAnalyzeErr.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnAnalyzeErr.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(245, 158, 11)
    $btnAnalyzeErr.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpDiagReport.Controls.Add($btnAnalyzeErr)

    $btnOpenPscLog = New-Object System.Windows.Forms.Button
    $btnOpenPscLog.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnOpenPscLog.Location = New-Object System.Drawing.Point(258, 20)
    $btnOpenPscLog.Size = New-Object System.Drawing.Size(202, 26)
    $btnOpenPscLog.BackColor = [System.Drawing.Color]::White
    $btnOpenPscLog.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $btnOpenPscLog.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOpenPscLog.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnOpenPscLog.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpDiagReport.Controls.Add($btnOpenPscLog)

    $btnCopyReport = New-Object System.Windows.Forms.Button
    $btnCopyReport.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnCopyReport.Location = New-Object System.Drawing.Point(($grpW - 144), 20)
    $btnCopyReport.Size = New-Object System.Drawing.Size(130, 26)
    $btnCopyReport.BackColor = [System.Drawing.Color]::White
    $btnCopyReport.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $btnCopyReport.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCopyReport.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnCopyReport.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpDiagReport.Controls.Add($btnCopyReport)

    $rtbDiagReport = New-Object System.Windows.Forms.RichTextBox
    $rtbDiagReport.ReadOnly = $true
    $rtbDiagReport.WordWrap = $true
    $rtbDiagReport.ScrollBars = [System.Windows.Forms.RichTextBoxScrollBars]::Vertical
    $rtbDiagReport.Font = New-Object System.Drawing.Font("Consolas", 8.5)
    $rtbDiagReport.BackColor = [System.Drawing.Color]::FromArgb(255, 251, 235)
    $rtbDiagReport.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $rtbDiagReport.Location = New-Object System.Drawing.Point(14, 52)
    $rtbDiagReport.Size = New-Object System.Drawing.Size(($grpW - 28), 118)
    $grpDiagReport.Controls.Add($rtbDiagReport)
    $tabExec.Controls.Add($grpDiagReport)

    $UpdateExecButtonsVisual = {
        if ($btnExecRunNow.Enabled) {
            $btnExecRunNow.BackColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
            $btnExecRunNow.ForeColor = [System.Drawing.Color]::White
        } else {
            $btnExecRunNow.BackColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
            $btnExecRunNow.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
        }
        if ($btnExecStop.Enabled) {
            $btnExecStop.BackColor = [System.Drawing.Color]::FromArgb(254, 226, 226)
            $btnExecStop.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            $btnExecStop.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(248, 113, 113)
        } else {
            $btnExecStop.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
            $btnExecStop.ForeColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
            $btnExecStop.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
        }
        if ($btnRunFarmCfgNow) {
            if ($btnRunFarmCfgNow.Enabled) {
                $btnRunFarmCfgNow.BackColor = [System.Drawing.Color]::FromArgb(16, 185, 129)
                $btnRunFarmCfgNow.ForeColor = [System.Drawing.Color]::White
            } else {
                $btnRunFarmCfgNow.BackColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
                $btnRunFarmCfgNow.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
            }
        }
    }

    $LayoutTab2 = {
        $t2W = [Math]::Max(860, $tabExec.ClientSize.Width - 24)
        $t2H = [Math]::Max(540, $tabExec.ClientSize.Height - 16)

        # Card 1: Full-width PSConfig command preview (shows all steps without clipping)
        $prevH = 160
        $grpPreview.SetBounds(12, 6, $t2W, $prevH)
        $pInW = $grpPreview.ClientSize.Width
        $btnOpenLogDir.SetBounds($pInW - 130, 17, 116, 24)
        $btnCopyCmd.SetBounds($btnOpenLogDir.Left - 110, 17, 104, 24)
        $lblDiagStatus.SetBounds(14, 17, [Math]::Max(200, $btnCopyCmd.Left - 22), 24)
        $txtCmdPreview.SetBounds(14, 46, ($pInW - 28), ($prevH - 56))

        # Distribute remaining height cleanly between Card 2 (58%) and Card 3 (42%)
        $remH = [Math]::Max(360, $t2H - $prevH - 16)
        $execH = [Math]::Max(200, [int][Math]::Floor($remH * 0.58))
        $diagH = [Math]::Max(152, $remH - $execH - 8)

        # Card 2: Live execution console
        $grpExecLive.SetBounds(12, ($grpPreview.Bottom + 8), $t2W, $execH)
        $eInW = $grpExecLive.ClientSize.Width
        $btnExecRunNow.SetBounds(14, 20, 198, 28)
        $btnExecStop.SetBounds(218, 20, 96, 28)
        $btnClearExecLog.SetBounds($eInW - 122, 20, 108, 28)
        $lblExecStatus.SetBounds(324, 21, [Math]::Max(180, $btnClearExecLog.Left - 332), 26)
        $pbExec.SetBounds(14, 53, ($eInW - 28), 12)
        $rtbExecLog.SetBounds(14, 71, ($eInW - 28), [Math]::Max(110, $execH - 81))

        # Card 3: PSCDiagnostics error analyzer
        $grpDiagReport.SetBounds(12, ($grpExecLive.Bottom + 8), $t2W, $diagH)
        $dInW = $grpDiagReport.ClientSize.Width
        $btnAnalyzeErr.SetBounds(14, 20, 236, 26)
        $btnOpenPscLog.SetBounds(258, 20, 202, 26)
        $btnCopyReport.SetBounds($dInW - 144, 20, 130, 26)
        $rtbDiagReport.SetBounds(14, 52, ($dInW - 28), [Math]::Max(90, $diagH - 62))
    }
    $tabExec.add_Resize($LayoutTab2)

    $AppendExecLog = {
        param([string]$Text, [string]$Level = "Info")
        if ($rtbExecLog.IsDisposed) { return }
        $clr = switch ($Level) {
            "Error"   { [System.Drawing.Color]::FromArgb(248, 113, 113) }
            "Warning" { [System.Drawing.Color]::FromArgb(251, 191, 36) }
            "Success" { [System.Drawing.Color]::FromArgb(74, 222, 128) }
            "Cyan"    { [System.Drawing.Color]::FromArgb(56, 189, 248) }
            default   { [System.Drawing.Color]::FromArgb(226, 232, 240) }
        }
        $ts = (Get-Date -Format "HH:mm:ss")
        $rtbExecLog.SelectionStart = $rtbExecLog.TextLength
        $rtbExecLog.SelectionLength = 0
        $rtbExecLog.SelectionColor = $clr
        $rtbExecLog.AppendText("[$ts] $Text$([Environment]::NewLine)")
        $rtbExecLog.ScrollToCaret()
        [System.Windows.Forms.Application]::DoEvents()
    }

    $SetExecProgress = {
        param([double]$Pct, [string]$Status)
        if ($pbExec.IsDisposed) { return }
        $clamped = [math]::Max(0, [math]::Min(1000, [int]([math]::Round($Pct * 10.0))))
        $pbExec.Value = $clamped
        if (-not [string]::IsNullOrWhiteSpace($Status)) {
            $lblExecStatus.Text = ("{0:0.0}% - {1}" -f $Pct, $Status)
        }
        [System.Windows.Forms.Application]::DoEvents()
    }

    $RunDiagnosticAnalysis = {
        if (-not (Get-Command Get-SPPsConfigDiagnosticReport -ErrorAction SilentlyContinue)) { return }
        $rep = Get-SPPsConfigDiagnosticReport -HiveShort $hiveShort -InstallerLogDir $LogDir -UiLanguage $script:CurrentWizardLang
        $script:LastDiagnosticLogPath = $rep.LatestPscLogPath
        $rtbDiagReport.Clear()
        $rtbDiagReport.Text = $rep.ReportText
        if ($rep.Findings.Count -gt 0) {
            $rtbDiagReport.BackColor = [System.Drawing.Color]::FromArgb(254, 242, 242)
        } else {
            $rtbDiagReport.BackColor = [System.Drawing.Color]::FromArgb(255, 251, 235)
        }
    }

    $btnAnalyzeErr.add_Click({ & $RunDiagnosticAnalysis })
    $btnClearExecLog.add_Click({ $rtbExecLog.Clear(); $pbExec.Value = 0 })
    $btnCopyReport.add_Click({
        try {
            $full = "=== EXECUTION LOG ===`r`n$($rtbExecLog.Text)`r`n=== DIAGNOSTIC REPORT ===`r`n$($rtbDiagReport.Text)"
            [System.Windows.Forms.Clipboard]::SetText($full)
        } catch {}
    })
    $btnOpenPscLog.add_Click({
        if ([string]::IsNullOrWhiteSpace($script:LastDiagnosticLogPath) -or -not (Test-Path -LiteralPath $script:LastDiagnosticLogPath -ErrorAction SilentlyContinue)) {
            & $RunDiagnosticAnalysis
        }
        if (-not [string]::IsNullOrWhiteSpace($script:LastDiagnosticLogPath) -and (Test-Path -LiteralPath $script:LastDiagnosticLogPath -ErrorAction SilentlyContinue)) {
            try { Start-Process "notepad.exe" -ArgumentList "`"$($script:LastDiagnosticLogPath)`"" } catch {}
        } else {
            [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardNoPscLogFound" "No PSCDiagnostics_*.log file found yet." "Nie znaleziono jeszcze pliku PSCDiagnostics_*.log."), "PSCDiagnostics", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        }
    })

    # ==========================================================================
    # TAB 3: REPAIR, CU/PU UPGRADE & SQL ORPHAN CLEANUP
    # ==========================================================================
    $grpCuStatus = New-Object System.Windows.Forms.GroupBox
    $grpCuStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpCuStatus.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpCuStatus.Location = New-Object System.Drawing.Point(12, 6)
    $grpCuStatus.Size = New-Object System.Drawing.Size($grpW, 218)
    $grpCuStatus.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)

    $lblMaintSummary = New-Object System.Windows.Forms.Label
    $lblMaintSummary.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblMaintSummary.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
    $lblMaintSummary.Location = New-Object System.Drawing.Point(14, 19)
    $lblMaintSummary.Size = New-Object System.Drawing.Size(($grpW - 28), 32)
    $lblMaintSummary.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpCuStatus.Controls.Add($lblMaintSummary)

    $lvFarmDbs = New-Object System.Windows.Forms.ListView
    $lvFarmDbs.View = [System.Windows.Forms.View]::Details
    $lvFarmDbs.FullRowSelect = $true; $lvFarmDbs.GridLines = $true
    $lvFarmDbs.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $lvFarmDbs.Location = New-Object System.Drawing.Point(14, 54)
    $lvFarmDbs.Size = New-Object System.Drawing.Size(($grpW - 28), 118)
    $lvFarmDbs.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $null = $lvFarmDbs.Columns.Add("Database", 240)
    $null = $lvFarmDbs.Columns.Add("Type", 210)
    $null = $lvFarmDbs.Columns.Add("Version", 120)
    $null = $lvFarmDbs.Columns.Add("NeedsUpgrade", 105)
    $null = $lvFarmDbs.Columns.Add("Status", 95)
    $grpCuStatus.Controls.Add($lvFarmDbs)

    $btnScanFarm = New-Object System.Windows.Forms.Button
    $btnScanFarm.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnScanFarm.Location = New-Object System.Drawing.Point(14, 180)
    $btnScanFarm.Size = New-Object System.Drawing.Size(185, 28)
    $btnScanFarm.BackColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
    $btnScanFarm.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnScanFarm.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnScanFarm.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(56, 189, 248)
    $btnScanFarm.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpCuStatus.Controls.Add($btnScanFarm)

    $btnRunCuUpgrade = New-Object System.Windows.Forms.Button
    $btnRunCuUpgrade.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnRunCuUpgrade.Location = New-Object System.Drawing.Point(207, 180)
    $btnRunCuUpgrade.Size = New-Object System.Drawing.Size(275, 28)
    $btnRunCuUpgrade.BackColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
    $btnRunCuUpgrade.ForeColor = [System.Drawing.Color]::White
    $btnRunCuUpgrade.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnRunCuUpgrade.FlatAppearance.BorderSize = 0
    $btnRunCuUpgrade.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpCuStatus.Controls.Add($btnRunCuUpgrade)

    $chkUpgradeContentDbs = New-Object System.Windows.Forms.CheckBox
    $chkUpgradeContentDbs.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $chkUpgradeContentDbs.Checked = $true
    $chkUpgradeContentDbs.Location = New-Object System.Drawing.Point(492, 183)
    $chkUpgradeContentDbs.Size = New-Object System.Drawing.Size(($grpW - 504), 22)
    $chkUpgradeContentDbs.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpCuStatus.Controls.Add($chkUpgradeContentDbs)
    $tabMaint.Controls.Add($grpCuStatus)

    # Group B: Orphaned SQL Databases Cleanup
    $grpSqlOrphans = New-Object System.Windows.Forms.GroupBox
    $grpSqlOrphans.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpSqlOrphans.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpSqlOrphans.Location = New-Object System.Drawing.Point(12, 228)
    $grpSqlOrphans.Size = New-Object System.Drawing.Size($grpW, 206)
    $grpSqlOrphans.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)

    $lvSqlDbs = New-Object System.Windows.Forms.ListView
    $lvSqlDbs.View = [System.Windows.Forms.View]::Details
    $lvSqlDbs.CheckBoxes = $true; $lvSqlDbs.FullRowSelect = $true; $lvSqlDbs.GridLines = $true
    $lvSqlDbs.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $lvSqlDbs.Location = New-Object System.Drawing.Point(14, 22)
    $lvSqlDbs.Size = New-Object System.Drawing.Size(($grpW - 28), 138)
    $lvSqlDbs.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $null = $lvSqlDbs.Columns.Add("SQL Database", 250)
    $null = $lvSqlDbs.Columns.Add("Size (MB)", 85)
    $null = $lvSqlDbs.Columns.Add("State", 90)
    $null = $lvSqlDbs.Columns.Add("Created", 130)
    $null = $lvSqlDbs.Columns.Add("Farm Status", 215)
    $grpSqlOrphans.Controls.Add($lvSqlDbs)

    $btnScanSqlDbs = New-Object System.Windows.Forms.Button
    $btnScanSqlDbs.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnScanSqlDbs.Location = New-Object System.Drawing.Point(14, 168)
    $btnScanSqlDbs.Size = New-Object System.Drawing.Size(170, 28)
    $btnScanSqlDbs.BackColor = [System.Drawing.Color]::White
    $btnScanSqlDbs.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnScanSqlDbs.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnScanSqlDbs.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpSqlOrphans.Controls.Add($btnScanSqlDbs)

    $btnSelectOrphans = New-Object System.Windows.Forms.Button
    $btnSelectOrphans.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnSelectOrphans.Location = New-Object System.Drawing.Point(192, 168)
    $btnSelectOrphans.Size = New-Object System.Drawing.Size(165, 28)
    $btnSelectOrphans.BackColor = [System.Drawing.Color]::White
    $btnSelectOrphans.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnSelectOrphans.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnSelectOrphans.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpSqlOrphans.Controls.Add($btnSelectOrphans)

    $btnDropSqlDbs = New-Object System.Windows.Forms.Button
    $btnDropSqlDbs.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnDropSqlDbs.Location = New-Object System.Drawing.Point(($grpW - 246), 168)
    $btnDropSqlDbs.Size = New-Object System.Drawing.Size(234, 28)
    $btnDropSqlDbs.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnDropSqlDbs.BackColor = [System.Drawing.Color]::FromArgb(254, 226, 226)
    $btnDropSqlDbs.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $btnDropSqlDbs.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnDropSqlDbs.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(248, 113, 113)
    $btnDropSqlDbs.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpSqlOrphans.Controls.Add($btnDropSqlDbs)
    $tabMaint.Controls.Add($grpSqlOrphans)

    # Group C: 1-Click Maintenance & Recovery Tools
    $grpTools = New-Object System.Windows.Forms.GroupBox
    $grpTools.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpTools.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpTools.Location = New-Object System.Drawing.Point(12, 440)
    $grpTools.Size = New-Object System.Drawing.Size($grpW, 134)
    $grpTools.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)

    $btnToolClearCache = New-Object System.Windows.Forms.Button
    $btnToolClearCache.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnToolClearCache.Location = New-Object System.Drawing.Point(14, 24)
    $btnToolClearCache.Size = New-Object System.Drawing.Size(250, 34)
    $btnToolClearCache.BackColor = [System.Drawing.Color]::White
    $btnToolClearCache.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnToolClearCache.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnToolClearCache.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpTools.Controls.Add($btnToolClearCache)

    $btnToolRepairDc = New-Object System.Windows.Forms.Button
    $btnToolRepairDc.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnToolRepairDc.Location = New-Object System.Drawing.Point(274, 24)
    $btnToolRepairDc.Size = New-Object System.Drawing.Size(258, 34)
    $btnToolRepairDc.BackColor = [System.Drawing.Color]::White
    $btnToolRepairDc.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnToolRepairDc.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnToolRepairDc.Enabled = ($hiveShort -ne "14")
    $btnToolRepairDc.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpTools.Controls.Add($btnToolRepairDc)

    $btnToolRepairSvc = New-Object System.Windows.Forms.Button
    $btnToolRepairSvc.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnToolRepairSvc.Location = New-Object System.Drawing.Point(542, 24)
    $btnToolRepairSvc.Size = New-Object System.Drawing.Size(($grpW - 554), 34)
    $btnToolRepairSvc.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnToolRepairSvc.BackColor = [System.Drawing.Color]::White
    $btnToolRepairSvc.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnToolRepairSvc.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnToolRepairSvc.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpTools.Controls.Add($btnToolRepairSvc)

    $btnToolResetDone = New-Object System.Windows.Forms.Button
    $btnToolResetDone.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $btnToolResetDone.Location = New-Object System.Drawing.Point(14, 68)
    $btnToolResetDone.Size = New-Object System.Drawing.Size(250, 32)
    $btnToolResetDone.BackColor = [System.Drawing.Color]::White
    $btnToolResetDone.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnToolResetDone.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnToolResetDone.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpTools.Controls.Add($btnToolResetDone)

    $btnToolDisconnect = New-Object System.Windows.Forms.Button
    $btnToolDisconnect.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnToolDisconnect.Location = New-Object System.Drawing.Point(274, 68)
    $btnToolDisconnect.Size = New-Object System.Drawing.Size(258, 32)
    $btnToolDisconnect.BackColor = [System.Drawing.Color]::FromArgb(254, 226, 226)
    $btnToolDisconnect.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $btnToolDisconnect.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnToolDisconnect.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(248, 113, 113)
    $btnToolDisconnect.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpTools.Controls.Add($btnToolDisconnect)

    $btnToolDeployWsp = New-Object System.Windows.Forms.Button
    $btnToolDeployWsp.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnToolDeployWsp.Location = New-Object System.Drawing.Point(542, 68)
    $btnToolDeployWsp.Size = New-Object System.Drawing.Size(($grpW - 554), 32)
    $btnToolDeployWsp.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnToolDeployWsp.BackColor = [System.Drawing.Color]::FromArgb(240, 249, 255)
    $btnToolDeployWsp.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnToolDeployWsp.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnToolDeployWsp.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(125, 211, 252)
    $btnToolDeployWsp.Enabled = ($hiveShort -ne "14")
    $btnToolDeployWsp.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpTools.Controls.Add($btnToolDeployWsp)

    $lblToolsNote = New-Object System.Windows.Forms.Label
    $lblToolsNote.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $lblToolsNote.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
    $lblToolsNote.Location = New-Object System.Drawing.Point(14, 106)
    $lblToolsNote.Size = New-Object System.Drawing.Size(($grpW - 28), 20)
    $lblToolsNote.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpTools.Controls.Add($lblToolsNote)
    $tabMaint.Controls.Add($grpTools)

    # ==========================================================================
    # SHARED BUILDERS, VALIDATION & LIVE EXECUTION ORCHESTRATORS
    # ==========================================================================
    $GetSelectedFarmOp = {
        if ($InstallMode -eq "2" -and (-not $isExistingFarm)) { return "Standalone" }
        if ($isExistingFarm) {
            if ($rbDisconnectFarm.Checked) { return "Disconnect" }
            return "UpgradeRepair"
        }
        if ($rbJoinFarm.Checked) { return "Connect" }
        return "Create"
    }

    $GetSelectedServerRoleCode = {
        if (-not $supportsMinRole) { return "" }
        $idxR = $cmbServerRole.SelectedIndex
        if ($idxR -ge 0 -and $idxR -lt $validMinRoles.Count) { return [string]$validMinRoles[$idxR].Code }
        return $resolvedDefaultRole
    }

    $BuildStage2Spec = {
        $waAuthCode = switch ($cmbWaAuth.SelectedIndex) { 1 { "ClaimsKerberos" }; 2 { "ClassicNTLM" }; default { "ClaimsNTLM" } }
        $waPortVal = 80
        $null = [int]::TryParse($txtWaPort.Text.Trim(), [ref]$waPortVal)
        $tplCode = if ($cmbSiteTpl.SelectedIndex -ge 0 -and $cmbSiteTpl.SelectedIndex -lt $siteTemplates.Count) { $siteTemplates[$cmbSiteTpl.SelectedIndex].Code } else { "STS#0" }
        $lcidVal = if ($cmbSiteLang.SelectedIndex -ge 0 -and $cmbSiteLang.SelectedIndex -lt $siteLangs.Count) { $siteLangs[$cmbSiteLang.SelectedIndex].Lcid } else { 1033 }
        $useSinglePw = [bool]$chkSinglePassword.Checked
        $useSepPw = (-not $useSinglePw)
        $effFarmPw = if ($useSinglePw) { $txtCommonPass.Text } else { $txtPass.Text }
        return @{
            RunAfterPsConfig        = [bool]$chkRunFarmAfterPsConfig.Checked
            FarmAccount             = $txtUser.Text.Trim()
            InstallAccount          = $(if ($txtMaInstall) { $txtMaInstall.Text.Trim() } else { "" })
            AppPoolAccount          = $txtMaAppPool.Text.Trim()
            ServicesAccount         = $txtMaServices.Text.Trim()
            SearchAccount           = $txtMaSearch.Text.Trim()
            CrawlAccount            = $txtMaCrawl.Text.Trim()
            AccountPassword         = $effFarmPw
            InstallPassword         = $(if ($InstallMode -ne "3") { "" } elseif ($useSinglePw) { $txtCommonPass.Text } else { $txtPassInstall.Text })
            UseSinglePassword       = $useSinglePw
            UseSeparatePasswords    = $useSepPw
            AppPoolPassword         = $(if ($useSinglePw) { $txtCommonPass.Text } else { $txtPassAppPool.Text })
            ServicesPassword        = $(if ($useSinglePw) { $txtCommonPass.Text } else { $txtPassServices.Text })
            SearchPassword          = $(if ($useSinglePw) { $txtCommonPass.Text } else { $txtPassSearch.Text })
            CrawlPassword           = $(if ($useSinglePw) { $txtCommonPass.Text } else { $txtPassCrawl.Text })
            FarmPassphrase          = $txtPassphrase.Text
            RegisterAppPoolAccount  = [bool]$chkRegAppPool.Checked
            RegisterServicesAccount = [bool]$chkRegServices.Checked
            RegisterSearchAccount   = [bool]$chkRegSearch.Checked
            RegisterFarmAccount     = [bool]$chkRegFarm.Checked
            DbPrefix                = (($txtDbPrefix.Text.Trim()) -replace '-', '_')
            RawPrefix               = $txtDbPrefix.Text.Trim()
            ServiceAppPoolName      = $txtSvcAppPool.Text.Trim()
            SvcState                = [bool]($chkSvcState.Enabled -and $chkSvcState.Checked)
            SvcUsage                = [bool]$chkSvcUsage.Checked
            SvcManagedMetadata      = [bool]($chkSvcMeta.Enabled -and $chkSvcMeta.Checked)
            SvcSecureStore          = [bool]($chkSvcSecure.Enabled -and $chkSvcSecure.Checked)
            SvcBdc                  = [bool]$chkSvcBdc.Checked
            SvcUserProfile          = [bool]($chkSvcUps.Enabled -and $chkSvcUps.Checked)
            SvcAppManagement                   = [bool]($chkSvcAppMgmt.Enabled -and $chkSvcAppMgmt.Checked)
            SvcSearch                          = [bool]$chkSvcSearch.Checked
            SkipRegisterAsDistributedCacheHost = [bool]$script:WizardExtraOpts.SkipRegisterAsDistributedCacheHost
            ConfigureUlsLimits                 = [bool]$script:WizardExtraOpts.ConfigureUlsLimits
            UlsDaysToKeep                      = [int]$script:WizardExtraOpts.UlsDaysToKeep
            UlsMaxDiskGB                       = [int]$script:WizardExtraOpts.UlsMaxDiskGB
            UsageMaxDiskGB                     = [int]$script:WizardExtraOpts.UsageMaxDiskGB
            ConfigureDistributedCacheSize      = [bool]$script:WizardExtraOpts.ConfigureDistributedCacheSize
            DistributedCacheSizeMB             = [int]$script:WizardExtraOpts.DistributedCacheSizeMB
            ConfigureSearchSchedule            = [bool]$script:WizardExtraOpts.ConfigureSearchSchedule
            SearchIncIntervalMinutes           = [int]$script:WizardExtraOpts.SearchIncIntervalMinutes
            SearchFullDayOfWeek                = [string]$script:WizardExtraOpts.SearchFullDayOfWeek
            SearchFullHour                     = [int]$script:WizardExtraOpts.SearchFullHour
            ConfigureAppDomain                 = [bool]$script:WizardExtraOpts.ConfigureAppDomain
            AppDomain                          = [string]$script:WizardExtraOpts.AppDomain
            AppPrefix                          = [string]$script:WizardExtraOpts.AppPrefix
            SmtpServer                         = [string]$script:WizardExtraOpts.SmtpServer
            SmtpFromAddress                    = [string]$script:WizardExtraOpts.SmtpFromAddress
            SmtpReplyToAddress                 = [string]$script:WizardExtraOpts.SmtpReplyToAddress
            InstallAdminExtensionsWsp          = [bool]$script:WizardExtraOpts.InstallAdminExtensionsWsp
            CreateWebApp                       = [bool]$chkCreateWebApp.Checked
            WebAppName              = $txtWaName.Text.Trim()
            WebAppPort              = $waPortVal
            WebAppUseHttps          = [bool]$chkWaHttps.Checked
            WebAppHostHeader        = $txtWaHost.Text.Trim()
            WebAppAuth              = $waAuthCode
            WebAppContentDb         = $txtWaDb.Text.Trim()
            WebAppPoolName          = $txtWaName.Text.Trim()
            SiteTitle               = $txtSiteTitle.Text.Trim()
            SitePrimaryAdmin        = $txtSiteAdmin1.Text.Trim()
            SiteSecondaryAdmin      = $txtSiteAdmin2.Text.Trim()
            SiteTemplate            = $tplCode
            SiteLcid                = $lcidVal
        }
    }

    $BuildCurrentConfigHashtable = {
        param([string]$ActionVal = "RunCliConfig")
        $finalOp = & $GetSelectedFarmOp
        $authVal = if ($cmbAuth.SelectedIndex -eq 1) { "Negotiate" } else { "NTLM" }
        $portVal = 8080
        $null = [int]::TryParse($txtPort.Text.Trim(), [ref]$portVal)
        $parsedSrv = Resolve-SqlAliasAndTarget -InputText $txtServer.Text.Trim() -CurrentMode $InstallMode
        $aliasUse = if ($InstallMode -eq "2") { "localhost\SHAREPOINT" } else { $parsedSrv.Alias }
        $saveP = if ($chkSaveJson.Checked) {
            if (-not [string]::IsNullOrWhiteSpace($SaveConfigPath)) { $SaveConfigPath } else { Join-Path $stateDir "sp_farm_config.json" }
        } else { "" }

        $sqlAuthCode = if ($cmbSqlAuthMode -and $cmbSqlAuthMode.SelectedIndex -eq 1) { "Kerberos" } else { "NTLM" }
        $effFarmPwCfg = if ($chkSinglePassword -and $chkSinglePassword.Checked) { $txtCommonPass.Text } else { $txtPass.Text }
        return @{
            Action                 = $ActionVal
            EditionCode            = $activeEdCodeWiz
            InstallMode            = $InstallMode
            FarmOperation          = $finalOp
            IsNewFarm              = ($finalOp -eq "Create")
            Server                 = $aliasUse
            TargetServer           = $parsedSrv.Target
            Database               = $txtDb.Text.Trim()
            AdminContentDb         = $txtAdminDb.Text.Trim()
            InstallAccount         = $(if ($txtMaInstall) { $txtMaInstall.Text.Trim() } else { "" })
            User                   = $txtUser.Text.Trim()
            Password               = $effFarmPwCfg
            InstallPassword        = $(if ($InstallMode -ne "3") { "" } elseif ($chkSinglePassword -and $chkSinglePassword.Checked) { $txtCommonPass.Text } elseif ($txtPassInstall) { $txtPassInstall.Text } else { "" })
            Passphrase             = $txtPassphrase.Text
            DomainFqdn             = $(if ($txtAdDomFqdn) { $txtAdDomFqdn.Text.Trim() } else { "" })
            DomainNetBios          = $(if ($txtAdDomNetBios) { $txtAdDomNetBios.Text.Trim() } else { "" })
            SharePointAdOu         = $(if ($txtAdSpOu) { $txtAdSpOu.Text.Trim() } else { "" })
            SqlAdOu                = $(if ($txtAdSqlOu) { $txtAdSqlOu.Text.Trim() } else { "" })
            PromoteToDcInMode3     = [bool]($chkAdPromoteDc -and $chkAdPromoteDc.Checked)
            SafeModePassword       = $(if ($txtAdSafePass) { $txtAdSafePass.Text } else { "" })
            RelaxLabPasswordPolicy = [bool]($chkAdRelaxPwd -and $chkAdRelaxPwd.Checked)
            SqlEngineAccount       = $(if ($txtSqlEngine) { $txtSqlEngine.Text.Trim() } else { "" })
            SqlAgentAccount        = $(if ($txtSqlAgent) { $txtSqlAgent.Text.Trim() } else { "" })
            UseSqlGmsa             = [bool]($chkSqlUseGmsa -and $chkSqlUseGmsa.Checked)
            SqlAuthMode            = $sqlAuthCode
            AuthMode               = $authVal
            Port                   = $portVal
            HostCentralAdmin       = [bool]$chkHostCa.Checked
            ServerRole             = (& $GetSelectedServerRoleCode)
            DataLocation                       = $txtData.Text.Trim()
            SkipHelpCollections                = [bool]$chkSkipHelp.Checked
            SkipRegisterAsDistributedCacheHost = [bool]$script:WizardExtraOpts.SkipRegisterAsDistributedCacheHost
            SaveConfigPath                     = $saveP
            Stage2Executed         = [bool]$script:WizardStage2Executed
            PostFarmConfig         = (& $BuildStage2Spec)
        }
    }

    $BuildAccountsConfigObject = {
        $parsedSrvA = Resolve-SqlAliasAndTarget -InputText $txtServer.Text.Trim() -CurrentMode $InstallMode
        $sqlTargetA = if ($InstallMode -eq "2") { "localhost\SHAREPOINT" } else { [string]$parsedSrvA.Target }
        $sqlTcpPortA = if ($accCfgDefaults -and $accCfgDefaults.PSObject.Properties['SqlTcpPort'] -and $accCfgDefaults.SqlTcpPort) { [int]$accCfgDefaults.SqlTcpPort } else { 1433 }
        if ($sqlTargetA -match ',(\d+)$') {
            $pParsedA = 0
            if ([int]::TryParse($matches[1], [ref]$pParsedA) -and $pParsedA -ge 1 -and $pParsedA -le 65535) { $sqlTcpPortA = $pParsedA }
        }
        $spAuthA = if (($cmbWaAuth -and $cmbWaAuth.SelectedIndex -eq 1) -or ($cmbAuth -and $cmbAuth.SelectedIndex -eq 1)) { "Kerberos" } else { "NTLM" }
        $sqlAuthA = if ($cmbSqlAuthMode -and $cmbSqlAuthMode.SelectedIndex -eq 1) { "Kerberos" } else { "NTLM" }
        $webHostA = if ($txtWaHost -and -not [string]::IsNullOrWhiteSpace($txtWaHost.Text)) {
            $txtWaHost.Text.Trim()
        } elseif ($accCfgDefaults -and $accCfgDefaults.PSObject.Properties['SpWebHost'] -and -not [string]::IsNullOrWhiteSpace([string]$accCfgDefaults.SpWebHost)) {
            [string]$accCfgDefaults.SpWebHost
        } else {
            [string]$env:COMPUTERNAME
        }
        $dcNameA = if ($accCfgDefaults -and $accCfgDefaults.PSObject.Properties['DomainController']) { [string]$accCfgDefaults.DomainController } else { "" }
        $lastVerUtcA = if ($script:WizardLastAdVerifyUtc) { $script:WizardLastAdVerifyUtc } elseif ($accCfgDefaults -and $accCfgDefaults.PSObject.Properties['LastVerifiedUtc']) { [string]$accCfgDefaults.LastVerifiedUtc } else { "" }
        $lastVerOkA  = if ($null -ne $script:WizardLastAdVerifyPassed) { [bool]$script:WizardLastAdVerifyPassed } elseif ($accCfgDefaults -and $accCfgDefaults.PSObject.Properties['LastVerifiedPassed']) { [bool]$accCfgDefaults.LastVerifiedPassed } else { $false }
        return [PSCustomObject]@{
            InstallMode            = $InstallMode
            EditionCode            = $activeEdCodeWiz
            IsDomainJoined         = $isWizDomainJoined
            IsDomainController     = $isWizDc
            DomainFqdn             = $(if ($txtAdDomFqdn) { $txtAdDomFqdn.Text.Trim() } else { $initDomFqdn })
            DomainNetBios          = $(if ($txtAdDomNetBios) { $txtAdDomNetBios.Text.Trim() } else { $initDomNetBios })
            DomainController       = $dcNameA
            SharePointAdOu         = $(if ($txtAdSpOu) { $txtAdSpOu.Text.Trim() } else { $initSpOu })
            SqlAdOu                = $(if ($txtAdSqlOu) { $txtAdSqlOu.Text.Trim() } else { $initSqlOu })
            PromoteToDcInMode3     = [bool]($chkAdPromoteDc -and $chkAdPromoteDc.Checked)
            RelaxLabPasswordPolicy = [bool]($chkAdRelaxPwd -and $chkAdRelaxPwd.Checked)
            InstallAccount         = $(if ($txtMaInstall) { $txtMaInstall.Text.Trim() } else { $defaultInstallAcct })
            FarmAccount            = $txtUser.Text.Trim()
            AppPoolAccount         = $txtMaAppPool.Text.Trim()
            ServicesAccount        = $txtMaServices.Text.Trim()
            SearchAccount          = $txtMaSearch.Text.Trim()
            CrawlAccount           = $txtMaCrawl.Text.Trim()
            SqlEngineAccount       = $(if ($txtSqlEngine) { $txtSqlEngine.Text.Trim() } else { $initSqlEngine })
            SqlAgentAccount        = $(if ($txtSqlAgent) { $txtSqlAgent.Text.Trim() } else { $initSqlAgent })
            UseSqlGmsa             = [bool]($chkSqlUseGmsa -and $chkSqlUseGmsa.Checked)
            UseSinglePassword      = [bool]($chkSinglePassword -and $chkSinglePassword.Checked)
            AccountPassword        = $(if ($chkSinglePassword -and $chkSinglePassword.Checked) { $txtCommonPass.Text } else { $txtPass.Text })
            InstallPassword        = $(if ($InstallMode -ne "3") { "" } elseif ($chkSinglePassword -and $chkSinglePassword.Checked) { $txtCommonPass.Text } elseif ($txtPassInstall) { $txtPassInstall.Text } else { "" })
            AppPoolPassword        = $(if ($chkSinglePassword -and $chkSinglePassword.Checked) { $txtCommonPass.Text } elseif ($txtPassAppPool) { $txtPassAppPool.Text } else { "" })
            ServicesPassword       = $(if ($chkSinglePassword -and $chkSinglePassword.Checked) { $txtCommonPass.Text } elseif ($txtPassServices) { $txtPassServices.Text } else { "" })
            SearchPassword         = $(if ($chkSinglePassword -and $chkSinglePassword.Checked) { $txtCommonPass.Text } elseif ($txtPassSearch) { $txtPassSearch.Text } else { "" })
            CrawlPassword          = $(if ($chkSinglePassword -and $chkSinglePassword.Checked) { $txtCommonPass.Text } elseif ($txtPassCrawl) { $txtPassCrawl.Text } else { "" })
            SafeModePassword       = $(if ($txtAdSafePass) { $txtAdSafePass.Text } else { $initSafePass })
            FarmPassphrase         = $txtPassphrase.Text
            SpAuthMode             = $spAuthA
            SqlAuthMode            = $sqlAuthA
            SqlServerInstance      = $sqlTargetA
            SqlTcpPort             = $sqlTcpPortA
            SpWebHost              = $webHostA
            LastVerifiedUtc        = $lastVerUtcA
            LastVerifiedPassed     = $lastVerOkA
        }
    }

    $EnsureAccountsModuleLoaded = {
        if (-not (Get-Command Save-SPAccountsConfiguration -ErrorAction SilentlyContinue)) {
            $accModP = Join-Path $scriptsRootDir "modules\SPInstaller.Accounts.ps1"
            if (Test-Path -LiteralPath $accModP) { try { . $accModP } catch { $null = $_ } }
        }
    }

    $SaveWizardAccountsConfig = {
        if ($InstallMode -eq "2") { return }
        & $EnsureAccountsModuleLoaded
        if (Get-Command Save-SPAccountsConfiguration -ErrorAction SilentlyContinue) {
            try {
                $accSaveObj = & $BuildAccountsConfigObject
                $null = Save-SPAccountsConfiguration -RootPath $parentDir -ConfigObject $accSaveObj
            } catch { $null = $_ }
        }
    }

    $ValidateTab1Inputs = {
        $op = & $GetSelectedFarmOp
        $errTitle = & $WStr "WizardValTitle" "Configuration Validation" "Walidacja konfiguracji"
        if ($op -eq "Disconnect") {
            $confirmMsg = & $WStr "WizardConfirmDisconnect" "Are you sure you want to disconnect this server from the SharePoint farm (-cmd configdb -disconnect)?`n`nIf this is the last server hosting Central Administration, the farm will become inaccessible." "Czy na pewno chcesz od$([char]0x0142)$([char]0x0105)czy$([char]0x0107) ten serwer od farmy SharePoint (-cmd configdb -disconnect)?`n`nJe$([char]0x015B)li to jedyny serwer z Centraln$([char]0x0105) Administracj$([char]0x0105), dost$([char]0x0119)p do farmy zostanie utracony."
            if ([System.Windows.Forms.MessageBox]::Show($form, $confirmMsg, $errTitle, [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning) -ne [System.Windows.Forms.DialogResult]::Yes) { return $false }
        }
        if ($op -in @("Create", "Connect")) {
            if ([string]::IsNullOrWhiteSpace($txtServer.Text)) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrEmptySrv" "Enter a SQL Server host or alias." "Podaj adres lub alias serwera SQL."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtServer.Focus(); return $false
            }
            if ([string]::IsNullOrWhiteSpace($txtDb.Text) -or $txtDb.Text.Trim() -match '[\\/:*?"<>|]') {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrBadDb" "Enter a valid Configuration Database name." "Podaj prawid$([char]0x0142)ow$([char]0x0105) nazw$([char]0x0119) bazy konfiguracyjnej."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtDb.Focus(); return $false
            }
            if ($op -eq "Create" -and ([string]::IsNullOrWhiteSpace($txtAdminDb.Text) -or $txtAdminDb.Text.Trim() -match '[\\/:*?"<>|]')) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrBadAdminDb" "Enter a valid Central Administration Content Database name." "Podaj prawid$([char]0x0142)ow$([char]0x0105) nazw$([char]0x0119) bazy Centralnej Administracji."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtAdminDb.Focus(); return $false
            }
            if ([string]::IsNullOrWhiteSpace($txtUser.Text) -or (Test-SPLooksLikeFilePath -Value $txtUser.Text) -or ($txtUser.Text.Trim() -notmatch '^[^\\]+\\[^\\]+$') -or ($txtUser.Text.Trim() -match '(?i)^NT AUTHORITY\\NetworkService$')) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrBadUser" "Enter a valid farm service account (DOMAIN\user)." "Podaj prawid$([char]0x0142)owe konto us$([char]0x0142)ug farmy (DOMENA\u$([char]0x017C)ytkownik)."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtUser.Focus(); return $false
            }
            $effFarmPassVal = if ($chkSinglePassword -and $chkSinglePassword.Checked) { $txtCommonPass.Text } else { $txtPass.Text }
            $farmPassFocusCtrl = if ($chkSinglePassword -and $chkSinglePassword.Checked) { $txtCommonPass } else { $txtPass }
            if ([string]::IsNullOrEmpty($effFarmPassVal)) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrEmptyPass" "Enter the farm service account password." "Podaj has$([char]0x0142)o konta us$([char]0x0142)ug farmy."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $farmPassFocusCtrl.Focus(); return $false
            }
            if (Test-SPLooksLikeFilePath -Value $effFarmPassVal) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrPathInPass" "The Farm Account Password field contains a folder path instead of a password!" "Pole 'Has$([char]0x0142)o konta farmy' zawiera $([char]0x015B)cie$([char]0x017C)k$([char]0x0119) do folderu zamiast has$([char]0x0142)a!"), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $farmPassFocusCtrl.Focus(); return $false
            }
            if ([string]::IsNullOrEmpty($txtPassphrase.Text)) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrEmptyPhrase" "Enter the Farm Passphrase." "Podaj has$([char]0x0142)o zabezpieczaj$([char]0x0105)ce farm$([char]0x0119) (Passphrase)."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtPassphrase.Focus(); return $false
            }
            if (Test-SPLooksLikeFilePath -Value $txtPassphrase.Text) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrPathInPhrase" "The Farm Passphrase field contains a folder path instead of a passphrase!" "Pole 'Passphrase farmy' zawiera $([char]0x015B)cie$([char]0x017C)k$([char]0x0119) do folderu zamiast has$([char]0x0142)a!"), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtPassphrase.Focus(); return $false
            }
            if ($op -eq "Create") {
                $phCheck = Test-SPPassphraseComplexity -Passphrase $txtPassphrase.Text
                if (-not $phCheck.IsValid) {
                    [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrPhraseComplex" "Farm Passphrase does not meet SharePoint security requirements (min 8 chars, 3 of 4 classes)." "Passphrase farmy nie spe$([char]0x0142)nia wymog$([char]0x00F3)w SharePoint (min. 8 znak$([char]0x00F3)w, 3 z 4 klas)."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                    $tabMain.SelectedTab = $tabConfig; $txtPassphrase.Focus(); return $false
                }
                if ($txtPassphrase.Text -cne $txtPassphraseConfirm.Text) {
                    [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrPhraseMismatch" "Farm Passphrase and Confirm Passphrase do not match." "Pola 'Passphrase farmy' i 'Potwierd$([char]0x017A) Passphrase' nie s$([char]0x0105) identyczne."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                    $tabMain.SelectedTab = $tabConfig; $txtPassphraseConfirm.Focus(); return $false
                }
            }
        }
        if ($chkHostCa.Checked -and $op -in @("Create", "Connect", "UpgradeRepair")) {
            $portChk = 0
            if (-not [int]::TryParse($txtPort.Text.Trim(), [ref]$portChk) -or $portChk -lt 1 -or $portChk -gt 65535) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrBadPort" "Enter a valid Central Administration port number (1-65535)." "Podaj prawid$([char]0x0142)owy numer portu CA (1-65535)."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtPort.Focus(); return $false
            }
        }
        if ($op -in @("Create", "Connect", "UpgradeRepair") -and -not [string]::IsNullOrWhiteSpace($txtData.Text)) {
            $dClean = $txtData.Text.Trim()
            if ($dClean -notmatch '^[A-Za-z]:\\' -or $dClean.Length -gt 110) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrBadDataLoc" "Data Location must be a local drive path shorter than 110 characters." "Folder danych musi by$([char]0x0107) lokaln$([char]0x0105) $([char]0x015B)cie$([char]0x017C)k$([char]0x0105) kr$([char]0x00F3)tsz$([char]0x0105) ni$([char]0x017C) 110 znak$([char]0x00F3)w."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtData.Focus(); return $false
            }
        }
        if ($InstallMode -eq "3" -and (-not $isWizDomainJoined) -and $chkAdPromoteDc -and $chkAdPromoteDc.Checked) {
            if ([string]::IsNullOrWhiteSpace($txtAdDomFqdn.Text) -or ($txtAdDomFqdn.Text.Trim() -notmatch '\.')) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrBadDomFqdn" "Enter a valid AD DNS Domain FQDN (e.g. spfarm.local) for Domain Controller promotion." "Podaj prawid$([char]0x0142)ow$([char]0x0105) nazw$([char]0x0119) DNS domeny AD (np. spfarm.local) dla promocji na Kontroler Domeny."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtAdDomFqdn.Focus(); return $false
            }
            if ([string]::IsNullOrWhiteSpace($txtAdDomNetBios.Text)) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrBadDomNb" "Enter a Domain NetBIOS name (e.g. SPFARM)." "Podaj nazw$([char]0x0119) NetBIOS domeny AD (np. SPFARM)."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtAdDomNetBios.Focus(); return $false
            }
            if ([string]::IsNullOrEmpty($txtAdSafePass.Text) -or (Test-SPLooksLikeFilePath -Value $txtAdSafePass.Text)) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrBadDsrm" "Enter a valid DSRM SafeMode Administrator password for Active Directory promotion." "Podaj prawid$([char]0x0142)owe has$([char]0x0142)o DSRM (SafeMode) dla promocji Active Directory."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtAdSafePass.Focus(); return $false
            }
        }
        if ($PreConfigMode -or $chkRunFarmAfterPsConfig.Checked) {
            if (-not (& $ValidateStage2Passwords)) { return $false }
        }
        return $true
    }

    $SetBusyUi = {
        param([bool]$Busy)
        $script:WizardIsBusy = $Busy
        $btnExecRunNow.Enabled = ((-not $Busy) -and (-not $PreConfigMode))
        $btnRunCli.Enabled = (-not $Busy)
        $btnLaunchUi.Enabled = (-not $Busy)
        $btnRunFarmCfgNow.Enabled = ((-not $Busy) -and (-not $PreConfigMode))
        $btnRunCuUpgrade.Enabled = (-not $Busy)
        $btnToolClearCache.Enabled = (-not $Busy)
        $btnToolRepairDc.Enabled = ((-not $Busy) -and ($hiveShort -ne "14"))
        $btnToolRepairSvc.Enabled = (-not $Busy)
        $btnToolDisconnect.Enabled = (-not $Busy)
        if ($btnToolDeployWsp) { $btnToolDeployWsp.Enabled = ((-not $Busy) -and ($hiveShort -ne "14")) }
        if ($btnAdVerify)    { $btnAdVerify.Enabled    = ((-not $Busy) -and ($InstallMode -eq "3")) }
        if ($btnAdProvision) { $btnAdProvision.Enabled = ((-not $Busy) -and ($InstallMode -eq "3")) }
        $btnExecStop.Enabled = $Busy
        if ($UpdateExecButtonsVisual) { & $UpdateExecButtonsVisual }
        [System.Windows.Forms.Application]::DoEvents()
    }

    $ValidateStage2Passwords = {
        $errTitleS2 = & $WStr "WizardValTitle" "Configuration Validation" "Walidacja konfiguracji"
        $pwChecks = if ($chkSinglePassword -and $chkSinglePassword.Checked) {
            @(@{ Ctrl = $txtCommonPass; Lbl = $chkSinglePassword.Text.TrimEnd(':') })
        } else {
            @(
                @{ Ctrl = $txtPassInstall;  Lbl = "$($lblPassInstall.Text.TrimEnd(':')) ($($lblMaInstall.Text.TrimEnd(':')))" },
                @{ Ctrl = $txtPassAppPool;  Lbl = "$($lblPassAppPool.Text.TrimEnd(':')) ($($chkRegAppPool.Text.TrimEnd(':')))" },
                @{ Ctrl = $txtPassServices; Lbl = "$($lblPassServices.Text.TrimEnd(':')) ($($chkRegServices.Text.TrimEnd(':')))" },
                @{ Ctrl = $txtPassSearch;   Lbl = "$($lblPassSearch.Text.TrimEnd(':')) ($($chkRegSearch.Text.TrimEnd(':')))" },
                @{ Ctrl = $txtPassCrawl;    Lbl = "$($lblPassCrawl.Text.TrimEnd(':')) ($($lblMaCrawl.Text.TrimEnd(':')))" }
            )
        }
        foreach ($pwChk in $pwChecks) {
            if ($pwChk.Ctrl -and (-not [string]::IsNullOrEmpty($pwChk.Ctrl.Text)) -and (Test-SPLooksLikeFilePath -Value $pwChk.Ctrl.Text)) {
                $msgBadS2 = [string]::Format((& $WStr "WizardErrPathInSvcPassFmt" "Field '{0}' contains a folder path instead of a password!" "Pole '{0}' zawiera $([char]0x015B)cie$([char]0x017C)k$([char]0x0119) folderu zamiast has$([char]0x0142)a!"), $pwChk.Lbl.TrimEnd(':'))
                [System.Windows.Forms.MessageBox]::Show($form, $msgBadS2, $errTitleS2, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
                $tabMain.SelectedTab = $tabConfig
                $pwChk.Ctrl.Focus()
                return $false
            }
        }
        return $true
    }

    $RunStage2FarmConfigLive = {
        if (-not (Get-Command Build-SPFarmConfigScript -ErrorAction SilentlyContinue)) { return $false }
        if (-not (& $ValidateStage2Passwords)) { return $false }
        $spec = & $BuildStage2Spec
        $scriptText = Build-SPFarmConfigScript -Spec $spec -EditionCode $activeEdCodeWiz -HiveShort $hiveShort -UseEnvironmentSecrets
        $stage2Secrets = @{
            SPWIZ_ACC_PASS        = [string]$spec.AccountPassword
            SPWIZ_APPPOOL_PASS    = [string]$spec.AppPoolPassword
            SPWIZ_SERVICES_PASS   = [string]$spec.ServicesPassword
            SPWIZ_SEARCH_PASS     = [string]$spec.SearchPassword
            SPWIZ_CRAWL_PASS      = [string]$spec.CrawlPassword
            SPWIZ_FARM_PASSPHRASE = [string]$spec.FarmPassphrase
            SPWIZ_PROJECT_ROOT    = (Split-Path -Parent $scriptsRootDir)
            SPWIZ_STATE_DIR       = [string]$stateDir
        }
        $tabMain.SelectedTab = $tabExec
        & $AppendExecLog "=== STAGE-2 FARM CONFIGURATION (Managed Accounts / Service Apps / WebApp & Site) ===" "Cyan"
        & $SetExecProgress 15.0 (& $WStr "WizardStage2Running" "Executing Stage-2 Farm Configuration PowerShell script..." "Wykonywanie skryptu konfiguracji farmy (us$([char]0x0142)ugi i witryna)...")
        $resS2 = Invoke-SPPowerShellChildScriptLive -ScriptContent $scriptText -HiveShort $hiveShort -OnLog $AppendExecLog -OnDoEvents { [System.Windows.Forms.Application]::DoEvents() } -CancelState $script:WizardCancelState -ChildEnvironment $stage2Secrets
        if ($resS2.Success) {
            $script:WizardStage2Executed = $true
            & $SetExecProgress 100.0 (& $WStr "WizardStage2Done" "Stage-2 Farm Configuration completed." "Konfiguracja farmy (us$([char]0x0142)ugi i witryna) zako$([char]0x0144)czona.")
            return $true
        } else {
            & $AppendExecLog "[WARN] Stage-2 Farm Configuration exited with code $($resS2.ExitCode)." "Warning"
            return $false
        }
    }

    $ExecutePsConfigLiveInWizard = {
        if ($script:WizardIsBusy) { return }
        if (-not (& $ValidateTab1Inputs)) { return }
        $cfgNow = & $BuildCurrentConfigHashtable "AlreadyExecuted"
        if ($InstallMode -ne "2" -and $cfgNow.FarmOperation -in @("Create", "Connect")) {
            Set-SqlAliasRegistry -AliasName $cfgNow.Server -TargetServer $cfgNow.TargetServer
        }
        if (-not [string]::IsNullOrWhiteSpace($cfgNow.SaveConfigPath)) {
            Save-SPWizardConfigJson -ConfigResult $cfgNow -Path $cfgNow.SaveConfigPath
        }
        if ($InstallMode -ne "2") { & $SaveWizardAccountsConfig }
        $psExeInfo = Find-SPPsConfigExecutable -HiveShort $hiveShort
        $tabMain.SelectedTab = $tabExec
        $rtbExecLog.Clear()
        $rtbDiagReport.Clear()
        $script:WizardCancelState.Requested = $false

        if (-not $psExeInfo.Found) {
            & $AppendExecLog "[ERROR] psconfig.exe not found on this machine (Hive $hiveShort). Install SharePoint binaries first." "Error"
            & $SetExecProgress 0.0 "psconfig.exe not found"
            return
        }

        & $SetBusyUi $true
        try {
            if (-not [string]::IsNullOrWhiteSpace($cfgNow.DataLocation) -and $cfgNow.FarmOperation -in @("Create", "Connect", "UpgradeRepair")) {
                try {
                    if (-not (Test-Path -LiteralPath $cfgNow.DataLocation)) { $null = New-Item -ItemType Directory -Path $cfgNow.DataLocation -Force -ErrorAction SilentlyContinue }
                    $wssDataKey = "HKLM:\Software\Microsoft\Shared Tools\Web Server Extensions\$hiveShort.0\WSS"
                    if (Test-Path -LiteralPath $wssDataKey) {
                        Set-ItemProperty -LiteralPath $wssDataKey -Name "DataPath" -Value ($cfgNow.DataLocation.TrimEnd('\') + '\') -ErrorAction SilentlyContinue
                    }
                    $srchDataKey = "HKLM:\SOFTWARE\Microsoft\Office Server\$hiveShort.0\Search\Setup"
                    if (Test-Path -LiteralPath $srchDataKey) {
                        $cleanDataDir = $cfgNow.DataLocation.TrimEnd('\')
                        Set-ItemProperty -LiteralPath $srchDataKey -Name "DataDirectory" -Value $cleanDataDir -ErrorAction SilentlyContinue
                        $srchGmKey = "HKLM:\SOFTWARE\Microsoft\Office Server\$hiveShort.0\Search\Global\Gathering Manager"
                        if (Test-Path -LiteralPath $srchGmKey) {
                            $appsDir = if ($cleanDataDir -match '(?i)\\Applications$') { $cleanDataDir } else { Join-Path $cleanDataDir "Applications" }
                            if (-not (Test-Path -LiteralPath $appsDir)) { $null = New-Item -ItemType Directory -Path $appsDir -Force -ErrorAction SilentlyContinue }
                            Set-ItemProperty -LiteralPath $srchGmKey -Name "DefaultApplicationsPath" -Value $appsDir -ErrorAction SilentlyContinue
                        }
                    }
                } catch {}
            }
            if ($hiveShort -eq "15" -and (Get-Command Repair-SP2013WindowsServer2019ReOpenFileBug -ErrorAction SilentlyContinue)) {
                $null = Repair-SP2013WindowsServer2019ReOpenFileBug
            }
            $script:WizardSddlSqlTarget = if (-not [string]::IsNullOrWhiteSpace($cfgNow.TargetServer)) { [string]$cfgNow.TargetServer } elseif (-not [string]::IsNullOrWhiteSpace($cfgNow.Server)) { [string]$cfgNow.Server } else { "localhost\SHAREPOINT" }
            $onPollSddl = $null
            $onRetrySddl = $null
            if ($InstallMode -eq "2" -and (Get-Command Ensure-SPStandaloneAnalyticsShares -ErrorAction SilentlyContinue)) {
                $onPollSddl = {
                    $null = Ensure-SPStandaloneAnalyticsShares -SqlServer $script:WizardSddlSqlTarget -InstallMode "2" -Quiet
                }
                $onRetrySddl = {
                    $null = Ensure-SPStandaloneAnalyticsShares -SqlServer $script:WizardSddlSqlTarget -InstallMode "2"
                }
            }
            $seqSteps = Build-SPPsConfigStepSequence -Config $cfgNow -UseMinRole $supportsMinRole
            & $AppendExecLog ("=== Starting PSConfig ({0}) via {1} ===" -f $cfgNow.FarmOperation, $psExeInfo.ExePath) "Cyan"
            $runRes = Invoke-SPPsConfigSequenceLive -PsConfigExe $psExeInfo.ExePath -Steps $seqSteps -LogDir $LogDir -OnLog $AppendExecLog -OnProgress $SetExecProgress -OnDoEvents { [System.Windows.Forms.Application]::DoEvents() } -CancelState $script:WizardCancelState -OnPollTick $onPollSddl -OnSddlWorkgroupRetry $onRetrySddl

            if ($runRes.Success) {
                $script:WizardExecutedLiveSuccess = $true
                $script:WizardActionTag = "AlreadyExecuted"
                & $AppendExecLog "[OK] PSConfig completed successfully!" "Success"
                if ($cfgNow.FarmOperation -eq "Disconnect") {
                    Remove-Item -LiteralPath (Join-Path $stateDir "psconfig.done") -Force -ErrorAction SilentlyContinue
                    & $AppendExecLog "[INFO] Server disconnected from farm. Removed psconfig.done marker." "Info"
                } elseif ($chkRunFarmAfterPsConfig.Checked) {
                    $null = & $RunStage2FarmConfigLive
                }
                $btnRunCli.Text = & $WStr "WizardBtnFinishClose" "Finish & Continue" "Zako$([char]0x0144)cz i kontynuuj"
                $btnRunCli.BackColor = [System.Drawing.Color]::FromArgb(16, 185, 129)
            } else {
                & $AppendExecLog ("[FAIL] PSConfig stopped on step '{0}' (ExitCode={1}). Running automatic PSCDiagnostics error analysis..." -f $runRes.FailedStep, $runRes.ExitCode) "Error"
                & $RunDiagnosticAnalysis
            }
        } finally {
            & $SetBusyUi $false
        }
    }

    $btnExecRunNow.add_Click({ & $ExecutePsConfigLiveInWizard })

    # Tab 3 buttons
    $btnPreviewFarmPs.add_Click({
        $spec = & $BuildStage2Spec
        $txt = Build-SPFarmConfigScript -Spec $spec -EditionCode $activeEdCodeWiz -HiveShort $hiveShort -UseEnvironmentSecrets
        $tabMain.SelectedTab = $tabExec
        $rtbExecLog.Clear()
        & $AppendExecLog "=== PREVIEW: Stage-2 Farm Configuration PowerShell Script ===" "Cyan"
        $masked = [regex]::Replace($txt, "ConvertTo-SecureString\s+'(?:''|[^'])*'", "ConvertTo-SecureString '********'")
        $masked = [regex]::Replace($masked, "(?i)(-Passphrase\s+)'(?:''|[^'])*'", '$1''********''')
        $masked = [regex]::Replace($masked, "(?i)(SPWIZ_(?:(?:ACC|APPPOOL|SERVICES|SEARCH|CRAWL)_PASS|FARM_PASSPHRASE)\s*=\s*)'(?:''|[^'])*'", '$1''********''')
        foreach ($ln in ($masked -split "`r?`n")) {
            & $AppendExecLog $ln "Info"
        }
    })

    $btnRunFarmCfgNow.add_Click({
        if ($script:WizardIsBusy) { return }
        $script:WizardCancelState.Requested = $false
        & $SetBusyUi $true
        try { $null = & $RunStage2FarmConfigLive } finally { & $SetBusyUi $false }
    })

    # Tab 4: Farm / DB / CU Scan & Upgrade
    $btnScanFarm.add_Click({
        if ($script:WizardIsBusy) { return }
        $lblMaintSummary.Text = & $WStr "WizardMaintScanning" "Scanning SharePoint farm, product status, databases and services..." "Skanowanie farmy SharePoint, statusu CU/PU, baz danych i us$([char]0x0142)ug..."
        $lvFarmDbs.Items.Clear()
        $form.Refresh()
        $st = Get-SPFarmMaintenanceStatus -HiveShort $hiveShort
        $svcParts = @($st.Services | ForEach-Object { "$($_.Name):$($_.Status)" })
        if ($st.FarmConnected) {
            $upgCnt = @($st.Databases | Where-Object { $_.NeedsUpgrade }).Count
            $lblMaintSummary.ForeColor = if ($upgCnt -gt 0 -or $st.FarmNeedsUpg) { [System.Drawing.Color]::FromArgb(180, 83, 9) } else { [System.Drawing.Color]::FromArgb(22, 101, 52) }
            $lblMaintSummary.Text = ("Build: {0} | Product: {1} | DBs: {2} (NeedsUpgrade: {3})`nServices: {4}" -f $st.BuildVersion, $st.ProductStatus, $st.Databases.Count, $upgCnt, ($svcParts -join " | "))
            foreach ($db in $st.Databases) {
                $li = New-Object System.Windows.Forms.ListViewItem([string]$db.Name)
                $null = $li.SubItems.Add([string]$db.Type)
                $null = $li.SubItems.Add([string]$db.Version)
                $null = $li.SubItems.Add($(if ($db.NeedsUpgrade) { "YES (!)" } else { "No" }))
                $null = $li.SubItems.Add([string]$db.Status)
                if ($db.NeedsUpgrade) {
                    $li.BackColor = [System.Drawing.Color]::FromArgb(254, 243, 199)
                    $li.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
                }
                $null = $lvFarmDbs.Items.Add($li)
            }
        } else {
            $lblMaintSummary.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            $shortErr = if ($st.ErrorMessage.Length -gt 120) { $st.ErrorMessage.Substring(0, 120) + "..." } else { $st.ErrorMessage }
            $lblMaintSummary.Text = ("Not connected to SharePoint farm ({0})`nServices: {1}" -f $shortErr, ($svcParts -join " | "))
        }
    })

    $btnRunCuUpgrade.add_Click({
        if ($script:WizardIsBusy) { return }
        $psExeInfo = Find-SPPsConfigExecutable -HiveShort $hiveShort
        if (-not $psExeInfo.Found) {
            [System.Windows.Forms.MessageBox]::Show($form, "psconfig.exe not found (Hive $hiveShort).", "CU Upgrade", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
            return
        }
        $tabMain.SelectedTab = $tabExec
        $rtbExecLog.Clear()
        $rtbDiagReport.Clear()
        $script:WizardCancelState.Requested = $false
        & $SetBusyUi $true
        try {
            & $AppendExecLog "=== CU / PU UPGRADE PIPELINE (PSConfig B2B + Upgrade-SPContentDatabase + Get-SPProduct) ===" "Cyan"
            if (Get-Command Grant-SPSetupAccountFarmDbAccess -ErrorAction SilentlyContinue) {
                try {
                    if (-not (Get-Command Get-SPDatabase -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name 'Microsoft.SharePoint.PowerShell' -ErrorAction SilentlyContinue))) {
                        Add-PSSnapin 'Microsoft.SharePoint.PowerShell' -ErrorAction SilentlyContinue
                    }
                    $cuFarmAcct = $txtUser.Text.Trim()
                    $cuFarmPass = if ($chkSinglePassword -and $chkSinglePassword.Checked) { $txtCommonPass.Text } else { $txtPass.Text }
                    if (Get-Command Get-SPDatabase -ErrorAction SilentlyContinue) {
                        foreach ($cuDb in @(Get-SPDatabase -ErrorAction SilentlyContinue)) {
                            if (-not (Test-SPDatabaseCallerSqlAccess -Database $cuDb)) {
                                $cuGr = Grant-SPSetupAccountFarmDbAccess -Database $cuDb -FarmAccount $cuFarmAcct -FarmPassword $cuFarmPass
                                if ($cuGr -and $cuGr.Success -and $cuGr.Changed) {
                                    & $AppendExecLog ("[OK] " + $cuGr.Message) "Success"
                                }
                            }
                        }
                    }
                } catch { $null = $_ }
            }
            $cuSteps = @(
                [PSCustomObject]@{ Name = "upgrade";            Args = "-cmd upgrade -inplace b2b -wait -force"; MaskedArgs = "-cmd upgrade -inplace b2b -wait -force"; Weight = 45.0 },
                [PSCustomObject]@{ Name = "applicationcontent"; Args = "-cmd applicationcontent -install";       MaskedArgs = "-cmd applicationcontent -install";       Weight = 15.0 },
                [PSCustomObject]@{ Name = "installfeatures";    Args = "-cmd installfeatures";                   MaskedArgs = "-cmd installfeatures";                   Weight = 20.0 },
                [PSCustomObject]@{ Name = "secureresources";    Args = "-cmd secureresources";                   MaskedArgs = "-cmd secureresources";                   Weight = 20.0 }
            )
            $uRes = Invoke-SPPsConfigSequenceLive -PsConfigExe $psExeInfo.ExePath -Steps $cuSteps -LogDir $LogDir -OnLog $AppendExecLog -OnProgress $SetExecProgress -OnDoEvents { [System.Windows.Forms.Application]::DoEvents() } -CancelState $script:WizardCancelState
            if (-not $uRes.Success) {
                & $RunDiagnosticAnalysis
                return
            }
            $doContentUpg = if ($chkUpgradeContentDbs.Checked) { '$true' } else { '$false' }
            $dbUpgScript = @"
`$ErrorActionPreference = 'Continue'
if (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name 'Microsoft.SharePoint.PowerShell' -ErrorAction SilentlyContinue))) { Add-PSSnapin 'Microsoft.SharePoint.PowerShell' -ErrorAction Stop }
`$dbs = @(Get-SPDatabase | Where-Object { `$_.NeedsUpgrade -eq `$true -or `$_.NeedsUpgradeIncludeChildren -eq `$true -or ([string]`$_.IsBackwardsCompatible -eq 'False') })
Write-Output "[INFO] Databases still flagging upgrade after PSConfig B2B: `$(`$dbs.Count)"
`$nonContentLeft = @()
foreach (`$d in `$dbs) {
    if ((`$d -is [Microsoft.SharePoint.Administration.SPContentDatabase]) -and (Get-Command Upgrade-SPContentDatabase -ErrorAction SilentlyContinue)) {
        Write-Output "[INFO] Upgrading content database: `$(`$d.Name)..."
        try {
            Upgrade-SPContentDatabase -Identity `$d -Confirm:`$false | Out-Null
            Write-Output "[OK] Upgraded `$(`$d.Name)"
        } catch { Write-Output "[ERROR] `$(`$d.Name): `$(`$_.Exception.Message)" }
    } elseif (`$d.GetType().Name -eq 'StateDatabase') {
        try {
            `$faCu = (Get-SPFarm -ErrorAction SilentlyContinue).DefaultServiceAccount
            if (`$faCu -and (-not [string]::IsNullOrEmpty([string]`$faCu.Name)) -and `$d.PSObject.Methods['GrantAccessToProcessIdentity']) { `$d.GrantAccessToProcessIdentity([string]`$faCu.Name) }
        } catch {}
        if (([string]`$d.IsBackwardsCompatible -eq 'False') -and (Get-Command Initialize-SPStateServiceDatabase -ErrorAction SilentlyContinue)) {
            try { `$null = Initialize-SPStateServiceDatabase -Identity `$d -ErrorAction SilentlyContinue } catch {}
        }
        if ([string]`$d.IsBackwardsCompatible -eq 'False') {
            try { `$d.Provision(); Write-Output "[OK] Re-provisioned StateDatabase `$(`$d.Name)" } catch { Write-Output "[WARN] StateDatabase `$(`$d.Name): `$(`$_.Exception.Message)" }
        }
        `$nonContentLeft += `$d
    } else {
        `$nonContentLeft += `$d
    }
}
if (`$nonContentLeft.Count -gt 0 -and (Get-Command Upgrade-SPFarm -ErrorAction SilentlyContinue)) {
    `$ncList = ((`$nonContentLeft | ForEach-Object { [string]`$_.Name }) -join ', ')
    Write-Output "[INFO] Running Upgrade-SPFarm for remaining service database(s): `$ncList"
    try { Upgrade-SPFarm -Confirm:`$false | Out-Null; Write-Output "[OK] Upgrade-SPFarm completed." } catch { Write-Output "[WARN] Upgrade-SPFarm: `$(`$_.Exception.Message)" }
}
if ($doContentUpg) {
    foreach (`$cdb in @(Get-SPContentDatabase -ErrorAction SilentlyContinue | Where-Object { `$_.NeedsUpgrade -eq `$true -or `$_.NeedsUpgradeIncludeChildren -eq `$true -or ([string]`$_.IsBackwardsCompatible -eq 'False') })) {
        Write-Output "[INFO] Upgrade-SPContentDatabase: `$(`$cdb.Name)..."
        try { Upgrade-SPContentDatabase -Identity `$cdb -Confirm:`$false; Write-Output "[OK] Upgraded content DB `$(`$cdb.Name)" } catch { Write-Output "[WARN] `$(`$cdb.Name): `$(`$_.Exception.Message)" }
    }
}
Write-Output "[INFO] Running Get-SPProduct -Local to refresh patch status..."
try { `$null = Get-SPProduct -Local; Write-Output "[OK] Get-SPProduct -Local refreshed." } catch { Write-Output "[WARN] Get-SPProduct: `$(`$_.Exception.Message)" }
"@
            $null = Invoke-SPPowerShellChildScriptLive -ScriptContent $dbUpgScript -HiveShort $hiveShort -OnLog $AppendExecLog -OnDoEvents { [System.Windows.Forms.Application]::DoEvents() } -CancelState $script:WizardCancelState
            & $SetExecProgress 100.0 "CU/PU Upgrade completed."
            & $AppendExecLog "[OK] CU/PU Upgrade pipeline finished." "Success"
        } finally {
            & $SetBusyUi $false
        }
    })

    # Tab 4: SQL Orphaned Databases Scan & Selective Drop
    $script:LastScannedActiveFarmDbs = @()
    $ScanSqlOrphansAction = {
        $lvSqlDbs.Items.Clear()
        $parsedS = Resolve-SqlAliasAndTarget -InputText $txtServer.Text.Trim() -CurrentMode $InstallMode
        $targetS = if ($InstallMode -eq "2") { "localhost\SHAREPOINT" } else { $parsedS.Target }
        $freshReg = Get-SPExistingFarmConfigInfo -HiveVersionFull $hiveVer
        $activeCfgDb = if ($freshReg.IsConnected) { $freshReg.Database } else { "" }
        $activeFarmDbNames = New-Object System.Collections.Generic.List[string]
        if (-not [string]::IsNullOrWhiteSpace($activeCfgDb)) { $activeFarmDbNames.Add($activeCfgDb) }
        if ($freshReg.IsConnected) {
            try {
                $farmStScan = Get-SPFarmMaintenanceStatus -HiveShort $hiveShort
                if ($farmStScan -and $farmStScan.FarmConnected -and $farmStScan.Databases) {
                    foreach ($fdb in $farmStScan.Databases) {
                        if ($fdb -and -not [string]::IsNullOrWhiteSpace([string]$fdb.Name)) {
                            $activeFarmDbNames.Add([string]$fdb.Name)
                        }
                    }
                }
            } catch {}
        }
        $script:LastScannedActiveFarmDbs = $activeFarmDbNames.ToArray()
        $resSql = Get-SPSqlSharePointDatabases -TargetServer $targetS -ActiveConfigDbName $activeCfgDb -ActiveFarmDatabaseNames $script:LastScannedActiveFarmDbs
        if (-not $resSql.Success) {
            [System.Windows.Forms.MessageBox]::Show($form, "SQL scan failed ($targetS):`n$($resSql.ErrorMessage)", "SQL Server", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
            return
        }
        foreach ($d in $resSql.Databases) {
            $li = New-Object System.Windows.Forms.ListViewItem([string]$d.Name)
            $li.Tag = $d
            $null = $li.SubItems.Add([string]$d.SizeMB)
            $null = $li.SubItems.Add([string]$d.StateDesc)
            $null = $li.SubItems.Add([string]$d.CreateDate)
            if ($d.IsActiveConfigDb) {
                $null = $li.SubItems.Add((& $WStr "WizardSqlDbActive" "ACTIVE Farm DB (Protected)" "AKTYWNA baza farmy (Chroniona)"))
                $li.BackColor = [System.Drawing.Color]::FromArgb(220, 252, 231)
                $li.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
            } else {
                $stLbl = if ($freshReg.IsConnected) {
                    & $WStr "WizardSqlDbFarmOrOther" "Unlinked / Other DB" "Niepod$([char]0x0142)$([char]0x0105)czona / inna baza"
                } else {
                    & $WStr "WizardSqlDbOrphan" "Orphaned (Server not joined)" "Osierocona (serwer niepod$([char]0x0142)$([char]0x0105)czony)"
                }
                $null = $li.SubItems.Add($stLbl)
                if (-not $freshReg.IsConnected) { $li.BackColor = [System.Drawing.Color]::FromArgb(254, 243, 199) }
            }
            $null = $lvSqlDbs.Items.Add($li)
        }
    }

    $btnScanSqlDbs.add_Click({ & $ScanSqlOrphansAction })
    $btnSelectOrphans.add_Click({
        if ($InstallMode -eq "1") {
            [System.Windows.Forms.MessageBox]::Show(
                $form,
                (& $WStr "WizardErrAutoSelectMode1" "Automatic orphan selection is disabled in Mode 1 (remote/shared SQL Server) to protect databases belonging to other farms. Review and check databases manually if needed." "Automatyczne zaznaczanie osieroconych baz jest zablokowane w Trybie 1 (zdalny/wsp$([char]0x00F3)$([char]0x0142)dzielony SQL Server), aby chroni$([char]0x0107) bazy innych farm. W razie potrzeby zaznacz bazy r$([char]0x0119)cznie po weryfikacji."),
                "SQL Protection",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            return
        }
        $curCfgOrph = $txtDb.Text.Trim()
        $curAdmOrph = $txtAdminDb.Text.Trim()
        foreach ($li in $lvSqlDbs.Items) {
            $meta = $li.Tag
            if ($meta -and (-not $meta.IsActiveConfigDb) -and (($meta.Name -match '^(?i)(SharePoint_Config|SharePoint_AdminContent)') -or (-not [string]::IsNullOrWhiteSpace($curCfgOrph) -and $meta.Name -ieq $curCfgOrph) -or (-not [string]::IsNullOrWhiteSpace($curAdmOrph) -and $meta.Name -ieq $curAdmOrph))) {
                $li.Checked = $true
            }
        }
    })
    $btnDropSqlDbs.add_Click({
        $selectedNames = New-Object System.Collections.Generic.List[string]
        foreach ($li in $lvSqlDbs.CheckedItems) {
            $meta = $li.Tag
            if ($meta -and $meta.IsActiveConfigDb) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrDropActive" "Cannot drop active farm database '$($meta.Name)'. Disconnect this server from the farm first." "Nie mo$([char]0x017C)na usun$([char]0x0105)$([char]0x0107) aktywnej bazy farmy '$($meta.Name)'. Najpierw od$([char]0x0142)$([char]0x0105)cz serwer od farmy."), "SQL Protection", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $li.Checked = $false
                return
            }
            $selectedNames.Add($li.Text)
        }
        if ($selectedNames.Count -eq 0) { return }
        $msgDrop = [string]::Format((& $WStr "WizardConfirmDropSqlFmt" "PERMANENTLY DROP the following {0} SQL database(s)?`n`n - {1}`n`nThis action cannot be undone!" "TRWALE USUN$([char]0x0104)$([char]0x0106) poni$([char]0x017C)sze bazy SQL ({0})?`n`n - {1}`n`nTej operacji nie mo$([char]0x017C)na cofn$([char]0x0105)$([char]0x0107)!"), $selectedNames.Count, ($selectedNames -join "`n - "))
        if ([System.Windows.Forms.MessageBox]::Show($form, $msgDrop, "DROP DATABASE", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning, [System.Windows.Forms.MessageBoxDefaultButton]::Button2) -ne [System.Windows.Forms.DialogResult]::Yes) { return }

        $parsedS = Resolve-SqlAliasAndTarget -InputText $txtServer.Text.Trim() -CurrentMode $InstallMode
        $targetS = if ($InstallMode -eq "2") { "localhost\SHAREPOINT" } else { $parsedS.Target }
        $freshReg = Get-SPExistingFarmConfigInfo -HiveVersionFull $hiveVer
        $tabMain.SelectedTab = $tabExec
        & $AppendExecLog "=== Dropping selected SQL databases on $targetS ===" "Cyan"
        $null = Remove-SPSqlOrphanDatabases -TargetServer $targetS -DatabaseNames $selectedNames.ToArray() -ProtectedConfigDbName $(if ($freshReg.IsConnected) { $freshReg.Database } else { "" }) -ProtectedDatabaseNames $script:LastScannedActiveFarmDbs -OnLog $AppendExecLog
        & $ScanSqlOrphansAction
    })

    # Tab 4: 1-Click Maintenance Tools
    $RunExtraScriptTool = {
        param([string]$ScriptFileName, [string]$Title, [string]$ExtraArgs = "")
        if ($script:WizardIsBusy) { return }
        $toolPath = Join-Path $scriptsRootDir "extra\$ScriptFileName"
        if (-not (Test-Path -LiteralPath $toolPath -ErrorAction SilentlyContinue)) {
            [System.Windows.Forms.MessageBox]::Show($form, "Tool script not found: $toolPath", $Title, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
            return
        }
        $tabMain.SelectedTab = $tabExec
        $script:WizardCancelState.Requested = $false
        & $SetBusyUi $true
        try {
            & $AppendExecLog "=== $Title ($ScriptFileName) ===" "Cyan"
            $wrapper = "& '$($toolPath -replace "'","''")' $ExtraArgs 2>&1 | ForEach-Object { Write-Output `$_ }"
            $rTool = Invoke-SPPowerShellChildScriptLive -ScriptContent $wrapper -HiveShort $hiveShort -OnLog $AppendExecLog -OnDoEvents { [System.Windows.Forms.Application]::DoEvents() } -CancelState $script:WizardCancelState
            if ($rTool.Success) { & $AppendExecLog "[OK] $Title completed." "Success" }
            else { & $AppendExecLog "[WARN] $Title exited with code $($rTool.ExitCode)." "Warning" }
        } finally {
            & $SetBusyUi $false
        }
    }

    $btnToolClearCache.add_Click({ & $RunExtraScriptTool "Clear-SPConfigCache.ps1" "Clear SharePoint Config Cache" "-Language '$($script:CurrentWizardLang)'" })
    $btnToolRepairDc.add_Click({ & $RunExtraScriptTool "Repair-SPDistributedCache.ps1" "Repair Distributed Cache (AppFabric)" "-InstallMode '$InstallMode' -Language '$($script:CurrentWizardLang)'" })
    $btnToolRepairSvc.add_Click({
        if ($script:WizardIsBusy) { return }
        $tabMain.SelectedTab = $tabExec
        & $AppendExecLog "=== Restarting Core SharePoint/IIS Services + Repairing Proxies ===" "Cyan"
        foreach ($sn in @("SPTimerV4", "SPAdminV4", "SPTraceV4", "W3SVC", "WAS")) {
            $sObj = Get-Service -Name $sn -ErrorAction SilentlyContinue
            if ($sObj) {
                try { Set-Service -Name $sn -StartupType Automatic -ErrorAction SilentlyContinue; if ($sObj.Status -ne "Running") { Start-Service -Name $sn -ErrorAction SilentlyContinue }; & $AppendExecLog "[OK] Service $sn : $((Get-Service -Name $sn).Status)" "Success" }
                catch { & $AppendExecLog "[WARN] Service $sn : $($_.Exception.Message)" "Warning" }
            }
        }
        & $RunExtraScriptTool "Repair-SPServices.ps1" "Repair Service Application Proxies" "-Language '$($script:CurrentWizardLang)'"
    })
    $btnToolResetDone.add_Click({
        $doneF = Join-Path $stateDir "psconfig.done"
        if (Test-Path -LiteralPath $doneF) {
            Remove-Item -LiteralPath $doneF -Force -ErrorAction SilentlyContinue
            [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardResetDoneOk" "Removed psconfig.done marker. The installer will now allow re-running the PSConfig stage cleanly." "Usuni$([char]0x0119)to znacznik psconfig.done. Instalator pozwoli teraz czysto ponowi$([char]0x0107) etap PSConfig."), "psconfig.done", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        } else {
            [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardResetDoneNone" "Marker psconfig.done does not exist (already clean)." "Znacznik psconfig.done nie istnieje (etap jest ju$([char]0x017C) gotowy do uruchomienia)."), "psconfig.done", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        }
    })
    $btnToolDisconnect.add_Click({
        if ($script:WizardIsBusy) { return }
        $confirmD = & $WStr "WizardConfirmDisconnect" "Are you sure you want to disconnect this server from the SharePoint farm (-cmd configdb -disconnect)?" "Czy na pewno chcesz od$([char]0x0142)$([char]0x0105)czy$([char]0x0107) ten serwer od farmy SharePoint (-cmd configdb -disconnect)?"
        if ([System.Windows.Forms.MessageBox]::Show($form, $confirmD, "Disconnect", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning) -ne [System.Windows.Forms.DialogResult]::Yes) { return }
        $psExeInfo = Find-SPPsConfigExecutable -HiveShort $hiveShort
        if (-not $psExeInfo.Found) { return }
        $tabMain.SelectedTab = $tabExec
        $script:WizardCancelState.Requested = $false
        & $SetBusyUi $true
        try {
            $dSteps = @([PSCustomObject]@{ Name = "configdb"; Args = "-cmd configdb -disconnect"; MaskedArgs = "-cmd configdb -disconnect"; Weight = 100.0 })
            $dRes = Invoke-SPPsConfigSequenceLive -PsConfigExe $psExeInfo.ExePath -Steps $dSteps -LogDir $LogDir -OnLog $AppendExecLog -OnProgress $SetExecProgress -OnDoEvents { [System.Windows.Forms.Application]::DoEvents() } -CancelState $script:WizardCancelState
            if ($dRes.Success) {
                Remove-Item -LiteralPath (Join-Path $stateDir "psconfig.done") -Force -ErrorAction SilentlyContinue
                & $AppendExecLog "[OK] Disconnected from farm and cleared psconfig.done." "Success"
            } else { & $RunDiagnosticAnalysis }
        } finally { & $SetBusyUi $false }
    })
    $btnToolDeployWsp.add_Click({
        if ($script:WizardIsBusy -or ($hiveShort -eq "14")) { return }
        $wspScript = Join-Path $scriptsRootDir "solutions\SPAdminExtensions\Deploy-SPAdminExtensionsWsp.ps1"
        if (-not (Test-Path -LiteralPath $wspScript -PathType Leaf)) {
            [System.Windows.Forms.MessageBox]::Show($form, "WSP deploy script not found: $wspScript", "SPAdminExtensions.wsp", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
            return
        }
        $tabMain.SelectedTab = $tabExec
        $script:WizardCancelState.Requested = $false
        & $SetBusyUi $true
        try {
            & $AppendExecLog "=== Deploying Central Administration Extensions (SPAdminExtensions.wsp) ===" "Cyan"
            $wspWrap = "& '$($wspScript -replace "'","''")' -StateDir '$($stateDir -replace "'","''")' -ForceRebuild 2>&1 | ForEach-Object { Write-Output `$_ }"
            $rWsp = Invoke-SPPowerShellChildScriptLive -ScriptContent $wspWrap -HiveShort $hiveShort -OnLog $AppendExecLog -OnDoEvents { [System.Windows.Forms.Application]::DoEvents() } -CancelState $script:WizardCancelState
            if ($rWsp.Success) { & $AppendExecLog "[OK] SPAdminExtensions.wsp deployed and activated in Central Administration." "Success" }
            else { & $AppendExecLog "[WARN] SPAdminExtensions.wsp deployment exited with code $($rWsp.ExitCode)." "Warning" }
        } finally {
            & $SetBusyUi $false
        }
    })

    # ==========================================================================
    # TAB 1 LIVE SYNC, PRE-FLIGHT, LOAD JSON & FOOTER HANDLERS
    # ==========================================================================
    $RefreshPassphraseIndicators = {
        $op = & $GetSelectedFarmOp
        if ($op -in @("Standalone", "UpgradeRepair", "Disconnect")) {
            $lblPhraseStatus.Text = ""; $lblPhraseMatch.Text = ""; return
        }
        $cmp = Test-SPPassphraseComplexity -Passphrase $txtPassphrase.Text
        if ($cmp.IsPath) {
            $lblPhraseStatus.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            $lblPhraseStatus.Text = & $WStr "WizardErrPathInField" "Folder path detected!" "Wykryto $([char]0x015B)cie$([char]0x017C)k$([char]0x0119) folderu!"
        } elseif ($cmp.IsValid) {
            $lblPhraseStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
            $lblPhraseStatus.Text = [string]::Format((& $WStr "WizardPhraseOkFmt" "OK ({0} chars, {1}/4)" "OK ({0} zn., {1}/4)"), $cmp.Length, $cmp.ClassCount)
        } else {
            $lblPhraseStatus.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9)
            $lblPhraseStatus.Text = [string]::Format((& $WStr "WizardPhraseWeakFmt" "Min 8 chars, 3/4 ({0}, {1}/4)" "Min. 8 zn., 3/4 ({0}, {1}/4)"), $cmp.Length, $cmp.ClassCount)
        }
        if ($op -eq "Create") {
            if ([string]::IsNullOrEmpty($txtPassphrase.Text) -and [string]::IsNullOrEmpty($txtPassphraseConfirm.Text)) {
                $lblPhraseMatch.Text = ""
            } elseif ($txtPassphrase.Text -ceq $txtPassphraseConfirm.Text) {
                $lblPhraseMatch.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                $lblPhraseMatch.Text = & $WStr "WizardPhraseMatchOk" "Match OK" "Zgodne OK"
            } else {
                $lblPhraseMatch.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
                $lblPhraseMatch.Text = & $WStr "WizardPhraseMatchErr" "Does not match!" "Niezgodne!"
            }
        } else { $lblPhraseMatch.Text = "" }
    }

    $UpdateExtraOptsSummary = {
        $isPlSum = ($script:CurrentWizardLang -like "pl*")
        $parts = New-Object System.Collections.Generic.List[string]
        if ([bool]$script:WizardExtraOpts.SkipRegisterAsDistributedCacheHost) {
            $parts.Add($(if ($isPlSum) { "[!] Bez Distributed Cache (-skipregisterasdistributedcachehost)" } else { "[!] Skip Distributed Cache (-skipregisterasdistributedcachehost)" }))
        } elseif ($hiveShort -ne "14" -and [bool]$script:WizardExtraOpts.ConfigureDistributedCacheSize) {
            $parts.Add("DC: $($script:WizardExtraOpts.DistributedCacheSizeMB) MB")
        }
        if ([bool]$script:WizardExtraOpts.ConfigureUlsLimits) {
            $parts.Add("ULS: $($script:WizardExtraOpts.UlsMaxDiskGB)GB/$($script:WizardExtraOpts.UlsDaysToKeep)d")
        }
        if ($hiveShort -ne "14" -and $chkSvcSearch.Checked -and [bool]$script:WizardExtraOpts.ConfigureSearchSchedule) {
            $parts.Add("Search: $($script:WizardExtraOpts.SearchIncIntervalMinutes)m")
        }
        if ($hiveShort -ne "14" -and $chkSvcAppMgmt.Checked -and [bool]$script:WizardExtraOpts.ConfigureAppDomain -and -not [string]::IsNullOrWhiteSpace([string]$script:WizardExtraOpts.AppDomain)) {
            $parts.Add("Apps: $($script:WizardExtraOpts.AppDomain)")
        }
        if (-not [string]::IsNullOrWhiteSpace([string]$script:WizardExtraOpts.SmtpServer)) {
            $parts.Add("SMTP: $($script:WizardExtraOpts.SmtpServer)")
        }
        if ($hiveShort -ne "14" -and [bool]$script:WizardExtraOpts.InstallAdminExtensionsWsp) {
            $parts.Add("CA .wsp")
        }
        $lblSvcAppsNote.ForeColor = if ([bool]$script:WizardExtraOpts.SkipRegisterAsDistributedCacheHost) {
            [System.Drawing.Color]::FromArgb(180, 83, 9)
        } else {
            [System.Drawing.Color]::FromArgb(71, 85, 105)
        }
        $lblSvcAppsNote.Text = if ($parts.Count -gt 0) {
            ($parts -join " | ")
        } else {
            & $WStr "WizardExtraOptsNoneSummary" "Default farm services; click 'Extra Options...' for ULS, Cache, Search, Apps & SkipDC." "Domy$([char]0x015B)lne opcje us$([char]0x0142)ug; kliknij 'Opcje dodatkowe...', aby zmieni$([char]0x0107) ULS, Cache, Search, Apps lub SkipDC."
        }
        $toolTip.SetToolTip($lblSvcAppsNote, $lblSvcAppsNote.Text)
    }

    $ShowExtraFarmOptionsDialog = {
        $isPlD = ($script:CurrentWizardLang -like "pl*")
        $opNow = & $GetSelectedFarmOp
        $roleNow = & $GetSelectedServerRoleCode
        $canSkipDcNow = ($hiveShort -ne "14") -and ($opNow -in @("Create", "Connect")) -and ((-not $supportsMinRole) -or ($roleNow -in @("", "Custom")))

        $dlg = New-Object System.Windows.Forms.Form
        $dlg.Text = if ($isPlD) { "Opcje dodatkowe PSConfig i Stage-2 (Distributed Cache, ULS, Search, Apps)" } else { "Extra PSConfig & Stage-2 Options (Distributed Cache, ULS, Search, Apps)" }
        $dlg.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
        $dlg.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
        $dlg.MaximizeBox = $false; $dlg.MinimizeBox = $false
        $dlg.ClientSize = New-Object System.Drawing.Size(610, 582)
        $dlg.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
        $dlg.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
        $dlgTip = New-Object System.Windows.Forms.ToolTip
        $dlgTip.AutoPopDelay = 25000; $dlgTip.InitialDelay = 200; $dlgTip.ReshowDelay = 100; $dlgTip.ShowAlways = $true

        # 1. PSConfig & Distributed Cache
        $gDc = New-Object System.Windows.Forms.GroupBox
        $gDc.Text = if ($isPlD) { "1. PSConfig i Distributed Cache (AppFabric 1.1)" } else { "1. PSConfig && Distributed Cache (AppFabric 1.1)" }
        $gDc.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
        $gDc.Location = New-Object System.Drawing.Point(12, 10); $gDc.Size = New-Object System.Drawing.Size(586, 86)
        $dlg.Controls.Add($gDc)

        $chkDlgSkipDc = New-Object System.Windows.Forms.CheckBox
        $chkDlgSkipDc.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
        $chkDlgSkipDc.Text = if ($isPlD) { "Pomi$([char]0x0144) rejestracj$([char]0x0119) tego serwera jako hosta Distributed Cache (-skipregisterasdistributedcachehost)" } else { "Skip registering this server as a Distributed Cache host (-skipregisterasdistributedcachehost)" }
        $chkDlgSkipDc.Checked = ($canSkipDcNow -and [bool]$script:WizardExtraOpts.SkipRegisterAsDistributedCacheHost)
        $chkDlgSkipDc.Enabled = $canSkipDcNow
        $chkDlgSkipDc.Location = New-Object System.Drawing.Point(14, 22); $chkDlgSkipDc.Size = New-Object System.Drawing.Size(560, 22)
        $gDc.Controls.Add($chkDlgSkipDc)
        $tipSkipDcFull = if ($isPlD) {
            "Przekazuje prze$([char]0x0142)$([char]0x0105)cznik -skipregisterasdistributedcachehost do 'psconfig.exe -cmd configdb' oraz wy$([char]0x0142)$([char]0x0105)cza automatyczne uruchamianie AppFabric na tym serwerze.`r`n`r`nKiedy zaznaczy$([char]0x0107)?`r`n- Do$([char]0x0142)$([char]0x0105)czanie dedykowanego serwera Search lub Application do istniej$([char]0x0105)cej farmy (Microsoft nie zaleca $([char]0x0142)$([char]0x0105)czenia Search i Distributed Cache na tym samym ho$([char]0x015B)cie).`r`n- Tworzenie nowej farmy na dedykowanym serwerze APP/CA, gdy Distributed Cache b$([char]0x0119)dzie uruchomiony dopiero na kolejnym serwerze WFE/DC.`r`n- Zostaw ODZNACZONE na farmie 1-serwerowej lub pierwszym WFE."
        } else {
            "Passes -skipregisterasdistributedcachehost to 'psconfig.exe -cmd configdb' and prevents automatic AppFabric provisioning on this host.`r`n`r`nWhen to check?`r`n- Joining a dedicated Search or Application server to an existing farm (Microsoft recommends separating Search and Distributed Cache in multi-server farms).`r`n- Creating a new farm on a dedicated APP/CA server when Distributed Cache will live on another WFE/DC server.`r`n- Leave UNCHECKED on single-server farms or primary WFE hosts."
        }
        $dlgTip.SetToolTip($chkDlgSkipDc, $tipSkipDcFull)

        $chkDlgDcSize = New-Object System.Windows.Forms.CheckBox
        $chkDlgDcSize.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
        $chkDlgDcSize.Text = if ($isPlD) { "Ustaw rozmiar pami$([char]0x0119)ci Distributed Cache (Update-SPDistributedCacheSize):" } else { "Configure Distributed Cache memory size (Update-SPDistributedCacheSize):" }
        $chkDlgDcSize.Checked = ($hiveShort -ne "14" -and [bool]$script:WizardExtraOpts.ConfigureDistributedCacheSize)
        $chkDlgDcSize.Enabled = ($hiveShort -ne "14" -and (-not $chkDlgSkipDc.Checked))
        $chkDlgDcSize.Location = New-Object System.Drawing.Point(14, 52); $chkDlgDcSize.Size = New-Object System.Drawing.Size(442, 22)
        $gDc.Controls.Add($chkDlgDcSize)

        $numDlgDcMb = New-Object System.Windows.Forms.NumericUpDown
        $numDlgDcMb.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
        $numDlgDcMb.Minimum = 256; $numDlgDcMb.Maximum = 16384; $numDlgDcMb.Increment = 128
        $numDlgDcMb.Value = [Math]::Max(256, [Math]::Min(16384, [int]$script:WizardExtraOpts.DistributedCacheSizeMB))
        $numDlgDcMb.Enabled = ($chkDlgDcSize.Enabled -and $chkDlgDcSize.Checked)
        $numDlgDcMb.Location = New-Object System.Drawing.Point(460, 51); $numDlgDcMb.Size = New-Object System.Drawing.Size(76, 22)
        $gDc.Controls.Add($numDlgDcMb)

        $lblDlgDcMb = New-Object System.Windows.Forms.Label
        $lblDlgDcMb.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblDlgDcMb.Text = "MB"
        $lblDlgDcMb.Location = New-Object System.Drawing.Point(540, 54); $lblDlgDcMb.Size = New-Object System.Drawing.Size(32, 18)
        $gDc.Controls.Add($lblDlgDcMb)
        $tipDcSizeD = if ($isPlD) { "Domy$([char]0x015B)lnie SharePoint przydziela 5-10% RAM. Zalecane 512 MB dla VM 8-12 GB RAM lub 1024 MB dla >=16 GB RAM (automatycznie ograniczane do max 40% RAM)." } else { "By default SharePoint allocates 5-10% RAM. Recommended: 512 MB on 8-12 GB VMs or 1024 MB on >=16 GB VMs (clamped safely to <=40% host RAM)." }
        $dlgTip.SetToolTip($chkDlgDcSize, $tipDcSizeD); $dlgTip.SetToolTip($numDlgDcMb, $tipDcSizeD)

        $farmScopeTag = if ($opNow -eq "Connect") {
            if ($isPlD) { " [globalne farmy]" } else { " [farm-wide]" }
        } else { "" }

        # 2. ULS & Usage Limits
        $gUls = New-Object System.Windows.Forms.GroupBox
        $gUls.Text = if ($isPlD) { "2. Limity log$([char]0x00F3)w ULS i Usage && Health$farmScopeTag" } else { "2. ULS && Usage Log Retention Limits$farmScopeTag" }
        $gUls.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
        $gUls.Location = New-Object System.Drawing.Point(12, 102); $gUls.Size = New-Object System.Drawing.Size(586, 78)
        $dlg.Controls.Add($gUls)

        $chkDlgUls = New-Object System.Windows.Forms.CheckBox
        $chkDlgUls.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
        $chkDlgUls.Text = if ($isPlD) { "Ogranicz miejsce na dysku i retencj$([char]0x0119) log$([char]0x00F3)w ULS / Usage (chroni dysk C: przed zape$([char]0x0142)nieniem)" } else { "Enforce ULS & Usage log disk quotas and retention (protects C: drive on VMs)" }
        $chkDlgUls.UseMnemonic = $false
        $chkDlgUls.Checked = [bool]$script:WizardExtraOpts.ConfigureUlsLimits
        $chkDlgUls.Location = New-Object System.Drawing.Point(14, 21); $chkDlgUls.Size = New-Object System.Drawing.Size(560, 20)
        $gUls.Controls.Add($chkDlgUls)

        $lblUlsD = New-Object System.Windows.Forms.Label; $lblUlsD.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblUlsD.Text = if ($isPlD) { "Dni ULS:" } else { "ULS Days:" }; $lblUlsD.Location = New-Object System.Drawing.Point(14, 49); $lblUlsD.Size = New-Object System.Drawing.Size(58, 18); $gUls.Controls.Add($lblUlsD)
        $numDlgUlsDays = New-Object System.Windows.Forms.NumericUpDown; $numDlgUlsDays.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $numDlgUlsDays.Minimum = 1; $numDlgUlsDays.Maximum = 365; $numDlgUlsDays.Value = [Math]::Max(1, [Math]::Min(365, [int]$script:WizardExtraOpts.UlsDaysToKeep)); $numDlgUlsDays.Location = New-Object System.Drawing.Point(74, 46); $numDlgUlsDays.Size = New-Object System.Drawing.Size(60, 22); $gUls.Controls.Add($numDlgUlsDays)

        $lblUlsG = New-Object System.Windows.Forms.Label; $lblUlsG.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblUlsG.Text = if ($isPlD) { "Max ULS (GB):" } else { "Max ULS (GB):" }; $lblUlsG.Location = New-Object System.Drawing.Point(150, 49); $lblUlsG.Size = New-Object System.Drawing.Size(88, 18); $gUls.Controls.Add($lblUlsG)
        $numDlgUlsGb = New-Object System.Windows.Forms.NumericUpDown; $numDlgUlsGb.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $numDlgUlsGb.Minimum = 1; $numDlgUlsGb.Maximum = 1000; $numDlgUlsGb.Value = [Math]::Max(1, [Math]::Min(1000, [int]$script:WizardExtraOpts.UlsMaxDiskGB)); $numDlgUlsGb.Location = New-Object System.Drawing.Point(240, 46); $numDlgUlsGb.Size = New-Object System.Drawing.Size(64, 22); $gUls.Controls.Add($numDlgUlsGb)

        $lblUsgG = New-Object System.Windows.Forms.Label; $lblUsgG.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblUsgG.Text = if ($isPlD) { "Max Usage (GB):" } else { "Max Usage (GB):" }; $lblUsgG.Location = New-Object System.Drawing.Point(322, 49); $lblUsgG.Size = New-Object System.Drawing.Size(102, 18); $gUls.Controls.Add($lblUsgG)
        $numDlgUsageGb = New-Object System.Windows.Forms.NumericUpDown; $numDlgUsageGb.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $numDlgUsageGb.Minimum = 1; $numDlgUsageGb.Maximum = 1000; $numDlgUsageGb.Value = [Math]::Max(1, [Math]::Min(1000, [int]$script:WizardExtraOpts.UsageMaxDiskGB)); $numDlgUsageGb.Location = New-Object System.Drawing.Point(426, 46); $numDlgUsageGb.Size = New-Object System.Drawing.Size(64, 22); $gUls.Controls.Add($numDlgUsageGb)

        # 3. Search Crawl Schedule
        $gSrch = New-Object System.Windows.Forms.GroupBox
        $gSrch.Text = if ($isPlD) { "3. Harmonogram indeksowania Search (Local SharePoint sites)$farmScopeTag" } else { "3. Search Crawl Schedule (Local SharePoint sites)$farmScopeTag" }
        $gSrch.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
        $gSrch.Location = New-Object System.Drawing.Point(12, 186); $gSrch.Size = New-Object System.Drawing.Size(586, 78)
        $dlg.Controls.Add($gSrch)

        $chkDlgSearchSched = New-Object System.Windows.Forms.CheckBox
        $chkDlgSearchSched.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
        $chkDlgSearchSched.Text = if ($isPlD) { "Skonfiguruj automatyczny harmonogram indeksowania (Incremental + tygodniowy Full Crawl)" } else { "Configure automatic Search Crawl schedules (Incremental + weekly Full Crawl)" }
        $canSearchSchedNow = ($hiveShort -ne "14") -and $chkSvcSearch.Checked
        $chkDlgSearchSched.Checked = ($canSearchSchedNow -and [bool]$script:WizardExtraOpts.ConfigureSearchSchedule)
        $chkDlgSearchSched.Enabled = $canSearchSchedNow
        $chkDlgSearchSched.Location = New-Object System.Drawing.Point(14, 21); $chkDlgSearchSched.Size = New-Object System.Drawing.Size(560, 20)
        $gSrch.Controls.Add($chkDlgSearchSched)
        $tipSearchSchedD = if ($isPlD) {
            "Ustawia automatyczny harmonogram indeksowania dla 'Local SharePoint sites' (Incremental co N min + tygodniowy Full Crawl).`r`nAktywne tylko, gdy zaznaczona jest us$([char]0x0142)uga Search Service na zak$([char]0x0142)adce g$([char]0x0142)$([char]0x00F3)wnej."
        } else {
            "Configures automatic crawl schedules on 'Local SharePoint sites' (Incremental every N min + weekly Full Crawl).`r`nEnabled only when Search Service is checked on the main tab."
        }
        $dlgTip.SetToolTip($chkDlgSearchSched, $tipSearchSchedD); $dlgTip.SetToolTip($gSrch, $tipSearchSchedD)

        $lblIncM = New-Object System.Windows.Forms.Label; $lblIncM.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblIncM.Text = if ($isPlD) { "Incremental co (min):" } else { "Incremental (min):" }; $lblIncM.Location = New-Object System.Drawing.Point(14, 49); $lblIncM.Size = New-Object System.Drawing.Size(124, 18); $gSrch.Controls.Add($lblIncM)
        $numDlgSearchInc = New-Object System.Windows.Forms.NumericUpDown; $numDlgSearchInc.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $numDlgSearchInc.Minimum = 5; $numDlgSearchInc.Maximum = 1440; $numDlgSearchInc.Increment = 5; $numDlgSearchInc.Value = [Math]::Max(5, [Math]::Min(1440, [int]$script:WizardExtraOpts.SearchIncIntervalMinutes)); $numDlgSearchInc.Location = New-Object System.Drawing.Point(140, 46); $numDlgSearchInc.Size = New-Object System.Drawing.Size(64, 22); $gSrch.Controls.Add($numDlgSearchInc)

        $lblFullD = New-Object System.Windows.Forms.Label; $lblFullD.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblFullD.Text = if ($isPlD) { "Full Crawl dzie$([char]0x0144):" } else { "Full Crawl day:" }; $lblFullD.Location = New-Object System.Drawing.Point(216, 49); $lblFullD.Size = New-Object System.Drawing.Size(96, 18); $gSrch.Controls.Add($lblFullD)
        $cmbDlgSearchDay = New-Object System.Windows.Forms.ComboBox; $cmbDlgSearchDay.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $cmbDlgSearchDay.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
        $daysArr = @("Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday")
        foreach ($dy in $daysArr) { $null = $cmbDlgSearchDay.Items.Add($dy) }
        $dIdx = [Array]::IndexOf($daysArr, [string]$script:WizardExtraOpts.SearchFullDayOfWeek)
        $cmbDlgSearchDay.SelectedIndex = if ($dIdx -ge 0) { $dIdx } else { 0 }
        $cmbDlgSearchDay.Location = New-Object System.Drawing.Point(314, 46); $cmbDlgSearchDay.Size = New-Object System.Drawing.Size(108, 22); $gSrch.Controls.Add($cmbDlgSearchDay)

        $lblFullH = New-Object System.Windows.Forms.Label; $lblFullH.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblFullH.Text = if ($isPlD) { "Godz.:" } else { "Hour:" }; $lblFullH.Location = New-Object System.Drawing.Point(434, 49); $lblFullH.Size = New-Object System.Drawing.Size(44, 18); $gSrch.Controls.Add($lblFullH)
        $numDlgSearchHr = New-Object System.Windows.Forms.NumericUpDown; $numDlgSearchHr.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $numDlgSearchHr.Minimum = 0; $numDlgSearchHr.Maximum = 23; $numDlgSearchHr.Value = [Math]::Max(0, [Math]::Min(23, [int]$script:WizardExtraOpts.SearchFullHour)); $numDlgSearchHr.Location = New-Object System.Drawing.Point(480, 46); $numDlgSearchHr.Size = New-Object System.Drawing.Size(58, 22); $gSrch.Controls.Add($numDlgSearchHr)

        # 4. SharePoint App Domain
        $gApps = New-Object System.Windows.Forms.GroupBox
        $gApps.Text = if ($isPlD) { "4. Domena aplikacji SharePoint Apps (Set-SPAppDomain)$farmScopeTag" } else { "4. SharePoint App Domain (Set-SPAppDomain)$farmScopeTag" }
        $gApps.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
        $gApps.Location = New-Object System.Drawing.Point(12, 270); $gApps.Size = New-Object System.Drawing.Size(586, 82)
        $dlg.Controls.Add($gApps)

        $chkDlgAppDom = New-Object System.Windows.Forms.CheckBox
        $chkDlgAppDom.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
        $chkDlgAppDom.Text = if ($isPlD) { "Wst$([char]0x0119)pnie skonfiguruj App Domain i prefiks (wymaga App Management + Subscription Settings)" } else { "Pre-configure App Domain & Prefix (requires App Management + Subscription Settings)" }
        $chkDlgAppDom.UseMnemonic = $false
        $canAppDomNow = ($hiveShort -ne "14") -and $chkSvcAppMgmt.Enabled -and $chkSvcAppMgmt.Checked
        $chkDlgAppDom.Checked = ($canAppDomNow -and [bool]$script:WizardExtraOpts.ConfigureAppDomain)
        $chkDlgAppDom.Enabled = $canAppDomNow
        $chkDlgAppDom.Location = New-Object System.Drawing.Point(14, 21); $chkDlgAppDom.Size = New-Object System.Drawing.Size(560, 20)
        $gApps.Controls.Add($chkDlgAppDom)

        $lblAppD = New-Object System.Windows.Forms.Label; $lblAppD.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblAppD.Text = "App Domain:"; $lblAppD.Location = New-Object System.Drawing.Point(14, 51); $lblAppD.Size = New-Object System.Drawing.Size(80, 18); $gApps.Controls.Add($lblAppD)
        $txtDlgAppDom = New-Object System.Windows.Forms.TextBox; $txtDlgAppDom.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $txtDlgAppDom.Text = [string]$script:WizardExtraOpts.AppDomain; $txtDlgAppDom.Location = New-Object System.Drawing.Point(96, 48); $txtDlgAppDom.Size = New-Object System.Drawing.Size(294, 22); $gApps.Controls.Add($txtDlgAppDom)

        $lblAppP = New-Object System.Windows.Forms.Label; $lblAppP.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblAppP.Text = if ($isPlD) { "Prefiks:" } else { "Prefix:" }; $lblAppP.Location = New-Object System.Drawing.Point(404, 51); $lblAppP.Size = New-Object System.Drawing.Size(52, 18); $gApps.Controls.Add($lblAppP)
        $txtDlgAppPfx = New-Object System.Windows.Forms.TextBox; $txtDlgAppPfx.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $txtDlgAppPfx.Text = [string]$script:WizardExtraOpts.AppPrefix; $txtDlgAppPfx.Location = New-Object System.Drawing.Point(458, 48); $txtDlgAppPfx.Size = New-Object System.Drawing.Size(114, 22); $gApps.Controls.Add($txtDlgAppPfx)
        $tipAppDomD = if ($isPlD) { "Zapisuje domen$([char]0x0119) aplikacji w bazie konfiguracyjnej SharePoint (bez b$([char]0x0142)$([char]0x0119)du nawet przed dodaniem DNS). Przed uruchomieniem SharePoint Add-ins w przegl$([char]0x0105)darce dodaj wpis wildcard DNS *.<AppDomain> -> IP serwera WFE." } else { "Writes the App Domain into SharePoint ConfigDB (succeeds even before DNS exists). Before opening SharePoint Add-ins in a browser, create a wildcard DNS record *.<AppDomain> -> WFE IP." }
        $dlgTip.SetToolTip($chkDlgAppDom, $tipAppDomD); $dlgTip.SetToolTip($txtDlgAppDom, $tipAppDomD); $dlgTip.SetToolTip($txtDlgAppPfx, $tipAppDomD)

        # 5. Optional Outgoing E-Mail (SMTP — blank by default so SharePoint never logs Event 6872 without an SMTP relay)
        $gSmtp = New-Object System.Windows.Forms.GroupBox
        $gSmtp.Text = if ($isPlD) { "5. Poczta wychodz$([char]0x0105)ca SMTP (opcjonalnie — domy$([char]0x015B)lnie puste)$farmScopeTag" } else { "5. Outgoing E-Mail / SMTP (Optional — blank by default)$farmScopeTag" }
        $gSmtp.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
        $gSmtp.Location = New-Object System.Drawing.Point(12, 358); $gSmtp.Size = New-Object System.Drawing.Size(586, 86)
        $dlg.Controls.Add($gSmtp)

        $lblSmtpSrv = New-Object System.Windows.Forms.Label; $lblSmtpSrv.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblSmtpSrv.Text = if ($isPlD) { "Serwer SMTP:" } else { "SMTP Server:" }; $lblSmtpSrv.Location = New-Object System.Drawing.Point(14, 24); $lblSmtpSrv.Size = New-Object System.Drawing.Size(82, 18); $gSmtp.Controls.Add($lblSmtpSrv)
        $txtDlgSmtpSrv = New-Object System.Windows.Forms.TextBox; $txtDlgSmtpSrv.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $txtDlgSmtpSrv.Text = [string]$script:WizardExtraOpts.SmtpServer; $txtDlgSmtpSrv.Location = New-Object System.Drawing.Point(98, 21); $txtDlgSmtpSrv.Size = New-Object System.Drawing.Size(218, 22); $gSmtp.Controls.Add($txtDlgSmtpSrv)

        $lblSmtpFrom = New-Object System.Windows.Forms.Label; $lblSmtpFrom.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblSmtpFrom.Text = if ($isPlD) { "Od (From):" } else { "From:" }; $lblSmtpFrom.Location = New-Object System.Drawing.Point(328, 24); $lblSmtpFrom.Size = New-Object System.Drawing.Size(64, 18); $gSmtp.Controls.Add($lblSmtpFrom)
        $txtDlgSmtpFrom = New-Object System.Windows.Forms.TextBox; $txtDlgSmtpFrom.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $txtDlgSmtpFrom.Text = [string]$script:WizardExtraOpts.SmtpFromAddress; $txtDlgSmtpFrom.Location = New-Object System.Drawing.Point(394, 21); $txtDlgSmtpFrom.Size = New-Object System.Drawing.Size(178, 22); $gSmtp.Controls.Add($txtDlgSmtpFrom)

        $lblSmtpReply = New-Object System.Windows.Forms.Label; $lblSmtpReply.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $lblSmtpReply.Text = if ($isPlD) { "Reply-To:" } else { "Reply-To:" }; $lblSmtpReply.Location = New-Object System.Drawing.Point(14, 54); $lblSmtpReply.Size = New-Object System.Drawing.Size(82, 18); $gSmtp.Controls.Add($lblSmtpReply)
        $txtDlgSmtpReply = New-Object System.Windows.Forms.TextBox; $txtDlgSmtpReply.Font = New-Object System.Drawing.Font("Segoe UI", 8.25); $txtDlgSmtpReply.Text = [string]$script:WizardExtraOpts.SmtpReplyToAddress; $txtDlgSmtpReply.Location = New-Object System.Drawing.Point(98, 51); $txtDlgSmtpReply.Size = New-Object System.Drawing.Size(218, 22); $gSmtp.Controls.Add($txtDlgSmtpReply)

        $lblSmtpHint = New-Object System.Windows.Forms.Label; $lblSmtpHint.Font = New-Object System.Drawing.Font("Segoe UI", 7.8); $lblSmtpHint.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
        $lblSmtpHint.Text = if ($isPlD) { "Puste = brak SMTP (bez b$([char]0x0142)$([char]0x0119)d$([char]0x00F3)w Event 6872)" } else { "Blank = skip SMTP (avoids Event 6872 errors)" }
        $lblSmtpHint.Location = New-Object System.Drawing.Point(328, 54); $lblSmtpHint.Size = New-Object System.Drawing.Size(246, 20); $gSmtp.Controls.Add($lblSmtpHint)

        $tipSmtpD = if ($isPlD) { "Zostaw pole 'Serwer SMTP' puste, je$([char]0x015B)li nie masz dzia$([char]0x0142)aj$([char]0x0105)cego serwera SMTP — SharePoint nie b$([char]0x0119)dzie wtedy logowa$([char]0x0142) b$([char]0x0142)$([char]0x0119)d$([char]0x00F3)w Event 6872.`r`nPo wpisaniu adresu (np. smtp.cantoso.local) instalator skonfiguruje globaln$([char]0x0105) poczt$([char]0x0119) wychodz$([char]0x0105)c$([char]0x0105) w UTF-8 (domy$([char]0x015B)lnie Od = sharepoint@<domena>)." } else { "Leave 'SMTP Server' blank if you do not have a working SMTP relay — SharePoint stays quiet with zero Event 6872 errors.`r`nWhen filled (e.g. smtp.cantoso.local), Stage-2 configures farm Outgoing E-Mail in UTF-8 (default From = sharepoint@<domain>)." }
        foreach ($stCtrl in @($txtDlgSmtpSrv, $txtDlgSmtpFrom, $txtDlgSmtpReply, $lblSmtpHint)) { $dlgTip.SetToolTip($stCtrl, $tipSmtpD) }

        # Sync nested enable states inside modal
        $syncDlgStates = {
            $chkDlgDcSize.Enabled = ($hiveShort -ne "14" -and (-not $chkDlgSkipDc.Checked))
            $numDlgDcMb.Enabled   = ($chkDlgDcSize.Enabled -and $chkDlgDcSize.Checked)
            foreach ($uC in @($numDlgUlsDays, $numDlgUlsGb, $numDlgUsageGb)) { $uC.Enabled = $chkDlgUls.Checked }
            foreach ($sC in @($numDlgSearchInc, $cmbDlgSearchDay, $numDlgSearchHr)) { $sC.Enabled = ($chkDlgSearchSched.Enabled -and $chkDlgSearchSched.Checked) }
            foreach ($aC in @($txtDlgAppDom, $txtDlgAppPfx)) { $aC.Enabled = ($chkDlgAppDom.Enabled -and $chkDlgAppDom.Checked) }
            $hasSmtp = (-not [string]::IsNullOrWhiteSpace($txtDlgSmtpSrv.Text))
            $txtDlgSmtpFrom.Enabled = $hasSmtp
            $txtDlgSmtpReply.Enabled = $hasSmtp
        }
        & $syncDlgStates
        $chkDlgSkipDc.add_CheckedChanged({ & $syncDlgStates })
        $chkDlgDcSize.add_CheckedChanged({ & $syncDlgStates })
        $chkDlgUls.add_CheckedChanged({ & $syncDlgStates })
        $chkDlgSearchSched.add_CheckedChanged({ & $syncDlgStates })
        $chkDlgAppDom.add_CheckedChanged({ & $syncDlgStates })
        $txtDlgSmtpSrv.add_TextChanged({ & $syncDlgStates })

        # 6. Central Administration Extensions (.wsp: HNSC Site + Content DB & Foundation Services)
        $gWsp = New-Object System.Windows.Forms.GroupBox
        $gWsp.Text = if ($isPlD) { "6. Rozszerzenia Centralnej Administracji (.wsp)$farmScopeTag" } else { "6. Central Administration Extensions (.wsp)$farmScopeTag" }
        $gWsp.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
        $gWsp.Location = New-Object System.Drawing.Point(12, 450); $gWsp.Size = New-Object System.Drawing.Size(586, 56)
        $dlg.Controls.Add($gWsp)

        $chkDlgAdminWsp = New-Object System.Windows.Forms.CheckBox
        $chkDlgAdminWsp.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
        $chkDlgAdminWsp.Text = if ($isPlD) { "Zainstaluj SPAdminExtensions.wsp (witryny HNSC + nowa baza Content oraz Search/State/Usage/Sub w CA)" } else { "Install SPAdminExtensions.wsp (HNSC Site + Content DB & Search/State/Usage/Sub in CA)" }
        $chkDlgAdminWsp.UseMnemonic = $false
        $chkDlgAdminWsp.Checked = ($hiveShort -ne "14" -and [bool]$script:WizardExtraOpts.InstallAdminExtensionsWsp)
        $chkDlgAdminWsp.Enabled = ($hiveShort -ne "14")
        $chkDlgAdminWsp.Location = New-Object System.Drawing.Point(14, 22); $chkDlgAdminWsp.Size = New-Object System.Drawing.Size(564, 22)
        $gWsp.Controls.Add($chkDlgAdminWsp)
        $tipAdminWspD = if ($isPlD) { "Kompiluje i wdra$([char]0x017C)a w farmie lekkie rozszerzenie SPAdminExtensions.wsp (aktywowane tylko w Centralnej Administracji):`r`n1. Formularz tworzenia witryn HNSC / $([char]0x015B)cie$([char]0x017C)kowych wraz z now$([char]0x0105) dedykowan$([char]0x0105) baz$([char]0x0105) zawarto$([char]0x015B)ci SQL.`r`n2. Przycisk 'New (Foundation)' w Manage Service Applications (tworzenie Search, State Service, Usage && Health i Subscription Settings z przegl$([char]0x0105)darki)." } else { "Compiles and deploys SPAdminExtensions.wsp to the farm (activated exclusively on Central Administration):`r`n1. GUI page to create HNSC or Path-based site collections with a dedicated new SQL Content Database.`r`n2. 'New (Foundation)' Ribbon menu in Manage Service Applications for Search, State Service, Usage && Health, and Subscription Settings." }
        $dlgTip.SetToolTip($chkDlgAdminWsp, $tipAdminWspD); $dlgTip.SetToolTip($gWsp, $tipAdminWspD)

        $lblSmtpNote = New-Object System.Windows.Forms.Label
        $lblSmtpNote.Font = New-Object System.Drawing.Font("Segoe UI", 7.8)
        $lblSmtpNote.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
        $lblSmtpNote.Text = if ($isPlD) { "Wskaz$([char]0x00F3)wka: Najed$([char]0x017A) kursorem na dowoln$([char]0x0105) opcj$([char]0x0119), aby zobaczy$([char]0x0107) szczeg$([char]0x00F3)$([char]0x0142)owy opis i zalecenia." } else { "Tip: Hover any option above to see detailed behavior and recommendations." }
        $lblSmtpNote.Location = New-Object System.Drawing.Point(14, 512); $lblSmtpNote.Size = New-Object System.Drawing.Size(584, 22)
        $dlg.Controls.Add($lblSmtpNote)

        $btnDlgOk = New-Object System.Windows.Forms.Button
        $btnDlgOk.Text = "OK"; $btnDlgOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $btnDlgOk.BackColor = [System.Drawing.Color]::FromArgb(2, 132, 199); $btnDlgOk.ForeColor = [System.Drawing.Color]::White
        $btnDlgOk.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat; $btnDlgOk.FlatAppearance.BorderSize = 0
        $btnDlgOk.Location = New-Object System.Drawing.Point(408, 540); $btnDlgOk.Size = New-Object System.Drawing.Size(92, 28)
        $dlg.Controls.Add($btnDlgOk)

        $btnDlgCancel = New-Object System.Windows.Forms.Button
        $btnDlgCancel.Text = if ($isPlD) { "Anuluj" } else { "Cancel" }; $btnDlgCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $btnDlgCancel.BackColor = [System.Drawing.Color]::White; $btnDlgCancel.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btnDlgCancel.Location = New-Object System.Drawing.Point(506, 540); $btnDlgCancel.Size = New-Object System.Drawing.Size(92, 28)
        $dlg.Controls.Add($btnDlgCancel)
        $dlg.AcceptButton = $btnDlgOk; $dlg.CancelButton = $btnDlgCancel

        try {
            if ($dlg.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $script:WizardExtraOpts.SkipRegisterAsDistributedCacheHost = ($canSkipDcNow -and $chkDlgSkipDc.Checked)
                $script:WizardExtraOpts.ConfigureDistributedCacheSize      = [bool]$chkDlgDcSize.Checked
                $script:WizardExtraOpts.DistributedCacheSizeMB             = [int]$numDlgDcMb.Value
                $script:WizardExtraOpts.ConfigureUlsLimits                 = [bool]$chkDlgUls.Checked
                $script:WizardExtraOpts.UlsDaysToKeep                      = [int]$numDlgUlsDays.Value
                $script:WizardExtraOpts.UlsMaxDiskGB                       = [int]$numDlgUlsGb.Value
                $script:WizardExtraOpts.UsageMaxDiskGB                     = [int]$numDlgUsageGb.Value
                $script:WizardExtraOpts.ConfigureSearchSchedule            = ($canSearchSchedNow -and [bool]$chkDlgSearchSched.Checked)
                $script:WizardExtraOpts.SearchIncIntervalMinutes           = [int]$numDlgSearchInc.Value
                $script:WizardExtraOpts.SearchFullDayOfWeek                = if ($cmbDlgSearchDay.SelectedIndex -ge 0) { [string]$cmbDlgSearchDay.Items[$cmbDlgSearchDay.SelectedIndex] } else { "Sunday" }
                $script:WizardExtraOpts.SearchFullHour                     = [int]$numDlgSearchHr.Value
                $script:WizardExtraOpts.ConfigureAppDomain                 = ($canAppDomNow -and [bool]$chkDlgAppDom.Checked)
                $newAppD = $txtDlgAppDom.Text.Trim()
                if ($newAppD -ine [string]$script:WizardExtraOpts.AppDomain) { $script:AppDomainUserEdited = $true }
                $script:WizardExtraOpts.AppDomain                          = $newAppD
                $script:WizardExtraOpts.AppPrefix                          = if (-not [string]::IsNullOrWhiteSpace($txtDlgAppPfx.Text)) { $txtDlgAppPfx.Text.Trim() } else { "app" }
                $script:WizardExtraOpts.SmtpServer                         = $txtDlgSmtpSrv.Text.Trim()
                $script:WizardExtraOpts.SmtpFromAddress                    = if (-not [string]::IsNullOrWhiteSpace($txtDlgSmtpSrv.Text)) { $txtDlgSmtpFrom.Text.Trim() } else { "" }
                $script:WizardExtraOpts.SmtpReplyToAddress                 = if (-not [string]::IsNullOrWhiteSpace($txtDlgSmtpSrv.Text)) { $txtDlgSmtpReply.Text.Trim() } else { "" }
                $script:WizardExtraOpts.InstallAdminExtensionsWsp          = ($hiveShort -ne "14" -and [bool]$chkDlgAdminWsp.Checked)
                $chkSkipDistCache.Checked = [bool]$script:WizardExtraOpts.SkipRegisterAsDistributedCacheHost
                & $UpdateExtraOptsSummary
                & $RefreshPreview
            }
        } finally {
            $dlgTip.Dispose()
            $dlg.Dispose()
        }
    }

    $btnAdvFarmOpts.add_Click({ & $ShowExtraFarmOptionsDialog })
    $chkSkipDistCache.add_CheckedChanged({
        $script:WizardExtraOpts.SkipRegisterAsDistributedCacheHost = [bool]$chkSkipDistCache.Checked
        & $UpdateExtraOptsSummary
        & $RefreshPreview
    })
    $chkSvcSearch.add_CheckedChanged({
        if (-not $script:SuppressDbPrefixSync) {
            $script:WizardExtraOpts.ConfigureSearchSchedule = ($hiveShort -ne "14" -and $chkSvcSearch.Checked)
        }
        & $UpdateExtraOptsSummary
    })
    $chkSvcAppMgmt.add_CheckedChanged({
        if (-not $script:SuppressDbPrefixSync) {
            $script:WizardExtraOpts.ConfigureAppDomain = ($hiveShort -ne "14" -and $chkSvcAppMgmt.Enabled -and $chkSvcAppMgmt.Checked)
        }
        & $UpdateExtraOptsSummary
    })

    $RefreshPreview = {
        $op = & $GetSelectedFarmOp
        $parsedP = Resolve-SqlAliasAndTarget -InputText $txtServer.Text.Trim() -CurrentMode $InstallMode
        $srvAlias = if ($InstallMode -eq "2") { "localhost\SHAREPOINT" } else { $parsedP.Alias }
        $authP = if ($cmbAuth.SelectedIndex -eq 1) { "Negotiate" } else { "NTLM" }
        $portP = 8080; $null = [int]::TryParse($txtPort.Text.Trim(), [ref]$portP)
        $txtCmdPreview.Text = Build-SPPsConfigPreviewLines -FarmOperation $op -ServerAlias $srvAlias -ConfigDb $txtDb.Text.Trim() -AdminDb $txtAdminDb.Text.Trim() -User $txtUser.Text.Trim() -AuthProvider $authP -Port $portP -HostCentralAdmin ([bool]$chkHostCa.Checked) -UseMinRole $supportsMinRole -ServerRole (& $GetSelectedServerRoleCode) -SkipHelpCollections ([bool]$chkSkipHelp.Checked) -EditionCode $activeEdCodeWiz -SkipRegisterAsDistributedCacheHost ([bool]$script:WizardExtraOpts.SkipRegisterAsDistributedCacheHost)
    }

    $SyncControlStates = {
        $op = & $GetSelectedFarmOp
        $isCreate = ($op -eq "Create"); $isConnect = ($op -eq "Connect"); $isStandalone = ($op -eq "Standalone"); $isUpgrade = ($op -eq "UpgradeRepair"); $isDisconnect = ($op -eq "Disconnect")
        $txtServer.Enabled = ($isCreate -or $isConnect); $btnCliConfig.Enabled = ($isCreate -or $isConnect); $btnCliConfig.Visible = (-not $isStandalone); $btnTestPreflight.Enabled = (-not $isDisconnect)
        $rbJoinFarm.Visible = ((-not $isExistingFarm) -and (-not $isStandalone))
        $txtDb.Enabled = ($isCreate -or $isConnect); $txtAdminDb.Enabled = $isCreate
        $txtUser.Enabled = ($isCreate -or $isConnect)
        $txtPassphrase.Enabled = ($isCreate -or $isConnect); $txtPassphraseConfirm.Enabled = $isCreate
        $chkShowPass.Visible = (-not $isStandalone)
        $chkRegFarm.Visible = (-not $isStandalone)
        if ($txtMaInstall) {
            $txtMaInstall.Enabled = ($InstallMode -eq "3")
            if ($InstallMode -ne "3") { $txtMaInstall.Text = $activeSetupAccount }
        }
        if ($grpAdSql)     { $grpAdSql.Visible = ($InstallMode -eq "3") }
        if ($chkAdPromoteDc) {
            $chkAdPromoteDc.Visible = ($InstallMode -eq "3")
            $chkAdPromoteDc.Enabled = ($InstallMode -eq "3" -and (-not $isWizDomainJoined))
        }
        if ($lblAdSafePass) { $lblAdSafePass.Visible = ($InstallMode -eq "3") }
        if ($txtAdSafePass) {
            $txtAdSafePass.Visible = ($InstallMode -eq "3")
            $txtAdSafePass.Enabled = ($InstallMode -eq "3" -and (-not $isWizDomainJoined) -and $chkAdPromoteDc.Checked)
        }
        if ($chkAdRelaxPwd) {
            $chkAdRelaxPwd.Visible = ($InstallMode -eq "3")
            $chkAdRelaxPwd.Enabled = ($InstallMode -eq "3")
        }
        if ($btnAdVerify)    { $btnAdVerify.Enabled    = (($InstallMode -eq "3") -and (-not $script:WizardIsBusy)) }
        if ($btnAdProvision) { $btnAdProvision.Enabled = (($InstallMode -eq "3") -and (-not $script:WizardIsBusy)) }
        foreach ($maCtl in @($chkRegAppPool, $txtMaAppPool, $chkRegServices, $txtMaServices, $chkRegSearch, $txtMaSearch, $txtMaCrawl)) {
            if ($maCtl) { $maCtl.Enabled = (-not $isStandalone) }
        }
        $cmbServerRole.Enabled = ($supportsMinRole -and ($isCreate -or $isConnect))
        if ($isCreate) { $chkHostCa.Checked = $true; $chkHostCa.Enabled = $false }
        elseif ($isConnect -or $isUpgrade) { $chkHostCa.Enabled = $true }
        else { $chkHostCa.Checked = $false; $chkHostCa.Enabled = $false }
        $caEn = ($chkHostCa.Checked -and ($isCreate -or $isConnect -or $isUpgrade))
        $cmbAuth.Enabled = $caEn; $txtPort.Enabled = $caEn; $btnRandPort.Enabled = $caEn
        $dataEn = ($isCreate -or $isConnect -or $isUpgrade -or $isStandalone)
        $txtData.Enabled = $dataEn; $btnBrowseData.Enabled = $dataEn; $btnResetData.Enabled = $dataEn; $chkSkipHelp.Enabled = $dataEn
        $roleCodeSync = & $GetSelectedServerRoleCode
        $canSkipDcSync = ($hiveShort -ne "14") -and ($isCreate -or $isConnect) -and ((-not $supportsMinRole) -or ($roleCodeSync -in @("", "Custom")))
        if (-not $canSkipDcSync) {
            $script:WizardExtraOpts.SkipRegisterAsDistributedCacheHost = $false
            if ($chkSkipDistCache.Checked) { $chkSkipDistCache.Checked = $false }
        }
        $chkSkipDistCache.Visible = ($isConnect -and $canSkipDcSync)
        $chkSkipDistCache.Enabled = ($isConnect -and $canSkipDcSync)
        $lblSvcAppsNote.Visible   = (-not $chkSkipDistCache.Visible)
        $btnAdvFarmOpts.Enabled   = (-not $isStandalone -and (-not $isDisconnect))
        if ($UpdateExtraOptsSummary) { & $UpdateExtraOptsSummary }
        if ($isStandalone) {
            $txtUser.Text = 'NT AUTHORITY\NetworkService'; $txtPass.Text = ''; $txtCommonPass.Text = ''; $txtPassInstall.Text = ''; $txtPassAppPool.Text = ''; $txtPassServices.Text = ''; $txtPassSearch.Text = ''; $txtPassCrawl.Text = ''
            $txtPassphrase.Text = ''; $txtPassphraseConfirm.Text = ''; $txtServer.Text = 'localhost\SHAREPOINT'
            $chkSinglePassword.Checked = $false
            $chkSinglePassword.Enabled = $false
        } else {
            $chkSinglePassword.Enabled = $true
        }
        & $SyncMaPasswordLayout
        if ($PreConfigMode) {
            $btnLaunchUi.Visible = $false
            $chkRunInWizard.Visible = $false
            $btnRunFarmCfgNow.Enabled = $false
            $btnExecRunNow.Enabled = $false
            $btnRunCli.BackColor = [System.Drawing.Color]::FromArgb(16, 185, 129)
        } elseif (-not $script:WizardExecutedLiveSuccess) {
            $btnRunCli.BackColor = if ($isDisconnect) { [System.Drawing.Color]::FromArgb(185, 28, 28) } else { [System.Drawing.Color]::FromArgb(2, 132, 199) }
        }
        if ($UpdateExecButtonsVisual) { & $UpdateExecButtonsVisual }
        & $RefreshPassphraseIndicators
        & $RefreshPreview
    }

    $chkAdPromoteDc.add_CheckedChanged({ & $SyncControlStates })

    $RunAdAccountsVerification = {
        param([bool]$ClearLog = $true)
        & $EnsureAccountsModuleLoaded
        if (-not (Get-Command Invoke-SPAccountsAndAuthVerification -ErrorAction SilentlyContinue)) {
            [System.Windows.Forms.MessageBox]::Show($form, "SPInstaller.Accounts.ps1 module is not available.", "AD / SQL Verification", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
            return
        }
        $accObjV = & $BuildAccountsConfigObject
        $tabMain.SelectedTab = $tabExec
        if ($ClearLog) { $rtbExecLog.Clear() }
        & $AppendExecLog ("=== AD / ACCOUNTS / SPN / SQL AUTH VERIFICATION (Mode {0} | {1}) ===" -f $InstallMode, $accObjV.DomainFqdn) "Cyan"
        & $SetExecProgress 25.0 (& $WStr "WizardAdVerifyRunning" "Verifying Active Directory, OUs, service accounts, SPNs, and SQL authentication..." "Weryfikacja Active Directory, OU, kont us$([char]0x0142)ugowych, SPN i autentykacji SQL...")
        $vRes = @(Invoke-SPAccountsAndAuthVerification -Config $accObjV)
        $cntPass = 0; $cntWarn = 0; $cntFail = 0
        foreach ($rV in $vRes) {
            $stCode = ([string]$rV.Status).ToUpperInvariant()
            $lvlColor = switch ($stCode) {
                "PASS" { $cntPass++; "Success" }
                "WARN" { $cntWarn++; "Warning" }
                "FAIL" { $cntFail++; "Error" }
                default { "Info" }
            }
            & $AppendExecLog ("[{0}] {1} | {2}: {3}" -f $stCode, $rV.Category, $rV.Item, $rV.Detail) $lvlColor
        }
        $script:WizardLastAdVerifyUtc = (Get-Date).ToUniversalTime().ToString("o")
        $script:WizardLastAdVerifyPassed = ($cntFail -eq 0)
        $sumTxt = [string]::Format((& $WStr "WizardAdVerifySummaryFmt" "AD/SQL Verification: {0} PASS, {1} WARN, {2} FAIL" "Weryfikacja AD/SQL: {0} PASS, {1} WARN, {2} FAIL"), $cntPass, $cntWarn, $cntFail)
        & $AppendExecLog ("=== $sumTxt ===") $(if ($cntFail -gt 0) { "Error" } elseif ($cntWarn -gt 0) { "Warning" } else { "Success" })
        & $SetExecProgress 100.0 $sumTxt
        if ($cntFail -gt 0) { $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28); $lblDiagStatus.Text = "[ERR] $sumTxt" }
        elseif ($cntWarn -gt 0) { $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9); $lblDiagStatus.Text = "[WARN] $sumTxt" }
        else { $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52); $lblDiagStatus.Text = "[OK] $sumTxt" }
    }

    $btnAdVerify.add_Click({
        if ($script:WizardIsBusy -or $InstallMode -ne "3") { return }
        & $SetBusyUi $true
        try {
            & $RunAdAccountsVerification $true
        } finally {
            & $SetBusyUi $false
        }
    })

    $btnAdProvision.add_Click({
        if ($script:WizardIsBusy -or $InstallMode -ne "3") { return }
        $adGuiScript = Join-Path $scriptsRootDir "extra\Initialize-SPF2013KerberosAD.ps1"
        if (-not (Test-Path -LiteralPath $adGuiScript)) {
            [System.Windows.Forms.MessageBox]::Show($form, "AD / Kerberos GUI script not found: $adGuiScript", "AD / Kerberos GUI", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
            return
        }

        & $SaveWizardAccountsConfig
        $accObjP = & $BuildAccountsConfigObject
        $stripDom = {
            param([string]$Val)
            if ([string]::IsNullOrWhiteSpace($Val)) { return "" }
            $v = $Val.Trim()
            if ($v -match '^[^\\]+\\(.+)$') { return $matches[1].Trim() }
            return $v
        }

        $rawPrefGui = if ($txtDbPrefix) { $txtDbPrefix.Text.Trim() } else { "SP-" }
        $acctPrefGui = if ([string]::IsNullOrWhiteSpace($rawPrefGui)) { "sp-" } else { $rawPrefGui.ToLowerInvariant() }
        $effPassGui = if ($chkSinglePassword -and $chkSinglePassword.Checked) { $txtCommonPass.Text } else { $txtPass.Text }
        $secPassGui = $null
        if (-not [string]::IsNullOrEmpty($effPassGui)) {
            try { $secPassGui = ConvertTo-SecureString -String $effPassGui -AsPlainText -Force } catch { $secPassGui = $null }
        }

        $sqlRawTarget = if ($accObjP.SqlServerInstance) { [string]$accObjP.SqlServerInstance } else { "$($env:COMPUTERNAME)\SHAREPOINT" }
        $sqlPortGui = if ($accObjP.SqlTcpPort -and [int]$accObjP.SqlTcpPort -ge 1 -and [int]$accObjP.SqlTcpPort -le 65535) { [int]$accObjP.SqlTcpPort } else { 1433 }
        $sqlHostPart = $sqlRawTarget
        $sqlInstPart = ""
        if ($sqlHostPart -match '^([^,]+),(\d+)$') {
            $sqlHostPart = $matches[1].Trim()
            $pTmp = 0
            if ([int]::TryParse($matches[2], [ref]$pTmp) -and $pTmp -ge 1 -and $pTmp -le 65535) { $sqlPortGui = $pTmp }
        }
        if ($sqlHostPart -match '^([^\\]+)\\(.+)$') {
            $sqlHostPart = $matches[1].Trim()
            $sqlInstPart = $matches[2].Trim()
        }
        if ([string]::IsNullOrWhiteSpace($sqlHostPart) -or ($sqlHostPart -in @(".", "localhost", "127.0.0.1"))) {
            $sqlHostPart = [string]$env:COMPUTERNAME
        }

        $isKerbSelected = (($cmbWaAuth -and $cmbWaAuth.SelectedIndex -eq 1) -or ($cmbAuth -and $cmbAuth.SelectedIndex -eq 1))
        $addHostsGui = @()
        if ($txtWaHost -and -not [string]::IsNullOrWhiteSpace($txtWaHost.Text)) {
            $addHostsGui = @($txtWaHost.Text.Trim())
        }

        $adGuiParams = @{
            SharePointOu       = [string]$accObjP.SharePointAdOu
            SqlOu              = [string]$accObjP.SqlAdOu
            AccountPrefix      = $acctPrefGui
            InstallAccount     = (& $stripDom $accObjP.InstallAccount)
            FarmAccount        = (& $stripDom $accObjP.FarmAccount)
            AppPoolAccount     = (& $stripDom $accObjP.AppPoolAccount)
            ServicesAccount    = (& $stripDom $accObjP.ServicesAccount)
            SearchAccount      = (& $stripDom $accObjP.SearchAccount)
            CrawlAccount       = (& $stripDom $accObjP.CrawlAccount)
            WfeHostNames       = @([string]$env:COMPUTERNAME)
            SqlServerHost      = $sqlHostPart
            SqlPort            = $sqlPortGui
            SqlEngineAccount   = ((& $stripDom $accObjP.SqlEngineAccount).TrimEnd('$'))
            SqlAgentAccount    = ((& $stripDom $accObjP.SqlAgentAccount).TrimEnd('$'))
            Gui                = $true
            ReturnSpec         = $true
            OwnerForm          = $form
            Lang               = $(if ($script:CurrentWizardLang -like "pl*") { "PL" } else { "EN" })
        }
        if ($addHostsGui.Count -gt 0) { $adGuiParams['AdditionalWebHosts'] = $addHostsGui }
        if (-not [string]::IsNullOrWhiteSpace($sqlInstPart)) { $adGuiParams['SqlInstanceName'] = $sqlInstPart }
        if ([bool]$accObjP.UseSqlGmsa) { $adGuiParams['UseSqlGmsa'] = $true }
        if ($InstallMode -eq "3") { $adGuiParams['CreateKdsRootKey'] = $true }
        if (-not $isKerbSelected) { $adGuiParams['SkipHttpSpns'] = $true }
        if ($null -ne $secPassGui) { $adGuiParams['Password'] = $secPassGui }

        try {
            $returnedSpec = & $adGuiScript @adGuiParams
            if ($returnedSpec -is [hashtable]) {
                $domNbSync = if ($txtAdDomNetBios -and -not [string]::IsNullOrWhiteSpace($txtAdDomNetBios.Text)) { $txtAdDomNetBios.Text.Trim() } else { [string]$accObjP.DomainNetBios }
                $withDom = {
                    param([string]$ShortVal, [bool]$AppendDollar = $false)
                    if ([string]::IsNullOrWhiteSpace($ShortVal)) { return "" }
                    $s = $ShortVal.Trim()
                    if ($s -match '^[^\\]+\\(.+)$') { $s = $matches[1].Trim() }
                    $s = $s.TrimEnd('$')
                    if ($AppendDollar) { $s = "$s$" }
                    return $(if (-not [string]::IsNullOrWhiteSpace($domNbSync)) { "$domNbSync\$s" } else { $s })
                }
                $script:SuppressDbPrefixSync = $true
                $script:SyncingWizAdFields = $true
                try {
                    if ($returnedSpec.ContainsKey('SharePointOu') -and -not [string]::IsNullOrWhiteSpace([string]$returnedSpec.SharePointOu)) { $txtAdSpOu.Text = ([string]$returnedSpec.SharePointOu).Trim() }
                    if ($returnedSpec.ContainsKey('SqlOu') -and -not [string]::IsNullOrWhiteSpace([string]$returnedSpec.SqlOu)) { $txtAdSqlOu.Text = ([string]$returnedSpec.SqlOu).Trim() }
                    if ($returnedSpec.ContainsKey('InstallAccount') -and -not [string]::IsNullOrWhiteSpace([string]$returnedSpec.InstallAccount)) { $txtMaInstall.Text = & $withDom ([string]$returnedSpec.InstallAccount) $false }
                    if ($returnedSpec.ContainsKey('FarmAccount') -and -not [string]::IsNullOrWhiteSpace([string]$returnedSpec.FarmAccount)) { $txtUser.Text = & $withDom ([string]$returnedSpec.FarmAccount) $false }
                    if ($returnedSpec.ContainsKey('AppPoolAccount') -and -not [string]::IsNullOrWhiteSpace([string]$returnedSpec.AppPoolAccount)) { $txtMaAppPool.Text = & $withDom ([string]$returnedSpec.AppPoolAccount) $false }
                    if ($returnedSpec.ContainsKey('ServicesAccount') -and -not [string]::IsNullOrWhiteSpace([string]$returnedSpec.ServicesAccount)) { $txtMaServices.Text = & $withDom ([string]$returnedSpec.ServicesAccount) $false }
                    if ($returnedSpec.ContainsKey('SearchAccount') -and -not [string]::IsNullOrWhiteSpace([string]$returnedSpec.SearchAccount)) { $txtMaSearch.Text = & $withDom ([string]$returnedSpec.SearchAccount) $false }
                    if ($returnedSpec.ContainsKey('CrawlAccount') -and -not [string]::IsNullOrWhiteSpace([string]$returnedSpec.CrawlAccount)) { $txtMaCrawl.Text = & $withDom ([string]$returnedSpec.CrawlAccount) $false }
                    if ($returnedSpec.ContainsKey('UseSqlGmsa')) { $chkSqlUseGmsa.Checked = [bool]$returnedSpec.UseSqlGmsa }
                    $useGmsaRet = [bool]$chkSqlUseGmsa.Checked
                    if ($returnedSpec.ContainsKey('SqlEngineAccount') -and -not [string]::IsNullOrWhiteSpace([string]$returnedSpec.SqlEngineAccount)) { $txtSqlEngine.Text = & $withDom ([string]$returnedSpec.SqlEngineAccount) $useGmsaRet }
                    if ($returnedSpec.ContainsKey('SqlAgentAccount') -and -not [string]::IsNullOrWhiteSpace([string]$returnedSpec.SqlAgentAccount)) { $txtSqlAgent.Text = & $withDom ([string]$returnedSpec.SqlAgentAccount) $useGmsaRet }
                } finally {
                    $script:SyncingWizAdFields = $false
                    $script:SuppressDbPrefixSync = $false
                }
                & $SaveWizardAccountsConfig
                & $SyncControlStates
                $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                $lblDiagStatus.Text = & $WStr "WizardAdGuiSynced" "Synchronized AD OUs, accounts, and SQL settings from AD/Kerberos GUI." "Zsynchronizowano OU, konta AD oraz ustawienia SQL z okna GUI konfiguratora AD/Kerberos."
            }
        } catch {
            [System.Windows.Forms.MessageBox]::Show($form, "Failed to launch AD / Kerberos GUI: $($_.Exception.Message)", "AD / Kerberos GUI", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        }
    })

    $rbNewFarm.add_CheckedChanged({
        if ($rbNewFarm.Checked) {
            $chkHostCa.Checked = $true
            if (-not $script:SuppressDbPrefixSync -and $InstallMode -ne "2") {
                $chkRunFarmAfterPsConfig.Checked = $true
                $chkSvcState.Checked   = $supportsStateAndSecure
                $chkSvcUsage.Checked   = $true
                $chkSvcMeta.Checked    = (-not $isFoundationEd)
                $chkSvcSecure.Checked  = $supportsStateAndSecure
                $chkSvcBdc.Checked     = $true
                $chkSvcUps.Checked     = (-not $isFoundationEd)
                $chkSvcAppMgmt.Checked = ($hiveShort -ne "14")
                $chkSvcSearch.Checked  = $true
                $chkCreateWebApp.Checked = $true
                $script:WizardExtraOpts.SkipRegisterAsDistributedCacheHost = $false
                $script:WizardExtraOpts.ConfigureUlsLimits                 = $true
                $script:WizardExtraOpts.ConfigureDistributedCacheSize      = ($hiveShort -ne "14")
                $script:WizardExtraOpts.ConfigureSearchSchedule            = ($hiveShort -ne "14")
                $script:WizardExtraOpts.ConfigureAppDomain                 = ($hiveShort -ne "14")
                $script:WizardExtraOpts.InstallAdminExtensionsWsp          = ($hiveShort -ne "14")
                $chkSkipDistCache.Checked = $false
            }
        }
        & $SyncControlStates
    })
    $rbJoinFarm.add_CheckedChanged({
        if ($rbJoinFarm.Checked) {
            $chkHostCa.Checked = $false
            if (-not $script:SuppressDbPrefixSync) {
                $chkRunFarmAfterPsConfig.Checked = $false
                # Join existing farm: default to minimum services and keep farm-wide settings (ULS, Search schedule, App Domain, SMTP) unchecked
                foreach ($svcC in @($chkSvcState, $chkSvcUsage, $chkSvcMeta, $chkSvcSecure, $chkSvcBdc, $chkSvcUps, $chkSvcAppMgmt, $chkSvcSearch)) {
                    $svcC.Checked = $false
                }
                $chkCreateWebApp.Checked = $false
                $script:WizardExtraOpts.ConfigureUlsLimits      = $false
                $script:WizardExtraOpts.ConfigureSearchSchedule = $false
                $script:WizardExtraOpts.ConfigureAppDomain      = $false
                $script:WizardExtraOpts.SmtpServer                = ""
                $script:WizardExtraOpts.SmtpFromAddress           = ""
                $script:WizardExtraOpts.SmtpReplyToAddress        = ""
                $script:WizardExtraOpts.InstallAdminExtensionsWsp = $false
            }
        }
        & $SyncControlStates
    })
    $rbUpgradeFarm.add_CheckedChanged({ if ($rbUpgradeFarm.Checked) { $chkHostCa.Checked = $false; if (-not $script:SuppressDbPrefixSync) { $chkRunFarmAfterPsConfig.Checked = $false } }; & $SyncControlStates })
    $rbDisconnectFarm.add_CheckedChanged({ if ($rbDisconnectFarm.Checked) { $chkHostCa.Checked = $false; if (-not $script:SuppressDbPrefixSync) { $chkRunFarmAfterPsConfig.Checked = $false } }; & $SyncControlStates })
    $chkHostCa.add_CheckedChanged({ & $SyncControlStates })
    $chkSkipHelp.add_CheckedChanged({ & $RefreshPreview })
    $cmbAuth.add_SelectedIndexChanged({ & $RefreshPreview })
    $cmbServerRole.add_SelectedIndexChanged({ & $SyncControlStates })
    $txtServer.add_TextChanged({ & $RefreshPreview })
    $txtDb.add_TextChanged({ & $RefreshPreview })
    $txtAdminDb.add_TextChanged({ & $RefreshPreview })
    $txtUser.add_TextChanged({ & $RefreshPreview })
    $txtPort.add_TextChanged({ & $RefreshPreview })
    $txtPassphrase.add_TextChanged({ & $RefreshPassphraseIndicators })
    $txtPassphraseConfirm.add_TextChanged({ & $RefreshPassphraseIndicators })

    $btnTestPreflight.add_Click({
        $op = & $GetSelectedFarmOp
        $isPlDiag = ($script:CurrentWizardLang -like "pl*")
        $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
        $lblDiagStatus.Text = & $WStr "WizardPreflightRunning" "Running pre-flight checks (SQL, credentials, CA port)..." "Trwa diagnostyka wst$([char]0x0119)pna (SQL, po$([char]0x015B)wiadczenia, port CA)..."
        $form.Refresh()

        $parsedT = Resolve-SqlAliasAndTarget -InputText $txtServer.Text.Trim() -CurrentMode $InstallMode
        $sqlTarget = if ($InstallMode -eq "2") { "localhost\SHAREPOINT" } else { $parsedT.Target }
        $aliasForDiag = if ($InstallMode -eq "2") { "" } else { [string]$parsedT.Alias }
        $cfgDbArg = $txtDb.Text.Trim()
        $admDbArg = $txtAdminDb.Text.Trim()
        $farmUserArg = $txtUser.Text.Trim()
        $farmPassArg = $txtPass.Text

        $caPortArg = 0
        $caPortInvalid = $false
        if ($chkHostCa.Checked -and $op -in @("Create", "Connect", "UpgradeRepair")) {
            $pTest = 0
            if ([int]::TryParse($txtPort.Text.Trim(), [ref]$pTest) -and $pTest -ge 1 -and $pTest -le 65535) {
                $caPortArg = $pTest
            } else {
                $caPortInvalid = $true
            }
        }
        $hasPathInPw = ($op -in @("Create", "Connect")) -and ((Test-SPLooksLikeFilePath -Value $txtPass.Text) -or (Test-SPLooksLikeFilePath -Value $txtPassphrase.Text))

        $sqlTestScript = Join-Path $scriptsRootDir "Test-SPDatabaseConnection.ps1"
        if (Test-Path -LiteralPath $sqlTestScript) {
            try {
                . $sqlTestScript
                $probeRes = Show-SPDatabaseTestDialog `
                    -TargetServer $sqlTarget `
                    -AliasName $aliasForDiag `
                    -ModeNumber $InstallMode `
                    -EditionCode $activeEdCodeWiz `
                    -SetupAccount $currentWinUser `
                    -FarmAccount $farmUserArg `
                    -FarmPassword $farmPassArg `
                    -FarmOperation $op `
                    -ConfigDbName $cfgDbArg `
                    -AdminDbName $admDbArg `
                    -CentralAdminPort $caPortArg `
                    -Language $script:CurrentWizardLang `
                    -OwnerForm $form

                if ($probeRes) {
                    if ($probeRes.PSObject.Properties['SelectedLanguage'] -and $probeRes.SelectedLanguage -and $probeRes.SelectedLanguage -ine $script:CurrentWizardLang) {
                        & $UpdateWizardLanguage $probeRes.SelectedLanguage
                        $isPlDiag = ($script:CurrentWizardLang -like "pl*")
                    }
                    $notes = New-Object System.Collections.Generic.List[string]
                    $hasErr = $false; $hasWarn = $false
                    if ($probeRes.SqlConnected) {
                        $loginTag = if ($probeRes.SqlConnectedLogin) { $probeRes.SqlConnectedLogin } else { $currentWinUser }
                        if ($probeRes.SetupRightsOk) {
                            $notes.Add("SQL OK ($loginTag)")
                        } else {
                            $hasErr = $true
                            $notes.Add($(if ($isPlDiag) { "SQL ($loginTag): brak dbcreator/securityadmin" } else { "SQL ($loginTag): missing dbcreator/securityadmin" }))
                        }
                        if ($probeRes.NeedsSqlConfigOptimization) {
                            $hasWarn = $true
                            $notes.Add("model=$($probeRes.ModelCompatLevel), MAXDOP=$($probeRes.MaxDop)")
                        }
                        $uDbs = if ($probeRes.PSObject.Properties['UserDatabases'] -and $probeRes.UserDatabases) { @($probeRes.UserDatabases) } else { @() }
                        $spDbCnt = @($uDbs | Where-Object { $_.IsSharePointDb }).Count
                        if ($op -eq "Create" -and ($probeRes.ConfigDbExists -or $probeRes.AdminDbExists)) {
                            $hasWarn = $true
                            $notes.Add($(if ($isPlDiag) { "Konflikt nazwy bazy na SQL (bazy: $($uDbs.Count))" } else { "DB exists on SQL (DBs: $($uDbs.Count))" }))
                        } elseif ($op -eq "Connect" -and (-not $probeRes.ConfigDbExists)) {
                            $hasErr = $true
                            $notes.Add($(if ($isPlDiag) { "Brak bazy '$cfgDbArg'!" } else { "ConfigDB '$cfgDbArg' not found!" }))
                        } else {
                            $notes.Add($(if ($isPlDiag) { "Bazy SQL: $($uDbs.Count) ($spDbCnt SP)" } else { "SQL DBs: $($uDbs.Count) ($spDbCnt SP)" }))
                        }
                    } else {
                        $hasErr = $true
                        $sErr = if ($probeRes.SqlError -and $probeRes.SqlError.Length -gt 55) { $probeRes.SqlError.Substring(0, 55) + "..." } elseif ($probeRes.SqlError) { $probeRes.SqlError } else { "Disconnected" }
                        $notes.Add("SQL ERR ($currentWinUser): $sErr")
                    }
                    if ($hasPathInPw) {
                        $hasErr = $true
                        $notes.Add("PATH IN PASSWORD FIELD!")
                    } elseif ($probeRes.PSObject.Properties['FarmWindowsLogonChecked'] -and [bool]$probeRes.FarmWindowsLogonChecked) {
                        if ([bool]$probeRes.FarmWindowsLogonOk) {
                            $notes.Add($(if ($isPlDiag) { "AD '$farmUserArg': OK" } else { "AD '$farmUserArg': OK" }))
                        } else {
                            $hasWarn = $true
                            $notes.Add($(if ($isPlDiag) { "AD '$farmUserArg': b$([char]0x0142)$([char]0x0105)d logowania" } else { "AD '$farmUserArg': logon failed" }))
                        }
                    }
                    if ($caPortInvalid) {
                        $hasErr = $true
                        $notes.Add($(if ($isPlDiag) { "Nieprawid$([char]0x0142)owy port CA" } else { "Invalid CA port" }))
                    } elseif ($probeRes.PSObject.Properties['CentralAdminPortChecked'] -and [bool]$probeRes.CentralAdminPortChecked) {
                        if ([bool]$probeRes.CentralAdminPortFree) {
                            $notes.Add($(if ($isPlDiag) { "Port $caPortArg wolny" } else { "Port $caPortArg free" }))
                        } else {
                            $hasWarn = $true
                            $notes.Add($(if ($isPlDiag) { "Port $caPortArg zaj$([char]0x0119)ty!" } else { "Port $caPortArg in use!" }))
                        }
                    }
                    if ($hasErr) { $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28); $lblDiagStatus.Text = "[ERR] " + ($notes -join " | ") }
                    elseif ($hasWarn) { $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9); $lblDiagStatus.Text = "[WARN] " + ($notes -join " | ") }
                    else { $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52); $lblDiagStatus.Text = "[OK] " + ($notes -join " | ") }
                }
                return
            } catch {
                $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
                $lblDiagStatus.Text = "[ERR] SQL Dialog: $($_.Exception.Message)"
                return
            }
        }

        # Fallback if Test-SPDatabaseConnection.ps1 is unavailable
        $notes = New-Object System.Collections.Generic.List[string]; $hasErr = $false; $hasWarn = $false
        $sqlRes = Test-SPWizardSqlPreflight -TargetServer $sqlTarget -ConfigDbName $cfgDbArg -AdminDbName $admDbArg
        if ($sqlRes.Connected) {
            if ($sqlRes.HasDbCreator -and $sqlRes.HasSecAdmin) { $notes.Add("SQL OK ($currentWinUser / $($sqlRes.SqlVersion))") }
            else { $hasErr = $true; $notes.Add("SQL ($currentWinUser): missing dbcreator/securityadmin") }
            if ($op -eq "Create" -and ($sqlRes.ConfigDbExists -or $sqlRes.AdminDbExists)) { $hasWarn = $true; $notes.Add("DB exists on SQL (see Tab 3)!") }
            elseif ($op -eq "Connect" -and (-not $sqlRes.ConfigDbExists)) { $hasErr = $true; $notes.Add("ConfigDB not found!") }
        } else {
            $hasErr = $true; $sErr = if ($sqlRes.ErrorMessage.Length -gt 55) { $sqlRes.ErrorMessage.Substring(0, 55) + "..." } else { $sqlRes.ErrorMessage }
            $notes.Add("SQL ERR: $sErr")
        }
        if ($op -in @("Create", "Connect")) {
            if ($hasPathInPw) { $hasErr = $true; $notes.Add("PATH IN PASSWORD FIELD!") }
            elseif (Test-SPWizardCredentials -Account $farmUserArg -Password $farmPassArg) { $notes.Add("Account OK") }
            else { $hasWarn = $true; $notes.Add("Account logon check failed") }
        }
        if ($chkHostCa.Checked -and $op -in @("Create", "Connect", "UpgradeRepair")) {
            if (-not $caPortInvalid) {
                if (Test-SPWizardPortAvailable -Port $caPortArg) { $notes.Add("Port $caPortArg free") } else { $hasWarn = $true; $notes.Add("Port $caPortArg in use!") }
            } else { $hasErr = $true; $notes.Add("Invalid CA port") }
        }
        if ($hasErr) { $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28); $lblDiagStatus.Text = "[ERR] " + ($notes -join " | ") }
        elseif ($hasWarn) { $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9); $lblDiagStatus.Text = "[WARN] " + ($notes -join " | ") }
        else { $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52); $lblDiagStatus.Text = "[OK] " + ($notes -join " | ") }
    })

    $ApplyLoadedProfileObject = {
        param($loaded, [string]$SourceLabel = "")
        if (-not $loaded) { return }
        if ($InstallMode -ne "2" -and $loaded.PSObject.Properties['Server'] -and $loaded.Server) {
            $srvRawL = if ($loaded.PSObject.Properties['TargetServer'] -and $loaded.TargetServer -and ($loaded.Server -notlike '*(*)*')) { "$($loaded.Server) ($($loaded.TargetServer))" } else { [string]$loaded.Server }
            $txtServer.Text = Get-FormattedSqlAliasText -Mode $InstallMode -CustomInput $srvRawL
        }
        $script:SuppressDbPrefixSync = $true
        $script:SyncingWizAdFields = $true
        try {
            if ($loaded.PSObject.Properties['DbPrefix'] -and $null -ne $loaded.DbPrefix) {
                $txtDbPrefix.Text = ([string]$loaded.DbPrefix).Trim()
                $script:LastAutoDbPrefix = ([string]$loaded.DbPrefix).Trim()
                & $UpdateSvcDbPrefixLabels
            }
            if ($loaded.PSObject.Properties['Database'] -and $loaded.Database) { $txtDb.Text = [string]$loaded.Database }
            if ($loaded.PSObject.Properties['AdminContentDb'] -and $loaded.AdminContentDb) { $txtAdminDb.Text = [string]$loaded.AdminContentDb }
            if ($InstallMode -ne "2") {
                if ($InstallMode -eq "3" -and $loaded.PSObject.Properties['InstallAccount'] -and $loaded.InstallAccount -and -not (Test-SPLooksLikeFilePath -Value ([string]$loaded.InstallAccount))) { $txtMaInstall.Text = [string]$loaded.InstallAccount }
                if ($loaded.PSObject.Properties['User'] -and $loaded.User -and -not (Test-SPLooksLikeFilePath -Value ([string]$loaded.User))) { $txtUser.Text = [string]$loaded.User }
                if ((-not $txtAdDomFqdn.ReadOnly) -and $loaded.PSObject.Properties['DomainFqdn'] -and $loaded.DomainFqdn) { $txtAdDomFqdn.Text = [string]$loaded.DomainFqdn }
                if ((-not $txtAdDomNetBios.ReadOnly) -and $loaded.PSObject.Properties['DomainNetBios'] -and $loaded.DomainNetBios) { $txtAdDomNetBios.Text = [string]$loaded.DomainNetBios }
                if ($loaded.PSObject.Properties['SharePointAdOu'] -and $loaded.SharePointAdOu) { $txtAdSpOu.Text = [string]$loaded.SharePointAdOu }
                if ($loaded.PSObject.Properties['SqlAdOu'] -and $loaded.SqlAdOu) { $txtAdSqlOu.Text = [string]$loaded.SqlAdOu }
                if ($InstallMode -eq "3" -and (-not $isWizDomainJoined) -and $loaded.PSObject.Properties['PromoteToDcInMode3'] -and $null -ne $loaded.PromoteToDcInMode3) { $chkAdPromoteDc.Checked = [bool]$loaded.PromoteToDcInMode3 }
                if ($InstallMode -eq "3" -and $loaded.PSObject.Properties['RelaxLabPasswordPolicy'] -and $null -ne $loaded.RelaxLabPasswordPolicy) { $chkAdRelaxPwd.Checked = [bool]$loaded.RelaxLabPasswordPolicy }
                if ($loaded.PSObject.Properties['UseSqlGmsa'] -and $null -ne $loaded.UseSqlGmsa) { $chkSqlUseGmsa.Checked = [bool]$loaded.UseSqlGmsa }
                if ($loaded.PSObject.Properties['SqlEngineAccount'] -and $loaded.SqlEngineAccount) { $txtSqlEngine.Text = [string]$loaded.SqlEngineAccount }
                if ($loaded.PSObject.Properties['SqlAgentAccount'] -and $loaded.SqlAgentAccount) { $txtSqlAgent.Text = [string]$loaded.SqlAgentAccount }
                if ($loaded.PSObject.Properties['SqlAuthMode'] -and $loaded.SqlAuthMode) { $cmbSqlAuthMode.SelectedIndex = if ([string]$loaded.SqlAuthMode -ieq "Kerberos") { 1 } else { 0 } }
            }
            if ($loaded.PSObject.Properties['Port'] -and $loaded.Port) { $txtPort.Text = [string]$loaded.Port }
            if ($loaded.PSObject.Properties['AuthMode'] -and $loaded.AuthMode) { $cmbAuth.SelectedIndex = if ([string]$loaded.AuthMode -match 'Kerberos|Negotiate') { 1 } else { 0 } }
            if ($loaded.PSObject.Properties['DataLocation'] -and $loaded.DataLocation) { $txtData.Text = [string]$loaded.DataLocation }
            if ($loaded.PSObject.Properties['HostCentralAdmin'] -and $null -ne $loaded.HostCentralAdmin -and $chkHostCa.Enabled) { $chkHostCa.Checked = [bool]$loaded.HostCentralAdmin }
            if ($loaded.PSObject.Properties['SkipHelpCollections'] -and $null -ne $loaded.SkipHelpCollections) { $chkSkipHelp.Checked = [bool]$loaded.SkipHelpCollections }
            if ($loaded.PSObject.Properties['SkipRegisterAsDistributedCacheHost'] -and $null -ne $loaded.SkipRegisterAsDistributedCacheHost) {
                $script:WizardExtraOpts.SkipRegisterAsDistributedCacheHost = [bool]$loaded.SkipRegisterAsDistributedCacheHost
                $chkSkipDistCache.Checked = [bool]$loaded.SkipRegisterAsDistributedCacheHost
            }
            if ($supportsMinRole -and $loaded.PSObject.Properties['ServerRole'] -and $loaded.ServerRole) {
                for ($ri = 0; $ri -lt $validMinRoles.Count; $ri++) { if ($validMinRoles[$ri].Code -ieq [string]$loaded.ServerRole) { $cmbServerRole.SelectedIndex = $ri; break } }
            }
            if (-not $isExistingFarm -and $InstallMode -ne "2" -and $loaded.PSObject.Properties['IsNewFarm'] -and $null -ne $loaded.IsNewFarm) {
                if ([bool]$loaded.IsNewFarm) { $rbNewFarm.Checked = $true } elseif ($canJoin) { $rbJoinFarm.Checked = $true }
            }
            if ($loaded.PSObject.Properties['Stage2'] -and $loaded.Stage2) {
                $s2L = $loaded.Stage2
                if ($InstallMode -ne "2") {
                    if ($s2L.PSObject.Properties['AppPoolAccount'] -and $s2L.AppPoolAccount)   { $txtMaAppPool.Text  = [string]$s2L.AppPoolAccount }
                    if ($s2L.PSObject.Properties['ServicesAccount'] -and $s2L.ServicesAccount) { $txtMaServices.Text = [string]$s2L.ServicesAccount }
                    if ($s2L.PSObject.Properties['SearchAccount'] -and $s2L.SearchAccount)     { $txtMaSearch.Text   = [string]$s2L.SearchAccount }
                    if ($s2L.PSObject.Properties['CrawlAccount'] -and $s2L.CrawlAccount)       { $txtMaCrawl.Text    = [string]$s2L.CrawlAccount }
                    if ($s2L.PSObject.Properties['RegisterAppPoolAccount'] -and $null -ne $s2L.RegisterAppPoolAccount)   { $chkRegAppPool.Checked  = [bool]$s2L.RegisterAppPoolAccount }
                    if ($s2L.PSObject.Properties['RegisterServicesAccount'] -and $null -ne $s2L.RegisterServicesAccount) { $chkRegServices.Checked = [bool]$s2L.RegisterServicesAccount }
                    if ($s2L.PSObject.Properties['RegisterSearchAccount'] -and $null -ne $s2L.RegisterSearchAccount)     { $chkRegSearch.Checked   = [bool]$s2L.RegisterSearchAccount }
                    if ($s2L.PSObject.Properties['RegisterFarmAccount'] -and $null -ne $s2L.RegisterFarmAccount)         { $chkRegFarm.Checked     = [bool]$s2L.RegisterFarmAccount }
                    if ($s2L.PSObject.Properties['UseSinglePassword'] -and $null -ne $s2L.UseSinglePassword)             { $chkSinglePassword.Checked = [bool]$s2L.UseSinglePassword }
                }
                if ($s2L.PSObject.Properties['RunAfterPsConfig'] -and $null -ne $s2L.RunAfterPsConfig) { $chkRunFarmAfterPsConfig.Checked = [bool]$s2L.RunAfterPsConfig }
                if ($s2L.PSObject.Properties['ServiceAppPoolName'] -and $s2L.ServiceAppPoolName) { $txtSvcAppPool.Text = [string]$s2L.ServiceAppPoolName }
                if ($s2L.PSObject.Properties['SvcState'] -and $null -ne $s2L.SvcState -and $chkSvcState.Enabled) { $chkSvcState.Checked = [bool]$s2L.SvcState }
                if ($s2L.PSObject.Properties['SvcUsage'] -and $null -ne $s2L.SvcUsage) { $chkSvcUsage.Checked = [bool]$s2L.SvcUsage }
                if ($s2L.PSObject.Properties['SvcManagedMetadata'] -and $null -ne $s2L.SvcManagedMetadata -and $chkSvcMeta.Enabled) { $chkSvcMeta.Checked = [bool]$s2L.SvcManagedMetadata }
                if ($s2L.PSObject.Properties['SvcSecureStore'] -and $null -ne $s2L.SvcSecureStore -and $chkSvcSecure.Enabled) { $chkSvcSecure.Checked = [bool]$s2L.SvcSecureStore }
                if ($s2L.PSObject.Properties['SvcBdc'] -and $null -ne $s2L.SvcBdc) { $chkSvcBdc.Checked = [bool]$s2L.SvcBdc }
                if ($s2L.PSObject.Properties['SvcUserProfile'] -and $null -ne $s2L.SvcUserProfile -and $chkSvcUps.Enabled) { $chkSvcUps.Checked = [bool]$s2L.SvcUserProfile }
                if ($s2L.PSObject.Properties['SvcAppManagement'] -and $null -ne $s2L.SvcAppManagement -and $chkSvcAppMgmt.Enabled) { $chkSvcAppMgmt.Checked = [bool]$s2L.SvcAppManagement }
                if ($s2L.PSObject.Properties['SvcSearch'] -and $null -ne $s2L.SvcSearch) { $chkSvcSearch.Checked = [bool]$s2L.SvcSearch }
                if ($s2L.PSObject.Properties['SkipRegisterAsDistributedCacheHost'] -and $null -ne $s2L.SkipRegisterAsDistributedCacheHost) {
                    $script:WizardExtraOpts.SkipRegisterAsDistributedCacheHost = [bool]$s2L.SkipRegisterAsDistributedCacheHost
                    $chkSkipDistCache.Checked = [bool]$s2L.SkipRegisterAsDistributedCacheHost
                }
                if ($s2L.PSObject.Properties['ConfigureUlsLimits'] -and $null -ne $s2L.ConfigureUlsLimits) { $script:WizardExtraOpts.ConfigureUlsLimits = [bool]$s2L.ConfigureUlsLimits }
                if ($s2L.PSObject.Properties['UlsDaysToKeep'] -and [int]$s2L.UlsDaysToKeep -gt 0) { $script:WizardExtraOpts.UlsDaysToKeep = [int]$s2L.UlsDaysToKeep }
                if ($s2L.PSObject.Properties['UlsMaxDiskGB'] -and [int]$s2L.UlsMaxDiskGB -gt 0) { $script:WizardExtraOpts.UlsMaxDiskGB = [int]$s2L.UlsMaxDiskGB }
                if ($s2L.PSObject.Properties['UsageMaxDiskGB'] -and [int]$s2L.UsageMaxDiskGB -gt 0) { $script:WizardExtraOpts.UsageMaxDiskGB = [int]$s2L.UsageMaxDiskGB }
                if ($s2L.PSObject.Properties['ConfigureDistributedCacheSize'] -and $null -ne $s2L.ConfigureDistributedCacheSize) { $script:WizardExtraOpts.ConfigureDistributedCacheSize = [bool]$s2L.ConfigureDistributedCacheSize }
                if ($s2L.PSObject.Properties['DistributedCacheSizeMB'] -and [int]$s2L.DistributedCacheSizeMB -ge 256) { $script:WizardExtraOpts.DistributedCacheSizeMB = [int]$s2L.DistributedCacheSizeMB }
                if ($s2L.PSObject.Properties['ConfigureSearchSchedule'] -and $null -ne $s2L.ConfigureSearchSchedule) { $script:WizardExtraOpts.ConfigureSearchSchedule = [bool]$s2L.ConfigureSearchSchedule }
                if ($s2L.PSObject.Properties['SearchIncIntervalMinutes'] -and [int]$s2L.SearchIncIntervalMinutes -ge 5) { $script:WizardExtraOpts.SearchIncIntervalMinutes = [int]$s2L.SearchIncIntervalMinutes }
                if ($s2L.PSObject.Properties['SearchFullDayOfWeek'] -and -not [string]::IsNullOrWhiteSpace([string]$s2L.SearchFullDayOfWeek)) { $script:WizardExtraOpts.SearchFullDayOfWeek = ([string]$s2L.SearchFullDayOfWeek).Trim() }
                if ($s2L.PSObject.Properties['SearchFullHour'] -and $null -ne $s2L.SearchFullHour) { $script:WizardExtraOpts.SearchFullHour = [int]$s2L.SearchFullHour }
                if ($s2L.PSObject.Properties['ConfigureAppDomain'] -and $null -ne $s2L.ConfigureAppDomain) { $script:WizardExtraOpts.ConfigureAppDomain = [bool]$s2L.ConfigureAppDomain }
                if ($s2L.PSObject.Properties['AppDomain'] -and -not [string]::IsNullOrWhiteSpace([string]$s2L.AppDomain)) { $script:WizardExtraOpts.AppDomain = ([string]$s2L.AppDomain).Trim(); $script:AppDomainUserEdited = $true }
                if ($s2L.PSObject.Properties['AppPrefix'] -and -not [string]::IsNullOrWhiteSpace([string]$s2L.AppPrefix)) { $script:WizardExtraOpts.AppPrefix = ([string]$s2L.AppPrefix).Trim() }
                if ($s2L.PSObject.Properties['SmtpServer'] -and $null -ne $s2L.SmtpServer) { $script:WizardExtraOpts.SmtpServer = ([string]$s2L.SmtpServer).Trim() }
                if ($s2L.PSObject.Properties['SmtpFromAddress'] -and $null -ne $s2L.SmtpFromAddress) { $script:WizardExtraOpts.SmtpFromAddress = ([string]$s2L.SmtpFromAddress).Trim() }
                if ($s2L.PSObject.Properties['SmtpReplyToAddress'] -and $null -ne $s2L.SmtpReplyToAddress) { $script:WizardExtraOpts.SmtpReplyToAddress = ([string]$s2L.SmtpReplyToAddress).Trim() }
                if ($s2L.PSObject.Properties['InstallAdminExtensionsWsp'] -and $null -ne $s2L.InstallAdminExtensionsWsp) { $script:WizardExtraOpts.InstallAdminExtensionsWsp = [bool]$s2L.InstallAdminExtensionsWsp }
                if ($s2L.PSObject.Properties['CreateWebApp'] -and $null -ne $s2L.CreateWebApp) { $chkCreateWebApp.Checked = [bool]$s2L.CreateWebApp }
                if ($s2L.PSObject.Properties['WebAppName'] -and $s2L.WebAppName) { $txtWaName.Text = [string]$s2L.WebAppName }
                if ($s2L.PSObject.Properties['WebAppPort'] -and $s2L.WebAppPort) { $txtWaPort.Text = [string]$s2L.WebAppPort }
                if ($s2L.PSObject.Properties['WebAppUseHttps'] -and $null -ne $s2L.WebAppUseHttps) { $chkWaHttps.Checked = [bool]$s2L.WebAppUseHttps }
                if ($s2L.PSObject.Properties['WebAppHostHeader'] -and $null -ne $s2L.WebAppHostHeader) { $txtWaHost.Text = [string]$s2L.WebAppHostHeader }
                if ($s2L.PSObject.Properties['WebAppAuth'] -and $s2L.WebAppAuth) {
                    $cmbWaAuth.SelectedIndex = switch ([string]$s2L.WebAppAuth) { "ClaimsKerberos" { 1 }; "ClassicNTLM" { 2 }; default { 0 } }
                }
                if ($s2L.PSObject.Properties['WebAppContentDb'] -and $s2L.WebAppContentDb) { $txtWaDb.Text = [string]$s2L.WebAppContentDb }
                if ($s2L.PSObject.Properties['SiteTitle'] -and $s2L.SiteTitle) { $txtSiteTitle.Text = [string]$s2L.SiteTitle }
                if ($s2L.PSObject.Properties['SitePrimaryAdmin'] -and $s2L.SitePrimaryAdmin -and ([string]$s2L.SitePrimaryAdmin -notmatch '(?i)^NT AUTHORITY\\NetworkService$')) { $txtSiteAdmin1.Text = [string]$s2L.SitePrimaryAdmin }
                if ($s2L.PSObject.Properties['SiteSecondaryAdmin'] -and $null -ne $s2L.SiteSecondaryAdmin) { $txtSiteAdmin2.Text = [string]$s2L.SiteSecondaryAdmin }
                if ($s2L.PSObject.Properties['SiteTemplate'] -and $s2L.SiteTemplate) {
                    for ($ti = 0; $ti -lt $siteTemplates.Count; $ti++) { if ($siteTemplates[$ti].Code -ieq [string]$s2L.SiteTemplate) { $cmbSiteTpl.SelectedIndex = $ti; break } }
                }
                if ($s2L.PSObject.Properties['SiteLcid'] -and [int]$s2L.SiteLcid -gt 0) {
                    for ($li = 0; $li -lt $siteLangs.Count; $li++) {
                        if ($siteLangs[$li].Lcid -eq [int]$s2L.SiteLcid) {
                            $script:SuppressSiteLangTrack = $true
                            $cmbSiteLang.SelectedIndex = $li
                            $script:SuppressSiteLangTrack = $false
                            $script:SiteLangUserEdited = $true
                            break
                        }
                    }
                }
            }
        } finally {
            $script:SyncingWizAdFields = $false
            $script:SuppressDbPrefixSync = $false
        }
        if ($SourceLabel) {
            $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
            $lblDiagStatus.Text = "Loaded profile: $SourceLabel"
        }
        & $SyncControlStates
    }

    $btnLoadJson.add_Click({
        $ofd = New-Object System.Windows.Forms.OpenFileDialog
        try {
            $ofd.Filter = "JSON Config (*.json)|*.json|All files (*.*)|*.*"
            if (Test-Path -LiteralPath $stateDir) { $ofd.InitialDirectory = $stateDir }
            if ($ofd.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $loaded = Get-Content -LiteralPath $ofd.FileName -Raw -Encoding UTF8 | ConvertFrom-Json
                & $ApplyLoadedProfileObject $loaded (Split-Path -Leaf $ofd.FileName)
            }
        } catch {
            [System.Windows.Forms.MessageBox]::Show($form, "Failed to load JSON profile: $($_.Exception.Message)", "JSON Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        } finally { $ofd.Dispose() }
    })

    $btnLaunchUi.add_Click({
        $script:WizardActionTag = "LaunchGuiWizard"
        $form.DialogResult = [System.Windows.Forms.DialogResult]::Yes
        $form.Close()
    })

    $btnRunCli.add_Click({
        if ($script:WizardExecutedLiveSuccess) {
            $script:WizardActionTag = "AlreadyExecuted"
            $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $form.Close()
            return
        }
        if ($PreConfigMode) {
            if (-not (& $ValidateTab1Inputs)) { return }
            $cfgPre = & $BuildCurrentConfigHashtable "PreConfigSaved"
            $preJsonPath = if (-not [string]::IsNullOrWhiteSpace($SaveConfigPath)) { $SaveConfigPath } else { Join-Path $stateDir "sp_farm_config.json" }
            Save-SPWizardConfigJson -ConfigResult $cfgPre -Path $preJsonPath
            if ($InstallMode -ne "2") {
                Set-SqlAliasRegistry -AliasName $cfgPre.Server -TargetServer $cfgPre.TargetServer
            }
            $preSqlDisplay = if ($InstallMode -eq "2") { "localhost\SHAREPOINT" } else { "$($cfgPre.Server) ($($cfgPre.TargetServer))" }
            $preSummary = if ($InstallMode -eq "2") {
                "Stand-alone | Port:$($cfgPre.Port) | $($cfgPre.PostFarmConfig.WebAppContentDb)"
            } else {
                "$($cfgPre.Database) | $($cfgPre.User) | $preSqlDisplay"
            }
            if (Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue) {
                $edDataMapPre = @{}
                if ($savedSettingsWiz -and $savedSettingsWiz.PSObject.Properties['EditionDataLocations'] -and $savedSettingsWiz.EditionDataLocations) {
                    if ($savedSettingsWiz.EditionDataLocations -is [hashtable]) {
                        foreach ($dkP in $savedSettingsWiz.EditionDataLocations.Keys) { $edDataMapPre[$dkP] = [string]$savedSettingsWiz.EditionDataLocations[$dkP] }
                    } else {
                        foreach ($dpP in $savedSettingsWiz.EditionDataLocations.PSObject.Properties) { $edDataMapPre[$dpP.Name] = [string]$dpP.Value }
                    }
                }
                if (-not [string]::IsNullOrWhiteSpace($cfgPre.DataLocation)) {
                    $edDataMapPre[$activeEdCodeWiz.ToUpperInvariant()] = $cfgPre.DataLocation
                }
                $null = Save-SPInstallerSettings -StateDir $stateDir -Updates @{
                    InstallMode              = $InstallMode
                    SqlServer                = $preSqlDisplay
                    FarmUser                 = $cfgPre.User
                    FarmPassword             = $cfgPre.Password
                    FarmPassphrase           = $cfgPre.Passphrase
                    DataLocation             = $cfgPre.DataLocation
                    EditionDataLocations     = $edDataMapPre
                    WizardPreConfigValidated = $true
                    WizardPreConfigMode      = $InstallMode
                    WizardPreConfigAt        = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
                    WizardPreConfigSummary   = $preSummary
                }
            }
            if ($InstallMode -ne "2") {
                & $SaveWizardAccountsConfig
            }
            $script:WizardActionTag = "PreConfigSaved"
            $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $form.Close()
            return
        }
        if ($chkRunInWizard.Checked) {
            & $ExecutePsConfigLiveInWizard
            return
        }
        if (-not (& $ValidateTab1Inputs)) { return }
        if ($InstallMode -ne "2") {
            & $SaveWizardAccountsConfig
        }
        $script:WizardActionTag = "RunCliConfig"
        $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $form.Close()
    })

    # ==========================================================================
    # LOCALIZATION UPDATER (49 LANGUAGES)
    # ==========================================================================
    $UpdateWizardLanguage = {
        param([string]$Lang)
        $normCult = if (Get-Command Resolve-SPLanguageCulture -ErrorAction SilentlyContinue) { Resolve-SPLanguageCulture -Code $Lang } else { $Lang }
        $script:CurrentWizardLang = $normCult
        $langObj = if (Get-Command Get-SPLanguageObject -ErrorAction SilentlyContinue) { Get-SPLanguageObject -Culture $normCult } else { $null }
        $t = if ($langObj -and $langObj.strings) { $langObj.strings } elseif (Get-Command Get-SPLanguageStrings -ErrorAction SilentlyContinue) { Get-SPLanguageStrings -Culture $normCult } else { $null }
        $script:WizLangStrings = $t
        $isPlUi = ($normCult -like "pl*")

        $rawWinTitle = if ($t -and $t.WizardWindowTitle) { [string]$t.WizardWindowTitle } else { "SharePoint 2013 Products Configuration Wizard" }
        $rawHdrTitle = if ($t -and $t.WizardHeaderTitle) { [string]$t.WizardHeaderTitle } else { "SharePoint 2013 Farm Configuration" }
        $form.Text = $rawWinTitle -replace 'SharePoint 2013', $edShortWiz
        $lblHeader.Text = $rawHdrTitle -replace 'SharePoint 2013', $edShortWiz

        $modeTitleShort = switch ($InstallMode) {
            "1"     { if ($t -and $t.RbComplete) { [string]$t.RbComplete } else { "Mode 1: Complete (Multi-Server Farm)" } }
            "2"     { if ($t -and $t.RbStandalone) { [string]$t.RbStandalone } else { "Mode 2: Stand-alone (Local SQL Express)" } }
            default { if ($t -and $t.RbSingleServer) { [string]$t.RbSingleServer } else { "Mode 3: Single-Server Farm" } }
        }
        $subLine2 = if ($PreConfigMode) {
            & $WStr "WizardSubPreConfig" "Pre-configuration mode — review and save SQL alias, accounts, databases, services, and site settings before starting installation." "Tryb konfiguracji wst$([char]0x0119)pnej — zweryfikuj i zapisz alias SQL, konta, bazy, us$([char]0x0142)ugi i witryn$([char]0x0119) przed uruchomieniem instalacji."
        } elseif ($isExistingFarm) {
            & $WStr "WizardSubExisting" "Server is already connected to a SharePoint farm. Choose upgrade/repair or disconnect." "Serwer jest ju$([char]0x017C) pod$([char]0x0142)$([char]0x0105)czony do farmy SharePoint. Wybierz napraw$([char]0x0119)/aktualizacj$([char]0x0119) lub od$([char]0x0142)$([char]0x0105)czenie."
        } elseif ($InstallMode -eq "2") {
            & $WStr "WizardSubStandalone" "Local Stand-alone installation with SQL Express (NT AUTHORITY\NetworkService)." "Lokalna instalacja Stand-alone z SQL Express (NT AUTHORITY\NetworkService)."
        } else {
            & $WStr "WizardSubFarm" "Verify database, farm credentials, passphrase, role and Central Administration settings." "Zweryfikuj parametry bazy SQL, po$([char]0x015B)wiadczenia farmy, rol$([char]0x0119) serwera i Centraln$([char]0x0105) Administracj$([char]0x0119)."
        }
        $lblSubHeader.Text = "$modeTitleShort`n$subLine2"
        $wizAdBadge = if ($isWizDomainJoined -and $wizDomNetBios) {
            $dcSuff = if ($isWizDc) { " [DC]" } else { "" }
            " | AD: $wizDomNetBios$dcSuff"
        } else {
            " | WORKGROUP"
        }
        $lblEditionBadge.Text = [string]::Format((& $WStr "WizardEditionBadgeFmt" "Hive {0} | {1} | Mode {2}{3}" "Hive {0} | {1} | Tryb {2}{3}"), $hiveVer, $activeEdCodeWiz, $InstallMode, $wizAdBadge)

        $escMn = {
            param([string]$s)
            if ([string]::IsNullOrEmpty($s)) { return $s }
            return ($s -replace '(?<!&)&(?!&)', '&&')
        }

        if ($langObj -and $t -and $t.HeaderLangBtn) { $btnLangSwitch.Text = [string]::Format($t.HeaderLangBtn, $langObj.nativeName, $langObj.culture) }
        else { $btnLangSwitch.Text = "$([char]::ConvertFromUtf32(0x1F310)) $normCult $([char]0x25BE)" }
        if ((-not $script:SiteLangUserEdited) -and $cmbSiteLang -and $siteLangs) {
            for ($sliU = 0; $sliU -lt $siteLangs.Count; $sliU++) {
                if ($siteLangs[$sliU].Culture -ieq $normCult) {
                    $script:SuppressSiteLangTrack = $true
                    $cmbSiteLang.SelectedIndex = $sliU
                    $script:SuppressSiteLangTrack = $false
                    break
                }
            }
        }
        foreach ($mi in $cmsLangs.Items) { if ($mi.Tag) { $mi.Checked = ($mi.Tag -ieq $normCult) } }

        # Tabs (3 unified tabs: 1 = Farm/Accounts/Services/Site, 2 = Execution/Preview/Logs, 3 = Repair/CU/Cleanup)
        $tabConfig.Text = & $escMn (& $WStr "WizardTabConfigUnified" "1. Farm, Accounts, Services & Site" "1. Farma, Konta, Us$([char]0x0142)ugi i Witryna")
        $tabExec.Text   = & $escMn (& $WStr "WizardTabExecUnified" "2. Execution, Preview & Logs" "2. Wykonanie, Podgl$([char]0x0105)d i Logi")
        $rawTabMaint    = & $WStr "WizardTabMaint" "3. Repair, CU Upgrade & Cleanup" "3. Naprawa, Upgrade CU i Czyszczenie"
        $tabMaint.Text  = & $escMn ($rawTabMaint -replace '^\s*4\.\s*', '3. ')

        # Tab 1
        $grpFarmType.Text     = & $WStr "WizardGrpFarmType" "Server Farm Operation Type" "Typ operacji farmy"
        $rbNewFarm.Text       = & $WStr "WizardRbNewFarm" "Create a new server farm (-cmd configdb -create)" "Utw$([char]0x00F3)rz now$([char]0x0105) farm$([char]0x0119) (-cmd configdb -create)"
        $rbJoinFarm.Text      = & $WStr "WizardRbJoinFarm" "Connect to an existing server farm (-cmd configdb -connect)" "Do$([char]0x0142)$([char]0x0105)cz do istniej$([char]0x0105)cej farmy (-cmd configdb -connect)"
        $rbUpgradeFarm.Text   = & $WStr "WizardRbUpgradeFarm" "Do not disconnect - run upgrade / repair (-cmd upgrade -inplace b2b)" "Nie od$([char]0x0142)$([char]0x0105)czaj od farmy - wykonaj aktualizacj$([char]0x0119)/napraw$([char]0x0119) (-cmd upgrade -inplace b2b)"
        $rbDisconnectFarm.Text = & $WStr "WizardRbDisconnectFarm" "Disconnect from this server farm (-cmd configdb -disconnect)" "Od$([char]0x0142)$([char]0x0105)cz ten serwer od farmy (-cmd configdb -disconnect)"
        if ($isExistingFarm) {
            $dsnSummary = if ($existingFarmInfo.Server -or $existingFarmInfo.Database) { "$($existingFarmInfo.Server) / $($existingFarmInfo.Database)" } else { "ConfigDB DSN" }
            $lblFarmStateInfo.Text = [string]::Format((& $WStr "WizardExistingFarmFmt" "Detected active farm connection in registry: {0}" "Wykryto aktywne po$([char]0x0142)$([char]0x0105)czenie z farm$([char]0x0105) w rejestrze: {0}"), $dsnSummary)
        } else {
            $lblFarmStateInfo.Text = & $WStr "WizardNoFarmInfo" "Server is not currently joined to a SharePoint farm." "Serwer nie jest obecnie pod$([char]0x0142)$([char]0x0105)czony do $([char]0x017C)adnej farmy SharePoint."
        }
        $grpDb.Text = & $escMn (& $WStr "WizardGrpDbUnified" "1. Database Settings (SQL Server) & Global Prefix" "1. Baza danych (SQL Server) i prefiks baz/kont")
        $lblServer.Text = & $WStr "WizardLblSrvShort" "SQL Server:" "Serwer SQL:"
        $lblDbPrefix.Text = & $WStr "WizardFarmLblDbAcctPrefix" "DB / Acct Prefix:" "Prefiks baz/kont:"
        $lblDb.Text = & $WStr "WizardLblConfigDbShort" "Config DB:" "Baza konfig.:"
        $lblAdminDb.Text = & $WStr "WizardLblAdminDb" "Admin Content DB:" "Baza Administracji:"
        $lblDbPrefixHint.Text = & $WStr "WizardDbPrefixHintUnified" "Prefix syncs SQL DBs ('-' -> '_'), lowercase AD accounts, Pools, Web App & Title." "Prefiks aktualizuje bazy SQL ('-' -> '_'), konta AD (ma$([char]0x0142)e), Pule, Web App i tytu$([char]0x0142)."
        $btnTestPreflight.Text = & $WStr "WizardBtnPreflight" "Pre-Flight Check" "Testuj SQL..."

        $grpCreds.Text = & $escMn (& $WStr "WizardGrpCredsUnified" "3. SharePoint Accounts (Farm, Setup & Managed Accounts), Passwords & Passphrase" "3. Konta SharePoint (Farma, Instalator i Managed Accounts), Has$([char]0x0142)a i Passphrase")
        $lblUser.Text = & $WStr "WizardLblFarmUserShort" "Farm Account:" "Konto farmy:"
        $pwdLblShort  = & $WStr "WizardLblPassShort" "Pwd:" "Has$([char]0x0142)o:"
        $lblPass.Text = $pwdLblShort
        $lblPassphrase.Text = & $WStr "WizardLblPassphrase" "Farm Passphrase:" "Passphrase farmy:"
        $lblPassphraseConfirm.Text = & $WStr "WizardLblPassphraseConfirmShort" "Confirm Phrase:" "Potwierd$([char]0x017A) Phrase:"
        if ($lblMaInstall) { $lblMaInstall.Text = & $WStr "WizardLblInstallAcctShort" "Setup Account:" "Konto instalacyjne:" }
        $chkShowPass.Text = & $WStr "WizardChkShowPass" "Show passwords" "Poka$([char]0x017C) has$([char]0x0142)a"

        $grpOpts.Text = & $escMn (& $WStr "WizardGrpOptsUnified" "2. Server Role, Central Administration & Data Location" "2. Rola serwera, Centralna Administracja i lokalizacja danych")
        $lblServerRole.Text = & $WStr "WizardLblServerRoleShort" "MinRole:" "Rola (MinRole):"
        $chkHostCa.Text = & $WStr "WizardChkHostCa" "Host Central Administration on this server" "Hostuj CA na tym serwerze"
        $lblAuth.Text = & $WStr "WizardLblAuth" "CA Authentication:" "Autentykacja CA:"
        $lblPort.Text = & $WStr "WizardLblPort" "CA Port:" "Port CA:"
        $btnRandPort.Text = & $WStr "WizardBtnRandPortShort" "Random" "Losowy"
        $lblData.Text = & $WStr "WizardLblDataLocShort" "Data Location:" "Folder danych:"
        $btnBrowseData.Text = "..."
        $btnResetData.Text = & $WStr "WizardBtnDefault" "Default" "Domy$([char]0x015B)lny"
        $chkSkipHelp.Text = & $WStr "WizardChkSkipHelpShort" "Skip helpcollections (faster)" "Pomi$([char]0x0144) helpcollections (szybciej)"
        $chkSaveJson.Text = & $WStr "WizardChkSaveJsonShort" "Save config (JSON)" "Zapisz konfig. (JSON)"
        $btnLoadJson.Text = & $WStr "WizardBtnLoadJson" "Load JSON..." "Wczytaj JSON..."
        $grpPreview.Text = & $escMn (& $WStr "WizardGrpPreviewCard" "1. Pre-Flight Status & PSConfig Command Preview" "1. Status wst$([char]0x0119)pny i podgl$([char]0x0105)d polece$([char]0x0144) PSConfig")
        $btnCopyCmd.Text = & $WStr "WizardBtnCopyCli" "Copy CLI" "Kopiuj CLI"
        $btnOpenLogDir.Text = & $WStr "WizardBtnLogsDir" "LOGS Folder..." "Folder LOGS..."

        $prevRoleIdx = $cmbServerRole.SelectedIndex
        $cmbServerRole.Items.Clear()
        if ($supportsMinRole) {
            $selIdx = 0
            for ($ri = 0; $ri -lt $validMinRoles.Count; $ri++) {
                $null = $cmbServerRole.Items.Add($(if ($isPlUi) { $validMinRoles[$ri].LabelPl } else { $validMinRoles[$ri].LabelEn }))
                if ($validMinRoles[$ri].Code -ieq $resolvedDefaultRole) { $selIdx = $ri }
            }
            $cmbServerRole.SelectedIndex = if ($prevRoleIdx -ge 0 -and $prevRoleIdx -lt $validMinRoles.Count) { $prevRoleIdx } else { $selIdx }
        } else {
            $null = $cmbServerRole.Items.Add($(if ($isPlUi) { "Nie dotyczy (SP 2010/2013 - Hive $hiveShort)" } else { "N/A (SP 2010/2013 - Hive $hiveShort)" }))
            $cmbServerRole.SelectedIndex = 0
        }

        # Tab 2
        $grpExecLive.Text   = & $escMn (& $WStr "WizardExecGrpLive" "2. Live Execution Output (PSConfig / PowerShell / AD)" "2. Wykonanie na $([char]0x017C)ywo (PSConfig / PowerShell / AD)")
        $grpDiagReport.Text = & $escMn (& $WStr "WizardExecGrpDiag" "3. PSCDiagnostics Error Analyzer (Root Cause & Remediation)" "3. Analizator b$([char]0x0142)$([char]0x0119)d$([char]0x00F3)w PSCDiagnostics (przyczyna i rozwi$([char]0x0105)zanie)")
        if ([string]::IsNullOrWhiteSpace($lblExecStatus.Text)) {
            $lblExecStatus.Text = if ($PreConfigMode) {
                & $WStr "WizardExecPreConfigHint" "Pre-configuration preview mode (live PSConfig execution runs after SharePoint binaries are installed)." "Tryb konfiguracji wst$([char]0x0119)pnej — wykonanie PSConfig na $([char]0x017C)ywo b$([char]0x0119)dzie dost$([char]0x0119)pne po instalacji plik$([char]0x00F3)w SharePoint."
            } else {
                & $WStr "WizardExecReady" "Ready to execute PSConfig or analyze the latest PSCDiagnostics_*.log." "Gotowy do uruchomienia PSConfig lub analizy ostatniego pliku PSCDiagnostics_*.log."
            }
        }
        $btnExecRunNow.Text    = & $WStr "WizardExecBtnRun" "Run PSConfig Live" "Uruchom PSConfig (na $([char]0x017C)ywo)"
        $btnExecStop.Text      = & $WStr "WizardExecBtnStop" "Stop" "Zatrzymaj"
        $btnAnalyzeErr.Text    = & $WStr "WizardExecBtnAnalyze" "Analyze Last PSConfig Error" "Analizuj ostatni b$([char]0x0142)$([char]0x0105)d PSConfig"
        $btnOpenPscLog.Text    = & $WStr "WizardExecBtnOpenLog" "Open PSCDiagnostics.log" "Otw$([char]0x00F3)rz PSCDiagnostics.log"
        $btnCopyReport.Text    = & $WStr "WizardExecBtnCopyRep" "Copy Report" "Kopiuj raport"
        $btnClearExecLog.Text  = & $WStr "WizardExecBtnClear" "Clear Log" "Wyczy$([char]0x015B)$([char]0x0107) log"

        # Tab 1 (Unified Accounts, Services & First Web App)
        $chkRegAppPool.Text     = & $WStr "WizardFarmChkAppPoolShort" "Web AppPool:" "Konto AppPool:"
        $chkRegServices.Text    = & $WStr "WizardFarmChkSvcAcctShort" "Services Acct:" "Konto us$([char]0x0142)ug:"
        $chkRegSearch.Text      = & $WStr "WizardFarmChkSearchAcctShort" "Search Acct:" "Konto Search:"
        $lblMaCrawl.Text        = & $WStr "WizardFarmLblCrawlAcctShort" "Crawler (AD):" "Crawler (AD):"
        $chkRegFarm.Text        = & $WStr "WizardFarmChkFarmAcct" "Also register Farm Account as Managed Account" "Zarejestruj r$([char]0x00F3)wnie$([char]0x017C) konto farmy jako Managed Account"
        $chkSinglePassword.Text = & $WStr "WizardFarmChkSinglePass" "One common password for ALL accounts:" "Jedno has$([char]0x0142)o dla WSZYSTKICH kont:"
        $lblPassInstall.Text    = $pwdLblShort
        $lblPassAppPool.Text    = $pwdLblShort
        $lblPassServices.Text   = $pwdLblShort
        $lblPassSearch.Text     = $pwdLblShort
        $lblPassCrawl.Text      = $pwdLblShort
        & $SyncMaPasswordLayout
        if ($grpAdSql) {
            $grpAdSql.Text = & $escMn (& $WStr "WizardGrpAdSqlMode3" "4. Active Directory, OUs, DC Promotion & SQL Accounts / Kerberos (Single-Server Farm)" "4. Active Directory, OU, promocja DC oraz Konta SQL / Kerberos (Farma 1-serwerowa)")
            $lblAdDomFqdn.Text    = & $WStr "WizardLblAdDomFqdn" "AD Domain (DNS):" "Domena AD (DNS):"
            $lblAdDomNetBios.Text = & $WStr "WizardLblAdDomNb" "NetBIOS:" "NetBIOS:"
            $lblAdSpOu.Text       = & $WStr "WizardLblAdSpOu" "SharePoint OU:" "OU SharePoint:"
            $lblAdSqlOu.Text      = & $WStr "WizardLblAdSqlOu" "SQL OU:" "OU SQL:"
            $chkAdPromoteDc.Text  = & $WStr "WizardChkAdPromoteDc" "Promote to Domain Controller (WORKGROUP)" "Promuj na Kontroler Domeny (WORKGROUP)"
            $lblAdSafePass.Text   = & $WStr "WizardLblAdDsrmPass" "DSRM Pass:" "Has$([char]0x0142)o DSRM:"
            $chkAdRelaxPwd.Text   = & $WStr "WizardChkAdRelaxPwd" "Lab DC: allow relaxing local domain password policy (short lab passwords)" "Lab DC: poluzuj polityk$([char]0x0119) hase$([char]0x0142) lokalnego DC (kr$([char]0x00F3)tkie has$([char]0x0142)a w labie)"
            $lblSqlEngine.Text    = & $WStr "WizardLblSqlEngine" "SQL Engine:" "SQL Engine:"
            $lblSqlAgent.Text     = & $WStr "WizardLblSqlAgent" "SQL Agent:" "SQL Agent:"
            $chkSqlUseGmsa.Text   = & $WStr "WizardChkSqlGmsa" "Use SQL gMSA (auto-rotated '$')" "U$([char]0x017C)yj gMSA dla SQL (sufiks '$')"
            $lblSqlAuthMode.Text  = & $WStr "WizardLblSqlAuth" "SQL Auth:" "SQL Auth:"
            $btnAdVerify.Text     = & $escMn (& $WStr "WizardBtnAdVerify" "Verify AD, Accounts & SPNs" "Weryfikuj AD, Konta i SPN")
            $btnAdProvision.Text  = & $escMn (& $WStr "WizardBtnAdProvisionGui" "Prepare AD, Accounts & SPNs (GUI)..." "Przygotuj AD, Konta i SPN (GUI)...")
        }
        $svcSecNum = if ($InstallMode -eq "3") { "5." } else { "4." }
        $waSecNum  = if ($InstallMode -eq "3") { "6." } else { "5." }
        $rawSvcHdr = & $WStr "WizardFarmGrpSvcAppsUnified" "4. Service Applications (Clean SQL DB names - zero GUIDs)" "4. Aplikacje us$([char]0x0142)ug (czyste nazwy baz SQL bez GUID)"
        $grpSvcApps.Text       = ($rawSvcHdr -replace '^\s*\d+\.\s*', "$svcSecNum ")
        $lblSvcAppPool.Text    = & $WStr "WizardFarmLblSvcPoolShort" "Service App Pool:" "Pula aplikacji us$([char]0x0142)ug:"
        $chkSkipDistCache.Text = & $WStr "WizardChkSkipDistCacheShort" "Skip Distributed Cache host" "Pomi$([char]0x0144) hosta Distributed Cache"
        $btnAdvFarmOpts.Text   = & $WStr "WizardBtnExtraFarmOpts" "Extra Options (DC / ULS / Apps)..." "Opcje dodatkowe (DC / ULS / Apps)..."
        $tipSkipDcInline = & $WStr "WizardTipSkipDistCacheInline" "Passes -skipregisterasdistributedcachehost to psconfig.exe -cmd configdb so this server is NOT registered as an AppFabric Distributed Cache host. Recommended when joining a dedicated Search or Application server." "Przekazuje -skipregisterasdistributedcachehost do psconfig.exe -cmd configdb, dzi$([char]0x0119)ki czemu ten serwer NIE zostanie zarejestrowany jako host AppFabric Distributed Cache. Zalecane przy do$([char]0x0142)$([char]0x0105)czaniu dedykowanego serwera Search lub Application."
        $tipAdvOptsBtn   = & $WStr "WizardTipExtraFarmOptsBtn" "Open additional PSConfig & Stage-2 options: -skipregisterasdistributedcachehost, Distributed Cache RAM (MB), ULS/Usage disk limits, Search Crawl schedule, and SharePoint App Domain." "Otw$([char]0x00F3)rz opcje dodatkowe PSConfig i Stage-2: -skipregisterasdistributedcachehost, pami$([char]0x0119)$([char]0x0107) Distributed Cache (MB), limity dyskowe ULS/Usage, harmonogram Search Crawl oraz App Domain."
        $toolTip.SetToolTip($chkSkipDistCache, $tipSkipDcInline)
        $toolTip.SetToolTip($btnAdvFarmOpts,   $tipAdvOptsBtn)
        if ($UpdateExtraOptsSummary) { & $UpdateExtraOptsSummary }
        $rawWaHdr = & $WStr "WizardFarmGrpWebAppUnified" "5. First Web Application & Root Site Collection" "5. Pierwsza Aplikacja Webowa i Kolekcja Witryn"
        $grpWebApp.Text        = & $escMn ($rawWaHdr -replace '^\s*\d+\.\s*', "$waSecNum ")
        $chkCreateWebApp.Text  = & $WStr "WizardFarmChkCreateWa" "Create first Web Application and Root Site Collection (idempotent)" "Utw$([char]0x00F3)rz pierwsz$([char]0x0105) aplikacj$([char]0x0119) Web i g$([char]0x0142)$([char]0x00F3)wn$([char]0x0105) kolekcj$([char]0x0119) witryn"
        $lblWaName.Text        = & $WStr "WizardFarmLblWaNameShort" "Web App Name:" "Nazwa Web App:"
        $lblWaPort.Text        = & $WStr "WizardFarmLblWaPort" "Port:" "Port:"
        $lblWaHost.Text        = & $WStr "WizardFarmLblWaHostShort" "Host Header:" "Host Header:"
        $lblWaAuth.Text        = & $WStr "WizardFarmLblWaAuthShort" "Auth:" "Auth:"
        $lblWaDb.Text          = & $WStr "WizardFarmLblWaDbShort" "Content DB:" "Baza zawarto$([char]0x015B)ci:"
        $lblSiteTitle.Text     = & $WStr "WizardFarmLblSiteTitleShort" "Title:" "Tytu$([char]0x0142):"
        $lblSiteAdmin1.Text    = & $WStr "WizardFarmLblAdmin1Short" "Primary Admin:" "G$([char]0x0142)$([char]0x00F3)wny admin:"
        $lblSiteAdmin2.Text    = & $WStr "WizardFarmLblAdmin2Short" "2nd:" "Drugi:"
        $lblSiteTpl.Text       = & $WStr "WizardFarmLblTplShort" "Template:" "Szablon:"
        $lblSiteLang.Text      = & $WStr "WizardFarmLblLang" "Lang:" "J$([char]0x0119)zyk:"
        $lblWaNote.Text        = & $WStr "WizardFarmWaNote" "Note: Replaces the browser-based SharePoint Farm Configuration Wizard without creating GUID-suffixed SQL databases. For HTTPS (SSL), bind a valid TLS certificate in IIS after creation." "Uwaga: Zast$([char]0x0119)puje przegl$([char]0x0105)darkowy Farm Configuration Wizard i tworzy czyste nazwy baz SQL bez GUID. Dla HTTPS (SSL) przypisz certyfikat TLS w IIS po utworzeniu."
        $chkRunFarmAfterPsConfig.Text = if ($InstallMode -eq "3") {
            & $WStr "WizardFarmChkAutoRunUnifiedAd" "Run services & site provisioning (sections 3, 5-6) automatically right after PSConfig" "Uruchom automatycznie us$([char]0x0142)ugi i witryn$([char]0x0119) (sekcje 3, 5-6) zaraz po zako$([char]0x0144)czeniu PSConfig"
        } else {
            & $WStr "WizardFarmChkAutoRunUnified" "Run services & site provisioning (sections 3-5) automatically right after PSConfig" "Uruchom automatycznie us$([char]0x0142)ugi i witryn$([char]0x0119) (sekcje 3-5) zaraz po zako$([char]0x0144)czeniu PSConfig"
        }
        $btnPreviewFarmPs.Text = & $WStr "WizardFarmBtnPreview" "Preview PS Script" "Podgl$([char]0x0105)d skryptu PS"
        $btnRunFarmCfgNow.Text = & $WStr "WizardFarmBtnRunNow" "Run Farm Config Now (PowerShell)" "Wykonaj konfiguracj$([char]0x0119) farmy teraz"

        # Tab 3 (Repair, CU Upgrade & Cleanup)
        $grpCuStatus.Text         = & $escMn (& $WStr "WizardMaintGrpCu" "1. Farm Build, CU/PU Patch Status & Database Upgrade" "1. Stan farmy, poprawek CU/PU i aktualizacja baz danych")
        if ([string]::IsNullOrWhiteSpace($lblMaintSummary.Text)) {
            $lblMaintSummary.Text = & $WStr "WizardMaintIdle" "Click 'Scan Farm & DBs' to check Get-SPProduct -Local, NeedsUpgrade databases, and SharePoint Windows services." "Kliknij 'Skanuj stan farmy i baz', aby sprawdzi$([char]0x0107) Get-SPProduct -Local, bazy wymagaj$([char]0x0105)ce upgrade i us$([char]0x0142)ugi Windows."
        }
        $btnScanFarm.Text         = & $WStr "WizardMaintBtnScanFarm" "Scan Farm & Databases" "Skanuj stan farmy i baz"
        $btnRunCuUpgrade.Text     = & $WStr "WizardMaintBtnCuUpg" "Run CU/PU Upgrade (PSConfig B2B + DB)" "Uruchom Upgrade po CU/PU (PSConfig B2B + DB)"
        $chkUpgradeContentDbs.Text = & $WStr "WizardMaintChkContentUpg" "Include Upgrade-SPContentDatabase" "Uwzgl$([char]0x0119)dnij Upgrade-SPContentDatabase"
        $grpSqlOrphans.Text       = & $WStr "WizardMaintGrpSql" "2. Orphaned SQL Databases Cleanup (After Failed PSConfig)" "2. Czyszczenie osieroconych baz SQL (po nieudanym PSConfig)"
        $btnScanSqlDbs.Text       = & $WStr "WizardMaintBtnScanSql" "Scan SQL Server" "Skanuj SQL Server"
        $btnSelectOrphans.Text    = & $WStr "WizardMaintBtnSelOrph" "Select Orphaned DBs" "Zaznacz osierocone"
        $btnDropSqlDbs.Text       = & $WStr "WizardMaintBtnDropSql" "Drop Selected SQL Databases..." "Usu$([char]0x0144) zaznaczone bazy SQL..."
        $grpTools.Text            = & $escMn (& $WStr "WizardMaintGrpTools" "3. 1-Click SharePoint Maintenance & Recovery Tools" "3. Narz$([char]0x0119)dzia naprawcze i utrzymaniowe 1-klik")
        $btnToolClearCache.Text   = & $WStr "WizardMaintBtnCache" "Clear Config Cache (cache.ini)" "Wyczy$([char]0x015B)$([char]0x0107) Config Cache (cache.ini)"
        $btnToolRepairDc.Text     = & $WStr "WizardMaintBtnDc" "Repair Distributed Cache (AppFabric)" "Napraw Distributed Cache (AppFabric)"
        $btnToolRepairSvc.Text    = & $WStr "WizardMaintBtnSvc" "Repair Services & Proxies" "Napraw us$([char]0x0142)ugi i Proxy"
        $btnToolResetDone.Text    = & $WStr "WizardMaintBtnResetDone" "Reset psconfig.done marker" "Resetuj znacznik psconfig.done"
        $btnToolDisconnect.Text   = & $WStr "WizardMaintBtnDisconnect" "Disconnect from Farm (-disconnect)" "Od$([char]0x0142)$([char]0x0105)cz od farmy (-disconnect)"
        if ($btnToolDeployWsp) {
            $btnToolDeployWsp.Text = & $WStr "WizardMaintBtnDeployWsp" "Deploy CA Extensions (.wsp)" "Wdr$([char]0x00F3)$([char]0x017C) rozszerzenia CA (.wsp)"
            $toolTip.SetToolTip($btnToolDeployWsp, (& $WStr "WizardTipMaintDeployWsp" "Compile and deploy SPAdminExtensions.wsp (HNSC Site + Content DB wizard and Foundation Service App creation forms) to Central Administration." "Kompiluje i wdra$([char]0x017C)a SPAdminExtensions.wsp (kreator witryn HNSC + nowa baza Content oraz tworzenie us$([char]0x0142)ug Foundation w Centralnej Administracji)."))
        }
        $lblToolsNote.Text        = & $WStr "WizardMaintToolsNote" "All maintenance actions stream live output to Tab 2 ('Execution & PSCDiagnostics')." "Wszystkie narz$([char]0x0119)dzia wy$([char]0x015B)wietlaj$([char]0x0105) log na $([char]0x017C)ywo w zak$([char]0x0142)adce 2 ('Wykonanie i Analiza Log$([char]0x00F3)w')."

        # Footer
        $chkRunInWizard.Text = & $WStr "WizardChkRunInWiz" "Execute live in this window" "Wykonaj na $([char]0x017C)ywo w tym oknie"
        $btnCancel.Text = & $WStr "WizardBtnCancel" "Cancel" "Anuluj"
        if ($script:WizardExecutedLiveSuccess) {
            $btnRunCli.Text = & $WStr "WizardBtnFinishClose" "Finish & Continue" "Zako$([char]0x0144)cz i kontynuuj"
        } elseif ($PreConfigMode) {
            $btnRunCli.Text = & $WStr "WizardBtnSavePreConfig" "Save & Validate Configuration" "Zapisz i zatwierd$([char]0x017A) konfiguracj$([char]0x0119)"
        } elseif ($InstallMode -ne "2") {
            $btnRunCli.Text   = & $WStr "WizardBtnRunCliFarm" "Next (Run PSConfig)" "Dalej (Uruchom PSConfig)"
            $btnLaunchUi.Text = & $WStr "WizardBtnLaunchUiFarm" "GUI Wizard (psconfigui.exe)" "Kreator graficzny (psconfigui.exe)"
        } else {
            $btnRunCli.Text   = & $WStr "WizardBtnRunCliStandalone" "Configure Automatically (PSConfig CLI)" "Konfiguruj automatycznie (PSConfig CLI)"
            $btnLaunchUi.Text = & $WStr "WizardBtnLaunchUiStandalone" "Launch GUI Wizard (psconfigui.exe)" "Uruchom Kreator GUI (psconfigui.exe)"
        }

        if (-not [string]::IsNullOrWhiteSpace($script:SanitizedPathWarning)) {
            $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9)
            $lblDiagStatus.Text = & $WStr "WizardWarnPathSanitized" "[WARN] Detected and cleared a folder path previously stored in a password field. Please verify passwords." "[UWAGA] Wykryto i wyczyszczono $([char]0x015B)cie$([char]0x017C)k$([char]0x0119) folderu w polu has$([char]0x0142)a. Zweryfikuj has$([char]0x0142)a."
        } elseif ([string]::IsNullOrWhiteSpace($lblDiagStatus.Text)) {
            $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
            $lblDiagStatus.Text = & $WStr "WizardReadyHint" "Click 'Pre-Flight Check' to verify SQL Server, account credentials, and CA port before running PSConfig." "Kliknij 'Testuj SQL...', aby zweryfikowa$([char]0x0107) SQL Server, konto i port CA przed uruchomieniem PSConfig."
        }

        $toolTip.SetToolTip($btnCliConfig, (& $WStr "WizardTipCliconfg" "Open SQL Client Network Utility (cliconfg.exe). Right-click for 32-bit/64-bit." "Otw$([char]0x00F3)rz cliconfg.exe (aliasy SQL). PPM wybiera 64-bit / 32-bit."))
        $toolTip.SetToolTip($btnTestPreflight, (& $WStr "WizardTipPreflight" "Open full SQL Diagnostics (engine, roles, existing DBs with owners & detected farm accounts, AD account logon, and CA port)." "Otw$([char]0x00F3)rz pe$([char]0x0142)n$([char]0x0105) diagnostyk$([char]0x0119) SQL (parametry, role, istniej$([char]0x0105)ce bazy z w$([char]0x0142)a$([char]0x015B)cicielami i kontami farmy, logowanie AD i port CA)."))
        $tipSinglePass   = & $WStr "WizardTipSinglePass" "Check to enter ONE shared password for ALL SharePoint accounts (Farm, Setup/Installer, AppPool, Services, Search, Crawler). Unchecked by default so every account has its own individual password." "Zaznacz, aby wpisa$([char]0x0107) JEDNO wsp$([char]0x00F3)lne has$([char]0x0142)o dla WSZYSTKICH kont SharePoint (Farma, Instalator, AppPool, Services, Search, Crawler). Domy$([char]0x015B)lnie odznaczone — ka$([char]0x017C)de konto ma indywidualne has$([char]0x0142)o."
        $tipCommonPassBox = & $WStr "WizardTipCommonPassBox" "Shared password applied to ALL 6 SharePoint accounts (including Farm Account) when 'One common password for ALL accounts' is checked." "Wsp$([char]0x00F3)lne has$([char]0x0142)o dla WSZYSTKICH 6 kont SharePoint (w tym konta farmy), aktywne po zaznaczeniu opcji 'Jedno has$([char]0x0142)o dla WSZYSTKICH kont'."
        $tipMaInstallReadOnly = & $WStr "WizardTipMaInstallReadOnly" "Currently signed-in Windows account running Setup / PSConfig (read-only in Complete Farm and Stand-alone modes; SharePoint uses the active Windows session directly)." "Aktualnie u$([char]0x017C)ywane konto Windows uruchamiaj$([char]0x0105)ce instalator / PSConfig (tylko do odczytu w Trybie 1 i 2 — SharePoint korzysta bezpo$([char]0x015B)rednio z bie$([char]0x017C)$([char]0x0105)cej sesji Windows)."
        $tipPassInstall  = if ($InstallMode -eq "3") {
            & $WStr "WizardTipPassInstall" "Individual AD password for Setup / Installer account (uncheck 'One common password' to edit separately)." "Indywidualne has$([char]0x0142)o AD konta instalacyjnego (odznacz 'Jedno has$([char]0x0142)o...', aby edytowa$([char]0x0107) osobno)."
        } else {
            & $WStr "WizardTipPassInstallNotReq" "Password is not required for the Setup / Installer account in Complete Farm (Mode 1) or Stand-alone (Mode 2) — PSConfig and SQL use the current signed-in Windows session." "Has$([char]0x0142)o konta instalacyjnego nie jest wymagane w Trybie 1 (Pe$([char]0x0142)na farma) ani Trybie 2 (Autonomiczny) — PSConfig i SQL korzystaj$([char]0x0105) z bie$([char]0x017C)$([char]0x0105)cej sesji Windows."
        }
        $tipPassAppPool  = & $WStr "WizardTipPassAppPool" "Individual AD password for Web AppPool account (uncheck 'One common password' to edit separately)." "Indywidualne has$([char]0x0142)o AD konta Web AppPool (odznacz 'Jedno has$([char]0x0142)o...', aby edytowa$([char]0x0107) osobno)."
        $tipPassServices = & $WStr "WizardTipPassSvc" "Individual AD password for Service Applications account (uncheck 'One common password' to edit separately)." "Indywidualne has$([char]0x0142)o AD konta aplikacji us$([char]0x0142)ug (odznacz 'Jedno has$([char]0x0142)o...', aby edytowa$([char]0x0107) osobno)."
        $tipPassSearch   = & $WStr "WizardTipPassSearch" "Individual AD password for Search Service account (uncheck 'One common password' to edit separately)." "Indywidualne has$([char]0x0142)o AD konta us$([char]0x0142)ugi Search (odznacz 'Jedno has$([char]0x0142)o...', aby edytowa$([char]0x0107) osobno)."
        $tipPassCrawl    = & $WStr "WizardTipPassCrawl" "Individual AD password for Search Crawler / Default Content Access account (uncheck 'One common password' to edit separately)." "Indywidualne has$([char]0x0142)o AD konta Crawler / Content Access (odznacz 'Jedno has$([char]0x0142)o...', aby edytowa$([char]0x0107) osobno)."
        $tipPassFarmInd  = & $WStr "WizardTipPassFarmInd" "Individual AD password for the SharePoint Farm Account (disabled when 'One common password for ALL accounts' is checked)." "Indywidualne has$([char]0x0142)o AD konta farmy SharePoint (wyszarzone, gdy zaznaczono 'Jedno has$([char]0x0142)o dla WSZYSTKICH kont')."
        $toolTip.SetToolTip($chkSinglePassword, $tipSinglePass)
        $toolTip.SetToolTip($txtCommonPass,     $tipCommonPassBox)
        $toolTip.SetToolTip($lblPassInstall,    $tipPassInstall)
        $toolTip.SetToolTip($txtPassInstall,    $tipPassInstall)
        $toolTip.SetToolTip($lblPassAppPool,    $tipPassAppPool)
        $toolTip.SetToolTip($txtPassAppPool,    $tipPassAppPool)
        $toolTip.SetToolTip($lblPassServices,   $tipPassServices)
        $toolTip.SetToolTip($txtPassServices,   $tipPassServices)
        $toolTip.SetToolTip($lblPassSearch,     $tipPassSearch)
        $toolTip.SetToolTip($txtPassSearch,     $tipPassSearch)
        $toolTip.SetToolTip($lblPassCrawl,      $tipPassCrawl)
        $toolTip.SetToolTip($txtPassCrawl,      $tipPassCrawl)
        $toolTip.SetToolTip($lblWaNote,         $lblWaNote.Text)
        $toolTip.SetToolTip($lblDbPrefixHint,   $lblDbPrefixHint.Text)
        $script:MaDisabledTipMap = @{
            $txtMaInstall    = $tipMaInstallReadOnly
            $txtCommonPass   = $tipCommonPassBox
            $txtPass         = $tipPassFarmInd
            $txtPassInstall  = $tipPassInstall
            $txtPassAppPool  = $tipPassAppPool
            $txtPassServices = $tipPassServices
            $txtPassSearch   = $tipPassSearch
            $txtPassCrawl    = $tipPassCrawl
        }
        if (Get-Command Register-SPToolTipReArm -ErrorAction SilentlyContinue) {
            Register-SPToolTipReArm -ToolTip $toolTip -Control $btnCliConfig
            Register-SPToolTipReArm -ToolTip $toolTip -Control $btnTestPreflight
            Register-SPToolTipReArm -ToolTip $toolTip -Control $chkSkipDistCache
            Register-SPToolTipReArm -ToolTip $toolTip -Control $btnAdvFarmOpts
            Register-SPToolTipReArm -ToolTip $toolTip -Control $lblSvcAppsNote
            foreach ($ttMaC in @($chkSinglePassword, $txtCommonPass, $lblPassInstall, $txtPassInstall, $lblPassAppPool, $txtPassAppPool, $lblPassServices, $txtPassServices, $lblPassSearch, $txtPassSearch, $lblPassCrawl, $txtPassCrawl)) {
                Register-SPToolTipReArm -ToolTip $toolTip -Control $ttMaC
            }
        }

        if (Get-Command Set-SPFieldToolTip -ErrorAction SilentlyContinue) {
            # Header & Footer
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($btnLangSwitch)                     -Key "UiLanguage"              -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkRunInWizard)                    -Key "WizardRunLive"           -Language $Lang

            # Tab 1: Farm Config (PSConfig 1:1)
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($rbNewFarm)                         -Key "WizardOpNewFarm"         -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($rbJoinFarm)                        -Key "WizardOpJoinFarm"        -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($rbUpgradeFarm)                     -Key "WizardOpUpgradeFarm"     -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($rbDisconnectFarm)                  -Key "WizardOpDisconnectFarm"  -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtServer, $lblServer)             -Key "SqlServerAddress"        -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtDb, $lblDb)                     -Key "WizardConfigDb"          -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtAdminDb, $lblAdminDb)           -Key "WizardAdminDb"           -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtUser, $lblUser)                 -Key "FarmAccount"             -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtPass, $lblPass)                 -Key "FarmAccountPassword"     -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtPassphrase, $lblPassphrase)     -Key "FarmPassphrase"          -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtPassphraseConfirm, $lblPassphraseConfirm) -Key "FarmPassphraseConfirm" -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkShowPass)                       -Key "ShowPasswords"           -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($cmbServerRole, $lblServerRole)     -Key "WizardServerRole"        -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkHostCa)                         -Key "WizardHostCa"            -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($cmbAuth, $lblAuth)                 -Key "WizardCaAuth"            -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtPort, $lblPort)                 -Key "CentralAdminPort"        -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtData, $lblData)                 -Key "DataLocation"            -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkSkipHelp)                       -Key "WizardSkipHelp"          -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkSaveJson)                       -Key "WizardSaveJson"          -Language $Lang

            # Tab 1: Accounts, AD/OU/SQL & Services
            if ($txtMaInstall) { Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtMaInstall, $lblMaInstall) -Key "AccInstall" -Language $Lang }
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkRegAppPool, $txtMaAppPool)      -Key "AccAppPool"              -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkRegServices, $txtMaServices)    -Key "AccServices"             -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkRegSearch, $txtMaSearch)        -Key "AccSearch"               -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($lblMaCrawl, $txtMaCrawl)           -Key "AccCrawl"                -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkRegFarm)                        -Key "WizardRegFarmMa"         -Language $Lang
            if ($grpAdSql) {
                Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtAdDomFqdn, $lblAdDomFqdn)       -Key "AdDomainFqdn"            -Language $Lang
                Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtAdDomNetBios, $lblAdDomNetBios) -Key "AdDomainNetBios"         -Language $Lang
                Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtAdSpOu, $lblAdSpOu)             -Key "SharePointAdOu"          -Language $Lang
                Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtAdSqlOu, $lblAdSqlOu)           -Key "SqlAdOu"                 -Language $Lang
                Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkAdPromoteDc)                    -Key "AdPromoteDc"             -Language $Lang
                Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtAdSafePass, $lblAdSafePass)     -Key "AdDsrmPassword"          -Language $Lang
                Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkAdRelaxPwd)                     -Key "AccKerbChkRelaxPwd"      -Language $Lang
                Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtSqlEngine, $lblSqlEngine)       -Key "AccSqlEngine"            -Language $Lang
                Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtSqlAgent, $lblSqlAgent)         -Key "AccSqlAgent"             -Language $Lang
                Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkSqlUseGmsa)                     -Key "UseSqlGmsa"              -Language $Lang
                Set-SPFieldToolTip -ToolTip $toolTip -Controls @($cmbSqlAuthMode, $lblSqlAuthMode)   -Key "SqlAuthMode"             -Language $Lang
                Set-SPFieldToolTip -ToolTip $toolTip -Controls @($btnAdVerify)                       -Key "AccKerbBtnVerify"        -Language $Lang
                $tipAdProvGui = & $WStr "WizardTipAdProvisionGui" "Opens the dedicated AD / Kerberos / NTLM provisioning GUI (Initialize-SPF2013KerberosAD.ps1) pre-filled with current OUs, accounts, prefix, auth mode, and SQL settings. Supports OU picker, -WhatIf simulation, manual PS command export, live AD execution, and read-only SPN audit." "Otwiera dedykowane okno GUI konfiguracji AD / Kerberos / NTLM (Initialize-SPF2013KerberosAD.ps1) wst$([char]0x0119)pnie wype$([char]0x0142)nione bie$([char]0x017C)$([char]0x0105)cymi OU, kontami, prefiksem, trybem NTLM/Kerberos i ustawieniami SQL. Udost$([char]0x0119)pnia wyb$([char]0x00F3)r OU, symulacj$([char]0x0119) -WhatIf, eksport r$([char]0x0119)cznych polece$([char]0x0144) PowerShell, wykonanie w AD oraz audyt SPN."
                $toolTip.SetToolTip($btnAdProvision, $tipAdProvGui)
                if (Get-Command Register-SPToolTipReArm -ErrorAction SilentlyContinue) { Register-SPToolTipReArm -ToolTip $toolTip -Control $btnAdProvision }
            }
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtDbPrefix, $lblDbPrefix)         -Key "WizardDbPrefix"          -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtSvcAppPool, $lblSvcAppPool)     -Key "WizardSvcAppPool"        -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkSvcState)                       -Key "SvcState"                -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkSvcUsage)                       -Key "SvcUsage"                -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkSvcMeta)                        -Key "SvcMetadata"             -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkSvcSecure)                      -Key "SvcSecureStore"          -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkSvcBdc)                         -Key "SvcBdc"                  -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkSvcUps)                         -Key "SvcUps"                  -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkSvcAppMgmt)                     -Key "SvcAppMgmt"              -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkSvcSearch)                      -Key "SvcSearch"               -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkCreateWebApp)                   -Key "WizardCreateWebApp"      -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtWaName, $lblWaName)             -Key "WizardWaName"            -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtWaPort, $lblWaPort)             -Key "WizardWaPort"            -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkWaHttps)                        -Key "WizardWaHttps"           -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtWaHost, $lblWaHost)             -Key "WizardWaHost"            -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($cmbWaAuth, $lblWaAuth)             -Key "WizardWaAuth"            -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtWaDb, $lblWaDb)                 -Key "WizardWaDb"              -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtSiteTitle, $lblSiteTitle)       -Key "WizardSiteTitle"         -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtSiteAdmin1, $lblSiteAdmin1)     -Key "WizardSiteAdmin1"        -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($txtSiteAdmin2, $lblSiteAdmin2)     -Key "WizardSiteAdmin2"        -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($cmbSiteTpl, $lblSiteTpl)           -Key "WizardSiteTemplate"      -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($cmbSiteLang, $lblSiteLang)         -Key "WizardSiteLang"          -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkRunFarmAfterPsConfig)           -Key "WizardAutoRunStage2"     -Language $Lang

            # Tab 4: Repair, CU Upgrade & Cleanup
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkUpgradeContentDbs)              -Key "WizardUpgradeContentDbs" -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($lvSqlDbs)                          -Key "WizardOrphanSqlList"     -Language $Lang
        }
        & $SyncControlStates
    }

    $langCatalog = if (Get-Command Get-SPLanguagesCatalog -ErrorAction SilentlyContinue) { Get-SPLanguagesCatalog } else { $null }
    if ($langCatalog -and $langCatalog.SortedLanguages) {
        foreach ($lo in $langCatalog.SortedLanguages) {
            $mi = New-Object System.Windows.Forms.ToolStripMenuItem
            $mi.Text = "$($lo.nativeName) - $($lo.nameEn) [$($lo.culture)]"
            $mi.Tag = $lo.culture
            $mi.Checked = ($lo.culture -ieq $script:CurrentWizardLang)
            $mi.Add_Click({
                param($srcObj, $e)
                $chosenCult = [string]$srcObj.Tag
                if ($chosenCult) {
                    & $UpdateWizardLanguage $chosenCult
                    if (Get-Command Set-SPConsoleLanguage -ErrorAction SilentlyContinue) { Set-SPConsoleLanguage -Language $chosenCult | Out-Null }
                    try {
                        if (Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue) { Save-SPInstallerSettings -StateDir $stateDir -Updates @{ UiLanguage = $chosenCult } }
                        else {
                            if (-not (Test-Path $stateDir)) { New-Item -ItemType Directory -Path $stateDir -Force -ErrorAction SilentlyContinue | Out-Null }
                            $chosenCult | Out-File -FilePath (Join-Path $stateDir "install_language.txt") -Encoding UTF8 -Force -ErrorAction SilentlyContinue
                        }
                    } catch {}
                }
            })
            [void]$cmsLangs.Items.Add($mi)
        }
    }
    $btnLangSwitch.add_Click({ $cmsLangs.Show($btnLangSwitch, (New-Object System.Drawing.Point(0, $btnLangSwitch.Height))) })

    & $UpdateWizardLanguage $script:CurrentWizardLang

    # Auto-restore previously saved configuration profile (sp_farm_config.json) when matching the current install mode
    $autoFarmCfgFile = if (-not [string]::IsNullOrWhiteSpace($SaveConfigPath)) { $SaveConfigPath } else { Join-Path $stateDir "sp_farm_config.json" }
    if ((Test-Path -LiteralPath $autoFarmCfgFile) -and (-not $isExistingFarm)) {
        try {
            $autoLoadedCfg = Get-Content -LiteralPath $autoFarmCfgFile -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($autoLoadedCfg -and ($autoLoadedCfg.PSObject.Properties['InstallMode']) -and ([string]$autoLoadedCfg.InstallMode -eq $InstallMode)) {
                & $ApplyLoadedProfileObject $autoLoadedCfg (Split-Path -Leaf $autoFarmCfgFile)
            }
        } catch { $null = $_ }
    }
    if ($PreConfigMode) {
        $btnRunCli.Location = New-Object System.Drawing.Point(14, 9)
        $btnRunCli.Size = New-Object System.Drawing.Size(($initW - 132), 36)
    }

    foreach ($tpRes in @($tabConfig, $tabExec, $tabMaint)) {
        $tpRes.ResumeLayout($false)
    }
    $tabMain.ResumeLayout($false)
    $form.ResumeLayout($true)
    & $LayoutTab1Columns
    & $LayoutTab2
    $tabMain.add_SelectedIndexChanged({
        & $LayoutTab1Columns
        & $LayoutTab2
    })

    $form.CancelButton = $btnCancel
    $form.Add_Shown({
        & $LayoutTab1Columns
        & $LayoutTab2
        try { $form.TopMost = $true; $form.Activate(); $form.BringToFront(); $form.TopMost = $false } catch {}
    })
    $form.Add_FormClosing({
        param($srcFrm, $closeEvt)
        if ($script:WizardIsBusy) {
            $warnMsg = & $WStr "WizardWarnBusyClose" "A SharePoint farm configuration or PSConfig operation is currently running. Wait for completion or stop it before closing the window." "Operacja konfiguracji farmy SharePoint lub PSConfig jest w toku. Poczekaj na zako$([char]0x0144)czenie lub zatrzymaj operacj$([char]0x0119) przed zamkni$([char]0x0119)ciem okna."
            $warnTtl = & $WStr "WizardWarnBusyCloseTitle" "Operation in Progress" "Operacja w toku"
            [System.Windows.Forms.MessageBox]::Show(
                $srcFrm,
                $warnMsg,
                $warnTtl,
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            $closeEvt.Cancel = $true
        }
    })

    $configResult = $null
    try {
        $dlgRes = $form.ShowDialog()
        $finalAction = if ($script:WizardExecutedLiveSuccess) { "AlreadyExecuted" }
        elseif ($script:WizardActionTag -eq "PreConfigSaved") { "PreConfigSaved" }
        elseif ($dlgRes -eq [System.Windows.Forms.DialogResult]::OK) { "RunCliConfig" }
        elseif ($dlgRes -eq [System.Windows.Forms.DialogResult]::Yes) { "LaunchGuiWizard" }
        elseif ($script:WizardActionTag -ne "Cancel") { $script:WizardActionTag }
        else { "Cancel" }
        $configResult = & $BuildCurrentConfigHashtable $finalAction
    } finally {
        # Collect and dispose all custom GDI Font instances created across the wizard control tree
        $fontsToDispose = New-Object 'System.Collections.Generic.HashSet[System.Drawing.Font]'
        $sysFonts = @([System.Windows.Forms.Control]::DefaultFont, [System.Drawing.SystemFonts]::DefaultFont, [System.Drawing.SystemFonts]::MessageBoxFont, [System.Drawing.SystemFonts]::DialogFont, [System.Drawing.SystemFonts]::StatusFont)
        $walkQ = New-Object 'System.Collections.Generic.Queue[object]'
        $walkQ.Enqueue($form)
        while ($walkQ.Count -gt 0) {
            $ctrlNode = $walkQ.Dequeue()
            if ($null -eq $ctrlNode) { continue }
            try {
                if ($ctrlNode.Font -and ($sysFonts -notcontains $ctrlNode.Font)) {
                    [void]$fontsToDispose.Add($ctrlNode.Font)
                }
            } catch { $null = $_ }
            if ($ctrlNode -is [System.Windows.Forms.TabControl]) {
                foreach ($tpNode in $ctrlNode.TabPages) { $walkQ.Enqueue($tpNode) }
            }
            if ($ctrlNode -is [System.Windows.Forms.Control]) {
                foreach ($chNode in $ctrlNode.Controls) { $walkQ.Enqueue($chNode) }
            }
        }
        foreach ($extraDisp in @($toolTip, $ttWiz, $cmsLangs, $form)) {
            if ($extraDisp) { try { $extraDisp.Dispose() } catch { $null = $_ } }
        }
        foreach ($fDisp in $fontsToDispose) {
            try { $fDisp.Dispose() } catch { $null = $_ }
        }
    }

    if ($configResult.Action -in @("LaunchGuiWizard", "RunCliConfig", "AlreadyExecuted", "PreConfigSaved")) {
        if ($InstallMode -ne "2" -and $configResult.FarmOperation -in @("Create", "Connect")) {
            Set-SqlAliasRegistry -AliasName $configResult.Server -TargetServer $configResult.TargetServer
        }
        if (-not [string]::IsNullOrWhiteSpace($configResult.SaveConfigPath)) {
            Save-SPWizardConfigJson -ConfigResult $configResult -Path $configResult.SaveConfigPath
        }
    }

    return $configResult
}
catch {
    try {
        [System.Windows.Forms.MessageBox]::Show(
            "An error occurred while initializing the SharePoint Configuration Wizard:`n$($_.Exception.Message)",
            "GUI Error",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        ) | Out-Null
    } catch {
        Write-Warning "SharePoint Configuration Wizard GUI Error: $($_.Exception.Message)"
    }
    return @{ Action = "Cancel"; Error = $_.Exception.Message }
}
