<#
.SYNOPSIS
    Graphical (WinForms) and console (CLI) SharePoint Farm Configuration Wizard
    (1:1 psconfigui.exe parity + Live Execution & PSCDiagnostics Analyzer + Stage-2 Farm Config + CU Upgrade & Repair).

.DESCRIPTION
    4-tab interactive configuration & maintenance suite for SharePoint 2010 / 2013 / 2016 / 2019 / Subscription Edition:
      Tab 1 - Farm Configuration (1:1 psconfigui.exe parity):
        - Existing Farm detection (Upgrade/Repair vs Disconnect), New Farm, Join Existing Farm, Stand-alone
        - MinRole Server Role selection (Hive 16: SP2016/2019/SE), Host Central Admin toggle, custom/random CA port, NTLM/Kerberos
        - Farm Passphrase confirmation + live complexity check + defensive path-in-password sanitization
        - Live Pre-Flight Check (SQL, roles, DB conflicts, AD credentials, CA port), masked CLI preview, JSON profile save/load
      Tab 2 - Live PSConfig Execution & PSCDiagnostics Error Analyzer:
        - Step-by-step live execution of psconfig.exe with progress bar, streaming console output, and Stop button
        - Automatic and on-demand PSCDiagnostics_*.log error analysis with 12+ SharePoint root-cause signatures and remediation tips
      Tab 3 - Stage-2 Farm Configuration Wizard (replaces browser Farm Configuration Wizard):
        - Managed Accounts registration, Service Applications provisioning with clean DB prefix (zero GUID suffixes)
        - First Web Application (HTTP/HTTPS, Host Header, Claims NTLM/Kerberos) & Root Site Collection (Template & LCID)
      Tab 4 - Repair, CU/PU Upgrade & SQL Cleanup:
        - Live Farm/Build/Product/Database status scan & post-CU B2B upgrade pipeline (PSConfig + DB.Upgrade() + Upgrade-SPContentDatabase)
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
    [string]$LogDir = ""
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
        $DefaultServer = "sql-single-server-farm (localhost\SHAREPOINT)"
    }
}

$savedAccCfg = $null
$accCfgFile = Join-Path $stateDir "sp_accounts_config.json"
if (Test-Path -LiteralPath $accCfgFile) {
    try {
        $savedAccCfg = Get-Content -LiteralPath $accCfgFile -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($savedAccCfg) {
            $accHealDirty = $false
            foreach ($apName in @("FarmAccount", "AppPoolAccount", "ServicesAccount", "SearchAccount", "CrawlAccount", "AccountPassword", "SafeModePassword", "FarmPassphrase", "SpAuthMode", "SqlServerInstance")) {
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

$currentWinUser = try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { $DefaultUser }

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
    $DefaultServer = if ($InstallMode -eq "3") { "sql-single-server-farm (localhost\SHAREPOINT)" } else { "localhost\SHAREPOINT" }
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
        [bool]$UseMinRole, [string]$ServerRole, [bool]$SkipHelpCollections, [string]$EditionCode = ""
    )
    if (Get-Command Build-SPPsConfigStepSequence -ErrorAction SilentlyContinue) {
        $seq = Build-SPPsConfigStepSequence -Config @{
            EditionCode         = $EditionCode
            FarmOperation       = $FarmOperation
            InstallMode         = if ($FarmOperation -eq "Standalone") { "2" } else { "1" }
            IsNewFarm           = ($FarmOperation -eq "Create")
            Server              = $ServerAlias
            Database            = $ConfigDb
            AdminContentDb      = $AdminDb
            User                = $User
            Password            = "********"
            Passphrase          = "********"
            AuthMode            = $AuthProvider
            Port                = $Port
            HostCentralAdmin    = $HostCentralAdmin
            ServerRole          = $ServerRole
            SkipHelpCollections = $SkipHelpCollections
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
            User                = $ConfigResult.User
            AuthMode            = $ConfigResult.AuthMode
            Port                = [int]$ConfigResult.Port
            HostCentralAdmin    = [bool]$ConfigResult.HostCentralAdmin
            ServerRole          = $ConfigResult.ServerRole
            DataLocation        = $ConfigResult.DataLocation
            SkipHelpCollections = [bool]$ConfigResult.SkipHelpCollections
        }
        $json = $exportObj | ConvertTo-Json -Depth 4
        [System.IO.File]::WriteAllText($Path, $json, (New-Object System.Text.UTF8Encoding($true)))
    } catch {}
}

if ($InstallMode -ne "2") {
    Set-SqlAliasRegistry -AliasName "sql-single-server-farm" -TargetServer "localhost\SHAREPOINT"
    $existingComp = Get-SqlAliasRegistry -AliasName "sql-complete"
    $initialCompTarget = if (-not [string]::IsNullOrWhiteSpace($DefaultServer)) {
        (Resolve-SqlAliasAndTarget -InputText $DefaultServer -CurrentMode "1").Target
    } elseif (-not [string]::IsNullOrWhiteSpace($existingComp) -and $existingComp -ne "sql-complete") {
        $existingComp
    } else { "localhost\SHAREPOINT" }
    Set-SqlAliasRegistry -AliasName "sql-complete" -TargetServer $initialCompTarget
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
    $initW = [math]::Min(876, [math]::Max(760, $workArea.Width - 40))
    $initH = [math]::Min(748, [math]::Max(560, $workArea.Height - 40))
    $form.ClientSize = New-Object System.Drawing.Size($initW, $initH)
    $form.MinimumSize = New-Object System.Drawing.Size(780, [math]::Min(600, $workArea.Height - 20))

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
    # MAIN 4-TAB CONTAINER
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
    $tabConfig.Text = "1. Farm Config (PSConfig 1:1)"
    $tabConfig.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $tabConfig.AutoScroll = $true
    $tabConfig.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $tabExec = New-Object System.Windows.Forms.TabPage
    $tabExec.SuspendLayout()
    $tabExec.Size = New-Object System.Drawing.Size($tabInitW, $tabInitH)
    $tabExec.Text = "2. Execution & PSCDiagnostics"
    $tabExec.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $tabExec.AutoScroll = $true
    $tabExec.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $tabFarmCfg = New-Object System.Windows.Forms.TabPage
    $tabFarmCfg.SuspendLayout()
    $tabFarmCfg.Size = New-Object System.Drawing.Size($tabInitW, $tabInitH)
    $tabFarmCfg.Text = "3. Farm Services & Site"
    $tabFarmCfg.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $tabFarmCfg.AutoScroll = $true
    $tabFarmCfg.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $tabMaint = New-Object System.Windows.Forms.TabPage
    $tabMaint.SuspendLayout()
    $tabMaint.Size = New-Object System.Drawing.Size($tabInitW, $tabInitH)
    $tabMaint.Text = "4. Repair, CU Upgrade & Cleanup"
    $tabMaint.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)
    $tabMaint.AutoScroll = $true
    $tabMaint.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    $tabMain.TabPages.Add($tabConfig)
    $tabMain.TabPages.Add($tabExec)
    $tabMain.TabPages.Add($tabFarmCfg)
    $tabMain.TabPages.Add($tabMaint)

    $grpW = $tabInitW - 38

    # ==========================================================================
    # TAB 1: FARM CONFIGURATION (1:1 psconfigui.exe PARITY)
    # ==========================================================================
    $grpFarmType = New-Object System.Windows.Forms.GroupBox
    $grpFarmType.Text = "Server Farm Operation Type"
    $grpFarmType.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpFarmType.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpFarmType.Location = New-Object System.Drawing.Point(12, 6)
    $grpFarmType.Size = New-Object System.Drawing.Size($grpW, 84)
    $grpFarmType.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)

    $rbNewFarm = New-Object System.Windows.Forms.RadioButton
    $rbNewFarm.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $rbNewFarm.Location = New-Object System.Drawing.Point(14, 18)
    $rbNewFarm.Size = New-Object System.Drawing.Size(($grpW - 28), 21)
    $rbNewFarm.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $rbNewFarm.Checked = (-not $isExistingFarm)
    $grpFarmType.Controls.Add($rbNewFarm)

    $rbJoinFarm = New-Object System.Windows.Forms.RadioButton
    $rbJoinFarm.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $rbJoinFarm.Location = New-Object System.Drawing.Point(14, 39)
    $rbJoinFarm.Size = New-Object System.Drawing.Size(($grpW - 28), 21)
    $rbJoinFarm.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    if (-not $canJoin) { $rbJoinFarm.Enabled = $false }
    $grpFarmType.Controls.Add($rbJoinFarm)

    $rbUpgradeFarm = New-Object System.Windows.Forms.RadioButton
    $rbUpgradeFarm.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $rbUpgradeFarm.Location = New-Object System.Drawing.Point(14, 18)
    $rbUpgradeFarm.Size = New-Object System.Drawing.Size(($grpW - 28), 21)
    $rbUpgradeFarm.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $rbUpgradeFarm.Visible = $isExistingFarm
    $rbUpgradeFarm.Checked = $isExistingFarm
    $grpFarmType.Controls.Add($rbUpgradeFarm)

    $rbDisconnectFarm = New-Object System.Windows.Forms.RadioButton
    $rbDisconnectFarm.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $rbDisconnectFarm.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $rbDisconnectFarm.Location = New-Object System.Drawing.Point(14, 39)
    $rbDisconnectFarm.Size = New-Object System.Drawing.Size(($grpW - 28), 21)
    $rbDisconnectFarm.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $rbDisconnectFarm.Visible = $isExistingFarm
    $grpFarmType.Controls.Add($rbDisconnectFarm)

    if ($isExistingFarm) { $rbNewFarm.Visible = $false; $rbJoinFarm.Visible = $false }

    $lblFarmStateInfo = New-Object System.Windows.Forms.Label
    $lblFarmStateInfo.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $lblFarmStateInfo.ForeColor = if ($isExistingFarm) { [System.Drawing.Color]::FromArgb(22, 101, 52) } else { [System.Drawing.Color]::FromArgb(71, 85, 105) }
    $lblFarmStateInfo.Location = New-Object System.Drawing.Point(14, 62)
    $lblFarmStateInfo.Size = New-Object System.Drawing.Size(($grpW - 28), 18)
    $lblFarmStateInfo.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpFarmType.Controls.Add($lblFarmStateInfo)
    $tabConfig.Controls.Add($grpFarmType)

    # Group 2: Database Settings
    $grpDb = New-Object System.Windows.Forms.GroupBox
    $grpDb.Text = "Database Settings (SQL Server)"
    $grpDb.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpDb.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpDb.Location = New-Object System.Drawing.Point(12, 94)
    $grpDb.Size = New-Object System.Drawing.Size($grpW, 102)
    $grpDb.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)

    $lblServer = New-Object System.Windows.Forms.Label
    $lblServer.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblServer.Location = New-Object System.Drawing.Point(14, 21)
    $lblServer.Size = New-Object System.Drawing.Size(176, 20)
    $grpDb.Controls.Add($lblServer)

    $txtServer = New-Object System.Windows.Forms.TextBox
    $txtServer.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtServer.Text = Get-FormattedSqlAliasText -Mode $InstallMode -CustomInput $DefaultServer
    $txtServer.Location = New-Object System.Drawing.Point(194, 18)
    $txtServer.Size = New-Object System.Drawing.Size(($grpW - 418), 23)
    $txtServer.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpDb.Controls.Add($txtServer)

    $btnCliConfig = New-Object System.Windows.Forms.Button
    $btnCliConfig.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $btnCliConfig.Text = "cliconfg..."
    $btnCliConfig.Location = New-Object System.Drawing.Point(($grpW - 218), 17)
    $btnCliConfig.Size = New-Object System.Drawing.Size(96, 25)
    $btnCliConfig.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnCliConfig.BackColor = [System.Drawing.Color]::White
    $btnCliConfig.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCliConfig.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnCliConfig.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpDb.Controls.Add($btnCliConfig)

    $btnTestPreflight = New-Object System.Windows.Forms.Button
    $btnTestPreflight.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $btnTestPreflight.Text = "Pre-Flight Check"
    $btnTestPreflight.Location = New-Object System.Drawing.Point(($grpW - 116), 17)
    $btnTestPreflight.Size = New-Object System.Drawing.Size(104, 25)
    $btnTestPreflight.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnTestPreflight.BackColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
    $btnTestPreflight.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnTestPreflight.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnTestPreflight.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(56, 189, 248)
    $btnTestPreflight.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpDb.Controls.Add($btnTestPreflight)

    $LaunchCliconfgWizard = {
        param([string]$Arch = "64")
        $srvVal = $txtServer.Text.Trim()
        if ($InstallMode -ne "2" -and -not [string]::IsNullOrWhiteSpace($srvVal)) {
            $parsed = Resolve-SqlAliasAndTarget -InputText $srvVal -CurrentMode $InstallMode
            Set-SqlAliasRegistry -AliasName $parsed.Alias -TargetServer $parsed.Target
        }
        $p = if ($Arch -eq "32") { "$env:windir\SysWOW64\cliconfg.exe" } else { "$env:windir\System32\cliconfg.exe" }
        if (-not (Test-Path $p)) { $p = "cliconfg.exe" }
        try {
            Start-Process -FilePath $p -Wait
            if ($InstallMode -ne "2") {
                $aliasName = if ($InstallMode -eq "1") { "sql-complete" } else { "sql-single-server-farm" }
                $freshTarget = Get-SqlAliasRegistry -AliasName $aliasName
                if (-not [string]::IsNullOrWhiteSpace($freshTarget)) { $txtServer.Text = "$aliasName ($freshTarget)" }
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

    $lblDb = New-Object System.Windows.Forms.Label
    $lblDb.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblDb.Location = New-Object System.Drawing.Point(14, 48)
    $lblDb.Size = New-Object System.Drawing.Size(176, 20)
    $grpDb.Controls.Add($lblDb)

    $txtDb = New-Object System.Windows.Forms.TextBox
    $txtDb.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtDb.Text = $DefaultDatabase
    $txtDb.Location = New-Object System.Drawing.Point(194, 45)
    $txtDb.Size = New-Object System.Drawing.Size(($grpW - 206), 23)
    $txtDb.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpDb.Controls.Add($txtDb)

    $lblAdminDb = New-Object System.Windows.Forms.Label
    $lblAdminDb.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblAdminDb.Location = New-Object System.Drawing.Point(14, 74)
    $lblAdminDb.Size = New-Object System.Drawing.Size(176, 20)
    $grpDb.Controls.Add($lblAdminDb)

    $txtAdminDb = New-Object System.Windows.Forms.TextBox
    $txtAdminDb.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtAdminDb.Text = $DefaultAdminDb
    $txtAdminDb.Location = New-Object System.Drawing.Point(194, 71)
    $txtAdminDb.Size = New-Object System.Drawing.Size(($grpW - 206), 23)
    $txtAdminDb.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpDb.Controls.Add($txtAdminDb)
    $tabConfig.Controls.Add($grpDb)

    # Group 3: Farm Credentials & Security
    $grpCreds = New-Object System.Windows.Forms.GroupBox
    $grpCreds.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpCreds.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpCreds.Location = New-Object System.Drawing.Point(12, 200)
    $grpCreds.Size = New-Object System.Drawing.Size($grpW, 146)
    $grpCreds.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)

    $lblUser = New-Object System.Windows.Forms.Label
    $lblUser.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblUser.Location = New-Object System.Drawing.Point(14, 21)
    $lblUser.Size = New-Object System.Drawing.Size(176, 20)
    $grpCreds.Controls.Add($lblUser)

    $txtUser = New-Object System.Windows.Forms.TextBox
    $txtUser.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtUser.Text = $DefaultUser
    $txtUser.Location = New-Object System.Drawing.Point(194, 18)
    $txtUser.Size = New-Object System.Drawing.Size(($grpW - 206), 23)
    $txtUser.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpCreds.Controls.Add($txtUser)

    $lblPass = New-Object System.Windows.Forms.Label
    $lblPass.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblPass.Location = New-Object System.Drawing.Point(14, 47)
    $lblPass.Size = New-Object System.Drawing.Size(176, 20)
    $grpCreds.Controls.Add($lblPass)

    $txtPass = New-Object System.Windows.Forms.TextBox
    $txtPass.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtPass.Text = $DefaultPass
    $txtPass.UseSystemPasswordChar = $true
    $txtPass.Location = New-Object System.Drawing.Point(194, 44)
    $txtPass.Size = New-Object System.Drawing.Size(($grpW - 206), 23)
    $txtPass.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpCreds.Controls.Add($txtPass)

    $lblPassphrase = New-Object System.Windows.Forms.Label
    $lblPassphrase.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblPassphrase.Location = New-Object System.Drawing.Point(14, 73)
    $lblPassphrase.Size = New-Object System.Drawing.Size(176, 20)
    $grpCreds.Controls.Add($lblPassphrase)

    $txtPassphrase = New-Object System.Windows.Forms.TextBox
    $txtPassphrase.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtPassphrase.Text = $DefaultPassphrase
    $txtPassphrase.UseSystemPasswordChar = $true
    $txtPassphrase.Location = New-Object System.Drawing.Point(194, 70)
    $txtPassphrase.Size = New-Object System.Drawing.Size(($grpW - 398), 23)
    $txtPassphrase.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpCreds.Controls.Add($txtPassphrase)

    $lblPhraseStatus = New-Object System.Windows.Forms.Label
    $lblPhraseStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $lblPhraseStatus.Location = New-Object System.Drawing.Point(($grpW - 196), 73)
    $lblPhraseStatus.Size = New-Object System.Drawing.Size(184, 20)
    $lblPhraseStatus.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpCreds.Controls.Add($lblPhraseStatus)

    $lblPassphraseConfirm = New-Object System.Windows.Forms.Label
    $lblPassphraseConfirm.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblPassphraseConfirm.Location = New-Object System.Drawing.Point(14, 99)
    $lblPassphraseConfirm.Size = New-Object System.Drawing.Size(176, 20)
    $grpCreds.Controls.Add($lblPassphraseConfirm)

    $txtPassphraseConfirm = New-Object System.Windows.Forms.TextBox
    $txtPassphraseConfirm.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtPassphraseConfirm.Text = $DefaultPassphrase
    $txtPassphraseConfirm.UseSystemPasswordChar = $true
    $txtPassphraseConfirm.Location = New-Object System.Drawing.Point(194, 96)
    $txtPassphraseConfirm.Size = New-Object System.Drawing.Size(($grpW - 398), 23)
    $txtPassphraseConfirm.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpCreds.Controls.Add($txtPassphraseConfirm)

    $lblPhraseMatch = New-Object System.Windows.Forms.Label
    $lblPhraseMatch.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $lblPhraseMatch.Location = New-Object System.Drawing.Point(($grpW - 196), 99)
    $lblPhraseMatch.Size = New-Object System.Drawing.Size(184, 20)
    $lblPhraseMatch.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpCreds.Controls.Add($lblPhraseMatch)

    $chkShowPass = New-Object System.Windows.Forms.CheckBox
    $chkShowPass.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkShowPass.Location = New-Object System.Drawing.Point(194, 122)
    $chkShowPass.Size = New-Object System.Drawing.Size(145, 20)
    $chkShowPass.add_CheckedChanged({
        $hide = (-not $chkShowPass.Checked)
        $txtPass.UseSystemPasswordChar = $hide
        $txtPassphrase.UseSystemPasswordChar = $hide
        $txtPassphraseConfirm.UseSystemPasswordChar = $hide
    })
    $grpCreds.Controls.Add($chkShowPass)

    $lblHintPass = New-Object System.Windows.Forms.Label
    $lblHintPass.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $lblHintPass.Location = New-Object System.Drawing.Point(344, 124)
    $lblHintPass.Size = New-Object System.Drawing.Size(($grpW - 356), 18)
    $lblHintPass.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $lblHintPass.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
    $grpCreds.Controls.Add($lblHintPass)
    $tabConfig.Controls.Add($grpCreds)

    # Group 4: MinRole, CA, Ports & Data Location
    $grpOpts = New-Object System.Windows.Forms.GroupBox
    $grpOpts.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpOpts.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpOpts.Location = New-Object System.Drawing.Point(12, 350)
    $grpOpts.Size = New-Object System.Drawing.Size($grpW, 130)
    $grpOpts.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)

    $lblServerRole = New-Object System.Windows.Forms.Label
    $lblServerRole.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblServerRole.Location = New-Object System.Drawing.Point(14, 21)
    $lblServerRole.Size = New-Object System.Drawing.Size(176, 20)
    $grpOpts.Controls.Add($lblServerRole)

    $cmbServerRole = New-Object System.Windows.Forms.ComboBox
    $cmbServerRole.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $cmbServerRole.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmbServerRole.Location = New-Object System.Drawing.Point(194, 18)
    $cmbServerRole.Size = New-Object System.Drawing.Size(295, 23)
    $grpOpts.Controls.Add($cmbServerRole)

    $chkHostCa = New-Object System.Windows.Forms.CheckBox
    $chkHostCa.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $chkHostCa.Checked = (-not $isExistingFarm)
    $chkHostCa.Location = New-Object System.Drawing.Point(500, 20)
    $chkHostCa.Size = New-Object System.Drawing.Size(($grpW - 512), 21)
    $chkHostCa.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpOpts.Controls.Add($chkHostCa)

    $lblAuth = New-Object System.Windows.Forms.Label
    $lblAuth.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblAuth.Location = New-Object System.Drawing.Point(14, 48)
    $lblAuth.Size = New-Object System.Drawing.Size(176, 20)
    $grpOpts.Controls.Add($lblAuth)

    $cmbAuth = New-Object System.Windows.Forms.ComboBox
    $cmbAuth.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $cmbAuth.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $null = $cmbAuth.Items.Add("NTLM")
    $null = $cmbAuth.Items.Add("Negotiate (Kerberos)")
    $cmbAuth.SelectedIndex = if ($DefaultAuth -match "Kerberos|Negotiate") { 1 } else { 0 }
    $cmbAuth.Location = New-Object System.Drawing.Point(194, 45)
    $cmbAuth.Size = New-Object System.Drawing.Size(220, 23)
    $grpOpts.Controls.Add($cmbAuth)

    $lblPort = New-Object System.Windows.Forms.Label
    $lblPort.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblPort.Location = New-Object System.Drawing.Point(426, 48)
    $lblPort.Size = New-Object System.Drawing.Size(68, 20)
    $grpOpts.Controls.Add($lblPort)

    $txtPort = New-Object System.Windows.Forms.TextBox
    $txtPort.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtPort.Text = "$DefaultPort"
    $txtPort.Location = New-Object System.Drawing.Point(498, 45)
    $txtPort.Size = New-Object System.Drawing.Size(($grpW - 620), 23)
    $txtPort.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpOpts.Controls.Add($txtPort)

    $btnRandPort = New-Object System.Windows.Forms.Button
    $btnRandPort.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnRandPort.Location = New-Object System.Drawing.Point(($grpW - 116), 44)
    $btnRandPort.Size = New-Object System.Drawing.Size(104, 25)
    $btnRandPort.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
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
    $lblData.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $lblData.Location = New-Object System.Drawing.Point(14, 75)
    $lblData.Size = New-Object System.Drawing.Size(176, 20)
    $grpOpts.Controls.Add($lblData)

    $txtData = New-Object System.Windows.Forms.TextBox
    $txtData.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $txtData.Text = $DefaultDataLocation
    $txtData.Location = New-Object System.Drawing.Point(194, 72)
    $txtData.Size = New-Object System.Drawing.Size(($grpW - 434), 23)
    $txtData.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpOpts.Controls.Add($txtData)

    $btnBrowseData = New-Object System.Windows.Forms.Button
    $btnBrowseData.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnBrowseData.Location = New-Object System.Drawing.Point(($grpW - 234), 71)
    $btnBrowseData.Size = New-Object System.Drawing.Size(78, 25)
    $btnBrowseData.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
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
    $btnOpenData.Location = New-Object System.Drawing.Point(($grpW - 152), 71)
    $btnOpenData.Size = New-Object System.Drawing.Size(68, 25)
    $btnOpenData.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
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
    $btnResetData.Location = New-Object System.Drawing.Point(($grpW - 80), 71)
    $btnResetData.Size = New-Object System.Drawing.Size(68, 25)
    $btnResetData.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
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
    $chkSkipHelp.Size = New-Object System.Drawing.Size(280, 21)
    $grpOpts.Controls.Add($chkSkipHelp)

    $chkSaveJson = New-Object System.Windows.Forms.CheckBox
    $chkSaveJson.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $chkSaveJson.Checked = (-not [string]::IsNullOrWhiteSpace($SaveConfigPath))
    $chkSaveJson.Location = New-Object System.Drawing.Point(300, 102)
    $chkSaveJson.Size = New-Object System.Drawing.Size(($grpW - 422), 21)
    $chkSaveJson.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpOpts.Controls.Add($chkSaveJson)

    $btnLoadJson = New-Object System.Windows.Forms.Button
    $btnLoadJson.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnLoadJson.Location = New-Object System.Drawing.Point(($grpW - 116), 100)
    $btnLoadJson.Size = New-Object System.Drawing.Size(104, 24)
    $btnLoadJson.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnLoadJson.BackColor = [System.Drawing.Color]::White
    $btnLoadJson.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnLoadJson.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnLoadJson.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpOpts.Controls.Add($btnLoadJson)
    $tabConfig.Controls.Add($grpOpts)

    # Group 5: Pre-Flight & CLI Preview
    $grpPreview = New-Object System.Windows.Forms.GroupBox
    $grpPreview.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpPreview.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpPreview.Location = New-Object System.Drawing.Point(12, 484)
    $grpPreview.Size = New-Object System.Drawing.Size($grpW, 96)
    $grpPreview.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)

    $lblDiagStatus = New-Object System.Windows.Forms.Label
    $lblDiagStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.25, [System.Drawing.FontStyle]::Bold)
    $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblDiagStatus.Location = New-Object System.Drawing.Point(14, 17)
    $lblDiagStatus.Size = New-Object System.Drawing.Size(($grpW - 28), 18)
    $lblDiagStatus.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpPreview.Controls.Add($lblDiagStatus)

    $txtCmdPreview = New-Object System.Windows.Forms.TextBox
    $txtCmdPreview.Multiline = $true; $txtCmdPreview.ReadOnly = $true; $txtCmdPreview.WordWrap = $false
    $txtCmdPreview.ScrollBars = [System.Windows.Forms.ScrollBars]::Both
    $txtCmdPreview.Font = New-Object System.Drawing.Font("Consolas", 8.25)
    $txtCmdPreview.BackColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $txtCmdPreview.ForeColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $txtCmdPreview.Location = New-Object System.Drawing.Point(14, 37)
    $txtCmdPreview.Size = New-Object System.Drawing.Size(($grpW - 134), 52)
    $txtCmdPreview.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpPreview.Controls.Add($txtCmdPreview)

    $btnCopyCmd = New-Object System.Windows.Forms.Button
    $btnCopyCmd.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnCopyCmd.Location = New-Object System.Drawing.Point(($grpW - 114), 37)
    $btnCopyCmd.Size = New-Object System.Drawing.Size(102, 24)
    $btnCopyCmd.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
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
    $btnOpenLogDir.Location = New-Object System.Drawing.Point(($grpW - 114), 65)
    $btnOpenLogDir.Size = New-Object System.Drawing.Size(102, 24)
    $btnOpenLogDir.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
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
    $tabConfig.Controls.Add($grpPreview)

    # ==========================================================================
    # TAB 2: LIVE PSCONFIG EXECUTION & PSCDIAGNOSTICS LOG ANALYZER
    # ==========================================================================
    $lblExecStatus = New-Object System.Windows.Forms.Label
    $lblExecStatus.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $lblExecStatus.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $lblExecStatus.Location = New-Object System.Drawing.Point(12, 10)
    $lblExecStatus.Size = New-Object System.Drawing.Size($grpW, 20)
    $lblExecStatus.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $tabExec.Controls.Add($lblExecStatus)

    $pbExec = New-Object System.Windows.Forms.ProgressBar
    $pbExec.Location = New-Object System.Drawing.Point(12, 33)
    $pbExec.Size = New-Object System.Drawing.Size($grpW, 20)
    $pbExec.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $pbExec.Minimum = 0; $pbExec.Maximum = 1000; $pbExec.Value = 0
    $tabExec.Controls.Add($pbExec)

    $btnExecRunNow = New-Object System.Windows.Forms.Button
    $btnExecRunNow.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnExecRunNow.Location = New-Object System.Drawing.Point(12, 60)
    $btnExecRunNow.Size = New-Object System.Drawing.Size(172, 28)
    $btnExecRunNow.BackColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
    $btnExecRunNow.ForeColor = [System.Drawing.Color]::White
    $btnExecRunNow.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnExecRunNow.FlatAppearance.BorderSize = 0
    $btnExecRunNow.Cursor = [System.Windows.Forms.Cursors]::Hand
    $tabExec.Controls.Add($btnExecRunNow)

    $btnExecStop = New-Object System.Windows.Forms.Button
    $btnExecStop.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnExecStop.Location = New-Object System.Drawing.Point(190, 60)
    $btnExecStop.Size = New-Object System.Drawing.Size(92, 28)
    $btnExecStop.BackColor = [System.Drawing.Color]::FromArgb(254, 226, 226)
    $btnExecStop.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
    $btnExecStop.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnExecStop.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(248, 113, 113)
    $btnExecStop.Enabled = $false
    $btnExecStop.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnExecStop.add_Click({ $script:WizardCancelState.Requested = $true })
    $tabExec.Controls.Add($btnExecStop)

    $btnAnalyzeErr = New-Object System.Windows.Forms.Button
    $btnAnalyzeErr.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnAnalyzeErr.Location = New-Object System.Drawing.Point(290, 60)
    $btnAnalyzeErr.Size = New-Object System.Drawing.Size(222, 28)
    $btnAnalyzeErr.BackColor = [System.Drawing.Color]::FromArgb(254, 243, 199)
    $btnAnalyzeErr.ForeColor = [System.Drawing.Color]::FromArgb(146, 64, 14)
    $btnAnalyzeErr.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnAnalyzeErr.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(251, 191, 36)
    $btnAnalyzeErr.Cursor = [System.Windows.Forms.Cursors]::Hand
    $tabExec.Controls.Add($btnAnalyzeErr)

    $btnOpenPscLog = New-Object System.Windows.Forms.Button
    $btnOpenPscLog.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnOpenPscLog.Location = New-Object System.Drawing.Point(518, 60)
    $btnOpenPscLog.Size = New-Object System.Drawing.Size(148, 28)
    $btnOpenPscLog.BackColor = [System.Drawing.Color]::White
    $btnOpenPscLog.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOpenPscLog.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnOpenPscLog.Cursor = [System.Windows.Forms.Cursors]::Hand
    $tabExec.Controls.Add($btnOpenPscLog)

    $btnCopyReport = New-Object System.Windows.Forms.Button
    $btnCopyReport.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnCopyReport.Location = New-Object System.Drawing.Point(672, 60)
    $btnCopyReport.Size = New-Object System.Drawing.Size(88, 28)
    $btnCopyReport.BackColor = [System.Drawing.Color]::White
    $btnCopyReport.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCopyReport.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnCopyReport.Cursor = [System.Windows.Forms.Cursors]::Hand
    $tabExec.Controls.Add($btnCopyReport)

    $btnClearExecLog = New-Object System.Windows.Forms.Button
    $btnClearExecLog.Font = New-Object System.Drawing.Font("Segoe UI", 8.25)
    $btnClearExecLog.Location = New-Object System.Drawing.Point(764, 60)
    $btnClearExecLog.Size = New-Object System.Drawing.Size(76, 28)
    $btnClearExecLog.BackColor = [System.Drawing.Color]::White
    $btnClearExecLog.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnClearExecLog.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnClearExecLog.Cursor = [System.Windows.Forms.Cursors]::Hand
    $tabExec.Controls.Add($btnClearExecLog)

    $lblLiveConsoleHdr = New-Object System.Windows.Forms.Label
    $lblLiveConsoleHdr.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $lblLiveConsoleHdr.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
    $lblLiveConsoleHdr.Location = New-Object System.Drawing.Point(12, 94)
    $lblLiveConsoleHdr.Size = New-Object System.Drawing.Size($grpW, 18)
    $tabExec.Controls.Add($lblLiveConsoleHdr)

    $rtbExecLog = New-Object System.Windows.Forms.RichTextBox
    $rtbExecLog.ReadOnly = $true
    $rtbExecLog.WordWrap = $false
    $rtbExecLog.ScrollBars = [System.Windows.Forms.RichTextBoxScrollBars]::Both
    $rtbExecLog.Font = New-Object System.Drawing.Font("Consolas", 8.5)
    $rtbExecLog.BackColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $rtbExecLog.ForeColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $rtbExecLog.Location = New-Object System.Drawing.Point(12, 114)
    $rtbExecLog.Size = New-Object System.Drawing.Size($grpW, 250)
    $rtbExecLog.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $tabExec.Controls.Add($rtbExecLog)

    $lblDiagPanelHdr = New-Object System.Windows.Forms.Label
    $lblDiagPanelHdr.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $lblDiagPanelHdr.ForeColor = [System.Drawing.Color]::FromArgb(146, 64, 14)
    $lblDiagPanelHdr.Location = New-Object System.Drawing.Point(12, 370)
    $lblDiagPanelHdr.Size = New-Object System.Drawing.Size($grpW, 18)
    $tabExec.Controls.Add($lblDiagPanelHdr)

    $rtbDiagReport = New-Object System.Windows.Forms.RichTextBox
    $rtbDiagReport.ReadOnly = $true
    $rtbDiagReport.WordWrap = $true
    $rtbDiagReport.ScrollBars = [System.Windows.Forms.RichTextBoxScrollBars]::Vertical
    $rtbDiagReport.Font = New-Object System.Drawing.Font("Consolas", 8.5)
    $rtbDiagReport.BackColor = [System.Drawing.Color]::FromArgb(255, 251, 235)
    $rtbDiagReport.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $rtbDiagReport.Location = New-Object System.Drawing.Point(12, 390)
    $rtbDiagReport.Size = New-Object System.Drawing.Size($grpW, 188)
    $rtbDiagReport.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $tabExec.Controls.Add($rtbDiagReport)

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
    # TAB 3: STAGE-2 FARM CONFIGURATION WIZARD (Managed Accounts, Service Apps, Web App & Site)
    # ==========================================================================
    $grpManaged = New-Object System.Windows.Forms.GroupBox
    $grpManaged.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpManaged.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpManaged.Location = New-Object System.Drawing.Point(12, 6)
    $grpManaged.Size = New-Object System.Drawing.Size($grpW, 108)
    $grpManaged.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)

    $chkRegAppPool = New-Object System.Windows.Forms.CheckBox
    $chkRegAppPool.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkRegAppPool.Checked = ($InstallMode -ne "2")
    $chkRegAppPool.Location = New-Object System.Drawing.Point(14, 21)
    $chkRegAppPool.Size = New-Object System.Drawing.Size(185, 22)
    $grpManaged.Controls.Add($chkRegAppPool)

    $txtMaAppPool = New-Object System.Windows.Forms.TextBox
    $txtMaAppPool.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtMaAppPool.Text = $defaultAppPoolAcct
    $txtMaAppPool.Location = New-Object System.Drawing.Point(202, 20)
    $txtMaAppPool.Size = New-Object System.Drawing.Size(200, 22)
    $grpManaged.Controls.Add($txtMaAppPool)

    $chkRegServices = New-Object System.Windows.Forms.CheckBox
    $chkRegServices.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkRegServices.Checked = ($InstallMode -ne "2")
    $chkRegServices.Location = New-Object System.Drawing.Point(418, 21)
    $chkRegServices.Size = New-Object System.Drawing.Size(185, 22)
    $grpManaged.Controls.Add($chkRegServices)

    $txtMaServices = New-Object System.Windows.Forms.TextBox
    $txtMaServices.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtMaServices.Text = $defaultServicesAcct
    $txtMaServices.Location = New-Object System.Drawing.Point(606, 20)
    $txtMaServices.Size = New-Object System.Drawing.Size(($grpW - 618), 22)
    $txtMaServices.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpManaged.Controls.Add($txtMaServices)

    $chkRegSearch = New-Object System.Windows.Forms.CheckBox
    $chkRegSearch.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkRegSearch.Checked = ($InstallMode -ne "2")
    $chkRegSearch.Location = New-Object System.Drawing.Point(14, 49)
    $chkRegSearch.Size = New-Object System.Drawing.Size(185, 22)
    $grpManaged.Controls.Add($chkRegSearch)

    $txtMaSearch = New-Object System.Windows.Forms.TextBox
    $txtMaSearch.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtMaSearch.Text = $defaultSearchAcct
    $txtMaSearch.Location = New-Object System.Drawing.Point(202, 48)
    $txtMaSearch.Size = New-Object System.Drawing.Size(200, 22)
    $grpManaged.Controls.Add($txtMaSearch)

    $lblMaCrawl = New-Object System.Windows.Forms.Label
    $lblMaCrawl.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblMaCrawl.Location = New-Object System.Drawing.Point(418, 51)
    $lblMaCrawl.Size = New-Object System.Drawing.Size(185, 20)
    $grpManaged.Controls.Add($lblMaCrawl)

    $txtMaCrawl = New-Object System.Windows.Forms.TextBox
    $txtMaCrawl.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtMaCrawl.Text = $defaultCrawlAcct
    $txtMaCrawl.Location = New-Object System.Drawing.Point(606, 48)
    $txtMaCrawl.Size = New-Object System.Drawing.Size(($grpW - 618), 22)
    $txtMaCrawl.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpManaged.Controls.Add($txtMaCrawl)

    $chkRegFarm = New-Object System.Windows.Forms.CheckBox
    $chkRegFarm.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkRegFarm.Checked = $false
    $chkRegFarm.Location = New-Object System.Drawing.Point(14, 77)
    $chkRegFarm.Size = New-Object System.Drawing.Size(390, 22)
    $grpManaged.Controls.Add($chkRegFarm)

    $lblMaPassHint = New-Object System.Windows.Forms.Label
    $lblMaPassHint.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $lblMaPassHint.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)
    $lblMaPassHint.Location = New-Object System.Drawing.Point(418, 79)
    $lblMaPassHint.Size = New-Object System.Drawing.Size(($grpW - 430), 20)
    $lblMaPassHint.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpManaged.Controls.Add($lblMaPassHint)
    $tabFarmCfg.Controls.Add($grpManaged)

    # Group B: Service Applications
    $grpSvcApps = New-Object System.Windows.Forms.GroupBox
    $grpSvcApps.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpSvcApps.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpSvcApps.Location = New-Object System.Drawing.Point(12, 118)
    $grpSvcApps.Size = New-Object System.Drawing.Size($grpW, 152)
    $grpSvcApps.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)

    $lblDbPrefix = New-Object System.Windows.Forms.Label
    $lblDbPrefix.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblDbPrefix.Location = New-Object System.Drawing.Point(14, 22)
    $lblDbPrefix.Size = New-Object System.Drawing.Size(145, 20)
    $grpSvcApps.Controls.Add($lblDbPrefix)

    $txtDbPrefix = New-Object System.Windows.Forms.TextBox
    $txtDbPrefix.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtDbPrefix.Text = "SP_"
    $txtDbPrefix.Location = New-Object System.Drawing.Point(162, 19)
    $txtDbPrefix.Size = New-Object System.Drawing.Size(120, 22)
    $grpSvcApps.Controls.Add($txtDbPrefix)

    $lblSvcAppPool = New-Object System.Windows.Forms.Label
    $lblSvcAppPool.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblSvcAppPool.Location = New-Object System.Drawing.Point(300, 22)
    $lblSvcAppPool.Size = New-Object System.Drawing.Size(155, 20)
    $grpSvcApps.Controls.Add($lblSvcAppPool)

    $txtSvcAppPool = New-Object System.Windows.Forms.TextBox
    $txtSvcAppPool.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $txtSvcAppPool.Text = "SharePoint Web Services Default"
    $txtSvcAppPool.Location = New-Object System.Drawing.Point(458, 19)
    $txtSvcAppPool.Size = New-Object System.Drawing.Size(($grpW - 470), 22)
    $txtSvcAppPool.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpSvcApps.Controls.Add($txtSvcAppPool)

    $chkSvcState = New-Object System.Windows.Forms.CheckBox
    $chkSvcState.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkSvcState.Text = "State Service (SP_StateService)"
    $chkSvcState.Checked = (-not $isFoundationEd)
    $chkSvcState.Enabled = (-not $isFoundationEd)
    $chkSvcState.Location = New-Object System.Drawing.Point(14, 48)
    $chkSvcState.Size = New-Object System.Drawing.Size(390, 21)
    $grpSvcApps.Controls.Add($chkSvcState)

    $chkSvcUsage = New-Object System.Windows.Forms.CheckBox
    $chkSvcUsage.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkSvcUsage.Text = "Usage and Health Data Collection (SP_UsageAndHealth)"
    $chkSvcUsage.Checked = $true
    $chkSvcUsage.Location = New-Object System.Drawing.Point(418, 48)
    $chkSvcUsage.Size = New-Object System.Drawing.Size(($grpW - 430), 21)
    $grpSvcApps.Controls.Add($chkSvcUsage)

    $chkSvcMeta = New-Object System.Windows.Forms.CheckBox
    $chkSvcMeta.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkSvcMeta.Text = "Managed Metadata Service (SP_ManagedMetadata)"
    $chkSvcMeta.Checked = (-not $isFoundationEd)
    $chkSvcMeta.Enabled = (-not $isFoundationEd)
    $chkSvcMeta.Location = New-Object System.Drawing.Point(14, 72)
    $chkSvcMeta.Size = New-Object System.Drawing.Size(390, 21)
    $grpSvcApps.Controls.Add($chkSvcMeta)

    $chkSvcSecure = New-Object System.Windows.Forms.CheckBox
    $chkSvcSecure.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkSvcSecure.Text = "Secure Store Service (SP_SecureStore)"
    $chkSvcSecure.Checked = (-not $isFoundationEd)
    $chkSvcSecure.Enabled = (-not $isFoundationEd)
    $chkSvcSecure.Location = New-Object System.Drawing.Point(418, 72)
    $chkSvcSecure.Size = New-Object System.Drawing.Size(($grpW - 430), 21)
    $grpSvcApps.Controls.Add($chkSvcSecure)

    $chkSvcBdc = New-Object System.Windows.Forms.CheckBox
    $chkSvcBdc.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkSvcBdc.Text = "Business Data Connectivity - BDC (SP_BDC)"
    $chkSvcBdc.Checked = $false
    $chkSvcBdc.Location = New-Object System.Drawing.Point(14, 96)
    $chkSvcBdc.Size = New-Object System.Drawing.Size(390, 21)
    $grpSvcApps.Controls.Add($chkSvcBdc)

    $chkSvcUps = New-Object System.Windows.Forms.CheckBox
    $chkSvcUps.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkSvcUps.Text = "User Profile Service Application (SP_Profile/Sync/Social)"
    $chkSvcUps.Checked = $false
    $chkSvcUps.Enabled = (-not $isFoundationEd)
    $chkSvcUps.Location = New-Object System.Drawing.Point(418, 96)
    $chkSvcUps.Size = New-Object System.Drawing.Size(($grpW - 430), 21)
    $grpSvcApps.Controls.Add($chkSvcUps)

    $chkSvcAppMgmt = New-Object System.Windows.Forms.CheckBox
    $chkSvcAppMgmt.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkSvcAppMgmt.Text = "App Management && Subscription (SP_AppManagement)"
    $chkSvcAppMgmt.Checked = ($hiveShort -ne "14")
    $chkSvcAppMgmt.Enabled = ($hiveShort -ne "14")
    $chkSvcAppMgmt.Location = New-Object System.Drawing.Point(14, 120)
    $chkSvcAppMgmt.Size = New-Object System.Drawing.Size(390, 21)
    $grpSvcApps.Controls.Add($chkSvcAppMgmt)

    $chkSvcSearch = New-Object System.Windows.Forms.CheckBox
    $chkSvcSearch.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkSvcSearch.Text = "Search Service Application (SP_Search)"
    $chkSvcSearch.Checked = $false
    $chkSvcSearch.Location = New-Object System.Drawing.Point(418, 120)
    $chkSvcSearch.Size = New-Object System.Drawing.Size(($grpW - 430), 21)
    $grpSvcApps.Controls.Add($chkSvcSearch)
    $tabFarmCfg.Controls.Add($grpSvcApps)

    $UpdateSvcDbPrefixLabels = {
        $pRaw = if ($txtDbPrefix) { $txtDbPrefix.Text.Trim() } else { "SP_" }
        $pEff = if ([string]::IsNullOrWhiteSpace($pRaw)) { "SP_" } else { $pRaw }
        $chkSvcState.Text   = "State Service (${pEff}StateService)"
        $chkSvcUsage.Text   = "Usage and Health Data Collection (${pEff}UsageAndHealth)"
        $chkSvcMeta.Text    = "Managed Metadata Service (${pEff}ManagedMetadata)"
        $chkSvcSecure.Text  = "Secure Store Service (${pEff}SecureStore)"
        $chkSvcBdc.Text     = "Business Data Connectivity - BDC (${pEff}BDC)"
        $chkSvcUps.Text     = "User Profile Service Application (${pEff}Profile/Sync/Social)"
        $chkSvcAppMgmt.Text = "App Mgmt && Sub. (${pEff}AppManagement / ${pEff}SubscriptionSettings)"
        $chkSvcSearch.Text  = if ($isFoundationEd -and $hiveShort -eq "14") { "SharePoint Foundation Search (${pEff}Search)" } else { "Search Service Application (${pEff}Search)" }
    }
    $txtDbPrefix.add_TextChanged({ & $UpdateSvcDbPrefixLabels })
    & $UpdateSvcDbPrefixLabels

    # Group C: First Web Application & Root Site Collection
    $grpWebApp = New-Object System.Windows.Forms.GroupBox
    $grpWebApp.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $grpWebApp.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $grpWebApp.Location = New-Object System.Drawing.Point(12, 274)
    $grpWebApp.Size = New-Object System.Drawing.Size($grpW, 226)
    $grpWebApp.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)

    $chkCreateWebApp = New-Object System.Windows.Forms.CheckBox
    $chkCreateWebApp.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $chkCreateWebApp.Checked = $true
    $chkCreateWebApp.Location = New-Object System.Drawing.Point(14, 20)
    $chkCreateWebApp.Size = New-Object System.Drawing.Size(($grpW - 28), 22)
    $grpWebApp.Controls.Add($chkCreateWebApp)

    $lblWaName = New-Object System.Windows.Forms.Label; $lblWaName.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $lblWaName.Location = New-Object System.Drawing.Point(14, 50); $lblWaName.Size = New-Object System.Drawing.Size(145, 20); $grpWebApp.Controls.Add($lblWaName)
    $txtWaName = New-Object System.Windows.Forms.TextBox; $txtWaName.Font = New-Object System.Drawing.Font("Segoe UI", 8.75); $txtWaName.Text = "SharePoint - 80"; $txtWaName.Location = New-Object System.Drawing.Point(162, 47); $txtWaName.Size = New-Object System.Drawing.Size(220, 22); $grpWebApp.Controls.Add($txtWaName)

    $lblWaPort = New-Object System.Windows.Forms.Label; $lblWaPort.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $lblWaPort.Location = New-Object System.Drawing.Point(398, 50); $lblWaPort.Size = New-Object System.Drawing.Size(60, 20); $grpWebApp.Controls.Add($lblWaPort)
    $txtWaPort = New-Object System.Windows.Forms.TextBox; $txtWaPort.Font = New-Object System.Drawing.Font("Segoe UI", 8.75); $txtWaPort.Text = "80"; $txtWaPort.Location = New-Object System.Drawing.Point(460, 47); $txtWaPort.Size = New-Object System.Drawing.Size(70, 22); $grpWebApp.Controls.Add($txtWaPort)

    $chkWaHttps = New-Object System.Windows.Forms.CheckBox; $chkWaHttps.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $chkWaHttps.Text = "HTTPS (SSL)"; $chkWaHttps.Location = New-Object System.Drawing.Point(542, 49); $chkWaHttps.Size = New-Object System.Drawing.Size(110, 21); $grpWebApp.Controls.Add($chkWaHttps)
    $chkWaHttps.add_CheckedChanged({ if ($chkWaHttps.Checked -and $txtWaPort.Text -eq "80") { $txtWaPort.Text = "443" } elseif (-not $chkWaHttps.Checked -and $txtWaPort.Text -eq "443") { $txtWaPort.Text = "80" } })

    $lblWaHost = New-Object System.Windows.Forms.Label; $lblWaHost.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $lblWaHost.Location = New-Object System.Drawing.Point(14, 78); $lblWaHost.Size = New-Object System.Drawing.Size(145, 20); $grpWebApp.Controls.Add($lblWaHost)
    $txtWaHost = New-Object System.Windows.Forms.TextBox; $txtWaHost.Font = New-Object System.Drawing.Font("Segoe UI", 8.75); $txtWaHost.Text = ""; $txtWaHost.Location = New-Object System.Drawing.Point(162, 75); $txtWaHost.Size = New-Object System.Drawing.Size(220, 22); $grpWebApp.Controls.Add($txtWaHost)

    $lblWaAuth = New-Object System.Windows.Forms.Label; $lblWaAuth.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $lblWaAuth.Location = New-Object System.Drawing.Point(398, 78); $lblWaAuth.Size = New-Object System.Drawing.Size(105, 20); $grpWebApp.Controls.Add($lblWaAuth)
    $cmbWaAuth = New-Object System.Windows.Forms.ComboBox; $cmbWaAuth.Font = New-Object System.Drawing.Font("Segoe UI", 8.75); $cmbWaAuth.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $null = $cmbWaAuth.Items.Add("Claims NTLM"); $null = $cmbWaAuth.Items.Add("Claims Kerberos (Negotiate)"); $null = $cmbWaAuth.Items.Add("Classic NTLM (SP2010)")
    $waPrefKerberos = ($DefaultAuth -match "Kerberos|Negotiate") -or ($savedAccCfg -and ([string]$savedAccCfg.SpAuthMode -match "Kerberos|Negotiate"))
    $cmbWaAuth.SelectedIndex = if ($waPrefKerberos) { 1 } else { 0 }
    $cmbWaAuth.Location = New-Object System.Drawing.Point(506, 75); $cmbWaAuth.Size = New-Object System.Drawing.Size(($grpW - 518), 22)
    $cmbWaAuth.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpWebApp.Controls.Add($cmbWaAuth)

    $lblWaDb = New-Object System.Windows.Forms.Label; $lblWaDb.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $lblWaDb.Location = New-Object System.Drawing.Point(14, 106); $lblWaDb.Size = New-Object System.Drawing.Size(145, 20); $grpWebApp.Controls.Add($lblWaDb)
    $txtWaDb = New-Object System.Windows.Forms.TextBox; $txtWaDb.Font = New-Object System.Drawing.Font("Segoe UI", 8.75); $txtWaDb.Text = "WSS_Content"; $txtWaDb.Location = New-Object System.Drawing.Point(162, 103); $txtWaDb.Size = New-Object System.Drawing.Size(220, 22); $grpWebApp.Controls.Add($txtWaDb)

    $lblSiteTitle = New-Object System.Windows.Forms.Label; $lblSiteTitle.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $lblSiteTitle.Location = New-Object System.Drawing.Point(398, 106); $lblSiteTitle.Size = New-Object System.Drawing.Size(105, 20); $grpWebApp.Controls.Add($lblSiteTitle)
    $txtSiteTitle = New-Object System.Windows.Forms.TextBox; $txtSiteTitle.Font = New-Object System.Drawing.Font("Segoe UI", 8.75); $txtSiteTitle.Text = "SharePoint Intranet"; $txtSiteTitle.Location = New-Object System.Drawing.Point(506, 103); $txtSiteTitle.Size = New-Object System.Drawing.Size(($grpW - 518), 22)
    $txtSiteTitle.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpWebApp.Controls.Add($txtSiteTitle)

    $lblSiteAdmin1 = New-Object System.Windows.Forms.Label; $lblSiteAdmin1.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $lblSiteAdmin1.Location = New-Object System.Drawing.Point(14, 134); $lblSiteAdmin1.Size = New-Object System.Drawing.Size(145, 20); $grpWebApp.Controls.Add($lblSiteAdmin1)
    $txtSiteAdmin1 = New-Object System.Windows.Forms.TextBox; $txtSiteAdmin1.Font = New-Object System.Drawing.Font("Segoe UI", 8.75); $txtSiteAdmin1.Text = $currentWinUser; $txtSiteAdmin1.Location = New-Object System.Drawing.Point(162, 131); $txtSiteAdmin1.Size = New-Object System.Drawing.Size(220, 22); $grpWebApp.Controls.Add($txtSiteAdmin1)

    $lblSiteAdmin2 = New-Object System.Windows.Forms.Label; $lblSiteAdmin2.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $lblSiteAdmin2.Location = New-Object System.Drawing.Point(398, 134); $lblSiteAdmin2.Size = New-Object System.Drawing.Size(105, 20); $grpWebApp.Controls.Add($lblSiteAdmin2)
    $txtSiteAdmin2 = New-Object System.Windows.Forms.TextBox; $txtSiteAdmin2.Font = New-Object System.Drawing.Font("Segoe UI", 8.75); $txtSiteAdmin2.Text = ""; $txtSiteAdmin2.Location = New-Object System.Drawing.Point(506, 131); $txtSiteAdmin2.Size = New-Object System.Drawing.Size(($grpW - 518), 22)
    $txtSiteAdmin2.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpWebApp.Controls.Add($txtSiteAdmin2)

    $lblSiteTpl = New-Object System.Windows.Forms.Label; $lblSiteTpl.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $lblSiteTpl.Location = New-Object System.Drawing.Point(14, 162); $lblSiteTpl.Size = New-Object System.Drawing.Size(145, 20); $grpWebApp.Controls.Add($lblSiteTpl)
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
    $cmbSiteTpl = New-Object System.Windows.Forms.ComboBox; $cmbSiteTpl.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $cmbSiteTpl.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    foreach ($tpl in $siteTemplates) { $null = $cmbSiteTpl.Items.Add($tpl.Label) }
    $cmbSiteTpl.SelectedIndex = if ($activeEdCodeWiz -in @("SPS2019", "SPSSE")) { 1 } else { 0 }
    $cmbSiteTpl.Location = New-Object System.Drawing.Point(162, 159); $cmbSiteTpl.Size = New-Object System.Drawing.Size(340, 22); $grpWebApp.Controls.Add($cmbSiteTpl)

    $lblSiteLang = New-Object System.Windows.Forms.Label; $lblSiteLang.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $lblSiteLang.Location = New-Object System.Drawing.Point(512, 162); $lblSiteLang.Size = New-Object System.Drawing.Size(80, 20); $grpWebApp.Controls.Add($lblSiteLang)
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
    $prefSiteLangCult = ""
    if ($savedSettingsWiz -and $savedSettingsWiz.PSObject.Properties['BaseSpLanguage'] -and -not [string]::IsNullOrWhiteSpace([string]$savedSettingsWiz.BaseSpLanguage)) {
        $prefSiteLangCult = ([string]$savedSettingsWiz.BaseSpLanguage).Trim()
    }
    if ([string]::IsNullOrWhiteSpace($prefSiteLangCult)) {
        $baseLangWizFile = Join-Path $stateDir "base_sp_language.txt"
        if (Test-Path -LiteralPath $baseLangWizFile) {
            try { $prefSiteLangCult = ([System.IO.File]::ReadAllText($baseLangWizFile, [System.Text.Encoding]::UTF8)).Trim() } catch {}
        }
    }
    if ([string]::IsNullOrWhiteSpace($prefSiteLangCult)) { $prefSiteLangCult = $script:CurrentWizardLang }
    $cmbSiteLang = New-Object System.Windows.Forms.ComboBox; $cmbSiteLang.Font = New-Object System.Drawing.Font("Segoe UI", 8.5); $cmbSiteLang.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $selSiteLangIdx = -1
    $uiSiteLangIdx = -1
    $enSiteLangIdx = 0
    for ($sli = 0; $sli -lt $siteLangs.Count; $sli++) {
        $null = $cmbSiteLang.Items.Add($siteLangs[$sli].Label)
        if ($siteLangs[$sli].Culture -ieq "en-US" -or $siteLangs[$sli].Lcid -eq 1033) { $enSiteLangIdx = $sli }
        if ($siteLangs[$sli].Culture -ieq $script:CurrentWizardLang) { $uiSiteLangIdx = $sli }
        if ($siteLangs[$sli].Culture -ieq $prefSiteLangCult) { $selSiteLangIdx = $sli }
    }
    if ($selSiteLangIdx -lt 0) {
        $selSiteLangIdx = if ($uiSiteLangIdx -ge 0) { $uiSiteLangIdx } else { $enSiteLangIdx }
    }
    $cmbSiteLang.SelectedIndex = $selSiteLangIdx
    $cmbSiteLang.Location = New-Object System.Drawing.Point(595, 159); $cmbSiteLang.Size = New-Object System.Drawing.Size(($grpW - 607), 22)
    $cmbSiteLang.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpWebApp.Controls.Add($cmbSiteLang)

    $lblWaNote = New-Object System.Windows.Forms.Label
    $lblWaNote.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $lblWaNote.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $lblWaNote.Location = New-Object System.Drawing.Point(14, 188)
    $lblWaNote.Size = New-Object System.Drawing.Size(($grpW - 28), 32)
    $lblWaNote.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $grpWebApp.Controls.Add($lblWaNote)
    $tabFarmCfg.Controls.Add($grpWebApp)

    $chkCreateWebApp.add_CheckedChanged({
        $enW = $chkCreateWebApp.Checked
        foreach ($ctrl in @($txtWaName, $txtWaPort, $chkWaHttps, $txtWaHost, $cmbWaAuth, $txtWaDb, $txtSiteTitle, $txtSiteAdmin1, $txtSiteAdmin2, $cmbSiteTpl, $cmbSiteLang)) {
            $ctrl.Enabled = $enW
        }
    })

    # Bottom action bar of Tab 3
    $chkRunFarmAfterPsConfig = New-Object System.Windows.Forms.CheckBox
    $chkRunFarmAfterPsConfig.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $chkRunFarmAfterPsConfig.Checked = $false
    $chkRunFarmAfterPsConfig.Location = New-Object System.Drawing.Point(14, 512)
    $chkRunFarmAfterPsConfig.Size = New-Object System.Drawing.Size(375, 24)
    $tabFarmCfg.Controls.Add($chkRunFarmAfterPsConfig)

    $btnPreviewFarmPs = New-Object System.Windows.Forms.Button
    $btnPreviewFarmPs.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $btnPreviewFarmPs.Location = New-Object System.Drawing.Point(($grpW - 418), 506)
    $btnPreviewFarmPs.Size = New-Object System.Drawing.Size(185, 34)
    $btnPreviewFarmPs.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnPreviewFarmPs.BackColor = [System.Drawing.Color]::White
    $btnPreviewFarmPs.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnPreviewFarmPs.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnPreviewFarmPs.Cursor = [System.Windows.Forms.Cursors]::Hand
    $tabFarmCfg.Controls.Add($btnPreviewFarmPs)

    $btnRunFarmCfgNow = New-Object System.Windows.Forms.Button
    $btnRunFarmCfgNow.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $btnRunFarmCfgNow.Location = New-Object System.Drawing.Point(($grpW - 225), 506)
    $btnRunFarmCfgNow.Size = New-Object System.Drawing.Size(235, 34)
    $btnRunFarmCfgNow.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnRunFarmCfgNow.BackColor = [System.Drawing.Color]::FromArgb(16, 185, 129)
    $btnRunFarmCfgNow.ForeColor = [System.Drawing.Color]::White
    $btnRunFarmCfgNow.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnRunFarmCfgNow.FlatAppearance.BorderSize = 0
    $btnRunFarmCfgNow.Cursor = [System.Windows.Forms.Cursors]::Hand
    $tabFarmCfg.Controls.Add($btnRunFarmCfgNow)

    # ==========================================================================
    # TAB 4: REPAIR, CU/PU UPGRADE & SQL ORPHAN CLEANUP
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
        return @{
            RunAfterPsConfig        = [bool]$chkRunFarmAfterPsConfig.Checked
            FarmAccount             = $txtUser.Text.Trim()
            AppPoolAccount          = $txtMaAppPool.Text.Trim()
            ServicesAccount         = $txtMaServices.Text.Trim()
            SearchAccount           = $txtMaSearch.Text.Trim()
            CrawlAccount            = $txtMaCrawl.Text.Trim()
            AccountPassword         = $txtPass.Text
            FarmPassphrase          = $txtPassphrase.Text
            RegisterAppPoolAccount  = [bool]$chkRegAppPool.Checked
            RegisterServicesAccount = [bool]$chkRegServices.Checked
            RegisterSearchAccount   = [bool]$chkRegSearch.Checked
            RegisterFarmAccount     = [bool]$chkRegFarm.Checked
            DbPrefix                = $txtDbPrefix.Text.Trim()
            ServiceAppPoolName      = $txtSvcAppPool.Text.Trim()
            SvcState                = [bool]($chkSvcState.Enabled -and $chkSvcState.Checked)
            SvcUsage                = [bool]$chkSvcUsage.Checked
            SvcManagedMetadata      = [bool]($chkSvcMeta.Enabled -and $chkSvcMeta.Checked)
            SvcSecureStore          = [bool]($chkSvcSecure.Enabled -and $chkSvcSecure.Checked)
            SvcBdc                  = [bool]$chkSvcBdc.Checked
            SvcUserProfile          = [bool]($chkSvcUps.Enabled -and $chkSvcUps.Checked)
            SvcAppManagement        = [bool]($chkSvcAppMgmt.Enabled -and $chkSvcAppMgmt.Checked)
            SvcSearch               = [bool]$chkSvcSearch.Checked
            CreateWebApp            = [bool]$chkCreateWebApp.Checked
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

        return @{
            Action              = $ActionVal
            EditionCode         = $activeEdCodeWiz
            InstallMode         = $InstallMode
            FarmOperation       = $finalOp
            IsNewFarm           = ($finalOp -eq "Create")
            Server              = $aliasUse
            TargetServer        = $parsedSrv.Target
            Database            = $txtDb.Text.Trim()
            AdminContentDb      = $txtAdminDb.Text.Trim()
            User                = $txtUser.Text.Trim()
            Password            = $txtPass.Text
            Passphrase          = $txtPassphrase.Text
            AuthMode            = $authVal
            Port                = $portVal
            HostCentralAdmin    = [bool]$chkHostCa.Checked
            ServerRole          = (& $GetSelectedServerRoleCode)
            DataLocation        = $txtData.Text.Trim()
            SkipHelpCollections = [bool]$chkSkipHelp.Checked
            SaveConfigPath      = $saveP
            Stage2Executed      = [bool]$script:WizardStage2Executed
            PostFarmConfig      = (& $BuildStage2Spec)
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
            if ([string]::IsNullOrWhiteSpace($txtUser.Text) -or (Test-SPLooksLikeFilePath -Value $txtUser.Text)) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrBadUser" "Enter a valid farm service account (DOMAIN\user)." "Podaj prawid$([char]0x0142)owe konto us$([char]0x0142)ug farmy (DOMENA\u$([char]0x017C)ytkownik)."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtUser.Focus(); return $false
            }
            if ([string]::IsNullOrEmpty($txtPass.Text)) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrEmptyPass" "Enter the farm service account password." "Podaj has$([char]0x0142)o konta us$([char]0x0142)ug farmy."), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtPass.Focus(); return $false
            }
            if (Test-SPLooksLikeFilePath -Value $txtPass.Text) {
                [System.Windows.Forms.MessageBox]::Show($form, (& $WStr "WizardErrPathInPass" "The Farm Account Password field contains a folder path instead of a password!" "Pole 'Has$([char]0x0142)o konta farmy' zawiera $([char]0x015B)cie$([char]0x017C)k$([char]0x0119) do folderu zamiast has$([char]0x0142)a!"), $errTitle, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
                $tabMain.SelectedTab = $tabConfig; $txtPass.Focus(); return $false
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
        return $true
    }

    $SetBusyUi = {
        param([bool]$Busy)
        $script:WizardIsBusy = $Busy
        $btnExecRunNow.Enabled = (-not $Busy)
        $btnRunCli.Enabled = (-not $Busy)
        $btnLaunchUi.Enabled = (-not $Busy)
        $btnRunFarmCfgNow.Enabled = (-not $Busy)
        $btnRunCuUpgrade.Enabled = (-not $Busy)
        $btnToolClearCache.Enabled = (-not $Busy)
        $btnToolRepairDc.Enabled = ((-not $Busy) -and ($hiveShort -ne "14"))
        $btnToolRepairSvc.Enabled = (-not $Busy)
        $btnToolDisconnect.Enabled = (-not $Busy)
        $btnExecStop.Enabled = $Busy
        [System.Windows.Forms.Application]::DoEvents()
    }

    $RunStage2FarmConfigLive = {
        if (-not (Get-Command Build-SPFarmConfigScript -ErrorAction SilentlyContinue)) { return $false }
        $spec = & $BuildStage2Spec
        $scriptText = Build-SPFarmConfigScript -Spec $spec -EditionCode $activeEdCodeWiz -HiveShort $hiveShort -UseEnvironmentSecrets
        $stage2Secrets = @{
            SPWIZ_ACC_PASS        = [string]$spec.AccountPassword
            SPWIZ_FARM_PASSPHRASE = [string]$spec.FarmPassphrase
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
        $masked = [regex]::Replace($masked, "(?i)(SPWIZ_(?:ACC_PASS|FARM_PASSPHRASE)\s*=\s*)'(?:''|[^'])*'", '$1''********''')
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
            & $AppendExecLog "=== CU / PU UPGRADE PIPELINE (PSConfig B2B + DB.Upgrade() / Upgrade-SPContentDatabase + Get-SPProduct) ===" "Cyan"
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
`$dbs = @(Get-SPDatabase | Where-Object { `$_.NeedsUpgrade })
Write-Output "[INFO] Databases needing upgrade: `$(`$dbs.Count)"
foreach (`$d in `$dbs) {
    Write-Output "[INFO] Upgrading database: `$(`$d.Name)..."
    try {
        if ((`$d -is [Microsoft.SharePoint.Administration.SPContentDatabase]) -and (Get-Command Upgrade-SPContentDatabase -ErrorAction SilentlyContinue)) {
            Upgrade-SPContentDatabase -Identity `$d -Confirm:`$false | Out-Null
        } else {
            `$d.Upgrade(`$true)
        }
        Write-Output "[OK] Upgraded `$(`$d.Name)"
    } catch { Write-Output "[ERROR] `$(`$d.Name): `$(`$_.Exception.Message)" }
}
if ($doContentUpg) {
    foreach (`$cdb in @(Get-SPContentDatabase -ErrorAction SilentlyContinue | Where-Object { `$_.NeedsUpgrade })) {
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
        foreach ($li in $lvSqlDbs.Items) {
            $meta = $li.Tag
            if ($meta -and (-not $meta.IsActiveConfigDb) -and ($meta.Name -match '^(?i)(SharePoint_Config|SharePoint_AdminContent)')) {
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

    $RefreshPreview = {
        $op = & $GetSelectedFarmOp
        $parsedP = Resolve-SqlAliasAndTarget -InputText $txtServer.Text.Trim() -CurrentMode $InstallMode
        $srvAlias = if ($InstallMode -eq "2") { "localhost\SHAREPOINT" } else { $parsedP.Alias }
        $authP = if ($cmbAuth.SelectedIndex -eq 1) { "Negotiate" } else { "NTLM" }
        $portP = 8080; $null = [int]::TryParse($txtPort.Text.Trim(), [ref]$portP)
        $txtCmdPreview.Text = Build-SPPsConfigPreviewLines -FarmOperation $op -ServerAlias $srvAlias -ConfigDb $txtDb.Text.Trim() -AdminDb $txtAdminDb.Text.Trim() -User $txtUser.Text.Trim() -AuthProvider $authP -Port $portP -HostCentralAdmin ([bool]$chkHostCa.Checked) -UseMinRole $supportsMinRole -ServerRole (& $GetSelectedServerRoleCode) -SkipHelpCollections ([bool]$chkSkipHelp.Checked) -EditionCode $activeEdCodeWiz
    }

    $SyncControlStates = {
        $op = & $GetSelectedFarmOp
        $isCreate = ($op -eq "Create"); $isConnect = ($op -eq "Connect"); $isStandalone = ($op -eq "Standalone"); $isUpgrade = ($op -eq "UpgradeRepair"); $isDisconnect = ($op -eq "Disconnect")
        $txtServer.Enabled = ($isCreate -or $isConnect); $btnCliConfig.Enabled = ($isCreate -or $isConnect); $btnTestPreflight.Enabled = (-not $isDisconnect)
        $txtDb.Enabled = ($isCreate -or $isConnect); $txtAdminDb.Enabled = $isCreate
        $txtUser.Enabled = ($isCreate -or $isConnect); $txtPass.Enabled = ($isCreate -or $isConnect)
        $txtPassphrase.Enabled = ($isCreate -or $isConnect); $txtPassphraseConfirm.Enabled = $isCreate
        $chkShowPass.Visible = (-not $isStandalone)
        $cmbServerRole.Enabled = ($supportsMinRole -and ($isCreate -or $isConnect))
        if ($isCreate) { $chkHostCa.Checked = $true; $chkHostCa.Enabled = $false }
        elseif ($isConnect -or $isUpgrade) { $chkHostCa.Enabled = $true }
        else { $chkHostCa.Checked = $false; $chkHostCa.Enabled = $false }
        $caEn = ($chkHostCa.Checked -and ($isCreate -or $isConnect -or $isUpgrade))
        $cmbAuth.Enabled = $caEn; $txtPort.Enabled = $caEn; $btnRandPort.Enabled = $caEn
        $dataEn = ($isCreate -or $isConnect -or $isUpgrade)
        $txtData.Enabled = $dataEn; $btnBrowseData.Enabled = $dataEn; $btnResetData.Enabled = $dataEn; $chkSkipHelp.Enabled = $dataEn
        if ($isStandalone) {
            $txtUser.Text = 'NT AUTHORITY\NetworkService'; $txtPass.Text = ''; $txtPassphrase.Text = ''; $txtPassphraseConfirm.Text = ''; $txtServer.Text = 'localhost\SHAREPOINT'
            $lblHintPass.Location = New-Object System.Drawing.Point(194, 124); $lblHintPass.Size = New-Object System.Drawing.Size(($grpW - 206), 18)
        } else {
            $lblHintPass.Location = New-Object System.Drawing.Point(344, 124); $lblHintPass.Size = New-Object System.Drawing.Size(($grpW - 356), 18)
        }
        if (-not $script:WizardExecutedLiveSuccess) {
            $btnRunCli.BackColor = if ($isDisconnect) { [System.Drawing.Color]::FromArgb(185, 28, 28) } else { [System.Drawing.Color]::FromArgb(2, 132, 199) }
        }
        & $RefreshPassphraseIndicators
        & $RefreshPreview
    }

    $rbNewFarm.add_CheckedChanged({ if ($rbNewFarm.Checked) { $chkHostCa.Checked = $true }; & $SyncControlStates })
    $rbJoinFarm.add_CheckedChanged({ if ($rbJoinFarm.Checked) { $chkHostCa.Checked = $false }; & $SyncControlStates })
    $rbUpgradeFarm.add_CheckedChanged({ if ($rbUpgradeFarm.Checked) { $chkHostCa.Checked = $false }; & $SyncControlStates })
    $rbDisconnectFarm.add_CheckedChanged({ if ($rbDisconnectFarm.Checked) { $chkHostCa.Checked = $false }; & $SyncControlStates })
    $chkHostCa.add_CheckedChanged({ & $SyncControlStates })
    $chkSkipHelp.add_CheckedChanged({ & $RefreshPreview })
    $cmbAuth.add_SelectedIndexChanged({ & $RefreshPreview })
    $cmbServerRole.add_SelectedIndexChanged({ & $RefreshPreview })
    $txtServer.add_TextChanged({ & $RefreshPreview })
    $txtDb.add_TextChanged({ & $RefreshPreview })
    $txtAdminDb.add_TextChanged({ & $RefreshPreview })
    $txtUser.add_TextChanged({ & $RefreshPreview })
    $txtPort.add_TextChanged({ & $RefreshPreview })
    $txtPassphrase.add_TextChanged({ & $RefreshPassphraseIndicators })
    $txtPassphraseConfirm.add_TextChanged({ & $RefreshPassphraseIndicators })

    $btnTestPreflight.add_Click({
        $op = & $GetSelectedFarmOp
        $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
        $lblDiagStatus.Text = & $WStr "WizardPreflightRunning" "Running pre-flight checks (SQL, credentials, CA port)..." "Trwa diagnostyka wst$([char]0x0119)pna (SQL, po$([char]0x015B)wiadczenia, port CA)..."
        $form.Refresh()
        $notes = New-Object System.Collections.Generic.List[string]; $hasErr = $false; $hasWarn = $false
        $parsedT = Resolve-SqlAliasAndTarget -InputText $txtServer.Text.Trim() -CurrentMode $InstallMode
        $sqlTarget = if ($InstallMode -eq "2") { "localhost\SHAREPOINT" } else { $parsedT.Target }
        $sqlRes = Test-SPWizardSqlPreflight -TargetServer $sqlTarget -ConfigDbName $txtDb.Text.Trim() -AdminDbName $txtAdminDb.Text.Trim()
        if ($sqlRes.Connected) {
            if ($sqlRes.HasDbCreator -and $sqlRes.HasSecAdmin) { $notes.Add("SQL OK ($($sqlRes.SqlVersion))") }
            else { $hasErr = $true; $notes.Add("SQL: missing dbcreator/securityadmin") }
            if ($op -eq "Create" -and ($sqlRes.ConfigDbExists -or $sqlRes.AdminDbExists)) { $hasWarn = $true; $notes.Add("DB exists on SQL (see Tab 4)!") }
            elseif ($op -eq "Connect" -and (-not $sqlRes.ConfigDbExists)) { $hasErr = $true; $notes.Add("ConfigDB not found!") }
        } else {
            $hasErr = $true; $sErr = if ($sqlRes.ErrorMessage.Length -gt 55) { $sqlRes.ErrorMessage.Substring(0, 55) + "..." } else { $sqlRes.ErrorMessage }
            $notes.Add("SQL ERR: $sErr")
        }
        if ($op -in @("Create", "Connect")) {
            if ((Test-SPLooksLikeFilePath -Value $txtPass.Text) -or (Test-SPLooksLikeFilePath -Value $txtPassphrase.Text)) { $hasErr = $true; $notes.Add("PATH IN PASSWORD FIELD!") }
            elseif (Test-SPWizardCredentials -Account $txtUser.Text.Trim() -Password $txtPass.Text) { $notes.Add("Account OK") }
            else { $hasWarn = $true; $notes.Add("Account logon check failed") }
        }
        if ($chkHostCa.Checked -and $op -in @("Create", "Connect", "UpgradeRepair")) {
            $pTest = 0
            if ([int]::TryParse($txtPort.Text.Trim(), [ref]$pTest) -and $pTest -ge 1 -and $pTest -le 65535) {
                if (Test-SPWizardPortAvailable -Port $pTest) { $notes.Add("Port $pTest free") } else { $hasWarn = $true; $notes.Add("Port $pTest in use!") }
            } else { $hasErr = $true; $notes.Add("Invalid CA port") }
        }
        if ($hasErr) { $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28); $lblDiagStatus.Text = "[ERR] " + ($notes -join " | ") }
        elseif ($hasWarn) { $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9); $lblDiagStatus.Text = "[WARN] " + ($notes -join " | ") }
        else { $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52); $lblDiagStatus.Text = "[OK] " + ($notes -join " | ") }
    })

    $btnLoadJson.add_Click({
        $ofd = New-Object System.Windows.Forms.OpenFileDialog
        try {
            $ofd.Filter = "JSON Config (*.json)|*.json|All files (*.*)|*.*"
            if (Test-Path -LiteralPath $stateDir) { $ofd.InitialDirectory = $stateDir }
            if ($ofd.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $loaded = Get-Content -LiteralPath $ofd.FileName -Raw -Encoding UTF8 | ConvertFrom-Json
                if ($loaded) {
                    if ($loaded.PSObject.Properties['Server'] -and $loaded.Server) {
                        $txtServer.Text = if ($loaded.PSObject.Properties['TargetServer'] -and $loaded.TargetServer -and ($loaded.Server -notlike '*(*)*')) { "$($loaded.Server) ($($loaded.TargetServer))" } else { [string]$loaded.Server }
                    }
                    if ($loaded.PSObject.Properties['Database'] -and $loaded.Database) { $txtDb.Text = [string]$loaded.Database }
                    if ($loaded.PSObject.Properties['AdminContentDb'] -and $loaded.AdminContentDb) { $txtAdminDb.Text = [string]$loaded.AdminContentDb }
                    if ($loaded.PSObject.Properties['User'] -and $loaded.User -and -not (Test-SPLooksLikeFilePath -Value ([string]$loaded.User))) { $txtUser.Text = [string]$loaded.User }
                    if ($loaded.PSObject.Properties['Port'] -and $loaded.Port) { $txtPort.Text = [string]$loaded.Port }
                    if ($loaded.PSObject.Properties['AuthMode'] -and $loaded.AuthMode) { $cmbAuth.SelectedIndex = if ([string]$loaded.AuthMode -match 'Kerberos|Negotiate') { 1 } else { 0 } }
                    if ($loaded.PSObject.Properties['DataLocation'] -and $loaded.DataLocation) { $txtData.Text = [string]$loaded.DataLocation }
                    if ($loaded.PSObject.Properties['HostCentralAdmin'] -and $null -ne $loaded.HostCentralAdmin -and $chkHostCa.Enabled) { $chkHostCa.Checked = [bool]$loaded.HostCentralAdmin }
                    if ($loaded.PSObject.Properties['SkipHelpCollections'] -and $null -ne $loaded.SkipHelpCollections) { $chkSkipHelp.Checked = [bool]$loaded.SkipHelpCollections }
                    if ($supportsMinRole -and $loaded.PSObject.Properties['ServerRole'] -and $loaded.ServerRole) {
                        for ($ri = 0; $ri -lt $validMinRoles.Count; $ri++) { if ($validMinRoles[$ri].Code -ieq [string]$loaded.ServerRole) { $cmbServerRole.SelectedIndex = $ri; break } }
                    }
                    if (-not $isExistingFarm -and $loaded.PSObject.Properties['IsNewFarm'] -and $null -ne $loaded.IsNewFarm) {
                        if ([bool]$loaded.IsNewFarm) { $rbNewFarm.Checked = $true } elseif ($canJoin) { $rbJoinFarm.Checked = $true }
                    }
                    $lblDiagStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                    $lblDiagStatus.Text = "Loaded profile: $(Split-Path -Leaf $ofd.FileName)"
                    & $SyncControlStates
                }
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
        if ($chkRunInWizard.Checked) {
            & $ExecutePsConfigLiveInWizard
            return
        }
        if (-not (& $ValidateTab1Inputs)) { return }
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
        $subLine2 = if ($isExistingFarm) {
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
        foreach ($mi in $cmsLangs.Items) { if ($mi.Tag) { $mi.Checked = ($mi.Tag -ieq $normCult) } }

        # Tabs
        $tabConfig.Text  = & $WStr "WizardTabConfig"  "1. Farm Config (PSConfig 1:1)"      "1. Konfiguracja farmy (PSConfig 1:1)"
        $tabExec.Text    = & $WStr "WizardTabExec"    "2. Execution & PSCDiagnostics"      "2. Wykonanie i Analiza Log$([char]0x00F3)w"
        $tabFarmCfg.Text = & $WStr "WizardTabFarmCfg" "3. Farm Services & Site"            "3. Us$([char]0x0142)ugi Farmy i Witryna"
        $tabMaint.Text   = & $WStr "WizardTabMaint"   "4. Repair, CU Upgrade & Cleanup"    "4. Naprawa, Upgrade CU i Czyszczenie"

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
        $grpDb.Text = & $WStr "WizardGrpDb" "Database Settings (SQL Server)" "Parametry bazy danych (SQL Server)"
        $lblServer.Text = if ($t -and $t.LblSrv) { [string]$t.LblSrv } else { "SQL Server / Instance:" }
        $lblDb.Text = & $WStr "WizardLblConfigDb" "Configuration Database:" "Baza konfiguracyjna:"
        $lblAdminDb.Text = & $WStr "WizardLblAdminDb" "Admin Content Database:" "Baza Administracji:"
        $btnTestPreflight.Text = & $WStr "WizardBtnPreflight" "Pre-Flight Check" "Testuj SQL..."

        $grpCreds.Text = & $WStr "WizardGrpCreds" "Farm Credentials and Security" "Po$([char]0x015B)wiadczenia farmy (Konta i has$([char]0x0142)a)"
        $lblUser.Text = & $WStr "WizardLblFarmUser" "Farm Account (User):" "Konto farmy (User):"
        $lblPass.Text = & $WStr "WizardLblFarmPass" "Farm Account Password:" "Has$([char]0x0142)o konta farmy:"
        $lblPassphrase.Text = & $WStr "WizardLblPassphrase" "Farm Passphrase:" "Passphrase farmy:"
        $lblPassphraseConfirm.Text = & $WStr "WizardLblPassphraseConfirm" "Confirm Passphrase:" "Potwierd$([char]0x017A) Passphrase:"
        $chkShowPass.Text = & $WStr "WizardChkShowPass" "Show passwords" "Poka$([char]0x017C) has$([char]0x0142)a"
        $lblHintPass.Text = if ($InstallMode -eq "2") {
            & $WStr "WizardHintStandalone" "NT AUTHORITY\NetworkService (Stand-alone mode does not require farm password)" "NT AUTHORITY\NetworkService (tryb Stand-alone nie wymaga has$([char]0x0142)a farmy)"
        } else {
            & $WStr "WizardHintPassphrase" "Passphrase: min. 8 chars, 3 of 4 classes (A-Z, a-z, 0-9, !@#)" "Passphrase: min. 8 znak$([char]0x00F3)w, 3 z 4 klas (A-Z, a-z, 0-9, !@#)"
        }

        $grpOpts.Text = & $escMn (& $WStr "WizardGrpOpts" "Server Role, Central Administration & Data Location" "Rola serwera, Centralna Administracja i lokalizacja danych")
        $lblServerRole.Text = & $WStr "WizardLblServerRole" "Server Role (MinRole):" "Rola serwera (MinRole):"
        $chkHostCa.Text = & $WStr "WizardChkHostCa" "Host Central Administration on this server" "Hostuj Centraln$([char]0x0105) Administracj$([char]0x0119) na tym serwerze"
        $lblAuth.Text = & $WStr "WizardLblAuth" "CA Authentication:" "Autentykacja CA:"
        $lblPort.Text = & $WStr "WizardLblPort" "CA Port:" "Port CA:"
        $btnRandPort.Text = & $WStr "WizardBtnRandPort" "Random port" "Losowy port"
        $lblData.Text = & $WStr "WizardLblDataLoc" "Data Location:" "Folder danych (Data Location):"
        if ($t -and $t.BtnBrowse) { $btnBrowseData.Text = [string]$t.BtnBrowse } else { $btnBrowseData.Text = "Browse..." }
        $btnResetData.Text = & $WStr "WizardBtnDefault" "Default" "Domy$([char]0x015B)lny"
        $chkSkipHelp.Text = & $WStr "WizardChkSkipHelp" "Skip helpcollections -installall (faster)" "Pomi$([char]0x0144) helpcollections -installall (szybciej)"
        $chkSaveJson.Text = & $WStr "WizardChkSaveJson" "Save configuration to JSON (sp_farm_config.json)" "Zapisz konfiguracj$([char]0x0119) do pliku JSON (sp_farm_config.json)"
        $btnLoadJson.Text = & $WStr "WizardBtnLoadJson" "Load JSON..." "Wczytaj JSON..."
        $grpPreview.Text = & $escMn (& $WStr "WizardGrpPreview" "Pre-Flight Status & PSConfig Command Preview" "Status wst$([char]0x0119)pny i podgl$([char]0x0105)d polece$([char]0x0144) PSConfig")
        $btnCopyCmd.Text = & $WStr "WizardBtnCopyCli" "Copy CLI" "Kopiuj CLI"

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
            $null = $cmbServerRole.Items.Add($(if ($isPlUi) { "Nie dotyczy (SharePoint 2010/2013 - Hive $hiveShort)" } else { "N/A (SharePoint 2010/2013 - Hive $hiveShort)" }))
            $cmbServerRole.SelectedIndex = 0
        }

        # Tab 2
        if ([string]::IsNullOrWhiteSpace($lblExecStatus.Text)) {
            $lblExecStatus.Text = & $WStr "WizardExecReady" "Ready to execute PSConfig or analyze the latest PSCDiagnostics_*.log." "Gotowy do uruchomienia PSConfig lub analizy ostatniego pliku PSCDiagnostics_*.log."
        }
        $btnExecRunNow.Text    = & $WStr "WizardExecBtnRun" "Run PSConfig Live" "Uruchom PSConfig (na $([char]0x017C)ywo)"
        $btnExecStop.Text      = & $WStr "WizardExecBtnStop" "Stop" "Zatrzymaj"
        $btnAnalyzeErr.Text    = & $WStr "WizardExecBtnAnalyze" "Analyze Last PSConfig Error" "Analizuj ostatni b$([char]0x0142)$([char]0x0105)d PSConfig"
        $btnOpenPscLog.Text    = & $WStr "WizardExecBtnOpenLog" "Open PSCDiagnostics.log" "Otw$([char]0x00F3)rz PSCDiagnostics.log"
        $btnCopyReport.Text    = & $WStr "WizardExecBtnCopyRep" "Copy Report" "Kopiuj raport"
        $btnClearExecLog.Text  = & $WStr "WizardExecBtnClear" "Clear" "Wyczy$([char]0x015B)$([char]0x0107)"
        $lblLiveConsoleHdr.Text = & $WStr "WizardExecConsoleHdr" "Live PSConfig / PowerShell Execution Output:" "Strumie$([char]0x0144) wyj$([char]0x015B)cia PSConfig / PowerShell na $([char]0x017C)ywo:"
        $lblDiagPanelHdr.Text   = & $WStr "WizardExecDiagHdr" "PSCDiagnostics Error Analyzer (Root Cause & Remediation):" "Analizator b$([char]0x0142)$([char]0x0119)d$([char]0x00F3)w PSCDiagnostics (przyczyna i rozwi$([char]0x0105)zanie):"

        # Tab 3
        $grpManaged.Text       = & $WStr "WizardFarmGrpManaged" "1. Managed Accounts Registration (New-SPManagedAccount)" "1. Rejestracja kont zarz$([char]0x0105)dzanych (New-SPManagedAccount)"
        $chkRegAppPool.Text    = & $WStr "WizardFarmChkAppPool" "Register Web AppPool:" "Zarejestruj konto AppPool:"
        $chkRegServices.Text   = & $WStr "WizardFarmChkSvcAcct" "Register Services Account:" "Zarejestruj konto us$([char]0x0142)ug:"
        $chkRegSearch.Text     = & $WStr "WizardFarmChkSearchAcct" "Register Search Account:" "Zarejestruj konto Search:"
        $lblMaCrawl.Text       = & $WStr "WizardFarmLblCrawlAcct" "Search Crawler (AD only):" "Crawler Search (tylko AD):"
        $chkRegFarm.Text       = & $WStr "WizardFarmChkFarmAcct" "Also register Farm Account as Managed Account" "Zarejestruj r$([char]0x00F3)wnie$([char]0x017C) konto farmy jako Managed Account"
        $lblMaPassHint.Text    = & $WStr "WizardFarmMaPassHint" "Uses account password from Tab 1 (idempotent - skips existing accounts)." "U$([char]0x017C)ywa has$([char]0x0142)a z zak$([char]0x0142)adki 1 (pomija ju$([char]0x017C) zarejestrowane konta)."
        $grpSvcApps.Text       = & $WStr "WizardFarmGrpSvcApps" "2. Service Applications (Clean SQL DB names - zero GUID suffixes)" "2. Aplikacje us$([char]0x0142)ug (czyste nazwy baz SQL bez GUID)"
        $lblDbPrefix.Text      = & $WStr "WizardFarmLblDbPrefix" "SQL Database Prefix:" "Prefiks baz SQL:"
        $lblSvcAppPool.Text    = & $WStr "WizardFarmLblSvcPool" "Service App Pool Name:" "Pula aplikacji us$([char]0x0142)ug:"
        $grpWebApp.Text        = & $escMn (& $WStr "WizardFarmGrpWebApp" "3. First Web Application & Root Site Collection" "3. Pierwsza Aplikacja Webowa i Kolekcja Witryn")
        $chkCreateWebApp.Text  = & $WStr "WizardFarmChkCreateWa" "Create first Web Application and Root Site Collection (idempotent)" "Utw$([char]0x00F3)rz pierwsz$([char]0x0105) aplikacj$([char]0x0119) Web i g$([char]0x0142)$([char]0x00F3)wn$([char]0x0105) kolekcj$([char]0x0119) witryn"
        $lblWaName.Text        = & $WStr "WizardFarmLblWaName" "Web Application Name:" "Nazwa aplikacji Web:"
        $lblWaPort.Text        = & $WStr "WizardFarmLblWaPort" "Port:" "Port:"
        $lblWaHost.Text        = & $WStr "WizardFarmLblWaHost" "Host Header (optional):" "Host Header (opcjonalny):"
        $lblWaAuth.Text        = & $WStr "WizardFarmLblWaAuth" "Authentication:" "Uwierzytelnianie:"
        $lblWaDb.Text          = & $WStr "WizardFarmLblWaDb" "Content DB Name:" "Baza zawarto$([char]0x015B)ci:"
        $lblSiteTitle.Text     = & $WStr "WizardFarmLblSiteTitle" "Root Site Title:" "Tytu$([char]0x0142) witryny:"
        $lblSiteAdmin1.Text    = & $WStr "WizardFarmLblAdmin1" "Primary Site Admin:" "G$([char]0x0142)$([char]0x00F3)wny admin witryny:"
        $lblSiteAdmin2.Text    = & $WStr "WizardFarmLblAdmin2" "Secondary Admin:" "Drugi admin (opc.):"
        $lblSiteTpl.Text       = & $WStr "WizardFarmLblTpl" "Site Template:" "Szablon witryny:"
        $lblSiteLang.Text      = & $WStr "WizardFarmLblLang" "Language:" "J$([char]0x0119)zyk:"
        $lblWaNote.Text        = & $WStr "WizardFarmWaNote" "Note: Replaces the browser-based SharePoint Farm Configuration Wizard without creating GUID-suffixed SQL databases. For HTTPS (SSL), bind a valid TLS certificate in IIS after creation." "Uwaga: Zast$([char]0x0119)puje przegl$([char]0x0105)darkowy Farm Configuration Wizard i tworzy czyste nazwy baz SQL bez GUID. Dla HTTPS (SSL) przypisz certyfikat TLS w IIS po utworzeniu."
        $chkRunFarmAfterPsConfig.Text = & $WStr "WizardFarmChkAutoRun" "Run automatically right after PSConfig succeeds" "Uruchom automatycznie zaraz po zako$([char]0x0144)czeniu PSConfig"
        $btnPreviewFarmPs.Text = & $WStr "WizardFarmBtnPreview" "Preview PS Script" "Podgl$([char]0x0105)d skryptu PS"
        $btnRunFarmCfgNow.Text = & $WStr "WizardFarmBtnRunNow" "Run Farm Config Now (PowerShell)" "Wykonaj konfiguracj$([char]0x0119) farmy teraz"

        # Tab 4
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
        $lblToolsNote.Text        = & $WStr "WizardMaintToolsNote" "All maintenance actions stream live output to Tab 2 ('Execution & PSCDiagnostics')." "Wszystkie narz$([char]0x0119)dzia wy$([char]0x015B)wietlaj$([char]0x0105) log na $([char]0x017C)ywo w zak$([char]0x0142)adce 2 ('Wykonanie i Analiza Log$([char]0x00F3)w')."

        # Footer
        $chkRunInWizard.Text = & $WStr "WizardChkRunInWiz" "Execute live in this window" "Wykonaj na $([char]0x017C)ywo w tym oknie"
        $btnCancel.Text = & $WStr "WizardBtnCancel" "Cancel" "Anuluj"
        if ($script:WizardExecutedLiveSuccess) {
            $btnRunCli.Text = & $WStr "WizardBtnFinishClose" "Finish & Continue" "Zako$([char]0x0144)cz i kontynuuj"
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
        $toolTip.SetToolTip($btnTestPreflight, (& $WStr "WizardTipPreflight" "Verify SQL connection, dbcreator/securityadmin roles, DB conflicts, account logon, and CA port." "Sprawd$([char]0x017A) SQL, role dbcreator/securityadmin, obecno$([char]0x015B)$([char]0x0107) baz, logowanie konta i port CA."))
        if (Get-Command Register-SPToolTipReArm -ErrorAction SilentlyContinue) {
            Register-SPToolTipReArm -ToolTip $toolTip -Control $btnCliConfig
            Register-SPToolTipReArm -ToolTip $toolTip -Control $btnTestPreflight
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

            # Tab 3: Farm Services & Site
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkRegAppPool, $txtMaAppPool)      -Key "AccAppPool"              -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkRegServices, $txtMaServices)    -Key "AccServices"             -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkRegSearch, $txtMaSearch)        -Key "AccSearch"               -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($lblMaCrawl, $txtMaCrawl)           -Key "AccCrawl"                -Language $Lang
            Set-SPFieldToolTip -ToolTip $toolTip -Controls @($chkRegFarm)                        -Key "WizardRegFarmMa"         -Language $Lang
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

    foreach ($tpRes in @($tabConfig, $tabExec, $tabFarmCfg, $tabMaint)) {
        $tpRes.ResumeLayout($false)
    }
    $tabMain.ResumeLayout($false)
    $form.ResumeLayout($true)

    $form.CancelButton = $btnCancel
    $form.Add_Shown({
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

    if ($configResult.Action -in @("LaunchGuiWizard", "RunCliConfig", "AlreadyExecuted")) {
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
