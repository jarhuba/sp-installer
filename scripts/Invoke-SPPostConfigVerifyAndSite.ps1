<#
.SYNOPSIS
    Verifies SharePoint and Windows services, repairs common post-install Event Viewer issues,
    provisions the default sample site (if missing), and launches Central Administration and the sample site.

.DESCRIPTION
    Executed as the final installation pipeline stage (sp-postconfig-verify-and-site) after PSConfig,
    or standalone by the administrator. Performs:
      1. Schannel TLS 1.0/1.1/1.2 compatibility check (prevents Search SQLOLEDB / Schannel 36871/36888 errors).
      2. Local security group memberships (WSS_ADMIN_WPG, WSS_WPG, Performance Monitor/Log Users).
      3. SQL Server database permissions verification (sysadmin / db_owner on all SharePoint databases).
      4. SharePoint service instances & Windows services verification (SPAdminV4, SPTimerV4, SPTraceV4,
         W3SVC, WAS, OSearch15/16, SPSearchHostController, AppFabricCachingService).
      5. IIS Application Pools and Web Sites verification (Central Administration & Port 80 site).
      6. Default Sample Site verification / provisioning (-cmd evalprovision / sampledata or New-SPWebApplication + New-SPSite).
      7. HTTP warm-up, Desktop shortcuts creation, and launching Central Administration & Sample Site in browser.

.PARAMETER InstallMode
    Installation mode: "1" (Complete), "2" (Stand-alone), "3" (Single-Server Farm).

.PARAMETER LaunchBrowser
    Opens Central Administration and the default Sample Site in the browser when verification completes.

.NOTES
    File Name: Invoke-SPPostConfigVerifyAndSite.ps1
    Requires:  PowerShell 5.1+ (Administrator privileges)
#>
[CmdletBinding()]
param(
    [string]$InstallMode = "",
    [string]$StateDir = "",
    [Alias("Lang", "UiLanguage")]
    [string]$Language = "",
    [object]$GuiController = $null,
    [switch]$LaunchBrowser = $true
)

$ErrorActionPreference = "Continue"

$scriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }
$projectRoot = Split-Path -Parent $scriptDir
foreach ($modRel in @("modules\SPInstaller.Core.ps1", "modules\SPInstaller.State.ps1", "modules\SPInstaller.Catalog.ps1", "modules\SPInstaller.SqlDiagnostics.ps1", "modules\SPInstaller.ConfigWizard.ps1")) {
    $modPath = Join-Path $scriptDir $modRel
    if (Test-Path -LiteralPath $modPath) { . $modPath }
}

if ([string]::IsNullOrWhiteSpace($StateDir)) {
    if (Get-Command Resolve-SPStateDirectory -ErrorAction SilentlyContinue) {
        $StateDir = Resolve-SPStateDirectory -ProjectRoot $projectRoot
    } else {
        $StateDir = Join-Path $projectRoot "config\state"
        if (-not (Test-Path -LiteralPath $StateDir) -and (Test-Path -LiteralPath "C:\Users\Public\SP2013_State")) {
            $StateDir = "C:\Users\Public\SP2013_State"
        }
    }
}
if (Get-Command Initialize-SPLocalization -ErrorAction SilentlyContinue) {
    $null = Initialize-SPLocalization -Language $Language -ProjectRoot $projectRoot -StateDir $StateDir
}

$activeGuiCtrl = $GuiController
if (-not $activeGuiCtrl) {
    for ($sc = 1; $sc -le 5; $sc++) {
        $candGui = try { Get-Variable -Name "GUIController" -Scope $sc -ValueOnly -ErrorAction SilentlyContinue } catch { $null }
        if ($candGui) { $activeGuiCtrl = $candGui; break }
    }
}

function Set-PostConfigProgress {
    param(
        [double]$Percent,
        [string]$StatusText
    )
    if ($activeGuiCtrl) {
        try {
            $activeGuiCtrl.SetSubProgress($Percent, $StatusText)
        } catch { $null = $_ }
    }
}

function Write-PostConfigLog {
    param(
        [string]$Message,
        [string]$Level = "Info"
    )
    if (Get-Command Write-InstallLog -ErrorAction SilentlyContinue) {
        Write-InstallLog $Message $Level
    } else {
        $color = switch ($Level) {
            "Success" { [ConsoleColor]::Green }
            "Warning" { [ConsoleColor]::Yellow }
            "Error"   { [ConsoleColor]::Red }
            "Cyan"    { [ConsoleColor]::Cyan }
            default   { [ConsoleColor]::Gray }
        }
        if (Get-Command Write-SPConsole -ErrorAction SilentlyContinue) {
            Write-SPConsole -Text "[PostConfig] $Message" -Color $color
        } else {
            Write-Host "[PostConfig] $Message" -ForegroundColor $color
        }
    }
}

Set-PostConfigProgress -Percent 3.0 -StatusText "PostConfig: Initializing SharePoint post-configuration checks..."
Write-PostConfigLog "Starting post-configuration verification of SharePoint services, Event Viewer health, Central Administration, and sample site..." "Cyan"

$hiveInfo = if (Get-Command Get-SPInstalledHiveInfo -ErrorAction SilentlyContinue) { Get-SPInstalledHiveInfo } else { $null }
$spHive = if ($hiveInfo -and $hiveInfo.Hive) { [string]$hiveInfo.Hive } else { "15" }
if (-not $hiveInfo) {
    foreach ($h in @("16", "15", "14")) {
        $regCfg = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$h.0\Secure\ConfigDB" -ErrorAction SilentlyContinue
        if ($regCfg -and $regCfg.dsn) {
            $spHive = $h
            break
        }
    }
    if ($spHive -eq "15" -and -not (Test-Path -LiteralPath "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\15.0\Secure\ConfigDB")) {
        foreach ($hFallback in @("16", "15", "14")) {
            if (Test-Path -LiteralPath "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$hFallback\BIN\psconfig.exe") {
                $spHive = $hFallback
                break
            }
        }
    }
}

if ($spHive -eq "15" -and [int][Environment]::OSVersion.Version.Build -ge 17763) {
    $_spShimDllPost = Get-ChildItem -Path "$env:WINDIR\Microsoft.NET\assembly\GAC_MSIL\SP2013.ReOpenFileShim" -Recurse -File -Filter "SP2013.ReOpenFileShim.dll" -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($_spShimDllPost) {
        try {
            [void][System.Reflection.Assembly]::Load([System.Reflection.AssemblyName]::GetAssemblyName($_spShimDllPost.FullName))
            $null = [SP2013.ReOpenFileShim.ReOpenFileShimInstaller]::EnsureInstalled()
        } catch { $null = $_ }
    }
}

$csPost = try { Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue } catch { $null }
if (-not $csPost) { $csPost = try { Get-WmiObject Win32_ComputerSystem -ErrorAction SilentlyContinue } catch { $null } }
$isDomainJoinedPost = if ($csPost) { [bool]$csPost.PartOfDomain } else { $false }
$isDcPost = if ($csPost) { ([int]$csPost.DomainRole -ge 4) } else { $false }
$domNetBiosPost = ""
if ($isDomainJoinedPost -or $isDcPost) {
    $candEnvDomPost = [string]$env:USERDOMAIN
    if ($candEnvDomPost -and ($candEnvDomPost -ine $env:COMPUTERNAME) -and ($candEnvDomPost -notin @("NT AUTHORITY", "BUILTIN", "WORKGROUP", ".", "IIS APPPOOL", "NT SERVICE"))) {
        $domNetBiosPost = $candEnvDomPost
    } elseif ($csPost -and $csPost.Domain) {
        $domNetBiosPost = ([string]$csPost.Domain).Split('.')[0].ToUpperInvariant()
    }
}

$savedPostSettings = $null
if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
    try { $savedPostSettings = Get-SPInstallerSettings -StateDir $StateDir } catch { $savedPostSettings = $null }
}
$installModeFile = Join-Path $StateDir "install_mode.txt"
$cfgLines = if (Test-Path -LiteralPath $installModeFile) { try { [System.IO.File]::ReadAllLines($installModeFile, [System.Text.Encoding]::UTF8) } catch { @() } } else { @() }
if ([string]::IsNullOrWhiteSpace($InstallMode)) {
    if ($savedPostSettings -and -not [string]::IsNullOrWhiteSpace([string]$savedPostSettings.InstallMode)) {
        $InstallMode = ([string]$savedPostSettings.InstallMode).Trim()
    } elseif ($cfgLines.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($cfgLines[0])) {
        $InstallMode = $cfgLines[0].Trim()
    } else {
        $InstallMode = "3"
    }
}
if ($InstallMode -eq "2" -and ($isDcPost -or $spHive -eq "16")) {
    $InstallMode = "3"
}
$cfgAccount = if ($cfgLines.Count -gt 2 -and -not [string]::IsNullOrWhiteSpace($cfgLines[2])) {
    $cfgLines[2].Trim()
} elseif ($savedPostSettings -and -not [string]::IsNullOrWhiteSpace([string]$savedPostSettings.FarmUser)) {
    ([string]$savedPostSettings.FarmUser).Trim()
} else { "" }
$cfgPass = if ($cfgLines.Count -gt 3 -and -not [string]::IsNullOrWhiteSpace($cfgLines[3])) {
    $cfgLines[3]
} elseif ($savedPostSettings -and -not [string]::IsNullOrWhiteSpace([string]$savedPostSettings.FarmPassword)) {
    [string]$savedPostSettings.FarmPassword
} else { "" }
$cfgAppPoolAccount  = ""
$cfgServicesAccount = ""
$cfgSearchAccount   = ""
$cfgCrawlAccount    = ""
$cfgAppPoolPass     = ""
$cfgServicesPass    = ""
$cfgSearchPass      = ""
$cfgUseSinglePass   = $false
$cfgSpAuthMode      = "NTLM"

$accJsonPath = Join-Path $StateDir "sp_accounts_config.json"
if (Test-Path -LiteralPath $accJsonPath) {
    try {
        $accObj = Get-Content -LiteralPath $accJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($accObj) {
            $unwrapPost = {
                param($v)
                if ($null -eq $v) { return "" }
                if ($v -isnot [string] -and $v.PSObject -and $v.PSObject.Properties['value'] -and $v.PSObject.Properties['PSPath']) { return [string]$v.value }
                $sv = [string]$v
                if ($sv -match '(?is)^@\{value=(.*?);\s*PSPath=') { return $matches[1] }
                return $sv
            }
            $aFarm   = & $unwrapPost $accObj.FarmAccount
            $aApp    = & $unwrapPost $accObj.AppPoolAccount
            $aSvc    = & $unwrapPost $accObj.ServicesAccount
            $aSearch = & $unwrapPost $accObj.SearchAccount
            $aCrawl  = & $unwrapPost $accObj.CrawlAccount
            $aPwd    = & $unwrapPost $accObj.AccountPassword
            $aSpAuth = & $unwrapPost $accObj.SpAuthMode
            if (-not [string]::IsNullOrWhiteSpace($aFarm))   { $cfgAccount         = $aFarm }
            if (-not [string]::IsNullOrWhiteSpace($aApp))    { $cfgAppPoolAccount  = $aApp }
            if (-not [string]::IsNullOrWhiteSpace($aSvc))    { $cfgServicesAccount = $aSvc }
            if (-not [string]::IsNullOrWhiteSpace($aSearch)) { $cfgSearchAccount   = $aSearch }
            if (-not [string]::IsNullOrWhiteSpace($aCrawl))  { $cfgCrawlAccount    = $aCrawl }
            if (-not [string]::IsNullOrWhiteSpace($aPwd))    { $cfgPass            = $aPwd }
            if (-not [string]::IsNullOrWhiteSpace($aSpAuth)) { $cfgSpAuthMode      = $aSpAuth.Trim() }
            if ($accObj.PSObject.Properties['UseSinglePassword'] -and $null -ne $accObj.UseSinglePassword) { $cfgUseSinglePass = [bool]$accObj.UseSinglePassword }
            if ($accObj.PSObject.Properties['AppPoolPassword'])  { $aAppPw  = & $unwrapPost $accObj.AppPoolPassword;  if (-not [string]::IsNullOrEmpty($aAppPw))  { $cfgAppPoolPass  = $aAppPw } }
            if ($accObj.PSObject.Properties['ServicesPassword']) { $aSvcPw  = & $unwrapPost $accObj.ServicesPassword; if (-not [string]::IsNullOrEmpty($aSvcPw))  { $cfgServicesPass = $aSvcPw } }
            if ($accObj.PSObject.Properties['SearchPassword'])   { $aSrchPw = & $unwrapPost $accObj.SearchPassword;   if (-not [string]::IsNullOrEmpty($aSrchPw)) { $cfgSearchPass   = $aSrchPw } }
        }
    } catch { $null = $_ }
}
if ($cfgUseSinglePass -or [string]::IsNullOrEmpty($cfgAppPoolPass))  { $cfgAppPoolPass  = $cfgPass }
if ($cfgUseSinglePass -or [string]::IsNullOrEmpty($cfgServicesPass)) { $cfgServicesPass = $cfgPass }
if ($cfgUseSinglePass -or [string]::IsNullOrEmpty($cfgSearchPass))   { $cfgSearchPass   = $cfgPass }

# Read active SharePoint ConfigDB DSN early (available for prefix inference & Step 3 SQL permission checks)
$sqlServerTarget = "localhost\SHAREPOINT"
$configDbName = "SharePoint_Config"
try {
    $regCfgDbEarly = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$spHive.0\Secure\ConfigDB" -ErrorAction SilentlyContinue
    if ($regCfgDbEarly -and $regCfgDbEarly.dsn) {
        $dsnStrEarly = [string]$regCfgDbEarly.dsn
        if ($dsnStrEarly -match '(?i)Data Source=([^;]+)') {
            $dsnSrvEarly = $matches[1].Trim()
            $aliasValEarly = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\MSSQLServer\Client\ConnectTo" -Name $dsnSrvEarly -ErrorAction SilentlyContinue).$dsnSrvEarly
            if ($aliasValEarly -and $aliasValEarly -match '^DBMSSOCN,(.+)$') {
                $sqlServerTarget = $matches[1].Trim()
            } else {
                $sqlServerTarget = $dsnSrvEarly
            }
        }
        if ($dsnStrEarly -match '(?i)Initial Catalog=([^;]+)') {
            $configDbName = $matches[1].Trim()
        }
    }
} catch { $null = $_ }

# Load saved sp_farm_config.json (if present) so Web App, Content DB prefix, port, auth & site settings are always honored
$farmCfgObjPost = $null
$farmCfgJsonPathPost = Join-Path $StateDir "sp_farm_config.json"
if (Test-Path -LiteralPath $farmCfgJsonPathPost) {
    try {
        $farmCfgObjPost = Get-Content -LiteralPath $farmCfgJsonPathPost -Raw -Encoding UTF8 | ConvertFrom-Json
    } catch { $farmCfgObjPost = $null }
}
$postWebAppCfg = if (Get-Command Resolve-SPPostConfigWebAppConfig -ErrorAction SilentlyContinue) {
    Resolve-SPPostConfigWebAppConfig -FarmConfig $farmCfgObjPost -InstallMode $InstallMode -SpAuthMode $cfgSpAuthMode -ComputerName $env:COMPUTERNAME -ActiveConfigDbName $configDbName
} else {
    [PSCustomObject]@{
        HasFarmConfig             = $false
        HasStage2                 = $false
        HasCustomWebAppConfig     = $false
        ConfigDbName              = $configDbName
        AdminContentDbName        = ""
        RawPrefix                 = ""
        SqlPrefix                 = ""
        CreateWebApp              = $true
        WebAppName                = "SharePoint - 80"
        AppPoolName               = "SharePoint - 80"
        ContentDbName             = "WSS_Content"
        Port                      = 80
        UseHttps                  = $false
        HostHeader                = ""
        WebAppUrl                 = "http://$($env:COMPUTERNAME.ToLower())"
        WebAppAuth                = $(if ($InstallMode -ne "2" -and ($cfgSpAuthMode -match 'Kerberos|Negotiate')) { "ClaimsKerberos" } else { "ClaimsNTLM" })
        AppPoolAccount            = ""
        SiteTitle                 = "$env:COMPUTERNAME - SharePoint Team Site"
        SitePrimaryAdmin          = ""
        SiteSecondaryAdmin        = ""
        HasExplicitSecondaryAdmin = $false
        SiteTemplate              = "STS#0"
        SiteLcid                  = 0
        CaPort                    = 8080
        CaAuth                    = "NTLM"
    }
}
if ($InstallMode -ne "2" -and -not [string]::IsNullOrWhiteSpace($postWebAppCfg.AppPoolAccount) -and [string]::IsNullOrWhiteSpace($cfgAppPoolAccount)) {
    $cfgAppPoolAccount = $postWebAppCfg.AppPoolAccount
}
if ($InstallMode -ne "2" -and $postWebAppCfg.WebAppAuth -eq "ClaimsKerberos") {
    $cfgSpAuthMode = "Kerberos"
}

# ------------------------------------------------------------------------------
# 1. SCHANNEL TLS 1.0 / 1.1 / 1.2 & LSA LOOPBACKCHECK COMPATIBILITY
# ------------------------------------------------------------------------------
Set-PostConfigProgress -Percent 8.0 -StatusText "PostConfig (1/7): Verifying Schannel TLS & LSA LoopbackCheck..."
Write-PostConfigLog "Step 1/7: Verifying Schannel TLS protocol settings and LSA DisableLoopbackCheck..." "Info"
try {
    $netPaths = @(
        "HKLM:\SOFTWARE\Microsoft\.NETFramework\v2.0.50727",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\.NETFramework\v2.0.50727",
        "HKLM:\SOFTWARE\Microsoft\.NETFramework\v4.0.30319",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\.NETFramework\v4.0.30319"
    )
    foreach ($np in $netPaths) {
        if (-not (Test-Path -LiteralPath $np)) { New-Item -Path $np -Force -ErrorAction SilentlyContinue | Out-Null }
        Set-ItemProperty -Path $np -Name "SchUseStrongCrypto" -Value 1 -Type DWord -ErrorAction SilentlyContinue
        Set-ItemProperty -Path $np -Name "SystemDefaultTlsVersions" -Value 1 -Type DWord -ErrorAction SilentlyContinue
    }
    # Always keep TLS 1.2 enabled; only enable legacy TLS 1.0/1.1 on SharePoint 2010/2013 (Hive 14/15) for legacy C++ SQLOLEDB (mssearch.exe)
    $schannelBase = "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols"
    $tlsProtocolsToEnable = if ($spHive -in @("14", "15")) { @("TLS 1.2", "TLS 1.1", "TLS 1.0") } else { @("TLS 1.2") }
    foreach ($prot in $tlsProtocolsToEnable) {
        foreach ($side in @("Server", "Client")) {
            $pKey = "$schannelBase\$prot\$side"
            if (-not (Test-Path -LiteralPath $pKey)) { New-Item -Path $pKey -Force -ErrorAction SilentlyContinue | Out-Null }
            Set-ItemProperty -Path $pKey -Name "Enabled" -Value 1 -Type DWord -ErrorAction SilentlyContinue
            Set-ItemProperty -Path $pKey -Name "DisabledByDefault" -Value 0 -Type DWord -ErrorAction SilentlyContinue
        }
    }
    # Disable NTLM LoopbackCheck so local Edge/IE requests to http://<servername> do not fail with HTTP 401.1
    $lsaPath = "HKLM:\SYSTEM\CurrentControlSet\Control\Lsa"
    if (Test-Path -LiteralPath $lsaPath) {
        Set-ItemProperty -LiteralPath $lsaPath -Name "DisableLoopbackCheck" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
    }
    $lanmanPath = "HKLM:\SYSTEM\CurrentControlSet\Services\LanmanServer\Parameters"
    if (Test-Path -LiteralPath $lanmanPath) {
        Set-ItemProperty -LiteralPath $lanmanPath -Name "DisableStrictNameChecking" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
    }
} catch {
    Write-PostConfigLog "Warning updating Schannel/LSA registry keys: $($_.Exception.Message)" "Warning"
}

# ------------------------------------------------------------------------------
# 2. LOCAL SECURITY GROUPS & PERFORMANCE COUNTER PERMISSIONS (Fixes Event ID 1008/1023/2004)
# ------------------------------------------------------------------------------
Set-PostConfigProgress -Percent 16.0 -StatusText "PostConfig (2/7): Verifying WSS_ADMIN_WPG, WSS_WPG & security groups..."
Write-PostConfigLog "Step 2/7: Verifying local security group memberships (WSS_ADMIN_WPG, WSS_WPG, Performance Monitor Users)..." "Info"
$adminAccountsForSp = New-Object System.Collections.Generic.List[string]
try {
    $netSvcName = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\NETWORK SERVICE" }
    $locSvcName = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-19")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\LOCAL SERVICE" }
    $curUser    = try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "" }
    $origUser   = if (Get-Command Resolve-SPOriginalInteractiveUser -ErrorAction SilentlyContinue) {
        Resolve-SPOriginalInteractiveUser -StateDir $StateDir
    } elseif ($StateDir -and (Test-Path -LiteralPath (Join-Path $StateDir "original_user.txt"))) {
        (Get-Content -LiteralPath (Join-Path $StateDir "original_user.txt") -Raw -ErrorAction SilentlyContinue).Trim()
    } else { "" }

    $localRid500Admin = try {
        if ($isDcPost -and $domNetBiosPost) {
            "$domNetBiosPost\Administrator"
        } else {
            $adminUserWmi = Get-CimInstance -ClassName Win32_UserAccount -Filter "LocalAccount=True AND SID LIKE 'S-1-5-21-%-500'" -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($adminUserWmi -and $adminUserWmi.Name) { "$env:COMPUTERNAME\$($adminUserWmi.Name)" } else { "$env:COMPUTERNAME\Administrator" }
        }
    } catch {
        if ($isDcPost -and $domNetBiosPost) { "$domNetBiosPost\Administrator" } else { "$env:COMPUTERNAME\Administrator" }
    }

    foreach ($uCand in @($curUser, $origUser, $cfgAccount, $localRid500Admin)) {
        if (-not [string]::IsNullOrWhiteSpace($uCand) -and $uCand -ine $netSvcName -and $uCand -ine $locSvcName -and $uCand -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') {
            $defaultPrefix = if ($isDcPost -and $domNetBiosPost) { $domNetBiosPost } else { $env:COMPUTERNAME }
            $normU = if ($uCand -match '^\.\\(.+)$') {
                "$defaultPrefix\$($matches[1])"
            } elseif ($uCand -notmatch '\\') {
                "$defaultPrefix\$uCand"
            } elseif ($isDcPost -and $domNetBiosPost -and $uCand -match '^([^\\]+)\\(.+)$' -and $matches[1] -ieq $env:COMPUTERNAME) {
                "$domNetBiosPost\$($matches[2])"
            } else {
                $uCand
            }
            try {
                $null = (New-Object System.Security.Principal.NTAccount($normU)).Translate([System.Security.Principal.SecurityIdentifier])
            } catch {
                if ($normU -match '^([^\\]+)\\(.+)$') {
                    $fallbackPrefix = if ($isDcPost -and $domNetBiosPost -and $matches[1] -ine $domNetBiosPost) {
                        $domNetBiosPost
                    } elseif ((-not $isDcPost) -and $matches[1] -ine $env:COMPUTERNAME) {
                        $env:COMPUTERNAME
                    } else { "" }
                    if ($fallbackPrefix) {
                        $altTry = "$fallbackPrefix\$($matches[2])"
                        try {
                            $null = (New-Object System.Security.Principal.NTAccount($altTry)).Translate([System.Security.Principal.SecurityIdentifier])
                            $normU = $altTry
                        } catch { $normU = "" }
                    } else {
                        $normU = ""
                    }
                } else {
                    $normU = ""
                }
            }
            if (-not [string]::IsNullOrWhiteSpace($normU) -and (-not $adminAccountsForSp.Contains($normU))) { $adminAccountsForSp.Add($normU) }
        }
    }

    # Also include all local/domain user members of BUILTIN\Administrators
    try {
        $admGrpNameLocal = ((New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value -split '\\')[-1]
        $admGrpAdsi = [ADSI]"WinNT://$env:COMPUTERNAME/$admGrpNameLocal,group"
        try {
            foreach ($mem in @($admGrpAdsi.psbase.Invoke("Members"))) {
                $de = New-Object System.DirectoryServices.DirectoryEntry($mem)
                try {
                    $mClass = [string]$de.SchemaClassName
                    $mName  = [string]$de.Name
                    $mPath  = [string]$de.Path
                    if ($mClass -ieq "User" -and $mName) {
                        $defPrefMem = if ($isDcPost -and $domNetBiosPost) { $domNetBiosPost } else { $env:COMPUTERNAME }
                        $fullMem = if ($mPath -match '^WinNT://(?:[^/]+/)?([^/]+)/([^/]+)$') { "$($matches[1])\$($matches[2])" } else { "$defPrefMem\$mName" }
                        if ($isDcPost -and $domNetBiosPost -and $fullMem -match ('^' + [regex]::Escape([string]$env:COMPUTERNAME) + '\\(.+)$')) {
                            $fullMem = "$domNetBiosPost\$($matches[1])"
                        }
                        if (-not $adminAccountsForSp.Contains($fullMem)) { $adminAccountsForSp.Add($fullMem) }
                    }
                } finally {
                    try { $de.Dispose() } catch { $null = $_ }
                }
            }
        } finally {
            try { $admGrpAdsi.Dispose() } catch { $null = $_ }
        }
    } catch { $null = $_ }

    $accountsToAdd = New-Object System.Collections.Generic.List[string]
    $svcCandidatesPost = @($netSvcName)
    if (-not $isDcPost) { $svcCandidatesPost += $locSvcName }
    foreach ($a in ($svcCandidatesPost + @($adminAccountsForSp.ToArray()) + @($cfgAppPoolAccount, $cfgServicesAccount, $cfgSearchAccount))) {
        if (-not [string]::IsNullOrWhiteSpace($a) -and $a -ne '.\Administrator') {
            $defPrefAdd = if ($isDcPost -and $domNetBiosPost) { $domNetBiosPost } else { $env:COMPUTERNAME }
            $normAcc = if ($a -match '^\.\\(.+)$') { "$defPrefAdd\$($matches[1])" } else { $a }
            if (-not $accountsToAdd.Contains($normAcc)) { $accountsToAdd.Add($normAcc) }
        }
    }

    # Resolve localized Performance Monitor / Log Users group names by SID (S-1-5-32-558 and S-1-5-32-559)
    $perfMonGrp = try { ((New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-558")).Translate([System.Security.Principal.NTAccount]).Value -split '\\')[-1] } catch { "Performance Monitor Users" }
    $perfLogGrp = try { ((New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-559")).Translate([System.Security.Principal.NTAccount]).Value -split '\\')[-1] } catch { "Performance Log Users" }

    $hasAdModPost = $false
    if ($isDcPost) {
        try {
            if (Get-Module -ListAvailable -Name ActiveDirectory) {
                Import-Module ActiveDirectory -ErrorAction Stop
                $hasAdModPost = $true
            }
        } catch { $null = $_ }
    }

    foreach ($grpName in @("WSS_ADMIN_WPG", "WSS_WPG", $perfMonGrp, $perfLogGrp)) {
        foreach ($acc in $accountsToAdd) {
            if ($grpName -eq "WSS_ADMIN_WPG" -and ($acc -ieq $cfgAppPoolAccount -or $acc -ieq $cfgServicesAccount -or $acc -ieq $cfgSearchAccount) -and ($adminAccountsForSp -notcontains $acc)) {
                continue
            }
            if ($hasAdModPost -and $acc -notmatch '^(?i)NT AUTHORITY\\|BUILTIN\\') {
                try {
                    $samPost = if ($acc -match '^[^\\]+\\(.+)$') { $matches[1] } else { $acc }
                    $adGrpPost = Get-ADGroup -Filter "Name -eq '$grpName'" -ErrorAction SilentlyContinue
                    if ($adGrpPost) { Add-ADGroupMember -Identity $adGrpPost -Members $samPost -ErrorAction SilentlyContinue }
                } catch { $null = $_ }
            }
            try {
                & net.exe localgroup "$grpName" "$acc" /add 2>&1 | Out-Null
            } catch { $null = $_ }
        }
    }

    if ($isDcPost) {
        # Defensive ACL hardening on DC for Office Server / WSS registry keys (since AD blocks LocalService in WSS_WPG)
        $sysSidPost = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-18")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\SYSTEM" }
        $admSidPost = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value } catch { "BUILTIN\Administrators" }
        $dcRegPrincipals = @($admSidPost, $sysSidPost, $netSvcName, $locSvcName) + @($accountsToAdd)
        foreach ($dcRegKey in @(
            "HKLM:\SOFTWARE\Microsoft\Office Server\$spHive.0",
            "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$spHive.0"
        )) {
            if (Test-Path -LiteralPath $dcRegKey) {
                try {
                    $rAcl = Get-Acl -LiteralPath $dcRegKey -ErrorAction Stop
                    foreach ($rp in ($dcRegPrincipals | Select-Object -Unique)) {
                        if ([string]::IsNullOrWhiteSpace($rp)) { continue }
                        try {
                            $rRule = New-Object System.Security.AccessControl.RegistryAccessRule($rp, "FullControl", "ContainerInherit,ObjectInherit", "None", "Allow")
                            $rAcl.AddAccessRule($rRule)
                        } catch { $null = $_ }
                    }
                    Set-Acl -LiteralPath $dcRegKey -AclObject $rAcl -ErrorAction SilentlyContinue
                } catch { $null = $_ }
            }
        }
    }

    # Grant WSS_WPG Read access to Perflib registry key to silence Perflib 1008/1023 warnings
    $perflibKey = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Perflib"
    if (Test-Path -LiteralPath $perflibKey) {
        try {
            $acl = Get-Acl -LiteralPath $perflibKey -ErrorAction Stop
            foreach ($g in @("WSS_ADMIN_WPG", "WSS_WPG")) {
                try {
                    $rule = New-Object System.Security.AccessControl.RegistryAccessRule($g, "ReadKey", "ContainerInherit,ObjectInherit", "None", "Allow")
                    $acl.AddAccessRule($rule)
                } catch { $null = $_ }
            }
            Set-Acl -LiteralPath $perflibKey -AclObject $acl -ErrorAction SilentlyContinue
        } catch { $null = $_ }
    }
} catch {
    Write-PostConfigLog "Warning updating local security groups: $($_.Exception.Message)" "Warning"
}

# ------------------------------------------------------------------------------
# 3. SQL SERVER DATABASE PERMISSIONS (Fixes Event ID 3760 / 5586 / 3355)
# ------------------------------------------------------------------------------
Set-PostConfigProgress -Percent 26.0 -StatusText "PostConfig (3/7): Verifying SQL Server logins & db_owner permissions..."
Write-PostConfigLog "Step 3/7: Verifying SQL Server logins and db_owner permissions on SharePoint databases..." "Info"
try {
    $regCfgDb = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$spHive.0\Secure\ConfigDB" -ErrorAction SilentlyContinue
    $sqlServerTarget = "localhost\SHAREPOINT"
    $configDbName = "SharePoint_Config"
    if ($regCfgDb -and $regCfgDb.dsn) {
        $dsnStr = [string]$regCfgDb.dsn
        if ($dsnStr -match '(?i)Data Source=([^;]+)') {
            $dsnSrv = $matches[1].Trim()
            $aliasVal = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\MSSQLServer\Client\ConnectTo" -Name $dsnSrv -ErrorAction SilentlyContinue).$dsnSrv
            if ($aliasVal -and $aliasVal -match '^DBMSSOCN,(.+)$') {
                $sqlServerTarget = $matches[1].Trim()
            } else {
                $sqlServerTarget = $dsnSrv
            }
        }
        if ($dsnStr -match '(?i)Initial Catalog=([^;]+)') {
            $configDbName = $matches[1].Trim()
        }
    }

    $sysSidName = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-18")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\SYSTEM" }
    $netSidName = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\NETWORK SERVICE" }
    $curUserSql = try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "" }
    $builtinAdminsSql = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value } catch { "BUILTIN\Administrators" }

    # Enforce least-privilege SQL roles across ALL modes (Mode 1 & Mode 3):
    # SetupAdmin (local Mode 2/3 setup admins only) > FarmRoles (securityadmin + dbcreator) > ConnectOnly (login only)
    $sqlRolePrio = @{ "ConnectOnly" = 1; "FarmRoles" = 2; "SetupAdmin" = 3 }
    $sqlLoginRoles = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
    $defDomSql = if ($isDcPost -and $domNetBiosPost) { $domNetBiosPost } else { $env:COMPUTERNAME }
    $addSqlRole = {
        param([string]$Acct, [string]$RoleProf)
        if ([string]::IsNullOrWhiteSpace($Acct) -or $Acct -eq '.\Administrator') { return }
        if ($InstallMode -eq "1" -and $Acct -match '(?i)Network\s*Service|Local\s*Service|SYSTEM$|^BUILTIN\\') { return }
        $normL = if ($Acct -match '^\.\\(.+)$') { "$defDomSql\$($matches[1])" } else { $Acct.Trim() }
        if ($isDcPost -and $domNetBiosPost -and $normL -match ('^' + [regex]::Escape([string]$env:COMPUTERNAME) + '\\(.+)$')) {
            $normL = "$domNetBiosPost\$($matches[1])"
        }
        $np = if ($sqlRolePrio.ContainsKey($RoleProf)) { $sqlRolePrio[$RoleProf] } else { 1 }
        $cp = if ($sqlLoginRoles.ContainsKey($normL)) { $sqlRolePrio[$sqlLoginRoles[$normL]] } else { 0 }
        if ($np -gt $cp) { $sqlLoginRoles[$normL] = $RoleProf }
    }

    if ($InstallMode -eq "1") {
        # Mode 1 (Complete Farm / External or Shared SQL):
        # Strictly preserve least-privilege SQL logins and database roles provisioned by SharePoint (PSConfig & Stage-2).
        # Never pre-create unused service logins (AppPool/Services/Search), never grant server roles to FarmAccount,
        # and never modify db_owner across shared SQL databases belonging to other farms.
        $connStrM1 = if (Get-Command New-SPSqlSafeConnectionString -ErrorAction SilentlyContinue) {
            New-SPSqlSafeConnectionString -ServerInstance $sqlServerTarget -Database "master" -ConnectTimeout 5
        } else {
            $csbM1 = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
            $csbM1["Data Source"] = $sqlServerTarget
            $csbM1["Initial Catalog"] = "master"
            $csbM1["Integrated Security"] = $true
            $csbM1["TrustServerCertificate"] = $true
            $csbM1["Connect Timeout"] = 5
            $csbM1.ConnectionString
        }
        $connM1 = New-Object System.Data.SqlClient.SqlConnection($connStrM1)
        try {
            $connM1.Open()
            Write-PostConfigLog "Mode 1 (External/Shared SQL): verified connectivity to '$sqlServerTarget'; preserving SharePoint-provisioned least-privilege SQL logins and DB roles (no extra logins or server roles added)." "Success"
        } finally {
            $connM1.Dispose()
        }
    } else {
    if ($InstallMode -eq "2") {
        & $addSqlRole $sysSidName "SetupAdmin"
        & $addSqlRole $netSidName "SetupAdmin"
        & $addSqlRole $builtinAdminsSql "SetupAdmin"
        & $addSqlRole $curUserSql "SetupAdmin"
        foreach ($aa in @($adminAccountsForSp.ToArray())) { & $addSqlRole $aa "SetupAdmin" }
    } elseif ($InstallMode -eq "3") {
        # Mode 3 (Local Single-Server Farm SQL): local setup admins only; SharePoint creates Farm/AppPool/Services/Search logins automatically
        & $addSqlRole $sysSidName "SetupAdmin"
        & $addSqlRole $builtinAdminsSql "SetupAdmin"
        & $addSqlRole $curUserSql "SetupAdmin"
        foreach ($aa in @($adminAccountsForSp.ToArray())) { & $addSqlRole $aa "SetupAdmin" }
    }

    $connStr = if (Get-Command New-SPSqlSafeConnectionString -ErrorAction SilentlyContinue) {
        New-SPSqlSafeConnectionString -ServerInstance $sqlServerTarget -Database "master" -ConnectTimeout 5
    } else {
        $csb = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
        $csb["Data Source"] = $sqlServerTarget
        $csb["Initial Catalog"] = "master"
        $csb["Integrated Security"] = $true
        $csb["TrustServerCertificate"] = $true
        $csb["Connect Timeout"] = 5
        $csb.ConnectionString
    }

    $conn = New-Object System.Data.SqlClient.SqlConnection($connStr)
    try {
        $conn.Open()
        foreach ($login in $sqlLoginRoles.Keys) {
            $roleProf = [string]$sqlLoginRoles[$login]
            try {
                $safeLogin = $login.Replace("'", "''")
                $safeBracket = $login.Replace("]", "]]")
                $cmd = $conn.CreateCommand()
                try {
                    if ($roleProf -eq "SetupAdmin") {
                        $cmd.CommandText = @"
IF NOT EXISTS (SELECT 1 FROM sys.server_principals WHERE name = N'$safeLogin')
    CREATE LOGIN [$safeBracket] FROM WINDOWS;
IF ISNULL(IS_SRVROLEMEMBER('sysadmin', N'$safeLogin'), 0) = 0
BEGIN
    BEGIN TRY ALTER SERVER ROLE [sysadmin] ADD MEMBER [$safeBracket]; END TRY
    BEGIN CATCH EXEC sp_addsrvrolemember @loginame = N'$safeLogin', @rolename = N'sysadmin'; END CATCH
END
"@
                    } elseif ($roleProf -eq "FarmRoles") {
                        $cmd.CommandText = @"
IF NOT EXISTS (SELECT 1 FROM sys.server_principals WHERE name = N'$safeLogin')
    CREATE LOGIN [$safeBracket] FROM WINDOWS;
IF ISNULL(IS_SRVROLEMEMBER('dbcreator', N'$safeLogin'), 0) = 0
BEGIN
    BEGIN TRY ALTER SERVER ROLE [dbcreator] ADD MEMBER [$safeBracket]; END TRY
    BEGIN CATCH EXEC sp_addsrvrolemember @loginame = N'$safeLogin', @rolename = N'dbcreator'; END CATCH
END
IF ISNULL(IS_SRVROLEMEMBER('securityadmin', N'$safeLogin'), 0) = 0
BEGIN
    BEGIN TRY ALTER SERVER ROLE [securityadmin] ADD MEMBER [$safeBracket]; END TRY
    BEGIN CATCH EXEC sp_addsrvrolemember @loginame = N'$safeLogin', @rolename = N'securityadmin'; END CATCH
END
"@
                    } else {
                        $cmd.CommandText = @"
IF NOT EXISTS (SELECT 1 FROM sys.server_principals WHERE name = N'$safeLogin')
    CREATE LOGIN [$safeBracket] FROM WINDOWS;
"@
                    }
                    $cmd.ExecuteNonQuery() | Out-Null
                } finally {
                    $cmd.Dispose()
                }
            } catch { $null = $_ }
        }

        # Restrict db_owner verification strictly to SharePoint databases (never non-SharePoint user databases)
        $targetSpDbs = New-Object System.Collections.Generic.List[string]
        try {
            $cmdDbs = $conn.CreateCommand()
            try {
                $safeCfgDbLit = $configDbName.Replace("'", "''")
                $extraDbClauses = New-Object System.Collections.Generic.List[string]
                if ($postWebAppCfg) {
                    if (-not [string]::IsNullOrWhiteSpace($postWebAppCfg.AdminContentDbName)) {
                        $extraDbClauses.Add("OR d.name = N'$($postWebAppCfg.AdminContentDbName.Replace("'", "''"))'")
                    }
                    if (-not [string]::IsNullOrWhiteSpace($postWebAppCfg.ContentDbName)) {
                        $extraDbClauses.Add("OR d.name = N'$($postWebAppCfg.ContentDbName.Replace("'", "''"))'")
                    }
                    if (-not [string]::IsNullOrWhiteSpace($postWebAppCfg.SqlPrefix)) {
                        $likeEscPref = $postWebAppCfg.SqlPrefix.Replace("[", "[[]").Replace("%", "[%]").Replace("_", "[_]").Replace("'", "''")
                        $extraDbClauses.Add("OR d.name LIKE N'${likeEscPref}%'")
                    }
                }
                $extraDbSql = if ($extraDbClauses.Count -gt 0) { "`n      " + ($extraDbClauses -join "`n      ") } else { "" }
                $cmdDbs.CommandText = @"
SELECT d.name
FROM sys.databases AS d
WHERE d.database_id > 4
  AND d.state_desc = 'ONLINE'
  AND (
      d.name = N'$safeCfgDbLit'$extraDbSql
      OR d.name LIKE N'SharePoint[_]%'
      OR d.name LIKE N'WSS[_]%'
      OR d.name LIKE N'StateService%'
      OR d.name LIKE N'Search[_]Service[_]Application%'
      OR d.name LIKE N'Bdc[_]Service%'
      OR d.name LIKE N'Managed[_]Metadata%'
      OR d.name LIKE N'User Profile%'
      OR d.name LIKE N'Profile DB%'
      OR d.name LIKE N'Social DB%'
      OR d.name LIKE N'Sync DB%'
      OR d.name LIKE N'Secure[_]Store%'
      OR d.name LIKE N'WordAutomation%'
      OR d.name LIKE N'AppManagement%'
      OR d.name LIKE N'SubscriptionSettings%'
      OR d.name LIKE N'UsageAndHealth%'
      OR d.name LIKE N'SP[_]%'
  );
"@
                $rdr = $cmdDbs.ExecuteReader()
                try {
                    while ($rdr.Read()) { $targetSpDbs.Add([string]$rdr.GetString(0)) }
                } finally {
                    $rdr.Close()
                }
            } finally {
                $cmdDbs.Dispose()
            }
        } catch { $null = $_ }

        # Grant db_owner on local Mode 2/3 SharePoint DBs only to local SetupAdmin accounts
        foreach ($dbName in $targetSpDbs) {
            $safeDb = $dbName.Replace("]", "]]")
            foreach ($login in $sqlLoginRoles.Keys) {
                if ($sqlLoginRoles[$login] -eq "ConnectOnly") { continue }
                try {
                    $safeLogin = $login.Replace("'", "''")
                    $safeBracket = $login.Replace("]", "]]")
                    $cmdDb = $conn.CreateCommand()
                    try {
                        $cmdDb.CommandText = @"
USE [$safeDb];
IF NOT EXISTS (SELECT 1 FROM sys.database_principals WHERE name = N'$safeLogin')
    CREATE USER [$safeBracket] FOR LOGIN [$safeBracket];
BEGIN TRY ALTER ROLE [db_owner] ADD MEMBER [$safeBracket]; END TRY
BEGIN CATCH EXEC sp_addrolemember N'db_owner', N'$safeLogin'; END CATCH
"@
                        $cmdDb.ExecuteNonQuery() | Out-Null
                    } finally {
                        $cmdDb.Dispose()
                    }
                } catch { $null = $_ }
            }
        }
        Write-PostConfigLog "Verified least-privilege SQL Server logins and database roles across $($targetSpDbs.Count) SharePoint database(s)." "Success"
    } finally {
        $conn.Dispose()
    }
    }
} catch {
    Write-PostConfigLog "Note: SQL permission check skipped or completed with warning: $($_.Exception.Message)" "Warning"
}

# ------------------------------------------------------------------------------
# 4. SHAREPOINT POWERSHELL SNAP-IN, SERVICE INSTANCES & WINDOWS SERVICES
# ------------------------------------------------------------------------------
Set-PostConfigProgress -Percent 38.0 -StatusText "PostConfig (4/7): Verifying SharePoint Windows & Farm service instances..."
Write-PostConfigLog "Step 4/7: Verifying SharePoint Windows services (SPAdminV4, SPTimerV4, W3SVC) and Farm Service Instances..." "Info"

$centralAdminUrl = ""
$sampleSiteUrl   = ""

if (-not ($spHive -eq "14" -and [Environment]::Version.Major -ge 4)) {
    if (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue))) {
        try { Add-PSSnapin "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue } catch { $null = $_ }
    }
}

# Start essential Windows Services first
$coreWinServices = @("WAS", "W3SVC", "SPAdminV4", "SPTimerV4", "SPTraceV4")
if (Get-Service -Name "MSSQL`$SHAREPOINT" -ErrorAction SilentlyContinue) {
    $coreWinServices = @("MSSQL`$SHAREPOINT") + $coreWinServices
}
foreach ($svcName in $coreWinServices) {
    $svcObj = Get-Service -Name $svcName -ErrorAction SilentlyContinue
    if ($svcObj) {
        try { Set-Service -Name $svcName -StartupType Automatic -ErrorAction SilentlyContinue } catch { $null = $_ }
        if ($svcObj.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
            try {
                Start-Service -Name $svcName -ErrorAction SilentlyContinue
                Write-PostConfigLog "Started Windows service: $svcName" "Success"
            } catch {
                Write-PostConfigLog "Could not start Windows service ${svcName}: $($_.Exception.Message)" "Warning"
            }
        }
    }
}

# If SharePoint 2010 (Hive 14) is running under PowerShell 3.0+ (CLR 4.0), execute Microsoft.SharePoint.PowerShell snap-in tasks via PowerShell 2.0 (CLR 2.0)
if ($spHive -eq "14" -and [Environment]::Version.Major -ge 4) {
    $sp2010HelperPath = ""
    try {
        $runtimeHelperDir = if (Get-Command Get-SPRuntimeDirectory -ErrorAction SilentlyContinue) {
            Get-SPRuntimeDirectory -InstallRoot $projectRoot
        } else {
            Join-Path $projectRoot "runtime"
        }
        if (-not (Test-Path -LiteralPath $runtimeHelperDir -ErrorAction SilentlyContinue)) {
            New-Item -ItemType Directory -Path $runtimeHelperDir -Force -ErrorAction SilentlyContinue | Out-Null
        }
        if (Get-Command Set-SPDirectoryAdminOnlyAcl -ErrorAction SilentlyContinue) {
            Set-SPDirectoryAdminOnlyAcl -DirectoryPath $runtimeHelperDir
        }
        $sp2010HelperPath = Join-Path $runtimeHelperDir ("sp2010_postconfig_" + [Guid]::NewGuid().ToString("N") + ".ps1")
        $adminListJoined = ($adminAccountsForSp -join "|")
        $env:SP2010_INSTALL_MODE     = [string]$InstallMode
        $env:SP2010_CFG_ACCOUNT      = [string]$cfgAccount
        $env:SP2010_APPPOOL_ACCOUNT  = [string]$cfgAppPoolAccount
        $env:SP2010_SVC_ACCOUNT      = if (-not [string]::IsNullOrWhiteSpace($cfgSearchAccount)) { [string]$cfgSearchAccount } else { [string]$cfgServicesAccount }
        $env:SP2010_CFG_PASS         = [string]$cfgPass
        $env:SP2010_APPPOOL_PASS     = [string]$cfgAppPoolPass
        $env:SP2010_SEARCH_PASS      = [string]$cfgSearchPass
        $env:SP2010_SP_AUTH_MODE     = [string]$cfgSpAuthMode
        $env:SP2010_IS_DC            = if ($isDcPost) { "1" } else { "0" }
        $env:SP2010_ADMIN_LIST       = [string]$adminListJoined
        $env:SP2010_STATE_DIR        = [string]$StateDir
        $env:SP2010_WA_CREATE        = if ($postWebAppCfg.CreateWebApp) { "1" } else { "0" }
        $env:SP2010_WA_CUSTOM        = if ($postWebAppCfg.HasCustomWebAppConfig) { "1" } else { "0" }
        $env:SP2010_WA_NAME          = [string]$postWebAppCfg.WebAppName
        $env:SP2010_WA_APPPOOL       = [string]$postWebAppCfg.AppPoolName
        $env:SP2010_WA_DB            = [string]$postWebAppCfg.ContentDbName
        $env:SP2010_WA_PORT          = [string]$postWebAppCfg.Port
        $env:SP2010_WA_HTTPS         = if ($postWebAppCfg.UseHttps) { "1" } else { "0" }
        $env:SP2010_WA_HOST          = [string]$postWebAppCfg.HostHeader
        $env:SP2010_WA_URL           = [string]$postWebAppCfg.WebAppUrl
        $env:SP2010_WA_AUTH          = [string]$postWebAppCfg.WebAppAuth
        $env:SP2010_SITE_TITLE       = [string]$postWebAppCfg.SiteTitle
        $env:SP2010_SITE_ADMIN1      = [string]$postWebAppCfg.SitePrimaryAdmin
        $env:SP2010_SITE_ADMIN2      = [string]$postWebAppCfg.SiteSecondaryAdmin
        $env:SP2010_SITE_HAS_ADMIN2  = if ($postWebAppCfg.HasExplicitSecondaryAdmin) { "1" } else { "0" }
        $env:SP2010_SITE_TEMPLATE    = [string]$postWebAppCfg.SiteTemplate
        $env:SP2010_SITE_LCID        = [string]$postWebAppCfg.SiteLcid
        $env:SP2010_CA_PORT          = [string]$postWebAppCfg.CaPort
        $env:SP2010_CA_AUTH          = [string]$postWebAppCfg.CaAuth
        $sp2010HelperCode = @'
$InstallMode    = if ($env:SP2010_INSTALL_MODE) { [string]$env:SP2010_INSTALL_MODE } else { "2" }
$CfgAccount     = [string]$env:SP2010_CFG_ACCOUNT
$AppPoolAccount = [string]$env:SP2010_APPPOOL_ACCOUNT
$SvcAccount     = [string]$env:SP2010_SVC_ACCOUNT
$CfgPass        = [string]$env:SP2010_CFG_PASS
$AppPoolPass    = if (-not [string]::IsNullOrEmpty([string]$env:SP2010_APPPOOL_PASS)) { [string]$env:SP2010_APPPOOL_PASS } else { $CfgPass }
$SearchPass     = if (-not [string]::IsNullOrEmpty([string]$env:SP2010_SEARCH_PASS)) { [string]$env:SP2010_SEARCH_PASS } else { $CfgPass }
$SpAuthMode     = if ($env:SP2010_SP_AUTH_MODE) { [string]$env:SP2010_SP_AUTH_MODE } else { "NTLM" }
$IsDcHost       = ($env:SP2010_IS_DC -eq "1")
$AdminListPipe  = [string]$env:SP2010_ADMIN_LIST
$StateDir       = [string]$env:SP2010_STATE_DIR
$WaCreate       = ($env:SP2010_WA_CREATE -ne "0")
$WaCustom       = ($env:SP2010_WA_CUSTOM -eq "1")
$WaName         = if (-not [string]::IsNullOrEmpty([string]$env:SP2010_WA_NAME)) { [string]$env:SP2010_WA_NAME } else { "SharePoint - 80" }
$WaAppPool      = if (-not [string]::IsNullOrEmpty([string]$env:SP2010_WA_APPPOOL)) { [string]$env:SP2010_WA_APPPOOL } else { $WaName }
$WaDb           = if (-not [string]::IsNullOrEmpty([string]$env:SP2010_WA_DB)) { [string]$env:SP2010_WA_DB } else { "WSS_Content" }
$WaPort         = 80; $null = [int]::TryParse([string]$env:SP2010_WA_PORT, [ref]$WaPort); if ($WaPort -lt 1 -or $WaPort -gt 65535) { $WaPort = 80 }
$WaHttps        = ($env:SP2010_WA_HTTPS -eq "1")
$WaHost         = [string]$env:SP2010_WA_HOST
$WaUrl          = [string]$env:SP2010_WA_URL
$WaAuth         = if (-not [string]::IsNullOrEmpty([string]$env:SP2010_WA_AUTH)) { [string]$env:SP2010_WA_AUTH } else { "ClaimsNTLM" }
$SiteTitle      = if (-not [string]::IsNullOrEmpty([string]$env:SP2010_SITE_TITLE)) { [string]$env:SP2010_SITE_TITLE } else { "$env:COMPUTERNAME - SharePoint Team Site" }
$SiteAdmin1     = [string]$env:SP2010_SITE_ADMIN1
$SiteAdmin2     = [string]$env:SP2010_SITE_ADMIN2
$SiteHasAdmin2  = ($env:SP2010_SITE_HAS_ADMIN2 -eq "1")
$SiteTemplate   = if (-not [string]::IsNullOrEmpty([string]$env:SP2010_SITE_TEMPLATE)) { [string]$env:SP2010_SITE_TEMPLATE } else { "STS#0" }
$SiteLcidCfg    = 0; $null = [int]::TryParse([string]$env:SP2010_SITE_LCID, [ref]$SiteLcidCfg)
$CaPort         = 8080; $null = [int]::TryParse([string]$env:SP2010_CA_PORT, [ref]$CaPort); if ($CaPort -lt 1 -or $CaPort -gt 65535) { $CaPort = 8080 }
$CaAuth         = if ([string]$env:SP2010_CA_AUTH -match 'Kerberos|Negotiate') { "Negotiate" } else { "NTLM" }
$ErrorActionPreference = "Continue"
function Write-Sp2010Out([string]$Msg, [string]$Lvl = "Info") {
    [Console]::Out.WriteLine("[SP2010LOG|$Lvl] $Msg")
}
function Test-NonEmpty([string]$Val) {
    return (-not [string]::IsNullOrEmpty($Val)) -and (-not [string]::IsNullOrEmpty($Val.Trim()))
}
if (-not (Get-PSSnapin -Name "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue)) {
    Add-PSSnapin "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue
}
$adminAccountsForSp = @($AdminListPipe -split '\|' | Where-Object { Test-NonEmpty $_ })
$netSvcName = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\NETWORK SERVICE" }

try {
    if (Get-Command Get-SPServiceInstance -ErrorAction SilentlyContinue) {
        $searchTargetUser = if (Test-NonEmpty $SvcAccount) { $SvcAccount } else { $CfgAccount }
        $searchManaged2010 = $null
        if (($IsDcHost -or $InstallMode -ne "2") -and (Test-NonEmpty $searchTargetUser) -and (Test-NonEmpty $SearchPass) -and $searchTargetUser -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') {
            if (Get-Command Get-SPManagedAccount -ErrorAction SilentlyContinue) {
                $searchManaged2010 = Get-SPManagedAccount -Identity $searchTargetUser -ErrorAction SilentlyContinue
                if (-not $searchManaged2010) {
                    try {
                        $secP2010 = ConvertTo-SecureString -String $SearchPass -AsPlainText -Force
                        $cred2010 = New-Object System.Management.Automation.PSCredential($searchTargetUser, $secP2010)
                        $searchManaged2010 = New-SPManagedAccount -Credential $cred2010 -ErrorAction SilentlyContinue
                    } catch { $null = $_ }
                }
            }
        }
        $allInstances = @(Get-SPServiceInstance -Server $env:COMPUTERNAME -ErrorAction SilentlyContinue)
        if ($allInstances.Count -eq 0) {
            $allInstances = @(Get-SPServiceInstance -ErrorAction SilentlyContinue | Where-Object { -not $_.Server -or $_.Server.Name -ieq $env:COMPUTERNAME })
        }
        foreach ($inst in $allInstances) {
            $tName = [string]$inst.TypeName
            if ($tName -match '(?i)Central Administration|Foundation Web Application|SharePoint Server Search|SharePoint Foundation Search|Claims to Windows Token') {
                if ($InstallMode -eq "1" -and $tName -match '(?i)SharePoint Foundation Search' -and (-not ($inst.PSObject.Properties['SearchDatabase'] -and $inst.SearchDatabase))) {
                    Write-Sp2010Out "Skipping auto-start of unconfigured '$tName' in Mode 1 (Complete Farm — host Search on dedicated Search server or provision via Stage-2)." "Info"
                    continue
                }
                $instStatus = [string]$inst.Status
                if (@("Disabled", "Offline") -contains $instStatus) {
                    if ($IsDcHost -and $tName -match '(?i)Search' -and $inst.Service -and $inst.Service.ProcessIdentity) {
                        try {
                            $pi2010 = $inst.Service.ProcessIdentity
                            if ([string]$pi2010.CurrentIdentityType -eq "LocalService") {
                                if ($searchManaged2010 -and $pi2010.PSObject.Properties["ManagedAccount"]) {
                                    $pi2010.CurrentIdentityType = [Microsoft.SharePoint.Administration.IdentityType]::SpecificUser
                                    $pi2010.ManagedAccount = $searchManaged2010
                                    $pi2010.Update()
                                    $pi2010.Deploy()
                                    Write-Sp2010Out "Assigned domain ManagedAccount '$($searchManaged2010.Username)' to '$tName' on Domain Controller." "Success"
                                } elseif ((Test-NonEmpty $searchTargetUser) -and (Test-NonEmpty $SearchPass)) {
                                    $secDirect = ConvertTo-SecureString -String $SearchPass -AsPlainText -Force
                                    $pi2010.CurrentIdentityType = [Microsoft.SharePoint.Administration.IdentityType]::SpecificUser
                                    $pi2010.Username = $searchTargetUser
                                    $pi2010.SetPassword($secDirect)
                                    $pi2010.Update()
                                    $pi2010.Deploy()
                                    Write-Sp2010Out "Assigned domain identity '$searchTargetUser' to '$tName' on Domain Controller." "Success"
                                }
                            }
                        } catch { $null = $_ }
                    }
                    try {
                        Write-Sp2010Out "Starting SharePoint Service Instance: $tName (Current status: $instStatus)..." "Info"
                        Start-SPServiceInstance -Identity $inst -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
                    } catch { $null = $_ }
                }
            }
        }
    }
} catch {
    Write-Sp2010Out "Warning checking SharePoint 2010 Service Instances: $($_.Exception.Message)" "Warning"
}

try {
    if (Get-Command Get-SPServiceApplicationProxy -ErrorAction SilentlyContinue) {
        foreach ($prx in @(Get-SPServiceApplicationProxy -ErrorAction SilentlyContinue)) {
            try {
                if ($prx.PSObject.Methods['Upgrade']) { $prx.Upgrade() }
                $prx.Update()
            } catch { $null = $_ }
        }
    }
    if (Get-Command Get-SPDatabase -ErrorAction SilentlyContinue) {
        $dbsNeedUpg14 = @(Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { $_.NeedsUpgrade -eq $true -or $_.NeedsUpgradeIncludeChildren -eq $true -or ([string]$_.IsBackwardsCompatible -eq 'False') })
        foreach ($db in $dbsNeedUpg14) {
            if (($db -is [Microsoft.SharePoint.Administration.SPContentDatabase]) -and (Get-Command Upgrade-SPContentDatabase -ErrorAction SilentlyContinue)) {
                Write-Sp2010Out "Upgrading content database schema: $($db.Name)..." "Info"
                try {
                    Upgrade-SPContentDatabase -Identity $db -Confirm:$false -ErrorAction Stop | Out-Null
                    Write-Sp2010Out "Upgraded content database schema: $($db.Name)" "Success"
                } catch {
                    Write-Sp2010Out "Note upgrading content database '$($db.Name)': $($_.Exception.Message)" "Warning"
                }
            }
        }
        $nonContentUpg14 = @(Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { (-not ($_ -is [Microsoft.SharePoint.Administration.SPContentDatabase])) -and ($_.NeedsUpgrade -eq $true -or $_.NeedsUpgradeIncludeChildren -eq $true -or ([string]$_.IsBackwardsCompatible -eq 'False')) })
        $upgradableNc14 = @()
        $lockedNc14 = @()
        foreach ($nc14 in $nonContentUpg14) {
            $canOpen14 = $true
            try {
                $ds14 = [string]$nc14.NormalizedDataSource
                if ([string]::IsNullOrEmpty($ds14)) { $ds14 = [string]$nc14.Server.Name }
                $csb14 = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
                $csb14["Data Source"] = $ds14; $csb14["Initial Catalog"] = [string]$nc14.Name; $csb14["Integrated Security"] = $true; $csb14["Connect Timeout"] = 5; $csb14["Pooling"] = $false
                $c14 = New-Object System.Data.SqlClient.SqlConnection($csb14.ConnectionString)
                try { $c14.Open() } finally { $c14.Close(); $c14.Dispose() }
            } catch { $canOpen14 = $false }
            if ($canOpen14) { $upgradableNc14 += $nc14 } else { $lockedNc14 += $nc14 }
        }
        if ($lockedNc14.Count -gt 0) {
            $lkNames14 = (($lockedNc14 | ForEach-Object { [string]$_.Name }) -join ", ")
            Write-Sp2010Out "Skipping PSConfig B2B for farm-owned DB(s) without Setup Account SQL login access: $lkNames14." "Warning"
        }
        if ($upgradableNc14.Count -gt 0) {
            $ncNames14 = (($upgradableNc14 | ForEach-Object { [string]$_.Name }) -join ", ")
            Write-Sp2010Out "Service database(s) require B2B schema upgrade: $ncNames14" "Info"
            $psCfg14Exe = Join-Path $env:CommonProgramFiles "Microsoft Shared\Web Server Extensions\14\BIN\psconfig.exe"
            if (Test-Path -LiteralPath $psCfg14Exe) {
                Write-Sp2010Out "Running PSConfig B2B upgrade (psconfig.exe -cmd upgrade -inplace b2b -wait -force)..." "Info"
                $null = & $psCfg14Exe -cmd upgrade -inplace b2b -wait -force 2>&1
                if ($LASTEXITCODE -eq 0) {
                    Write-Sp2010Out "PSConfig B2B database schema upgrade completed." "Success"
                } else {
                    Write-Sp2010Out "Note: PSConfig B2B upgrade exited with code $LASTEXITCODE." "Warning"
                }
            } elseif (Get-Command Upgrade-SPFarm -ErrorAction SilentlyContinue) {
                try {
                    Upgrade-SPFarm -Confirm:$false -ErrorAction Stop | Out-Null
                    Write-Sp2010Out "Upgrade-SPFarm completed." "Success"
                } catch {
                    Write-Sp2010Out "Note running Upgrade-SPFarm: $($_.Exception.Message)" "Warning"
                }
            }
        }
    }
    if (Get-Command Set-SPDiagnosticConfig -ErrorAction SilentlyContinue) {
        $diagSvc = [Microsoft.SharePoint.Administration.SPDiagnosticsService]::Local
        if ($diagSvc -and $diagSvc.LogLocation -match '%') {
            $expandedLogLoc = [Environment]::ExpandEnvironmentVariables($diagSvc.LogLocation)
            Set-SPDiagnosticConfig -LogLocation $expandedLogLoc -ErrorAction SilentlyContinue
            Write-Sp2010Out "Expanded SPDiagnosticsService LogLocation to: $expandedLogLoc" "Success"
        }
    }
} catch { $null = $_ }

$centralAdminUrl = ""
$sampleSiteUrl   = ""

try {
    if (Get-Command Get-SPWebApplication -ErrorAction SilentlyContinue) {
        $caWebApp = Get-SPWebApplication -IncludeCentralAdministration -ErrorAction SilentlyContinue | Where-Object { $_.IsAdministrationWebApplication } | Select-Object -First 1
        if ($caWebApp -and $caWebApp.Url) {
            $centralAdminUrl = [string]$caWebApp.Url
        }
    }
} catch { $null = $_ }

if ((-not (Test-NonEmpty $centralAdminUrl)) -and (Get-Command New-SPCentralAdministration -ErrorAction SilentlyContinue)) {
    try {
        Write-Sp2010Out "Central Administration Web Application was not found - provisioning on port $CaPort..." "Warning"
        $null = New-SPCentralAdministration -Port $CaPort -WindowsAuthProvider $CaAuth -ErrorAction SilentlyContinue
        $caWebApp = Get-SPWebApplication -IncludeCentralAdministration -ErrorAction SilentlyContinue | Where-Object { $_.IsAdministrationWebApplication } | Select-Object -First 1
        if ($caWebApp -and $caWebApp.Url) {
            $centralAdminUrl = [string]$caWebApp.Url
        }
    } catch { $null = $_ }
}

$contentWebApp = $null
$rootSite      = $null
try {
    if (Get-Command Get-SPWebApplication -ErrorAction SilentlyContinue) {
        $contentWebApp = Get-SPWebApplication -ErrorAction SilentlyContinue | Select-Object -First 1
    }
    if ($contentWebApp) {
        $baseUrl = ([string]$contentWebApp.Url).TrimEnd('/')
        $rootSite = Get-SPSite -Identity $baseUrl -ErrorAction SilentlyContinue
        if (-not $rootSite) {
            $rootSite = Get-SPSite -WebApplication $contentWebApp -ErrorAction SilentlyContinue | Select-Object -First 1
        }
        if ($rootSite -and $rootSite.Url) {
            $sampleSiteUrl = [string]$rootSite.Url
        }
    }
} catch { $null = $_ }

if ((-not (Test-NonEmpty $sampleSiteUrl)) -and (-not $WaCreate)) {
    Write-Sp2010Out "Skipping default Web Application & Root Site Collection provisioning (CreateWebApp=False in sp_farm_config.json)." "Info"
}

if ((-not (Test-NonEmpty $sampleSiteUrl)) -and $WaCreate) {
    $psconfigExe = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\14\BIN\psconfig.exe"
    if ((Test-Path -LiteralPath $psconfigExe) -and $InstallMode -eq "2" -and (-not $WaCustom)) {
        Write-Sp2010Out "Running PSConfig evaluation site provisioning (-cmd evalprovision -provision -cmd sampledata -install)..." "Info"
        foreach ($evalArg in @("-cmd evalprovision -provision", "-cmd sampledata -install")) {
            try {
                $pEval = Start-Process -FilePath $psconfigExe -ArgumentList $evalArg -WindowStyle Hidden -PassThru -Wait
                Write-Sp2010Out "PSConfig ($evalArg) exited with code: $($pEval.ExitCode)" "Info"
            } catch { $null = $_ }
        }
        try {
            $contentWebApp = Get-SPWebApplication -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($contentWebApp) {
                $rootSite = Get-SPSite -WebApplication $contentWebApp -ErrorAction SilentlyContinue | Select-Object -First 1
                if ($rootSite -and $rootSite.Url) {
                    $sampleSiteUrl = [string]$rootSite.Url
                }
            }
        } catch { $null = $_ }
    }

    if ((-not (Test-NonEmpty $sampleSiteUrl)) -and (Get-Command New-SPWebApplication -ErrorAction SilentlyContinue)) {
        try {
            $hostNameLower = $env:COMPUTERNAME.ToLower()
            $targetWaUrl2010 = if (Test-NonEmpty $WaUrl) { $WaUrl } else { "http://$hostNameLower" }
            $vdirFolder2010 = if (Test-NonEmpty $WaHost) { "$WaHost$WaPort" } else { "$WaPort" }
            $vdirWebCfg2010 = "C:\inetpub\wwwroot\wss\VirtualDirectories\$vdirFolder2010\web.config"
            if (-not $contentWebApp) {
                Write-Sp2010Out "Provisioning SharePoint Web Application '$WaName' on port $WaPort (Content DB: '$WaDb')..." "Info"
                # Wait briefly if OWSTIMER is still finishing SPWebServiceInstance provisioning to avoid SPUpdatedConcurrencyException
                try {
                    $tWssWait2010 = [datetime]::Now
                    while ((([datetime]::Now) - $tWssWait2010).TotalSeconds -lt 45) {
                        $wssWebInst2010 = @(Get-SPServiceInstance -Server $env:COMPUTERNAME -ErrorAction SilentlyContinue | Where-Object {
                            $_.GetType().Name -eq "SPWebServiceInstance" -and (-not ($_.Service -and $_.Service.Name -match '(?i)WSS_Administration'))
                        }) | Select-Object -First 1
                        if (-not $wssWebInst2010 -or [string]$wssWebInst2010.Status -ne "Provisioning") { break }
                        Start-Sleep -Seconds 2
                    }
                } catch { $null = $_ }
                $farmObj = Get-SPFarm -ErrorAction SilentlyContinue
                $defaultSvcAcct = if ($farmObj -and $farmObj.DefaultServiceAccount) { [string]$farmObj.DefaultServiceAccount.Name } else { "" }
                $managedAcct = $null
                if (Get-Command Get-SPManagedAccount -ErrorAction SilentlyContinue) {
                    if ($InstallMode -ne "2" -and (Test-NonEmpty $AppPoolAccount) -and (Test-NonEmpty $AppPoolPass)) {
                        $managedAcct = Get-SPManagedAccount -Identity $AppPoolAccount -ErrorAction SilentlyContinue
                        if (-not $managedAcct) {
                            try {
                                $secPassAp = ConvertTo-SecureString -String $AppPoolPass -AsPlainText -Force
                                $credObjAp = New-Object System.Management.Automation.PSCredential($AppPoolAccount, $secPassAp)
                                $managedAcct = New-SPManagedAccount -Credential $credObjAp -ErrorAction SilentlyContinue
                            } catch { $null = $_ }
                        }
                    }
                    if (-not $managedAcct) {
                        $managedAcct = Get-SPManagedAccount -ErrorAction SilentlyContinue | Select-Object -First 1
                    }
                    if (-not $managedAcct -and (Test-NonEmpty $CfgAccount) -and (Test-NonEmpty $CfgPass) -and $CfgAccount -ine $netSvcName -and $CfgAccount -notmatch '(?i)Network\s*Service') {
                        try {
                            $secPass = ConvertTo-SecureString -String $CfgPass -AsPlainText -Force
                            $credObj = New-Object System.Management.Automation.PSCredential($CfgAccount, $secPass)
                            $managedAcct = New-SPManagedAccount -Credential $credObj -ErrorAction SilentlyContinue
                        } catch { $null = $_ }
                    }
                }
                $useKerb2010 = ($InstallMode -ne "2") -and (($WaAuth -eq "ClaimsKerberos") -or ($SpAuthMode -match 'Kerberos|Negotiate'))
                $authProv2010 = $null
                if ($useKerb2010 -and (Get-Command New-SPAuthenticationProvider -ErrorAction SilentlyContinue)) {
                    try {
                        $authProv2010 = New-SPAuthenticationProvider -UseWindowsIntegratedAuthentication -DisableKerberos:$false
                        Write-Sp2010Out "Configured Kerberos (Negotiate) AuthenticationProvider for Web Application '$WaName'." "Info"
                    } catch { $null = $_ }
                } elseif ($WaAuth -eq "ClaimsNTLM" -and $WaCustom -and (Get-Command New-SPAuthenticationProvider -ErrorAction SilentlyContinue)) {
                    try {
                        $authProv2010 = New-SPAuthenticationProvider -UseWindowsIntegratedAuthentication -DisableKerberos
                    } catch { $null = $_ }
                }
                $appPoolName = $WaAppPool
                for ($waTry2010 = 1; $waTry2010 -le 3; $waTry2010++) {
                    $existingWebApp80 = Get-SPWebApplication -Identity $targetWaUrl2010 -ErrorAction SilentlyContinue
                    if (-not $existingWebApp80) {
                        $existingWebApp80 = Get-SPWebApplication -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -eq $WaName -or $_.DisplayName -eq $appPoolName -or $_.Url -match ":$WaPort/|/$" } | Select-Object -First 1
                    }
                    if ($existingWebApp80) {
                        $contentWebApp = $existingWebApp80
                        try {
                            if (-not (Test-Path -LiteralPath $vdirWebCfg2010)) {
                                Write-Sp2010Out "Web Application '$($contentWebApp.DisplayName)' exists in ConfigDB without IIS VirtualDirectory $vdirFolder2010 — running Provision()..." "Warning"
                                $contentWebApp.Provision()
                            }
                        } catch { $null = $_ }
                        break
                    }
                    try {
                        $waAcct2010 = if ($managedAcct) { $managedAcct } elseif (Test-NonEmpty $defaultSvcAcct) { $defaultSvcAcct } else { $null }
                        if ($waAcct2010) {
                            $waParams2010 = @{
                                Name                   = $WaName
                                Port                   = $WaPort
                                ApplicationPool        = $appPoolName
                                ApplicationPoolAccount = $waAcct2010
                                DatabaseName           = $WaDb
                                URL                    = $targetWaUrl2010
                                ErrorAction            = "Stop"
                            }
                            if (Test-NonEmpty $WaHost) { $waParams2010["HostHeader"] = $WaHost }
                            if ($WaHttps) { $waParams2010["SecureSocketsLayer"] = $true }
                            if ($authProv2010) { $waParams2010["AuthenticationProvider"] = $authProv2010 }
                            $contentWebApp = New-SPWebApplication @waParams2010
                        }
                        break
                    } catch {
                        $exType2010 = if ($_.Exception) { $_.Exception.GetType().FullName } else { "" }
                        $inType2010 = if ($_.Exception -and $_.Exception.InnerException) { $_.Exception.InnerException.GetType().FullName } else { "" }
                        $waErr2010 = [string]$_.Exception.Message
                        $isConc2010 = ($exType2010 -match 'SPUpdatedConcurrencyException') -or ($inType2010 -match 'SPUpdatedConcurrencyException') -or ($waErr2010 -match '(?i)update conflict|konflikt aktualizacji|SPUpdatedConcurrencyException|OWSTIMER|re-try this action')
                        if ($waTry2010 -lt 3 -and $isConc2010) {
                            Write-Sp2010Out "OWSTIMER concurrency conflict during Web Application creation (attempt $waTry2010/3); refreshing farm cache and retrying..." "Warning"
                            Start-Sleep -Seconds 5
                            continue
                        }
                        $afterWebApp80 = Get-SPWebApplication -Identity $targetWaUrl2010 -ErrorAction SilentlyContinue
                        if (-not $afterWebApp80) {
                            $afterWebApp80 = Get-SPWebApplication -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -eq $WaName -or $_.DisplayName -eq $appPoolName } | Select-Object -First 1
                        }
                        if ($afterWebApp80) {
                            $contentWebApp = $afterWebApp80
                            try { $contentWebApp.Provision() } catch { $null = $_ }
                            break
                        }
                        throw
                    }
                }
                if ($contentWebApp) {
                    try {
                        if (-not (Test-Path -LiteralPath $vdirWebCfg2010)) {
                            $contentWebApp.Provision()
                        }
                    } catch { $null = $_ }
                    if ($useKerb2010) {
                        for ($kTry = 1; $kTry -le 3; $kTry++) {
                            try {
                                $freshWa = Get-SPWebApplication -ErrorAction SilentlyContinue | Where-Object { $_.Id -eq $contentWebApp.Id } | Select-Object -First 1
                                if ($freshWa) { $contentWebApp = $freshWa }
                                $iisDefK = $contentWebApp.IisSettings[[Microsoft.SharePoint.Administration.SPUrlZone]::Default]
                                $wcpK = if ($iisDefK) { $iisDefK.WindowsClaimsAuthenticationProvider } else { $null }
                                if ($iisDefK -and ($iisDefK.DisableKerberos -or ($wcpK -and $wcpK.DisableKerberos))) {
                                    $iisDefK.DisableKerberos = $false
                                    if ($wcpK) { $wcpK.DisableKerberos = $false }
                                    $contentWebApp.Update()
                                    $contentWebApp.ProvisionGlobally()
                                    Write-Sp2010Out "Enforced DisableKerberos=False (Kerberos Negotiate) on Web Application '$($contentWebApp.DisplayName)'." "Success"
                                }
                                break
                            } catch {
                                if ($kTry -lt 3) { Start-Sleep -Seconds 4; continue }
                                Write-Sp2010Out "Note enforcing DisableKerberos=False on '$($contentWebApp.DisplayName)': $($_.Exception.Message)" "Warning"
                            }
                        }
                    }
                    Write-Sp2010Out "Ready Web Application: $($contentWebApp.Url) (Content DB: $WaDb)" "Success"
                }
            }
            if ($contentWebApp) {
                try {
                    if ($contentWebApp.ContentDatabases.Count -eq 0 -and (Get-Command New-SPContentDatabase -ErrorAction SilentlyContinue)) {
                        Write-Sp2010Out "Attaching content database '$WaDb' to Web Application '$($contentWebApp.DisplayName)'..." "Info"
                        $null = New-SPContentDatabase -Name $WaDb -WebApplication $contentWebApp -ErrorAction SilentlyContinue
                    }
                } catch { $null = $_ }
                $targetSiteUrl = ([string]$contentWebApp.Url).TrimEnd('/')
                try {
                    if (Get-Command Get-SPFeature -ErrorAction SilentlyContinue) {
                        $waDefFeats = @(Get-SPFeature -Limit All -ErrorAction SilentlyContinue | Where-Object { $_.Scope -eq "WebApplication" -and $_.ActivateOnDefault -eq $true })
                        foreach ($wf in $waDefFeats) {
                            if (-not (Get-SPFeature -Identity $wf.Id -WebApplication $contentWebApp -ErrorAction SilentlyContinue)) {
                                Enable-SPFeature -Identity $wf.Id -Url $targetSiteUrl -ErrorAction SilentlyContinue | Out-Null
                            }
                        }
                    }
                } catch { $null = $_ }
                $existingSite = Get-SPSite -Identity $targetSiteUrl -ErrorAction SilentlyContinue
                if (-not $existingSite) {
                    Write-Sp2010Out "Creating root Site Collection '$SiteTitle' at $targetSiteUrl..." "Info"
                    $ownerAcct = if ((Test-NonEmpty $SiteAdmin1) -and $SiteAdmin1 -notmatch '(?i)SYSTEM$|Network\s*Service|Local\s*Service') {
                        $SiteAdmin1
                    } else {
                        try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "$env:COMPUTERNAME\Administrator" }
                    }
                    if ($ownerAcct -match '(?i)SYSTEM$|Network\s*Service|Local\s*Service') {
                        if ((Test-NonEmpty $CfgAccount) -and $CfgAccount -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') { $ownerAcct = $CfgAccount }
                        elseif ($adminAccountsForSp.Count -gt 0) { $ownerAcct = $adminAccountsForSp[0] }
                    }
                    $effTpl2010 = $SiteTemplate
                    $templateLcid = 1033
                    try {
                        $prefBaseLcid = 0
                        if (Test-NonEmpty $StateDir) {
                            $stBaseFile14 = Join-Path $StateDir "base_sp_language.txt"
                            $stJsonFile14 = Join-Path $StateDir "settings.json"
                            $rawBaseCult14 = ""
                            if (Test-Path -LiteralPath $stJsonFile14) {
                                $rawJ14 = [System.IO.File]::ReadAllText($stJsonFile14, [System.Text.Encoding]::UTF8)
                                if ($rawJ14 -match '"BaseSpLanguage"\s*:\s*"([^"]+)"') { $rawBaseCult14 = $matches[1].Trim() }
                            }
                            if ((-not (Test-NonEmpty $rawBaseCult14)) -and (Test-Path -LiteralPath $stBaseFile14)) {
                                $rawBaseCult14 = ([System.IO.File]::ReadAllText($stBaseFile14, [System.Text.Encoding]::UTF8)).Trim()
                            }
                            if (Test-NonEmpty $rawBaseCult14) {
                                try { $prefBaseLcid = [int]([System.Globalization.CultureInfo]::GetCultureInfo($rawBaseCult14).LCID) } catch { $prefBaseLcid = 0 }
                            }
                        }
                        $availTmpl = @(Get-SPWebTemplate -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq $effTpl2010 })
                        if ($availTmpl.Count -eq 0 -and $effTpl2010 -ine "STS#0") {
                            $effTpl2010 = "STS#0"
                            $availTmpl = @(Get-SPWebTemplate -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq "STS#0" })
                        }
                        $tmplLcids = @($availTmpl | ForEach-Object { [int]$_.LocaleId })
                        if ($SiteLcidCfg -gt 0 -and ($tmplLcids -contains $SiteLcidCfg)) {
                            $templateLcid = $SiteLcidCfg
                        } elseif ($prefBaseLcid -gt 0 -and ($tmplLcids -contains $prefBaseLcid)) {
                            $templateLcid = $prefBaseLcid
                        } elseif ($availTmpl.Count -gt 0 -and ($tmplLcids -notcontains 1033)) {
                            $templateLcid = [int]($availTmpl[0].LocaleId)
                        }
                    } catch { $null = $_ }
                    $siteParams2010 = @{
                        Url         = $targetSiteUrl
                        OwnerAlias  = $ownerAcct
                        Template    = $effTpl2010
                        Name        = $SiteTitle
                        Language    = $templateLcid
                        ErrorAction = "Stop"
                    }
                    if ($SiteHasAdmin2 -and (Test-NonEmpty $SiteAdmin2)) {
                        $siteParams2010["SecondaryOwnerAlias"] = $SiteAdmin2
                    }
                    $createdSite = New-SPSite @siteParams2010
                    if ($createdSite) {
                        $sampleSiteUrl = [string]$createdSite.Url
                        Write-Sp2010Out "Created sample Team Site collection: $sampleSiteUrl" "Success"
                    }
                } else {
                    $sampleSiteUrl = [string]$existingSite.Url
                    Write-Sp2010Out "Verified existing sample site collection: $sampleSiteUrl" "Success"
                }
            }
        } catch {
            Write-Sp2010Out "Could not auto-provision port 80 sample site: $($_.Exception.Message)" "Warning"
        }
    }
}

try {
    $builtinAdminsAcct = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value } catch { "BUILTIN\Administrators" }
    $authUsersAcct     = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-11")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\Authenticated Users" }
    $sysAcct           = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-18")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\SYSTEM" }

    foreach ($wa in @(Get-SPWebApplication -IncludeCentralAdministration -ErrorAction SilentlyContinue)) {
        if (-not $wa) { continue }
        $fullCtrlRole = $wa.PolicyRoles.GetSpecialRole([Microsoft.SharePoint.Administration.SPPolicyRoleType]::FullControl)
        if (-not $fullCtrlRole) { continue }
        $useClaims = [bool]$wa.UseClaimsAuthentication
        $policyPrincipals = New-Object System.Collections.Generic.List[string]
        foreach ($admAcc in $adminAccountsForSp) {
            if (Test-NonEmpty $admAcc) {
                if (-not $policyPrincipals.Contains($admAcc)) { $policyPrincipals.Add($admAcc) }
                if ($useClaims) {
                    $claimAcc = "i:0#.w|$($admAcc.ToLower())"
                    if (-not $policyPrincipals.Contains($claimAcc)) { $policyPrincipals.Add($claimAcc) }
                }
            }
        }
        foreach ($extraP in @($builtinAdminsAcct, $sysAcct)) {
            if (-not $policyPrincipals.Contains($extraP)) { $policyPrincipals.Add($extraP) }
        }
        $waUpdated = $false
        foreach ($pLogin in $policyPrincipals) {
            try {
                $pol = $wa.Policies[$pLogin]
                if (-not $pol) { $pol = $wa.Policies.Add($pLogin, $pLogin) }
                if ($pol -and -not $pol.PolicyRoleBindings[$fullCtrlRole]) {
                    $pol.PolicyRoleBindings.Add($fullCtrlRole)
                    $waUpdated = $true
                }
            } catch { $null = $_ }
        }
        if ($waUpdated) { try { $wa.Update() } catch { $null = $_ } }
    }

    $sitesToGrant = @()
    if (Test-NonEmpty $centralAdminUrl) {
        $caSiteObj = Get-SPSite -Identity $centralAdminUrl.TrimEnd('/') -ErrorAction SilentlyContinue
        if ($caSiteObj) { $sitesToGrant += $caSiteObj }
    }
    if (Test-NonEmpty $sampleSiteUrl) {
        $smSiteObj = Get-SPSite -Identity $sampleSiteUrl.TrimEnd('/') -ErrorAction SilentlyContinue
        if ($smSiteObj) { $sitesToGrant += $smSiteObj }
    }
    foreach ($spSite in $sitesToGrant) {
        if (-not $spSite -or -not $spSite.RootWeb) { continue }
        $rw = $spSite.RootWeb
        $isClaimsSite = [bool]$spSite.WebApplication.UseClaimsAuthentication
        foreach ($admAcc in $adminAccountsForSp) {
            $loginsToTry = if ($isClaimsSite) { @("i:0#.w|$admAcc", $admAcc) } else { @($admAcc) }
            foreach ($lg in $loginsToTry) {
                try {
                    $ensuredUser = $rw.EnsureUser($lg)
                    if ($ensuredUser) {
                        $ensuredUser.IsSiteAdmin = $true
                        $ensuredUser.Update()
                        if ($rw.AssociatedOwnerGroup) { try { $rw.AssociatedOwnerGroup.AddUser($ensuredUser) } catch { $null = $_ } }
                        break
                    }
                } catch { $null = $_ }
            }
        }
        if (-not $spSite.WebApplication.IsAdministrationWebApplication) {
            $grpCandidates2010 = if ($InstallMode -eq "1") { @($builtinAdminsAcct) } else { @($builtinAdminsAcct, $authUsersAcct) }
            foreach ($grpLg in $grpCandidates2010) {
                try {
                    $uGrp = $rw.EnsureUser($grpLg)
                    if ($uGrp) {
                        $isBuiltinAdminGrp = ($grpLg -ieq $builtinAdminsAcct) -or ($grpLg -match '(?i)s-1-5-32-544')
                        if ($isBuiltinAdminGrp) {
                            $uGrp.IsSiteAdmin = $true
                            $uGrp.Update()
                            if ($rw.AssociatedOwnerGroup) { try { $rw.AssociatedOwnerGroup.AddUser($uGrp) } catch { $null = $_ } }
                        } else {
                            if ($rw.AssociatedVisitorGroup) { try { $rw.AssociatedVisitorGroup.AddUser($uGrp) } catch { $null = $_ } }
                            elseif ($rw.AssociatedMemberGroup) { try { $rw.AssociatedMemberGroup.AddUser($uGrp) } catch { $null = $_ } }
                        }
                    }
                } catch { $null = $_ }
            }
        }
        try {
            $installedSpLangs = @([Microsoft.SharePoint.SPRegionalSettings]::GlobalInstalledLanguages)
            if ($installedSpLangs.Count -gt 1) {
                $rw.IsMultilingual = $true
                $rw.OverwriteTranslationsOnChange = $true
                foreach ($spLang in $installedSpLangs) {
                    if ($spLang -and $spLang.LCID -ne $rw.Language) {
                        $ciObj = [System.Globalization.CultureInfo]::GetCultureInfo([int]$spLang.LCID)
                        if ($ciObj -and (@($rw.SupportedUICultures | ForEach-Object { $_.LCID }) -notcontains [int]$spLang.LCID)) {
                            $rw.AddSupportedUICulture($ciObj)
                        }
                    }
                }
            }
        } catch { $null = $_ }
        $rw.Update()
        try { $spSite.Dispose() } catch { $null = $_ }
    }
    Write-Sp2010Out "Verified Full Control Web Application policies and Site Collection Administrator permissions in SharePoint 2010 (CLR v2.0)." "Success"
} catch {
    Write-Sp2010Out "Warning configuring SharePoint 2010 site/webapp permissions: $($_.Exception.Message) (Line $($_.InvocationInfo.ScriptLineNumber))" "Warning"
}

[Console]::Out.WriteLine("SP2010_CA_URL=$centralAdminUrl")
[Console]::Out.WriteLine("SP2010_SITE_URL=$sampleSiteUrl")
'@
        [System.IO.File]::WriteAllText($sp2010HelperPath, $sp2010HelperCode, [System.Text.Encoding]::UTF8)
        if (Get-Command Set-SPPrivateStateFileAcl -ErrorAction SilentlyContinue) {
            Set-SPPrivateStateFileAcl -FilePath $sp2010HelperPath
        }
        if (Get-Command Repair-SPNet20MachineConfigForPs2 -ErrorAction SilentlyContinue) {
            if (Repair-SPNet20MachineConfigForPs2) {
                Write-PostConfigLog "Registered missing <section name='uri'> in .NET 2.0 machine.config for SharePoint 2010 PowerShell 2.0 compatibility." "Success"
            }
        }
        $nativePs2 = if (Get-Command Get-SPPowerShell20Exe -ErrorAction SilentlyContinue) { Get-SPPowerShell20Exe } elseif (Get-Command Get-SPNativePowerShellExe -ErrorAction SilentlyContinue) { Get-SPNativePowerShellExe } else { "powershell.exe" }
        $ps2Lines = @(& $nativePs2 -Version 2.0 -NoProfile -ExecutionPolicy Bypass -File $sp2010HelperPath 2>&1)
        foreach ($lineItem in $ps2Lines) {
            $lStr = [string]$lineItem
            if ($lStr -match '^\[SP2010LOG\|([^\]]+)\]\s*(.*)$') {
                Write-PostConfigLog $matches[2] $matches[1]
            } elseif ($lStr -match '^SP2010_CA_URL=(.*)$') {
                $centralAdminUrl = $matches[1].Trim()
            } elseif ($lStr -match '^SP2010_SITE_URL=(.*)$') {
                $sampleSiteUrl = $matches[1].Trim()
            }
        }
    } catch {
        Write-PostConfigLog "Warning executing SharePoint 2010 PowerShell 2.0 helper: $($_.Exception.Message)" "Warning"
    } finally {
        if ($sp2010HelperPath) {
            Remove-Item -LiteralPath $sp2010HelperPath -Force -ErrorAction SilentlyContinue
        }
        foreach ($sp2010EnvKey in @(
            "SP2010_INSTALL_MODE", "SP2010_CFG_ACCOUNT", "SP2010_APPPOOL_ACCOUNT", "SP2010_SVC_ACCOUNT",
            "SP2010_CFG_PASS", "SP2010_APPPOOL_PASS", "SP2010_SEARCH_PASS", "SP2010_SP_AUTH_MODE",
            "SP2010_IS_DC", "SP2010_ADMIN_LIST", "SP2010_STATE_DIR",
            "SP2010_WA_CREATE", "SP2010_WA_CUSTOM", "SP2010_WA_NAME", "SP2010_WA_APPPOOL",
            "SP2010_WA_DB", "SP2010_WA_PORT", "SP2010_WA_HTTPS", "SP2010_WA_HOST",
            "SP2010_WA_URL", "SP2010_WA_AUTH", "SP2010_SITE_TITLE", "SP2010_SITE_ADMIN1",
            "SP2010_SITE_ADMIN2", "SP2010_SITE_HAS_ADMIN2", "SP2010_SITE_TEMPLATE", "SP2010_SITE_LCID",
            "SP2010_CA_PORT", "SP2010_CA_AUTH"
        )) {
            [Environment]::SetEnvironmentVariable($sp2010EnvKey, $null, "Process")
        }
    }
}

# Verify SharePoint 2013 (Hive 15) MSI sub-packages have SP1 Mark 2 (>= 15.0.4571.1500) applied
# (Prevents Windows Update from offering KB2880556 when Catalyst setup.exe silently ignored error 1603 on coreservermuisp-*.msp).
# Note: 6 SharePoint 2013 LIP languages (az-Latn-AZ/042C, mk-MK/042F, cy-GB/0452, prs-AF/048C, ga-IE/083C, bs-Latn-BA/141A) ship as
# integrated SP1 media (SPF2013: 15.0.4569.1506; SPS2013: 15.0.4607.1000) with no standalone KB2880555/KB2880554 MSP.
if ($spHive -eq "15") {
    try {
        $minSp1MsiVer = [version]"15.0.4571.1500"
        $minSp1Mark1LipVer = [version]"15.0.4569.1506"
        $sp1Mark1OnlyLcidHex = @("042C", "042F", "0452", "048C", "083C", "141A")
        $unpatched15 = @(Get-ChildItem "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall" -ErrorAction SilentlyContinue |
            Where-Object { $_.PSChildName -match '^\{90150000-10(7F|80)-([0-9A-Fa-f]{4})-1000-0000000FF1CE\}$' } |
            ForEach-Object {
                $lcidHex = $matches[2].ToUpperInvariant()
                $reqVer = if ($sp1Mark1OnlyLcidHex -contains $lcidHex) { $minSp1Mark1LipVer } else { $minSp1MsiVer }
                $p = Get-ItemProperty -LiteralPath $_.PSPath -ErrorAction SilentlyContinue
                $vStr = if ($p) { [string]$p.DisplayVersion } else { "" }
                $vObj = try { [version]$vStr } catch { $null }
                if (-not $vObj -or $vObj -lt $reqVer) {
                    [PSCustomObject]@{
                        ProductCode    = $_.PSChildName.ToUpper()
                        DisplayName    = if ($p -and $p.DisplayName) { [string]$p.DisplayName } else { $_.PSChildName }
                        DisplayVersion = $vStr
                    }
                }
            })

        if ($unpatched15.Count -gt 0) {
            $searchRoots = New-Object 'System.Collections.Generic.List[string]'
            if (-not [string]::IsNullOrWhiteSpace($env:SP_INSTALL_DIR) -and (Test-Path -LiteralPath $env:SP_INSTALL_DIR -ErrorAction SilentlyContinue)) {
                $searchRoots.Add($env:SP_INSTALL_DIR.TrimEnd('\'))
            }
            if ($projectRoot -and (Test-Path -LiteralPath $projectRoot) -and (-not $searchRoots.Contains($projectRoot))) {
                $searchRoots.Add($projectRoot)
            }

            $perfProvKey = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Perflib\_V2Providers\{23de4b5f-b724-4b36-9843-7d237f851a5f}"
            $osrvManResolved = @(
                "C:\Program Files\Microsoft Office Servers\15.0\Bin\OSRVmanifest.man",
                "C:\Program Files\Windows SharePoint Services\15.0\Bin\OSRVmanifest.man"
            ) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1

            foreach ($item in $unpatched15) {
                Write-PostConfigLog "Detected SharePoint 2013 MSI component missing SP1 Mark 2 baseline: $($item.DisplayName) ($($item.ProductCode), version $($item.DisplayVersion)). Searching for slipstream MSP..." "Warning"
                $matchedMsp = $null
                foreach ($sRoot in $searchRoots) {
                    $candMsps = @(Get-ChildItem -LiteralPath $sRoot -Recurse -Filter "coreserver*.msp" -File -ErrorAction SilentlyContinue)
                    foreach ($cm in $candMsps) {
                        $cXml = [System.IO.Path]::ChangeExtension($cm.FullName, ".xml")
                        if (Test-Path -LiteralPath $cXml) {
                            $rawX = [System.IO.File]::ReadAllText($cXml, [System.Text.Encoding]::UTF8)
                            if ($rawX -imatch [regex]::Escape($item.ProductCode)) {
                                $matchedMsp = $cm.FullName
                                break
                            }
                        }
                    }
                    if ($matchedMsp) { break }
                }

                if ($matchedMsp) {
                    if ((Test-Path -LiteralPath $perfProvKey) -and $osrvManResolved) {
                        & "$env:windir\System32\unlodctr.exe" "/m:$osrvManResolved" >$null 2>&1
                    }
                    $fixLog = Join-Path $env:TEMP ("PostConfig_SP1Fix_{0}.log" -f ($item.ProductCode -replace '[^0-9A-Fa-f]', ''))
                    Write-PostConfigLog "Applying SP1 Mark 2 patch $(Split-Path -Leaf $matchedMsp) to $($item.ProductCode)..." "Info"
                    $pMsp = Start-Process -FilePath "$env:windir\System32\msiexec.exe" -ArgumentList ('/p "{0}" /n "{1}" /qn /norestart /l*v "{2}"' -f $matchedMsp, $item.ProductCode, $fixLog) -Wait -PassThru
                    if (-not (Test-Path -LiteralPath $perfProvKey) -and $osrvManResolved) {
                        & "$env:windir\System32\lodctr.exe" "/m:$osrvManResolved" (Split-Path -Parent $osrvManResolved) >$null 2>&1
                    }
                    $rechk = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\$($item.ProductCode)" -ErrorAction SilentlyContinue
                    $reVerStr = if ($rechk) { [string]$rechk.DisplayVersion } else { "" }
                    $reVer = try { [version]$reVerStr } catch { $null }
                    if ($reVer -and $reVer -ge $minSp1MsiVer) {
                        Write-PostConfigLog "Successfully updated $($item.DisplayName) ($($item.ProductCode)) to SP1 Mark 2 ($reVerStr)." "Success"
                    } else {
                        Write-PostConfigLog "ERROR: SharePoint 2013 MSI component $($item.DisplayName) ($($item.ProductCode)) remains at version '$reVerStr' (msiexec exit code: $($pMsp.ExitCode))." "Error"
                    }
                } else {
                    Write-PostConfigLog "ERROR: Could not locate coreserver*.msp for unpatched SharePoint 2013 MSI component $($item.DisplayName) ($($item.ProductCode), version $($item.DisplayVersion))." "Error"
                }
            }
        } else {
            Write-PostConfigLog "Verified all SharePoint 2013 Shared Components / MUI MSI packages are at SP1 Mark 2 baseline (>= 15.0.4571.1502)." "Success"
        }
    } catch {
        Write-PostConfigLog "Warning verifying SharePoint 2013 SP1 MSI baseline: $($_.Exception.Message)" "Warning"
    }
}

# Verify SharePoint Farm Service Instances (Central Administration, Foundation Web Application, Administration, Search)
try {
    if (($spHive -ne "14" -or [Environment]::Version.Major -eq 2) -and (Get-Command Get-SPServiceInstance -ErrorAction SilentlyContinue)) {
        $searchSvcAcctTarget = if (-not [string]::IsNullOrWhiteSpace($cfgSearchAccount)) { $cfgSearchAccount } elseif (-not [string]::IsNullOrWhiteSpace($cfgServicesAccount)) { $cfgServicesAccount } else { $cfgAccount }
        $searchManagedAcctPost = $null
        if (($isDcPost -or $InstallMode -ne "2") -and -not [string]::IsNullOrWhiteSpace($searchSvcAcctTarget) -and -not [string]::IsNullOrWhiteSpace($cfgSearchPass) -and $searchSvcAcctTarget -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') {
            if (Get-Command Get-SPManagedAccount -ErrorAction SilentlyContinue) {
                $searchManagedAcctPost = Get-SPManagedAccount -Identity $searchSvcAcctTarget -ErrorAction SilentlyContinue
                if (-not $searchManagedAcctPost) {
                    try {
                        $secSearchPass = ConvertTo-SecureString -String $cfgSearchPass -AsPlainText -Force
                        $credSearchObj = New-Object System.Management.Automation.PSCredential($searchSvcAcctTarget, $secSearchPass)
                        $searchManagedAcctPost = New-SPManagedAccount -Credential $credSearchObj -ErrorAction SilentlyContinue
                    } catch { $null = $_ }
                }
            }
            if (-not $searchManagedAcctPost) {
                $farmDefaultSearch = try { (Get-SPFarm -ErrorAction SilentlyContinue).DefaultServiceAccount } catch { $null }
                if ($farmDefaultSearch) { $searchManagedAcctPost = $farmDefaultSearch }
            }
        }
        # In Farm mode, also ensure dedicated sp-search account is assigned to Search Service process identity when still on LocalService
        if ($searchManagedAcctPost -and ($isDcPost -or $InstallMode -ne "2")) {
            try {
                if (Get-Command Get-SPEnterpriseSearchService -ErrorAction SilentlyContinue) {
                    $entSearchSvc = Get-SPEnterpriseSearchService -ErrorAction SilentlyContinue
                    if ($entSearchSvc -and $entSearchSvc.ProcessIdentity -and ([string]$entSearchSvc.ProcessIdentity.CurrentIdentityType -eq "LocalService" -or (-not [string]::IsNullOrWhiteSpace($cfgSearchAccount) -and $entSearchSvc.ProcessIdentity.Username -ine $searchManagedAcctPost.Username))) {
                        $entSearchSvc.ProcessIdentity.CurrentIdentityType = [Microsoft.SharePoint.Administration.IdentityType]::SpecificUser
                        $entSearchSvc.ProcessIdentity.ManagedAccount = $searchManagedAcctPost
                        $entSearchSvc.ProcessIdentity.Update()
                        try { $entSearchSvc.ProcessIdentity.Deploy() } catch { $null = $_ }
                        Write-PostConfigLog "Assigned Search Service Managed Account '$($searchManagedAcctPost.Username)' to SharePoint Server Search service." "Success"
                    }
                }
            } catch { $null = $_ }
        }

        $allInstances = @(Get-SPServiceInstance -Server $env:COMPUTERNAME -ErrorAction SilentlyContinue)
        if ($allInstances.Count -eq 0) {
            $allInstances = @(Get-SPServiceInstance -ErrorAction SilentlyContinue | Where-Object { -not $_.Server -or $_.Server.Name -ieq $env:COMPUTERNAME })
        }
        # Order instances so Search Host Controller starts before SharePoint Server Search
        $orderedInstances = @($allInstances | Sort-Object -Property @{
            Expression = {
                $tn = [string]$_.TypeName
                if ($tn -match '(?i)Search Host Controller') { 1 }
                elseif ($tn -match '(?i)SharePoint Server Search') { 2 }
                else { 0 }
            }
        })
        foreach ($inst in $orderedInstances) {
            $tName = [string]$inst.TypeName
            $tCls  = [string]$inst.GetType().Name
            if ($tCls -in @('SPWebServiceInstance', 'SPWindowsTokenServiceInstance', 'SearchServiceInstance', 'SearchRuntimeServiceInstance', 'SearchHostControllerServiceInstance', 'SPHelpSearchServiceInstance') -or
                $tName -match '(?i)Central Administration|Foundation Web Application|SharePoint Server Search|SharePoint Foundation Search|Search Host Controller|Claims to Windows Token') {
                $instStatus = [string]$inst.Status
                if (@("Disabled", "Offline") -contains $instStatus) {
                    if ($isDcPost -and ($tCls -in @('SearchServiceInstance', 'SPHelpSearchServiceInstance') -or $tName -match '(?i)Search') -and $inst.Service -and $inst.Service.ProcessIdentity) {
                        try {
                            $piSearch = $inst.Service.ProcessIdentity
                            if ([string]$piSearch.CurrentIdentityType -eq "LocalService" -and $searchManagedAcctPost) {
                                $piSearch.CurrentIdentityType = [Microsoft.SharePoint.Administration.IdentityType]::SpecificUser
                                $piSearch.ManagedAccount = $searchManagedAcctPost
                                $piSearch.Update()
                                try { $piSearch.Deploy() } catch { $null = $_ }
                                Write-PostConfigLog "Assigned domain ManagedAccount '$($searchManagedAcctPost.Username)' to '$tName' before provisioning on Domain Controller." "Success"
                            }
                        } catch { $null = $_ }
                    }
                    try {
                        Write-PostConfigLog "Starting SharePoint Service Instance: $tName (Current status: $instStatus)..." "Info"
                        Start-SPServiceInstance -Identity $inst -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
                    } catch { $null = $_ }
                } elseif ($instStatus -eq "Provisioning") {
                    $pendingInstJobs = @(Get-SPTimerJob -ErrorAction SilentlyContinue | Where-Object { $_.Name -like "*$($inst.Id)*" })
                    if ($pendingInstJobs.Count -eq 0) {
                        Write-PostConfigLog "SharePoint Service Instance '$tName' is stuck in Provisioning with no active OWSTIMER job - running synchronous Provision() to recover..." "Warning"
                        try {
                            $freshInst = Get-SPServiceInstance -Identity $inst.Id -ErrorAction SilentlyContinue
                            if ($freshInst -and ([string]$freshInst.Status -eq "Provisioning")) {
                                $freshInst.Provision()
                                Write-PostConfigLog "Recovered SharePoint Service Instance '$tName' to Online." "Success"
                            }
                        } catch {
                            Write-PostConfigLog "Note recovering stuck Provisioning instance '$tName': $($_.Exception.Message)" "Warning"
                        }
                    } else {
                        Write-PostConfigLog "SharePoint Service Instance '$tName' is currently Provisioning in OWSTIMER (skipping duplicate start to avoid Event ID 6481 update conflict)." "Info"
                    }
                }
            }
        }
    }
} catch {
    Write-PostConfigLog "Warning checking SharePoint Service Instances: $($_.Exception.Message)" "Warning"
}

# Ensure SPAdminV4 stays Automatic and Running (in Stand-alone mode, psconfig disables SPAdminV4)
try {
    $spAdminRegPath = "HKLM:\SYSTEM\CurrentControlSet\Services\SPAdminV4"
    if (Test-Path -LiteralPath $spAdminRegPath) {
        Set-ItemProperty -LiteralPath $spAdminRegPath -Name "Start" -Value 2 -Type DWord -ErrorAction SilentlyContinue
    }
    Set-Service -Name "SPAdminV4" -StartupType Automatic -ErrorAction SilentlyContinue
    $spAdm = Get-Service -Name "SPAdminV4" -ErrorAction SilentlyContinue
    if ($spAdm -and $spAdm.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
        Start-Service -Name "SPAdminV4" -ErrorAction SilentlyContinue
    }
} catch { $null = $_ }

# Check Search & Distributed Cache Windows services if installed
foreach ($optSvc in @("SPSearchHostController", "OSearch15", "OSearch16", "OSearch14", "SPSearch4", "c2wts")) {
    $sObj = Get-Service -Name $optSvc -ErrorAction SilentlyContinue
    if ($sObj -and $sObj.StartType -ne [System.ServiceProcess.ServiceStartMode]::Disabled) {
        if ($sObj.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
            try { Start-Service -Name $optSvc -ErrorAction SilentlyContinue } catch { $null = $_ }
        }
    }
}
# Check & repair Distributed Cache (AppFabric 1.1) across all installation modes (SP2013+)
if ($spHive -ne "14") {
    $skipDcPostCfg = [bool]($farmCfgObjPost -and $farmCfgObjPost.PSObject.Properties['SkipRegisterAsDistributedCacheHost'] -and $farmCfgObjPost.SkipRegisterAsDistributedCacheHost)
    if ($skipDcPostCfg) {
        Write-PostConfigLog "Skipping Distributed Cache provisioning/repair (-skipregisterasdistributedcachehost enabled in sp_farm_config.json)." "Info"
    } else {
        try {
            $repairDcScript = Join-Path $PSScriptRoot "extra\Repair-SPDistributedCache.ps1"
            if (Test-Path -LiteralPath $repairDcScript) {
                $null = & $repairDcScript -InstallMode $InstallMode
            }
        } catch {
            Write-PostConfigLog "Warning running Repair-SPDistributedCache.ps1: $($_.Exception.Message)" "Warning"
        }
    }
}

# Validate Service Application Proxies and upgrade any pending databases
try {
    if (Get-Command Get-SPServiceApplicationProxy -ErrorAction SilentlyContinue) {
        $proxies = @(Get-SPServiceApplicationProxy -ErrorAction SilentlyContinue)
        foreach ($prx in $proxies) {
            try {
                if (($prx.GetType().Name -eq "SPUsageApplicationProxy" -or [string]$prx.TypeName -like "*Usage and Health*") -and ([string]$prx.Status -ne "Online")) {
                    $prx.Provision()
                    Write-PostConfigLog "Provisioned stopped Usage and Health Data Collection Proxy (Status: Online)." "Success"
                    $defPgPost = Get-SPServiceApplicationProxyGroup -Default -ErrorAction SilentlyContinue
                    if ($defPgPost -and (-not ($defPgPost.Proxies | Where-Object { $_.Id -eq $prx.Id }))) {
                        $null = Add-SPServiceApplicationProxyGroupMember -Identity $defPgPost -Member $prx -ErrorAction SilentlyContinue
                    }
                }
                if ($prx.PSObject.Methods['ValidateBackwardsCompatibility']) { $prx.ValidateBackwardsCompatibility() }
                if ($prx.PSObject.Methods['Upgrade']) { $prx.Upgrade() }
                $prx.Update()
            } catch { $null = $_ }
        }
    }
    if (Get-Command Get-SPDatabase -ErrorAction SilentlyContinue) {
        # Ensure Setup Account can open farm-owned service DBs (SecureStore, BDC) before checking NeedsUpgrade / PSConfig B2B
        if (Get-Command Grant-SPSetupAccountFarmDbAccess -ErrorAction SilentlyContinue) {
            $farmDefNamePc = try { [string](Get-SPFarm -ErrorAction SilentlyContinue).DefaultServiceAccount.Name } catch { "" }
            if ([string]::IsNullOrWhiteSpace($farmDefNamePc)) { $farmDefNamePc = $cfgAccount }
            $curCallerPc = try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "" }
            foreach ($chkDb in @(Get-SPDatabase -ErrorAction SilentlyContinue)) {
                if (-not (Test-SPDatabaseCallerSqlAccess -Database $chkDb)) {
                    $grRes = Grant-SPSetupAccountFarmDbAccess -Database $chkDb -SetupAccount $curCallerPc -FarmAccount $farmDefNamePc -FarmPassword $cfgPass
                    if ($grRes -and $grRes.Success -and $grRes.Changed) {
                        Write-PostConfigLog $grRes.Message "Success"
                    }
                }
            }
        }
        $dbsNeedUpg = @(Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { $_.NeedsUpgrade -eq $true -or $_.NeedsUpgradeIncludeChildren -eq $true -or ([string]$_.IsBackwardsCompatible -eq 'False') })
        foreach ($db in $dbsNeedUpg) {
            if (($db -is [Microsoft.SharePoint.Administration.SPContentDatabase]) -and (Get-Command Upgrade-SPContentDatabase -ErrorAction SilentlyContinue)) {
                Write-PostConfigLog "Upgrading content database schema: $($db.Name)..." "Info"
                try {
                    Upgrade-SPContentDatabase -Identity $db -Confirm:$false -ErrorAction Stop | Out-Null
                    Write-PostConfigLog "Upgraded content database schema: $($db.Name)" "Success"
                } catch {
                    Write-PostConfigLog "Note upgrading content database '$($db.Name)': $($_.Exception.Message)" "Warning"
                }
            } elseif ($db.GetType().Name -eq 'StateDatabase') {
                try {
                    $farmDefAcctPc = (Get-SPFarm -ErrorAction SilentlyContinue).DefaultServiceAccount
                    if ($farmDefAcctPc -and (-not [string]::IsNullOrEmpty([string]$farmDefAcctPc.Name)) -and $db.PSObject.Methods['GrantAccessToProcessIdentity']) {
                        $db.GrantAccessToProcessIdentity([string]$farmDefAcctPc.Name)
                    }
                } catch { $null = $_ }
                if (([string]$db.IsBackwardsCompatible -eq 'False') -and (Get-Command Initialize-SPStateServiceDatabase -ErrorAction SilentlyContinue)) {
                    try { $null = Initialize-SPStateServiceDatabase -Identity $db -ErrorAction SilentlyContinue } catch { $null = $_ }
                }
            }
        }
        $nonContentUpg = @(Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { (-not ($_ -is [Microsoft.SharePoint.Administration.SPContentDatabase])) -and ($_.NeedsUpgrade -eq $true -or $_.NeedsUpgradeIncludeChildren -eq $true -or ([string]$_.IsBackwardsCompatible -eq 'False')) })
        $upgradableNc = @()
        $lockedNc = @()
        foreach ($ncDb in $nonContentUpg) {
            if (-not (Get-Command Test-SPDatabaseCallerSqlAccess -ErrorAction SilentlyContinue) -or (Test-SPDatabaseCallerSqlAccess -Database $ncDb)) {
                $upgradableNc += $ncDb
            } else {
                $lockedNc += $ncDb
            }
        }
        if ($lockedNc.Count -gt 0) {
            $lkNamesPc = (($lockedNc | ForEach-Object { [string]$_.Name }) -join ", ")
            $curAcctHint = try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "SetupAccount" }
            Write-PostConfigLog "Skipping PSConfig B2B for farm-owned database(s) not openable by '$curAcctHint': $lkNamesPc. Grant db_owner in SQL before running future CU PSConfig." "Warning"
        }
        if ($upgradableNc.Count -gt 0) {
            $ncNames = (($upgradableNc | ForEach-Object { [string]$_.Name }) -join ", ")
            Write-PostConfigLog "Service database(s) require build-to-build schema upgrade: $ncNames" "Info"
            $psCfgPcExe = Join-Path $env:CommonProgramFiles "Microsoft Shared\Web Server Extensions\$spHive\BIN\psconfig.exe"
            if (Test-Path -LiteralPath $psCfgPcExe) {
                Write-PostConfigLog "Running PSConfig B2B upgrade (psconfig.exe -cmd upgrade -inplace b2b -wait -force)..." "Info"
                $null = & $psCfgPcExe -cmd upgrade -inplace b2b -wait -force 2>&1
                if ($LASTEXITCODE -eq 0) {
                    Write-PostConfigLog "PSConfig B2B database schema upgrade completed cleanly." "Success"
                } else {
                    Write-PostConfigLog "Note: PSConfig B2B upgrade exited with code $LASTEXITCODE." "Warning"
                    if (Get-Command Upgrade-SPFarm -ErrorAction SilentlyContinue) {
                        try { Upgrade-SPFarm -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch { $null = $_ }
                    }
                }
            } elseif (Get-Command Upgrade-SPFarm -ErrorAction SilentlyContinue) {
                try {
                    Upgrade-SPFarm -Confirm:$false -ErrorAction Stop | Out-Null
                    Write-PostConfigLog "Upgrade-SPFarm completed." "Success"
                } catch {
                    Write-PostConfigLog "Note running Upgrade-SPFarm: $($_.Exception.Message)" "Warning"
                }
            }
            foreach ($stRemPc in @(Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { $_.GetType().Name -eq 'StateDatabase' -and ([string]$_.IsBackwardsCompatible -eq 'False') })) {
                try {
                    $stRemPc.Provision()
                    Write-PostConfigLog "Re-provisioned StateDatabase schema: $($stRemPc.Name)" "Success"
                } catch {
                    Write-PostConfigLog "Note re-provisioning StateDatabase '$($stRemPc.Name)': $($_.Exception.Message)" "Warning"
                }
            }
        }
    }
} catch { $null = $_ }

# Ensure WSS DataPath registry value and expanded SPDiagnosticsService.LogLocation (fixes ULS amsgw / amsgy in AppServerDrivesAreNearlyFull)
try {
    foreach ($hVer in @("14.0", "15.0", "16.0")) {
        $wssRegKey = "HKLM:\Software\Microsoft\Shared Tools\Web Server Extensions\$hVer\WSS"
        if (Test-Path -LiteralPath $wssRegKey) {
            $curDataPath = (Get-ItemProperty -LiteralPath $wssRegKey -Name "DataPath" -ErrorAction SilentlyContinue).DataPath
            if ([string]::IsNullOrWhiteSpace($curDataPath)) {
                $srchSetupKey = "HKLM:\SOFTWARE\Microsoft\Office Server\$hVer\Search\Setup"
                $resolvedDataPath = if (Test-Path -LiteralPath $srchSetupKey) {
                    (Get-ItemProperty -LiteralPath $srchSetupKey -Name "DataDirectory" -ErrorAction SilentlyContinue).DataDirectory
                } else { $null }
                if ([string]::IsNullOrWhiteSpace($resolvedDataPath)) {
                    $candWssData = "C:\Program Files\Windows SharePoint Services\$hVer\Data\"
                    $candMosData = "C:\Program Files\Microsoft Office Servers\$hVer\Data\"
                    $resolvedDataPath = if (Test-Path -LiteralPath $candWssData) { $candWssData } else { $candMosData }
                }
                Set-ItemProperty -LiteralPath $wssRegKey -Name "DataPath" -Value $resolvedDataPath -ErrorAction SilentlyContinue
                Write-PostConfigLog "Configured WSS DataPath in registry ($hVer): $resolvedDataPath" "Success"
            }
        }
    }
    if (Get-Command Set-SPDiagnosticConfig -ErrorAction SilentlyContinue) {
        $diagSvc = [Microsoft.SharePoint.Administration.SPDiagnosticsService]::Local
        if ($diagSvc -and $diagSvc.LogLocation -match '%') {
            $expandedLogLoc = [Environment]::ExpandEnvironmentVariables($diagSvc.LogLocation)
            Set-SPDiagnosticConfig -LogLocation $expandedLogLoc -ErrorAction SilentlyContinue
            Write-PostConfigLog "Expanded SPDiagnosticsService LogLocation to: $expandedLogLoc" "Success"
        }
    }
} catch { $null = $_ }

# Exclude unsupported 'topicpages://*' protocol in SharePoint Foundation Search to prevent HTTP 404 crawl error (ErrorID 760)
try {
    if (Get-Command Get-SPEnterpriseSearchServiceApplication -ErrorAction SilentlyContinue) {
        $ssaList = @(Get-SPEnterpriseSearchServiceApplication -ErrorAction SilentlyContinue)
        foreach ($ssa in $ssaList) {
            if (-not $ssa) { continue }
            $tpRule = Get-SPEnterpriseSearchCrawlRule -SearchApplication $ssa -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq "topicpages://*" }
            if (-not $tpRule) {
                $null = New-SPEnterpriseSearchCrawlRule -SearchApplication $ssa -Path "topicpages://*" -Type ExclusionRule -Confirm:$false -ErrorAction SilentlyContinue
                Write-PostConfigLog "Added Search Crawl Exclusion Rule for 'topicpages://*' on '$($ssa.Name)'." "Success"
                $csLocal = Get-SPEnterpriseSearchCrawlContentSource -SearchApplication $ssa -ErrorAction SilentlyContinue | Where-Object { $_.Type -eq 'SharePoint' } | Select-Object -First 1
                if ($csLocal -and $csLocal.CrawlStatus -eq "Idle" -and $csLocal.ErrorCount -gt 0) {
                    try { $csLocal.StartFullCrawl() } catch { $null = $_ }
                }
            }
        }
    }
} catch { $null = $_ }

# Ensure IIS & SharePoint Web Services (STS on localhost:32843) are started BEFORE Step 5/7 site verification/provisioning
# (prevents Event ID 8306 'no endpoint listening at .../SecurityTokenServiceApplication/securitytoken.svc' if PSConfig stopped IIS)
try {
    $w3SvcPre = Get-Service -Name "W3SVC" -ErrorAction SilentlyContinue
    if ($w3SvcPre -and $w3SvcPre.Status -ne "Running") {
        Start-Service -Name "W3SVC" -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 2
    }
    Import-Module WebAdministration -ErrorAction SilentlyContinue
    $startedStsIis = $false
    foreach ($prePool in @(Get-ChildItem IIS:\AppPools -ErrorAction SilentlyContinue)) {
        if ($prePool.Name -match '(?i)SharePoint|SecurityTokenService' -or ($postWebAppCfg -and -not [string]::IsNullOrWhiteSpace($postWebAppCfg.AppPoolName) -and $prePool.Name -ieq $postWebAppCfg.AppPoolName)) {
            if ($prePool.state -ne "Started") {
                try {
                    Start-WebAppPool -Name $prePool.Name -ErrorAction SilentlyContinue
                    Write-PostConfigLog "Started IIS Application Pool before site check: $($prePool.Name)" "Info"
                    if ($prePool.Name -match '(?i)SecurityTokenService|SharePoint Web Services') { $startedStsIis = $true }
                } catch { $null = $_ }
            }
        }
    }
    foreach ($preSite in @(Get-ChildItem IIS:\Sites -ErrorAction SilentlyContinue)) {
        if ($preSite.Name -match '(?i)^SharePoint Web Services$|^SharePoint Central Administration' -or ($postWebAppCfg -and -not [string]::IsNullOrWhiteSpace($postWebAppCfg.WebAppName) -and $preSite.Name -ieq $postWebAppCfg.WebAppName)) {
            if ($preSite.state -ne "Started") {
                try {
                    Start-Website -Name $preSite.Name -ErrorAction SilentlyContinue
                    Write-PostConfigLog "Started IIS Web Site before site check: $($preSite.Name)" "Info"
                    if ($preSite.Name -match '(?i)^SharePoint Web Services$') { $startedStsIis = $true }
                } catch { $null = $_ }
            }
        }
    }
    if ($startedStsIis) {
        $stsDeadline = [datetime]::UtcNow.AddSeconds(15)
        while ([datetime]::UtcNow -lt $stsDeadline) {
            $stsUp = $false
            try {
                $stsReq = [System.Net.HttpWebRequest]::Create("http://localhost:32843/SecurityTokenServiceApplication/securitytoken.svc")
                $stsReq.Timeout = 3000
                try {
                    $stsResp = $stsReq.GetResponse()
                    $stsResp.Close()
                    $stsUp = $true
                } catch [System.Net.WebException] {
                    if ($_.Exception.Response) {
                        try { $_.Exception.Response.Close() } catch { $null = $_ }
                        $stsUp = $true
                    }
                }
            } catch { $stsUp = $false }
            if ($stsUp) { break }
            Start-Sleep -Seconds 2
        }
    }
} catch { $null = $_ }

# ------------------------------------------------------------------------------
# 5. VERIFY OR PROVISION DEFAULT SAMPLE SITE (Port 80 Web Application & Root Site Collection)
#    (In Stand-alone mode, psconfig -cmd standaloneconfig runs '-cmd evalprovision -provision'
#     and '-cmd sampledata -install'; in Farm modes PSConfig CLI does not create the port 80 site)
# ------------------------------------------------------------------------------
Set-PostConfigProgress -Percent 56.0 -StatusText "PostConfig (5/7): Verifying Central Administration & default Sample Site..."
Write-PostConfigLog "Step 5/7: Checking Central Administration and default Sample Site (http://$($env:COMPUTERNAME.ToLower())/)..." "Info"

if (-not ($spHive -eq "14" -and [Environment]::Version.Major -ge 4)) {
    try {
        if (Get-Command Get-SPWebApplication -ErrorAction SilentlyContinue) {
            $caWebApp = Get-SPWebApplication -IncludeCentralAdministration -ErrorAction SilentlyContinue | Where-Object { $_.IsAdministrationWebApplication } | Select-Object -First 1
            if ($caWebApp -and $caWebApp.Url) {
                $centralAdminUrl = [string]$caWebApp.Url
            }
        }
    } catch { $null = $_ }

# If Central Administration Web Application is still not provisioned, provision it on the configured CA port
if ([string]::IsNullOrWhiteSpace($centralAdminUrl) -and (Get-Command New-SPCentralAdministration -ErrorAction SilentlyContinue)) {
    try {
        $caPortPost = if ($postWebAppCfg -and $postWebAppCfg.CaPort -ge 1 -and $postWebAppCfg.CaPort -le 65535) { [int]$postWebAppCfg.CaPort } else { 8080 }
        $caAuthPost = if ($postWebAppCfg -and $postWebAppCfg.CaAuth -match 'Kerberos|Negotiate') { "Negotiate" } else { "NTLM" }
        Write-PostConfigLog "Central Administration Web Application was not found - provisioning on port $caPortPost..." "Warning"
        $null = New-SPCentralAdministration -Port $caPortPost -WindowsAuthProvider $caAuthPost -ErrorAction SilentlyContinue
        $caWebApp = Get-SPWebApplication -IncludeCentralAdministration -ErrorAction SilentlyContinue | Where-Object { $_.IsAdministrationWebApplication } | Select-Object -First 1
        if ($caWebApp -and $caWebApp.Url) {
            $centralAdminUrl = [string]$caWebApp.Url
        }
    } catch { $null = $_ }
}

# Enable Central Administration MUI (Multilingual User Interface) for all installed SharePoint Language Packs (Hive 15/16)
if ((-not [string]::IsNullOrWhiteSpace($centralAdminUrl)) -and $spHive -ne "14") {
    try {
        $caSiteMui = Get-SPSite -Identity $centralAdminUrl -ErrorAction SilentlyContinue
        if ($caSiteMui) {
            try {
                $caWebMui = $caSiteMui.RootWeb
                if ($caWebMui) {
                    try {
                        $compatMui = if ($spHive -eq "16") { 16 } else { 15 }
                        $lpsMui = @([Microsoft.SharePoint.SPLanguageSettings]::GetGlobalInstalledLanguages($compatMui))
                        $muiUpd = $false
                        if ($lpsMui.Count -gt 1 -and (-not $caWebMui.IsMultilingual)) {
                            $caWebMui.IsMultilingual = $true
                            $muiUpd = $true
                        }
                        $curLcids = @([int]$caWebMui.Language)
                        foreach ($scM in @($caWebMui.SupportedUICultures)) {
                            if ($scM -and $scM.LCID) { $curLcids += [int]$scM.LCID }
                        }
                        $addedMui = @()
                        foreach ($lpM in $lpsMui) {
                            if ($lpM -and $lpM.LCID -and ($curLcids -notcontains [int]$lpM.LCID)) {
                                try {
                                    $ciM = [System.Globalization.CultureInfo]::GetCultureInfo([int]$lpM.LCID)
                                    $caWebMui.AddSupportedUICulture($ciM)
                                    $addedMui += $ciM.Name
                                    $muiUpd = $true
                                } catch { $null = $_ }
                            }
                        }
                        if ($muiUpd) {
                            $caWebMui.Update()
                            $addedStr = if ($addedMui.Count -gt 0) { " (added UI cultures: $($addedMui -join ', '))" } else { "" }
                            Write-PostConfigLog "Enabled Central Administration MUI on $centralAdminUrl$addedStr." "Success"
                        }
                    } finally {
                        $caWebMui.Dispose()
                    }
                }
            } finally {
                $caSiteMui.Dispose()
            }
        }
    } catch {
        Write-PostConfigLog "Note enabling Central Administration MUI: $($_.Exception.Message)" "Warning"
    }
}

# Check existing content web applications and root site collection
$contentWebApp = $null
$rootSite      = $null
try {
    if (Get-Command Get-SPWebApplication -ErrorAction SilentlyContinue) {
        $contentWebApp = Get-SPWebApplication -ErrorAction SilentlyContinue | Select-Object -First 1
    }
    if ($contentWebApp) {
        $baseUrl = ([string]$contentWebApp.Url).TrimEnd('/')
        $rootSite = Get-SPSite -Identity $baseUrl -ErrorAction SilentlyContinue
        if (-not $rootSite) {
            $rootSite = Get-SPSite -WebApplication $contentWebApp -ErrorAction SilentlyContinue | Select-Object -First 1
        }
        if ($rootSite -and $rootSite.Url) {
            $sampleSiteUrl = [string]$rootSite.Url
        }
    }
} catch { $null = $_ }

# If no sample site exists yet, honor sp_farm_config.json (CreateWebApp, WebAppName, ContentDbName, prefix, port, auth, site title/admins/template/LCID)
if ([string]::IsNullOrWhiteSpace($sampleSiteUrl) -and (-not $postWebAppCfg.CreateWebApp)) {
    Write-PostConfigLog "Skipping default Web Application & Root Site Collection provisioning (CreateWebApp=False in sp_farm_config.json)." "Info"
}

if ([string]::IsNullOrWhiteSpace($sampleSiteUrl) -and $postWebAppCfg.CreateWebApp) {
    $psconfigExe = $null
    foreach ($hiveTry in @("16", "15", "14")) {
        $candExe = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$hiveTry\BIN\psconfig.exe"
        if (Test-Path -LiteralPath $candExe) {
            $psconfigExe = $candExe
            break
        }
    }

    if ($psconfigExe -and $InstallMode -eq "2" -and (-not $postWebAppCfg.HasCustomWebAppConfig)) {
        Write-PostConfigLog "Running PSConfig evaluation site provisioning (-cmd evalprovision -provision -cmd sampledata -install)..." "Info"
        foreach ($evalArg in @("-cmd evalprovision -provision", "-cmd sampledata -install")) {
            try {
                $pEval = Start-Process -FilePath $psconfigExe -ArgumentList $evalArg -WindowStyle Hidden -PassThru -Wait
                Write-PostConfigLog "PSConfig ($evalArg) exited with code: $($pEval.ExitCode)" "Info"
            } catch { $null = $_ }
        }
        try {
            $contentWebApp = Get-SPWebApplication -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($contentWebApp) {
                $rootSite = Get-SPSite -WebApplication $contentWebApp -ErrorAction SilentlyContinue | Select-Object -First 1
                if ($rootSite -and $rootSite.Url) {
                    $sampleSiteUrl = [string]$rootSite.Url
                }
            }
        } catch { $null = $_ }
    }

    # If still no Content Web Application or Root Site Collection (typical in Single-Server Farm / Complete modes or custom DB prefix), provision via PowerShell
    if ([string]::IsNullOrWhiteSpace($sampleSiteUrl) -and (Get-Command New-SPWebApplication -ErrorAction SilentlyContinue)) {
        try {
            $hostNameLower   = $env:COMPUTERNAME.ToLower()
            $targetWaName    = $postWebAppCfg.WebAppName
            $targetAppPool   = $postWebAppCfg.AppPoolName
            $targetContentDb = $postWebAppCfg.ContentDbName
            $targetWaPort    = [int]$postWebAppCfg.Port
            $targetWaHttps   = [bool]$postWebAppCfg.UseHttps
            $targetWaHost    = [string]$postWebAppCfg.HostHeader
            $targetWaUrl     = if (-not [string]::IsNullOrWhiteSpace($postWebAppCfg.WebAppUrl)) { [string]$postWebAppCfg.WebAppUrl } else { "http://$hostNameLower" }
            $targetWaAuth    = [string]$postWebAppCfg.WebAppAuth
            $useKerb15       = ($InstallMode -ne "2") -and (($targetWaAuth -eq "ClaimsKerberos") -or ($cfgSpAuthMode -match 'Kerberos|Negotiate'))
            $vdirFolder15    = if (-not [string]::IsNullOrWhiteSpace($targetWaHost)) { "$targetWaHost$targetWaPort" } else { "$targetWaPort" }
            $vdirWebCfg15    = "C:\inetpub\wwwroot\wss\VirtualDirectories\$vdirFolder15\web.config"

            if (-not $contentWebApp) {
                Set-PostConfigProgress -Percent 64.0 -StatusText "PostConfig (5/7): Provisioning Web Application '$targetWaName' (DB: $targetContentDb)..."
                Write-PostConfigLog "Provisioning SharePoint Web Application '$targetWaName' on port $targetWaPort (Content DB: '$targetContentDb')..." "Info"

                # Wait briefly if OWSTIMER is still finishing SPWebServiceInstance provisioning to avoid SPUpdatedConcurrencyException
                try {
                    $tWssWait = [datetime]::Now
                    while ((([datetime]::Now) - $tWssWait).TotalSeconds -lt 45) {
                        $wssWebInst = @(Get-SPServiceInstance -Server $env:COMPUTERNAME -ErrorAction SilentlyContinue | Where-Object {
                            $_.GetType().Name -eq "SPWebServiceInstance" -and (-not ($_.Service -and $_.Service.Name -match '(?i)WSS_Administration'))
                        }) | Select-Object -First 1
                        if (-not $wssWebInst -or [string]$wssWebInst.Status -ne "Provisioning") { break }
                        Start-Sleep -Seconds 2
                    }
                } catch { $null = $_ }

                $farmObj = Get-SPFarm -ErrorAction SilentlyContinue
                $defaultSvcAcct = if ($farmObj -and $farmObj.DefaultServiceAccount) { [string]$farmObj.DefaultServiceAccount.Name } else { "" }

                # Ensure Managed Account exists if running in Farm mode (prefer dedicated AppPoolAccount if provisioned)
                $managedAcct = $null
                if (Get-Command Get-SPManagedAccount -ErrorAction SilentlyContinue) {
                    if (-not [string]::IsNullOrWhiteSpace($cfgAppPoolAccount)) {
                        $managedAcct = Get-SPManagedAccount -Identity $cfgAppPoolAccount -ErrorAction SilentlyContinue
                        if (-not $managedAcct -and -not [string]::IsNullOrWhiteSpace($cfgAppPoolPass)) {
                            try {
                                $secPassAp = ConvertTo-SecureString -String $cfgAppPoolPass -AsPlainText -Force
                                $credObjAp = New-Object System.Management.Automation.PSCredential($cfgAppPoolAccount, $secPassAp)
                                $managedAcct = New-SPManagedAccount -Credential $credObjAp -ErrorAction SilentlyContinue
                            } catch { $null = $_ }
                        }
                    }
                    if (-not $managedAcct) {
                        $managedAcct = Get-SPManagedAccount -ErrorAction SilentlyContinue | Select-Object -First 1
                    }
                    if (-not $managedAcct -and -not [string]::IsNullOrWhiteSpace($cfgAccount) -and -not [string]::IsNullOrWhiteSpace($cfgPass) -and $cfgAccount -ine $netSvcName -and $cfgAccount -notmatch '(?i)Network\s*Service') {
                        try {
                            $secPass = ConvertTo-SecureString -String $cfgPass -AsPlainText -Force
                            $credObj = New-Object System.Management.Automation.PSCredential($cfgAccount, $secPass)
                            $managedAcct = New-SPManagedAccount -Credential $credObj -ErrorAction SilentlyContinue
                        } catch { $null = $_ }
                    }
                }

                $appPoolName = $targetAppPool
                for ($waTry = 1; $waTry -le 3; $waTry++) {
                    $existingWebApp80 = Get-SPWebApplication -Identity $targetWaUrl -ErrorAction SilentlyContinue
                    if (-not $existingWebApp80) {
                        $existingWebApp80 = Get-SPWebApplication -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -eq $targetWaName -or $_.DisplayName -eq $appPoolName -or $_.Url -match ":$targetWaPort/|/$" } | Select-Object -First 1
                    }
                    if ($existingWebApp80) {
                        if ($existingWebApp80.ContentDatabases.Count -eq 0 -and (Get-Command Mount-SPContentDatabase -ErrorAction SilentlyContinue)) {
                            Write-PostConfigLog "Detected Web Application '$($existingWebApp80.DisplayName)' with 0 content databases; preserving any existing SQL database (never dropping '$targetContentDb') and attaching/provisioning cleanly..." "Warning"
                            $contentWebApp = $existingWebApp80
                            try {
                                if (-not (Test-Path -LiteralPath $vdirWebCfg15)) {
                                    $contentWebApp.Provision()
                                }
                            } catch { $null = $_ }
                            break
                        } else {
                            $contentWebApp = $existingWebApp80
                            try {
                                if (-not (Test-Path -LiteralPath $vdirWebCfg15)) {
                                    $contentWebApp.Provision()
                                }
                            } catch { $null = $_ }
                            break
                        }
                    }
                    try {
                        $authProv2013 = $null
                        if ($useKerb15 -and (Get-Command New-SPAuthenticationProvider -ErrorAction SilentlyContinue)) {
                            try {
                                $authProv2013 = New-SPAuthenticationProvider -UseWindowsIntegratedAuthentication -DisableKerberos:$false
                                Write-PostConfigLog "Configured Kerberos (Negotiate) AuthenticationProvider for Web Application '$targetWaName'." "Info"
                            } catch { $null = $_ }
                        } elseif ($targetWaAuth -eq "ClaimsNTLM" -and (Get-Command New-SPAuthenticationProvider -ErrorAction SilentlyContinue)) {
                            try {
                                $authProv2013 = New-SPAuthenticationProvider -UseWindowsIntegratedAuthentication -DisableKerberos
                            } catch { $null = $_ }
                        }
                        $waAcct15 = if ($managedAcct) { $managedAcct } elseif (-not [string]::IsNullOrWhiteSpace($defaultSvcAcct)) { $defaultSvcAcct } else { $null }
                        if ($waAcct15) {
                            $waParams15 = @{
                                Name                   = $targetWaName
                                Port                   = $targetWaPort
                                ApplicationPool        = $appPoolName
                                ApplicationPoolAccount = $waAcct15
                                DatabaseName           = $targetContentDb
                                URL                    = $targetWaUrl
                                ErrorAction            = "Stop"
                            }
                            if (-not [string]::IsNullOrWhiteSpace($targetWaHost)) { $waParams15["HostHeader"] = $targetWaHost }
                            if ($targetWaHttps) { $waParams15["SecureSocketsLayer"] = $true }
                            if ($authProv2013) { $waParams15["AuthenticationProvider"] = $authProv2013 }
                            $contentWebApp = New-SPWebApplication @waParams15
                        }
                        break
                    } catch {
                        $exType15 = if ($_.Exception) { $_.Exception.GetType().FullName } else { "" }
                        $inType15 = if ($_.Exception -and $_.Exception.InnerException) { $_.Exception.InnerException.GetType().FullName } else { "" }
                        $waErr = [string]$_.Exception.Message
                        $isConc15 = ($exType15 -match 'SPUpdatedConcurrencyException') -or ($inType15 -match 'SPUpdatedConcurrencyException') -or ($waErr -match '(?i)update conflict|konflikt aktualizacji|SPUpdatedConcurrencyException|OWSTIMER|re-try this action')
                        if ($waTry -lt 3 -and $isConc15) {
                            Write-PostConfigLog "OWSTIMER concurrency conflict during Web Application creation (attempt $waTry/3); refreshing farm cache and retrying..." "Warning"
                            Start-Sleep -Seconds 5
                            continue
                        }
                        $afterWebApp80 = Get-SPWebApplication -Identity $targetWaUrl -ErrorAction SilentlyContinue
                        if (-not $afterWebApp80) {
                            $afterWebApp80 = Get-SPWebApplication -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -eq $targetWaName -or $_.DisplayName -eq $appPoolName } | Select-Object -First 1
                        }
                        if ($afterWebApp80) {
                            $contentWebApp = $afterWebApp80
                            try { $contentWebApp.Provision() } catch { $null = $_ }
                            break
                        }
                        throw
                    }
                }
                if ($contentWebApp) {
                    if ($useKerb15) {
                        for ($kTry15 = 1; $kTry15 -le 3; $kTry15++) {
                            try {
                                $freshWa15 = Get-SPWebApplication -ErrorAction SilentlyContinue | Where-Object { $_.Id -eq $contentWebApp.Id } | Select-Object -First 1
                                if ($freshWa15) { $contentWebApp = $freshWa15 }
                                $iisDefK15 = $contentWebApp.IisSettings[[Microsoft.SharePoint.Administration.SPUrlZone]::Default]
                                $wcpK15 = if ($iisDefK15) { $iisDefK15.WindowsClaimsAuthenticationProvider } else { $null }
                                if ($iisDefK15 -and ($iisDefK15.DisableKerberos -or ($wcpK15 -and $wcpK15.DisableKerberos))) {
                                    $iisDefK15.DisableKerberos = $false
                                    if ($wcpK15) { $wcpK15.DisableKerberos = $false }
                                    $contentWebApp.Update()
                                    $contentWebApp.ProvisionGlobally()
                                    Write-PostConfigLog "Enforced DisableKerberos=False (Kerberos Negotiate) on Web Application '$($contentWebApp.DisplayName)'." "Success"
                                }
                                break
                            } catch {
                                if ($kTry15 -lt 3) { Start-Sleep -Seconds 4; continue }
                                Write-PostConfigLog "Note enforcing DisableKerberos=False on '$($contentWebApp.DisplayName)': $($_.Exception.Message)" "Warning"
                            }
                        }
                    }
                    Write-PostConfigLog "Ready Web Application: $($contentWebApp.Url) (Content DB: $targetContentDb)" "Success"
                }
            }

            if ($contentWebApp -and $InstallMode -ne "2" -and -not [string]::IsNullOrWhiteSpace($cfgCrawlAccount) -and $cfgCrawlAccount -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') {
                try {
                    $crawlPolicyUser = if ($contentWebApp.UseClaimsAuthentication -and (Get-Command New-SPClaimsPrincipal -ErrorAction SilentlyContinue)) {
                        (New-SPClaimsPrincipal -Identity $cfgCrawlAccount -IdentityType WindowsSamAccountName).ToEncodedString()
                    } else {
                        $cfgCrawlAccount
                    }
                    $existingCrawlPol = $contentWebApp.Policies | Where-Object { $_.UserName -ieq $crawlPolicyUser -or $_.UserName -ieq $cfgCrawlAccount } | Select-Object -First 1
                    if (-not $existingCrawlPol) {
                        $fullReadRole = $contentWebApp.PolicyRoles.GetSpecialRole([Microsoft.SharePoint.Administration.SPPolicyRoleType]::FullRead)
                        if ($fullReadRole) {
                            $newCrawlPol = $contentWebApp.Policies.Add($crawlPolicyUser, "SharePoint Search Crawler")
                            $newCrawlPol.PolicyRoleBindings.Add($fullReadRole)
                            $contentWebApp.Update()
                            Write-PostConfigLog "Granted 'Full Read' Web Application policy to Search Crawler account '$cfgCrawlAccount'." "Success"
                        }
                    }
                } catch {
                    Write-PostConfigLog "Note configuring 'Full Read' policy for Search Crawler '$cfgCrawlAccount': $($_.Exception.Message)" "Info"
                }
            }

            if ($contentWebApp) {
                try {
                    if ($contentWebApp.ContentDatabases.Count -eq 0) {
                        Write-PostConfigLog "Attaching content database '$targetContentDb' to Web Application '$($contentWebApp.DisplayName)'..." "Info"
                        $mountedDb = $null
                        if (Get-Command Mount-SPContentDatabase -ErrorAction SilentlyContinue) {
                            $mountedDb = Mount-SPContentDatabase -Name $targetContentDb -WebApplication $contentWebApp -ErrorAction SilentlyContinue
                        }
                        if (-not $mountedDb -and $contentWebApp.ContentDatabases.Count -eq 0 -and (Get-Command New-SPContentDatabase -ErrorAction SilentlyContinue)) {
                            $null = New-SPContentDatabase -Name $targetContentDb -WebApplication $contentWebApp -ErrorAction SilentlyContinue
                            if ($contentWebApp.ContentDatabases.Count -eq 0) {
                                $null = New-SPContentDatabase -Name "${targetContentDb}_Main" -WebApplication $contentWebApp -ErrorAction SilentlyContinue
                            }
                        }
                    }
                } catch { $null = $_ }
                $targetSiteUrl = ([string]$contentWebApp.Url).TrimEnd('/')
                try {
                    if (Get-Command Get-SPFeature -ErrorAction SilentlyContinue) {
                        $waDefFeats = @(Get-SPFeature -Limit All -ErrorAction SilentlyContinue | Where-Object { $_.Scope -eq "WebApplication" -and $_.ActivateOnDefault -eq $true })
                        foreach ($wf in $waDefFeats) {
                            if (-not (Get-SPFeature -Identity $wf.Id -WebApplication $contentWebApp -ErrorAction SilentlyContinue)) {
                                Enable-SPFeature -Identity $wf.Id -Url $targetSiteUrl -ErrorAction SilentlyContinue | Out-Null
                            }
                        }
                    }
                } catch { $null = $_ }
                $existingSite = Get-SPSite -Identity $targetSiteUrl -ErrorAction SilentlyContinue
                if (-not $existingSite) {
                    $targetSiteTitle = $postWebAppCfg.SiteTitle
                    Set-PostConfigProgress -Percent 76.0 -StatusText "PostConfig (5/7): Creating root Site Collection '$targetSiteTitle' ($targetSiteUrl)..."
                    Write-PostConfigLog "Creating root Site Collection '$targetSiteTitle' at $targetSiteUrl..." "Info"
                    $ownerAcct = if (-not [string]::IsNullOrWhiteSpace($postWebAppCfg.SitePrimaryAdmin) -and $postWebAppCfg.SitePrimaryAdmin -notmatch '(?i)SYSTEM$|Network\s*Service|Local\s*Service') {
                        $postWebAppCfg.SitePrimaryAdmin
                    } else {
                        try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "$env:COMPUTERNAME\Administrator" }
                    }
                    if ($ownerAcct -match '(?i)SYSTEM$|Network\s*Service|Local\s*Service') {
                        if (-not [string]::IsNullOrWhiteSpace($cfgAccount) -and $cfgAccount -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') { $ownerAcct = $cfgAccount }
                        elseif ($adminAccountsForSp.Count -gt 0) { $ownerAcct = $adminAccountsForSp[0] }
                    }
                    $secondaryOwner = if ($postWebAppCfg.HasExplicitSecondaryAdmin) {
                        if (-not [string]::IsNullOrWhiteSpace($postWebAppCfg.SiteSecondaryAdmin)) { $postWebAppCfg.SiteSecondaryAdmin } else { $null }
                    } else {
                        $farmUser = if (-not [string]::IsNullOrWhiteSpace($cfgAccount) -and $cfgAccount -ine $netSvcName -and $cfgAccount -notmatch '(?i)Network\s*Service') {
                            if ($cfgAccount -match '^\.\\(.+)$') { "$env:COMPUTERNAME\$($matches[1])" } else { $cfgAccount }
                        } else {
                            $ownerAcct
                        }
                        if ($farmUser -ine $ownerAcct) { $farmUser } else { $null }
                    }

                    # Pick installed template and language (prefer sp_farm_config.json SiteLcid -> BaseSpLanguage -> 1033 -> first available)
                    $effTpl15 = if (-not [string]::IsNullOrWhiteSpace($postWebAppCfg.SiteTemplate)) { $postWebAppCfg.SiteTemplate } else { "STS#0" }
                    $templateLcid = 1033
                    try {
                        $prefBaseLcid15 = 0
                        $stBaseFile15 = Join-Path $StateDir "base_sp_language.txt"
                        $stJsonFile15 = Join-Path $StateDir "settings.json"
                        $rawBaseCult15 = ""
                        if (Test-Path -LiteralPath $stJsonFile15) {
                            $rawJ15 = [System.IO.File]::ReadAllText($stJsonFile15, [System.Text.Encoding]::UTF8)
                            if ($rawJ15 -match '"BaseSpLanguage"\s*:\s*"([^"]+)"') { $rawBaseCult15 = $matches[1].Trim() }
                        }
                        if ([string]::IsNullOrWhiteSpace($rawBaseCult15) -and (Test-Path -LiteralPath $stBaseFile15)) {
                            $rawBaseCult15 = ([System.IO.File]::ReadAllText($stBaseFile15, [System.Text.Encoding]::UTF8)).Trim()
                        }
                        if (-not [string]::IsNullOrWhiteSpace($rawBaseCult15)) {
                            try { $prefBaseLcid15 = [int]([System.Globalization.CultureInfo]::GetCultureInfo($rawBaseCult15).LCID) } catch { $prefBaseLcid15 = 0 }
                        }
                        $availTmpl = @(Get-SPWebTemplate -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq $effTpl15 })
                        if ($availTmpl.Count -eq 0 -and $effTpl15 -ine "STS#0") {
                            $effTpl15 = "STS#0"
                            $availTmpl = @(Get-SPWebTemplate -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq "STS#0" })
                        }
                        $tmplLcids15 = @($availTmpl | ForEach-Object { [int]$_.LocaleId })
                        if ($postWebAppCfg.SiteLcid -gt 0 -and ($tmplLcids15 -contains [int]$postWebAppCfg.SiteLcid)) {
                            $templateLcid = [int]$postWebAppCfg.SiteLcid
                        } elseif ($prefBaseLcid15 -gt 0 -and ($tmplLcids15 -contains $prefBaseLcid15)) {
                            $templateLcid = $prefBaseLcid15
                        } elseif ($availTmpl.Count -gt 0 -and ($tmplLcids15 -notcontains 1033)) {
                            $templateLcid = [int]($availTmpl[0].LocaleId)
                        }
                    } catch { $null = $_ }

                    $newSiteParams = @{
                        Url          = $targetSiteUrl
                        OwnerAlias   = $ownerAcct
                        Template     = $effTpl15
                        Name         = $targetSiteTitle
                        Language     = $templateLcid
                        ErrorAction  = "Stop"
                    }
                    if ($secondaryOwner) {
                        $newSiteParams["SecondaryOwnerAlias"] = $secondaryOwner
                    }
                    for ($stTry = 1; $stTry -le 3; $stTry++) {
                        try {
                            $createdSite = New-SPSite @newSiteParams
                            if ($createdSite) {
                                $sampleSiteUrl = [string]$createdSite.Url
                                try { $createdSite.Dispose() } catch { $null = $_ }
                                Write-PostConfigLog "Created root Site Collection: $sampleSiteUrl (Content DB: $targetContentDb, Template: $effTpl15, LCID: $templateLcid)" "Success"
                            }
                            break
                        } catch {
                            if ($stTry -lt 3 -and $_.Exception.Message -match '(?i)update conflict|SPUpdatedConcurrencyException|re-try this action') {
                                Start-Sleep -Seconds 3
                                continue
                            }
                            throw
                        }
                    }
                } else {
                    $sampleSiteUrl = [string]$existingSite.Url
                    try { $existingSite.Dispose() } catch { $null = $_ }
                    Write-PostConfigLog "Verified existing sample site collection: $sampleSiteUrl" "Success"
                }
            }
        } catch {
            Write-PostConfigLog "Could not auto-provision port 80 sample site: $($_.Exception.Message)" "Warning"
        }
    }
}

# Ensure Full Control Web Application Policies, Farm Admin, and Site Collection Admin permissions
# for all local administrators and installer accounts (prevents 'Sorry, this site hasn't been shared with you' & UAC filtering)
try {
    $builtinAdminsAcct = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value } catch { "BUILTIN\Administrators" }
    $authUsersAcct     = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-11")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\Authenticated Users" }

    $allSpWebApps = @()
    if (Get-Command Get-SPWebApplication -ErrorAction SilentlyContinue) {
        $allSpWebApps = @(Get-SPWebApplication -IncludeCentralAdministration -ErrorAction SilentlyContinue)
    }
    foreach ($wa in $allSpWebApps) {
        if (-not $wa) { continue }
        $fullCtrlRole = $wa.PolicyRoles.GetSpecialRole([Microsoft.SharePoint.Administration.SPPolicyRoleType]::FullControl)
        if (-not $fullCtrlRole) { continue }
        $useClaims = [bool]$wa.UseClaimsAuthentication
        $policyPrincipals = New-Object System.Collections.Generic.List[string]
        foreach ($admAcc in $adminAccountsForSp) {
            if (-not [string]::IsNullOrWhiteSpace($admAcc)) {
                if (-not $policyPrincipals.Contains($admAcc)) { $policyPrincipals.Add($admAcc) }
                if ($useClaims) {
                    $claimAcc = "i:0#.w|$($admAcc.ToLower())"
                    if (-not $policyPrincipals.Contains($claimAcc)) { $policyPrincipals.Add($claimAcc) }
                }
            }
        }
        if (-not $policyPrincipals.Contains($builtinAdminsAcct)) { $policyPrincipals.Add($builtinAdminsAcct) }
        if ($useClaims -and -not $policyPrincipals.Contains("c:0+.w|s-1-5-32-544")) {
            $policyPrincipals.Add("c:0+.w|s-1-5-32-544")
        }
        $sysAcct = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-18")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\SYSTEM" }
        if (-not $policyPrincipals.Contains($sysAcct)) { $policyPrincipals.Add($sysAcct) }
        if ($useClaims -and -not $policyPrincipals.Contains("i:0#.w|$($sysAcct.ToLower())")) {
            $policyPrincipals.Add("i:0#.w|$($sysAcct.ToLower())")
        }

        $waUpdated = $false
        foreach ($pLogin in $policyPrincipals) {
            try {
                $pol = $wa.Policies[$pLogin]
                if (-not $pol) {
                    $pol = $wa.Policies.Add($pLogin, $pLogin)
                }
                if ($pol -and -not $pol.PolicyRoleBindings[$fullCtrlRole]) {
                    $pol.PolicyRoleBindings.Add($fullCtrlRole)
                    $waUpdated = $true
                }
            } catch { $null = $_ }
        }
        if ($waUpdated) {
            try { $wa.Update() } catch { $null = $_ }
        }
    }

    # Grant Site Collection Administrator and group membership on Central Admin & Sample Site
    $sitesToGrant = @()
    if (-not [string]::IsNullOrWhiteSpace($centralAdminUrl)) {
        $caSiteObj = Get-SPSite -Identity $centralAdminUrl.TrimEnd('/') -ErrorAction SilentlyContinue
        if ($caSiteObj) { $sitesToGrant += $caSiteObj }
    }
    if (-not [string]::IsNullOrWhiteSpace($sampleSiteUrl)) {
        $smSiteObj = Get-SPSite -Identity $sampleSiteUrl.TrimEnd('/') -ErrorAction SilentlyContinue
        if ($smSiteObj) { $sitesToGrant += $smSiteObj }
    }

    foreach ($spSite in $sitesToGrant) {
        if (-not $spSite -or -not $spSite.RootWeb) { continue }
        $rw = $spSite.RootWeb
        $isClaimsSite = [bool]$spSite.WebApplication.UseClaimsAuthentication
        foreach ($admAcc in $adminAccountsForSp) {
            $loginsToTry = if ($isClaimsSite) { @("i:0#.w|$admAcc", $admAcc) } else { @($admAcc) }
            foreach ($lg in $loginsToTry) {
                try {
                    $ensuredUser = $rw.EnsureUser($lg)
                    if ($ensuredUser) {
                        $ensuredUser.IsSiteAdmin = $true
                        $ensuredUser.Update()
                        if ($rw.AssociatedOwnerGroup) {
                            try { $rw.AssociatedOwnerGroup.AddUser($ensuredUser) } catch { $null = $_ }
                        }
                        break
                    }
                } catch { $null = $_ }
            }
        }
        # On content site, grant BUILTIN\Administrators (and Authenticated Users in evaluation/single-server modes 2/3)
        if (-not $spSite.WebApplication.IsAdministrationWebApplication) {
            $groupLogins = if ($InstallMode -eq "1") {
                if ($isClaimsSite) { @("c:0+.w|s-1-5-32-544", $builtinAdminsAcct) } else { @($builtinAdminsAcct) }
            } else {
                if ($isClaimsSite) {
                    @("c:0+.w|s-1-5-32-544", "c:0(.s|true", $builtinAdminsAcct, $authUsersAcct)
                } else {
                    @($builtinAdminsAcct, $authUsersAcct)
                }
            }
            foreach ($grpLg in $groupLogins) {
                try {
                    $uGrp = $rw.EnsureUser($grpLg)
                    if ($uGrp) {
                        $isBuiltinAdminGrp = ($grpLg -ieq $builtinAdminsAcct) -or ($grpLg -match '(?i)s-1-5-32-544')
                        if ($isBuiltinAdminGrp) {
                            $uGrp.IsSiteAdmin = $true
                            $uGrp.Update()
                            if ($rw.AssociatedOwnerGroup) {
                                try { $rw.AssociatedOwnerGroup.AddUser($uGrp) } catch { $null = $_ }
                            }
                        } else {
                            # Never add Authenticated Users to AssociatedOwnerGroup; place only in Visitors (Read) or Members
                            if ($rw.AssociatedVisitorGroup) {
                                try { $rw.AssociatedVisitorGroup.AddUser($uGrp) } catch { $null = $_ }
                            } elseif ($rw.AssociatedMemberGroup) {
                                try { $rw.AssociatedMemberGroup.AddUser($uGrp) } catch { $null = $_ }
                            }
                        }
                    }
                } catch { $null = $_ }
            }
        }
        # Enable Multilingual UI (MUI) for all installed SharePoint Language Packs on Central Admin and Sample Site
        try {
            $installedSpLangs = @([Microsoft.SharePoint.SPRegionalSettings]::GlobalInstalledLanguages)
            if ($installedSpLangs.Count -gt 1) {
                $rw.IsMultilingual = $true
                $rw.OverwriteTranslationsOnChange = $true
                foreach ($spLang in $installedSpLangs) {
                    if ($spLang -and $spLang.LCID -ne $rw.Language) {
                        $ciObj = [System.Globalization.CultureInfo]::GetCultureInfo([int]$spLang.LCID)
                        if ($ciObj -and (@($rw.SupportedUICultures | ForEach-Object { $_.LCID }) -notcontains [int]$spLang.LCID)) {
                            $rw.AddSupportedUICulture($ciObj)
                        }
                    }
                }
            }
        } catch { $null = $_ }
        $rw.Update()
        try { $spSite.Dispose() } catch { $null = $_ }
    }
    Write-PostConfigLog "Verified Full Control Web Application policies and Site Collection Administrator permissions for local administrators ($($adminAccountsForSp -join ', '))." "Success"
} catch {
    Write-PostConfigLog "Warning configuring SharePoint site/webapp permissions: $($_.Exception.Message)" "Warning"
}
}

# ------------------------------------------------------------------------------
# 6. IIS APPLICATION POOLS & WEB SITES VERIFICATION
# ------------------------------------------------------------------------------
Set-PostConfigProgress -Percent 86.0 -StatusText "PostConfig (6/7): Verifying IIS Application Pools & Web Sites..."
Write-PostConfigLog "Step 6/7: Verifying IIS Application Pools and Web Sites..." "Info"
try {
    Import-Module WebAdministration -ErrorAction SilentlyContinue
    if (Get-Command Get-ChildItem -ErrorAction SilentlyContinue) {
        $pools = @(Get-ChildItem IIS:\AppPools -ErrorAction SilentlyContinue)
        foreach ($pool in $pools) {
            if ($pool.Name -match '(?i)SharePoint|SecurityTokenService' -or ($postWebAppCfg -and -not [string]::IsNullOrWhiteSpace($postWebAppCfg.AppPoolName) -and $pool.Name -ieq $postWebAppCfg.AppPoolName)) {
                if ($pool.state -ne "Started") {
                    try {
                        Start-WebAppPool -Name $pool.Name -ErrorAction SilentlyContinue
                        Write-PostConfigLog "Started IIS Application Pool: $($pool.Name)" "Success"
                    } catch { $null = $_ }
                }
            }
        }
        $sites = @(Get-ChildItem IIS:\Sites -ErrorAction SilentlyContinue)
        $cfgWaIisName = if ($postWebAppCfg -and -not [string]::IsNullOrWhiteSpace($postWebAppCfg.WebAppName)) { $postWebAppCfg.WebAppName } else { "SharePoint - 80" }
        $isSpContentIisSite = {
            param($SiteObj)
            if (-not $SiteObj) { return $false }
            $sn = [string]$SiteObj.Name
            if ($sn -match '(?i)Central Administration|SharePoint Web Services|^Default Web Site$|^SP-HTTPS-Redirect$') { return $false }
            return ($sn -ieq $cfgWaIisName) -or ($sn -match '(?i)SharePoint - 80') -or ($sn -match '(?i)SharePoint')
        }
        $spPort80Site = $sites | Where-Object {
            (& $isSpContentIisSite $_) -and (
                ($_.Name -match '(?i)SharePoint - 80') -or
                (($_.Name -ieq $cfgWaIisName) -and ($postWebAppCfg.Port -eq 80)) -or
                ($_.bindings -and ($_.bindings.Collection | Where-Object { $_.bindingInformation -match ':80:' }))
            )
        } | Select-Object -First 1
        if ($spPort80Site) {
            $defIisSite = $sites | Where-Object { $_.Name -ieq 'Default Web Site' -and $_.state -eq 'Started' } | Select-Object -First 1
            if ($defIisSite) {
                try {
                    Stop-Website -Name $defIisSite.Name -ErrorAction SilentlyContinue
                    Write-PostConfigLog "Stopped IIS 'Default Web Site' so '$($spPort80Site.Name)' owns TCP port 80 cleanly." "Info"
                } catch { $null = $_ }
            }
        }
        $wantIisKerberos = ($InstallMode -ne "2") -and (($cfgSpAuthMode -match 'Kerberos|Negotiate') -or ($postWebAppCfg -and $postWebAppCfg.WebAppAuth -eq 'ClaimsKerberos'))
        foreach ($site in $sites) {
            $isTargetSpSite = ($site.Name -match '(?i)SharePoint') -or ($site.Name -ieq $cfgWaIisName)
            if ($isTargetSpSite) {
                if ($site.state -ne "Started") {
                    try {
                        Start-Website -Name $site.Name -ErrorAction SilentlyContinue
                        Write-PostConfigLog "Started IIS Web Site: $($site.Name)" "Success"
                    } catch { $null = $_ }
                }
                # Fallback URL discovery from IIS bindings if snap-in did not return URLs
                if ([string]::IsNullOrWhiteSpace($centralAdminUrl) -and $site.Name -match '(?i)Central Administration') {
                    $bind = $site.bindings.Collection | Select-Object -First 1
                    if ($bind -and $bind.bindingInformation -match ':(\d+):') {
                        $centralAdminUrl = "http://$($env:COMPUTERNAME.ToLower()):$($matches[1])/"
                    }
                }
                if ([string]::IsNullOrWhiteSpace($sampleSiteUrl) -and $postWebAppCfg.CreateWebApp -and (& $isSpContentIisSite $site)) {
                    $sampleSiteUrl = if ($site.Name -ieq $cfgWaIisName -and -not [string]::IsNullOrWhiteSpace($postWebAppCfg.WebAppUrl)) {
                        $postWebAppCfg.WebAppUrl.TrimEnd('/') + "/"
                    } else {
                        "http://$($env:COMPUTERNAME.ToLower())/"
                    }
                }
                if ($wantIisKerberos -and (& $isSpContentIisSite $site)) {
                    try {
                        # Use Microsoft.Web.Administration.ServerManager.GetApplicationHostConfiguration() so CLR 2.0 (SP2010) web.config
                        # is never parsed under CLR 4.0 (avoids duplicate 'scriptResourceHandler' section error in Set-WebConfigurationProperty).
                        $mwaDll = "$env:SystemRoot\System32\inetsrv\Microsoft.Web.Administration.dll"
                        if (Test-Path -LiteralPath $mwaDll) {
                            Add-Type -Path $mwaDll -ErrorAction Stop
                            $iisSm = New-Object Microsoft.Web.Administration.ServerManager
                            try {
                                $appHostCfg = $iisSm.GetApplicationHostConfiguration()
                                $winAuthSec = $appHostCfg.GetSection("system.webServer/security/authentication/windowsAuthentication", $site.Name)
                                $winAuthSec["enabled"] = $true
                                $winAuthSec["useAppPoolCredentials"] = $true
                                $provCol = $winAuthSec.GetCollection("providers")
                                $hasNeg = $false
                                foreach ($pItem in $provCol) {
                                    if ([string]$pItem["value"] -ieq "Negotiate") { $hasNeg = $true; break }
                                }
                                if (-not $hasNeg) {
                                    $negEl = $provCol.CreateElement("add")
                                    $negEl["value"] = "Negotiate"
                                    $null = $provCol.AddAt(0, $negEl)
                                }
                                $iisSm.CommitChanges()
                            } finally {
                                $iisSm.Dispose()
                            }
                        } else {
                            Set-WebConfigurationProperty -Filter "/system.webServer/security/authentication/windowsAuthentication" -PSPath "IIS:\" -Location $site.Name -Name "useAppPoolCredentials" -Value $true -ErrorAction Stop
                        }
                        Write-PostConfigLog "Configured IIS Windows Authentication useAppPoolCredentials=True (applicationHost.config) for Kerberos on '$($site.Name)'." "Success"
                    } catch {
                        Write-PostConfigLog "Note configuring useAppPoolCredentials on '$($site.Name)': $($_.Exception.Message)" "Warning"
                    }
                }
            }
        }
        # Ensure SP-HTTPS-Redirect IIS site (HTTP :80 -> HTTPS :443 for HTTPS HNSC/WebApp hostnames, or editable example.<domain> placeholder)
        if (Get-Command Ensure-SPHttpsRedirectSite -ErrorAction SilentlyContinue) {
            try {
                $httpOwnedHosts = New-Object 'System.Collections.Generic.List[string]'
                $httpsTargetHosts = New-Object 'System.Collections.Generic.List[string]'
                if (-not [string]::IsNullOrWhiteSpace($sampleSiteUrl)) {
                    if ($sampleSiteUrl -match '(?i)^http://([^/:]+)') {
                        $hHttp0 = $matches[1].Trim().ToLower()
                        if (-not $httpOwnedHosts.Contains($hHttp0)) { $httpOwnedHosts.Add($hHttp0) }
                    } elseif ($sampleSiteUrl -match '(?i)^https://([^/:]+)') {
                        $hHttps0 = $matches[1].Trim().ToLower()
                        if (-not $httpsTargetHosts.Contains($hHttps0)) { $httpsTargetHosts.Add($hHttps0) }
                    }
                }
                if ($postWebAppCfg -and -not [string]::IsNullOrWhiteSpace($postWebAppCfg.WebAppUrl)) {
                    if ($postWebAppCfg.WebAppUrl -match '(?i)^https://([^/:]+)') {
                        $hCfgHttps = $matches[1].Trim().ToLower()
                        if (-not $httpsTargetHosts.Contains($hCfgHttps)) { $httpsTargetHosts.Add($hCfgHttps) }
                    }
                }
                if (Get-Command Get-SPSite -ErrorAction SilentlyContinue) {
                    try {
                        foreach ($spScanSite in @(Get-SPSite -Limit All -ErrorAction SilentlyContinue)) {
                            try {
                                $su = [string]$spScanSite.Url
                                if ($su -match '(?i)^http://([^/:]+)') {
                                    $sh = $matches[1].Trim().ToLower()
                                    if (-not $httpOwnedHosts.Contains($sh)) { $httpOwnedHosts.Add($sh) }
                                } elseif ($su -match '(?i)^https://([^/:]+)') {
                                    $shs = $matches[1].Trim().ToLower()
                                    if (-not $httpsTargetHosts.Contains($shs)) { $httpsTargetHosts.Add($shs) }
                                }
                            } finally {
                                try { $spScanSite.Dispose() } catch { $null = $_ }
                            }
                        }
                    } catch { $null = $_ }
                }
                if (Get-Command Get-SPAlternateURL -ErrorAction SilentlyContinue) {
                    try {
                        foreach ($aamItem in @(Get-SPAlternateURL -ErrorAction SilentlyContinue)) {
                            $au = [string]$aamItem.IncomingUrl
                            if ($au -match '(?i)^http://([^/:]+)') {
                                $ah = $matches[1].Trim().ToLower()
                                if (-not $httpOwnedHosts.Contains($ah)) { $httpOwnedHosts.Add($ah) }
                            }
                        }
                    } catch { $null = $_ }
                }
                $filteredHttpsHosts = @($httpsTargetHosts | Where-Object { -not $httpOwnedHosts.Contains($_) })
                $redirRuntime = if ($spHive -eq "14") { "v2.0" } else { "v4.0" }
                $redirRes = Ensure-SPHttpsRedirectSite -HttpsHostNames $filteredHttpsHosts -NoticeSeconds 2 -RuntimeVersion $redirRuntime
                if ($redirRes -and $redirRes.Success) {
                    Write-PostConfigLog "Verified HTTP->HTTPS redirect site '$($redirRes.SiteName)' ($($redirRes.PhysicalPath); bindings: $($redirRes.BoundHosts -join ', '); notice=$($redirRes.NoticeSeconds)s)." "Success"
                } elseif ($redirRes) {
                    Write-PostConfigLog "Note configuring SP-HTTPS-Redirect IIS site: $($redirRes.Message)" "Warning"
                }
            } catch {
                Write-PostConfigLog "Note configuring SP-HTTPS-Redirect IIS site: $($_.Exception.Message)" "Warning"
            }
        }
    }
} catch {
    Write-PostConfigLog "Warning verifying IIS pools/sites: $($_.Exception.Message)" "Warning"
}

# Final check on SPAdminV4 & SPTimerV4 after IIS and site provisioning
foreach ($svcFinal in @("SPAdminV4", "SPTimerV4", "W3SVC")) {
    try {
        Set-Service -Name $svcFinal -StartupType Automatic -ErrorAction SilentlyContinue
        $sObj = Get-Service -Name $svcFinal -ErrorAction SilentlyContinue
        if ($sObj -and $sObj.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
            Start-Service -Name $svcFinal -ErrorAction SilentlyContinue
        }
    } catch { $null = $_ }
}

# ------------------------------------------------------------------------------
# 7. BROWSER INTRANET ZONE, DESKTOP SHORTCUTS, WARM-UP & LAUNCH
# ------------------------------------------------------------------------------
Set-PostConfigProgress -Percent 92.0 -StatusText "PostConfig (7/7): Configuring Intranet SSO, shortcuts & warming up IIS..."
Write-PostConfigLog "Step 7/7: Configuring browser Intranet zone, creating shortcuts, warming up IIS, and launching sites..." "Info"

# Configure IE/Windows Local Intranet Zone & Microsoft Edge SSO for automatic NTLM/Kerberos logon without prompts
try {
    # Disable IE Enhanced Security Configuration (IE ESC) on Windows Server so Local Intranet SSO is not blocked
    foreach ($escKey in @(
        "HKLM:\SOFTWARE\Microsoft\Active Setup\Installed Components\{A509B1A7-37EF-4b3f-8CFC-4F3A74704073}",
        "HKLM:\SOFTWARE\Microsoft\Active Setup\Installed Components\{A509B1A8-37EF-4b3f-8CFC-4F3A74704073}"
    )) {
        if (Test-Path -LiteralPath $escKey) {
            Set-ItemProperty -LiteralPath $escKey -Name "IsInstalled" -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue
        }
    }

    foreach ($ieMain in @(
        "HKLM:\SOFTWARE\Policies\Microsoft\Internet Explorer\Main",
        "HKLM:\SOFTWARE\Microsoft\Internet Explorer\Main",
        "HKCU:\Software\Microsoft\Internet Explorer\Main"
    )) {
        if (-not (Test-Path -LiteralPath $ieMain)) { New-Item -Path $ieMain -Force -ErrorAction SilentlyContinue | Out-Null }
        Set-ItemProperty -Path $ieMain -Name "DisableFirstRunCustomize" -Value 1 -Type DWord -ErrorAction SilentlyContinue
    }

    $hostLower = $env:COMPUTERNAME.ToLower()
    $hostsForIntranet = @("localhost", $hostLower, "127.0.0.1")
    $edgeExtraHosts = @()
    try {
        $csIntranet = Get-WmiObject Win32_ComputerSystem -ErrorAction SilentlyContinue
        if ($csIntranet -and $csIntranet.PartOfDomain -and -not [string]::IsNullOrWhiteSpace([string]$csIntranet.Domain)) {
            $domIntLow = ([string]$csIntranet.Domain).Trim().ToLower()
            $hostsForIntranet += "$hostLower.$domIntLow"
            if ($domIntLow -ne $hostLower) { $hostsForIntranet += $domIntLow }
            $edgeExtraHosts += "*.$domIntLow"
        }
    } catch { $null = $_ }
    $hostsForIntranet = @($hostsForIntranet | Select-Object -Unique)

    # Apply ZoneMap (Domains + EscDomains) and Zone 1 (1A00 = 0 Automatic Logon) across HKLM, HKCU, and all loaded user hives
    $inetSettingsRoots = New-Object System.Collections.Generic.List[string]
    foreach ($baseRoot in @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Internet Settings",
        "HKLM:\SOFTWARE\Policies\Microsoft\Windows\CurrentVersion\Internet Settings",
        "HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings"
    )) {
        $inetSettingsRoots.Add($baseRoot)
    }
    try {
        $hkuSids = @(Get-ChildItem -Path "Registry::HKEY_USERS" -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -match '^S-1-5-21-\d+-\d+-\d+-\d+$' })
        foreach ($sidKey in $hkuSids) {
            $uInet = "Registry::HKEY_USERS\$($sidKey.PSChildName)\Software\Microsoft\Windows\CurrentVersion\Internet Settings"
            if (-not $inetSettingsRoots.Contains($uInet)) { $inetSettingsRoots.Add($uInet) }
        }
    } catch { $null = $_ }

    foreach ($inetRoot in $inetSettingsRoots) {
        try {
            $zmPath = "$inetRoot\ZoneMap"
            if (-not (Test-Path -LiteralPath $zmPath)) { New-Item -Path $zmPath -Force -ErrorAction SilentlyContinue | Out-Null }
            Set-ItemProperty -LiteralPath $zmPath -Name "IntranetName" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
            Set-ItemProperty -LiteralPath $zmPath -Name "UNCAsIntranet" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
            Set-ItemProperty -LiteralPath $zmPath -Name "AutoDetect" -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue

            foreach ($domSub in @("Domains", "EscDomains")) {
                foreach ($hostEntry in $hostsForIntranet) {
                    $domKey = "$zmPath\$domSub\$hostEntry"
                    if (-not (Test-Path -LiteralPath $domKey)) { New-Item -Path $domKey -Force -ErrorAction SilentlyContinue | Out-Null }
                    Set-ItemProperty -LiteralPath $domKey -Name "http" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
                    Set-ItemProperty -LiteralPath $domKey -Name "https" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
                    Set-ItemProperty -LiteralPath $domKey -Name "*" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
                }
            }

            # Zone 1 (Local Intranet only): 1A00 = 0 (Automatic logon with current user name and password)
            # Never auto-send NTLM/Kerberos credentials to Zone 2 (Trusted Sites).
            $zKey = "$inetRoot\Zones\1"
            if (-not (Test-Path -LiteralPath $zKey)) { New-Item -Path $zKey -Force -ErrorAction SilentlyContinue | Out-Null }
            Set-ItemProperty -LiteralPath $zKey -Name "1A00" -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue
        } catch { $null = $_ }
    }

    # Configure Microsoft Edge (Chromium) Integrated Authentication SSO allowlist
    $edgeAllowList = (($hostsForIntranet + $edgeExtraHosts) | Select-Object -Unique) -join ","
    foreach ($edgePolKey in @(
        "HKLM:\SOFTWARE\Policies\Microsoft\Edge",
        "HKCU:\Software\Policies\Microsoft\Edge"
    )) {
        if (-not (Test-Path -LiteralPath $edgePolKey)) { New-Item -Path $edgePolKey -Force -ErrorAction SilentlyContinue | Out-Null }
        Set-ItemProperty -LiteralPath $edgePolKey -Name "AuthServerAllowlist" -Value $edgeAllowList -Type String -Force -ErrorAction SilentlyContinue
        Set-ItemProperty -LiteralPath $edgePolKey -Name "AuthNegotiateDelegateAllowlist" -Value $edgeAllowList -Type String -Force -ErrorAction SilentlyContinue
        Set-ItemProperty -LiteralPath $edgePolKey -Name "AuthSchemes" -Value "ntlm,negotiate" -Type String -Force -ErrorAction SilentlyContinue
    }
} catch { $null = $_ }

# Create Desktop Shortcuts for Central Administration and Sample Site (with verified SharePoint icons)
try {
    if (Get-Command Ensure-SPSharePointWebDesktopShortcuts -ErrorAction SilentlyContinue) {
        $null = Ensure-SPSharePointWebDesktopShortcuts -CentralAdminUrl $centralAdminUrl -SampleSiteUrl $sampleSiteUrl
    } else {
        $wsh = New-Object -ComObject WScript.Shell
        $sysRoot = if ($env:SystemRoot) { $env:SystemRoot } else { "C:\Windows" }
        $explorerExe = "$sysRoot\explorer.exe"
        $commonFiles = if ($env:CommonProgramFiles) { $env:CommonProgramFiles } else { "C:\Program Files\Common Files" }
        $spFallbackIcon = "$sysRoot\System32\shell32.dll,13"
        foreach ($hv in @("16", "15", "14")) {
            $candPs = "$commonFiles\Microsoft Shared\Web Server Extensions\$hv\BIN\PSCONFIGUI.EXE"
            if (Test-Path -LiteralPath $candPs -ErrorAction SilentlyContinue) {
                $spFallbackIcon = "$candPs,0"
                break
            }
        }
        $edgeFallbackExe = ""
        foreach ($ec in @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe")) {
            if (-not [string]::IsNullOrWhiteSpace($ec) -and (Test-Path -LiteralPath $ec -PathType Leaf -ErrorAction SilentlyContinue)) { $edgeFallbackExe = $ec; break }
        }
        $edgeCaProfDir = "$(if ($env:ProgramData) { $env:ProgramData } else { 'C:\ProgramData' })\SharePoint-CA-Edge"
        $setLnkRunAs = {
            param([string]$PathToLnk)
            try {
                $lb = [System.IO.File]::ReadAllBytes($PathToLnk)
                if ($lb.Length -gt 0x15) { $lb[0x15] = $lb[0x15] -bor 0x20; [System.IO.File]::WriteAllBytes($PathToLnk, $lb) }
            } catch { $null = $_ }
        }
        if (-not [string]::IsNullOrWhiteSpace($centralAdminUrl)) {
            $caLnkPath = "$env:PUBLIC\Desktop\SharePoint Central Administration.lnk"
            if (Test-Path -LiteralPath $caLnkPath) { Remove-Item -LiteralPath $caLnkPath -Force -ErrorAction SilentlyContinue }
            $caLnk = $wsh.CreateShortcut($caLnkPath)
            if ($edgeFallbackExe) {
                $caLnk.TargetPath = $edgeFallbackExe
                $caLnk.Arguments = "--user-data-dir=`"$edgeCaProfDir`" --do-not-de-elevate --no-first-run --no-default-browser-check `"$centralAdminUrl`""
                $caLnk.WorkingDirectory = Split-Path -Parent $edgeFallbackExe
            } else {
                $caLnk.TargetPath = $explorerExe
                $caLnk.Arguments = $centralAdminUrl
                $caLnk.WorkingDirectory = $sysRoot
            }
            $caLnk.IconLocation = $spFallbackIcon
            $caLnk.Description = "SharePoint Central Administration ($centralAdminUrl)"
            $caLnk.Save()
            if ($edgeFallbackExe) { & $setLnkRunAs $caLnkPath }
        }
        if (-not [string]::IsNullOrWhiteSpace($sampleSiteUrl)) {
            $siteLnkPath = "$env:PUBLIC\Desktop\SharePoint Sample Site.lnk"
            if (Test-Path -LiteralPath $siteLnkPath) { Remove-Item -LiteralPath $siteLnkPath -Force -ErrorAction SilentlyContinue }
            $siteLnk = $wsh.CreateShortcut($siteLnkPath)
            if ($edgeFallbackExe) {
                $siteLnk.TargetPath = $edgeFallbackExe
                $siteLnk.Arguments = "--user-data-dir=`"$edgeCaProfDir`" --do-not-de-elevate --no-first-run --no-default-browser-check `"$sampleSiteUrl`""
                $siteLnk.WorkingDirectory = Split-Path -Parent $edgeFallbackExe
            } else {
                $siteLnk.TargetPath = $explorerExe
                $siteLnk.Arguments = $sampleSiteUrl
                $siteLnk.WorkingDirectory = $sysRoot
            }
            $siteLnk.IconLocation = $spFallbackIcon
            $siteLnk.Description = "SharePoint Sample Site ($sampleSiteUrl)"
            $siteLnk.Save()
            if ($edgeFallbackExe) { & $setLnkRunAs $siteLnkPath }
        }
    }
    if (Get-Command Ensure-SPAdminDesktopShortcuts -ErrorAction SilentlyContinue) {
        $null = Ensure-SPAdminDesktopShortcuts -Include @("ULS", "SSMS", "IIS", "ISE")
    }
} catch { $null = $_ }

# Warm up URLs and launch browser
foreach ($urlToWarm in @($centralAdminUrl, $sampleSiteUrl)) {
    if (-not [string]::IsNullOrWhiteSpace($urlToWarm)) {
        try {
            Write-PostConfigLog "Warming up SharePoint web application: $urlToWarm..." "Info"
            $null = Invoke-WebRequest -Uri $urlToWarm -UseDefaultCredentials -UseBasicParsing -TimeoutSec 45 -ErrorAction SilentlyContinue
            Write-PostConfigLog "Web application responded: $urlToWarm" "Success"
        } catch {
            Write-PostConfigLog "Warm-up note for ${urlToWarm}: $($_.Exception.Message)" "Info"
        }
    }
}

if ($LaunchBrowser) {
    $urlsToOpen = @()
    if (-not [string]::IsNullOrWhiteSpace($sampleSiteUrl))   { $urlsToOpen += $sampleSiteUrl }
    if (-not [string]::IsNullOrWhiteSpace($centralAdminUrl)) { $urlsToOpen += $centralAdminUrl }

    foreach ($u in ($urlsToOpen | Select-Object -Unique)) {
        try {
            Write-PostConfigLog "Launching browser for: $u" "Success"
            if (Get-Command Resolve-SPElevatedBrowserTarget -ErrorAction SilentlyContinue) {
                $bTarget = Resolve-SPElevatedBrowserTarget -Url $u
                if ($bTarget -and (-not [string]::IsNullOrWhiteSpace($bTarget.TargetPath)) -and ($bTarget.TargetPath -notmatch '(?i)\\explorer\.exe$')) {
                    Start-Process -FilePath $bTarget.TargetPath -ArgumentList $bTarget.Arguments -WorkingDirectory $bTarget.WorkingDirectory -ErrorAction SilentlyContinue | Out-Null
                } else {
                    Start-Process $u -ErrorAction SilentlyContinue | Out-Null
                }
            } else {
                Start-Process $u -ErrorAction SilentlyContinue | Out-Null
            }
            Start-Sleep -Seconds 2
        } catch { $null = $_ }
    }
}

# Proactive Windows Server 2025+ (KB5070568) duplicate Machine SID check for multi-server farms
try {
    if ([int][Environment]::OSVersion.Version.Build -ge 26100) {
        $ev6167 = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; ProviderName = 'LsaSrv'; Id = 6167; StartTime = (Get-Date).AddMinutes(-30) } -MaxEvents 5 -ErrorAction SilentlyContinue)
        if ($ev6167.Count -gt 0) {
            Write-PostConfigLog "WARNING: Detected $($ev6167.Count) LsaSrv Event ID 6167 ('partial mismatch in the machine ID' / KB5070568) in the last 30 minutes. In a multi-server Windows Server 2025 farm, cloned VMs that share a duplicate Machine SID cannot authenticate cross-server WCF/Search/DistributedCache traffic. Generalize cloned server images with 'sysprep /generalize' before joining the farm." "Warning"
        }
    }
} catch { $null = $_ }

$hasVerifiedSiteOrCa = (-not [string]::IsNullOrWhiteSpace($centralAdminUrl)) -or (-not [string]::IsNullOrWhiteSpace($sampleSiteUrl))
if (-not $hasVerifiedSiteOrCa) {
    Write-PostConfigLog "CRITICAL: Neither Central Administration nor Sample Site URL could be verified or provisioned. Marking post-configuration verification as incomplete." "Error"
    Set-PostConfigProgress -Percent 100.0 -StatusText "Post-configuration verification incomplete (no Central Admin or Sample Site detected)"
    return $false
}

try {
    if (-not (Test-Path -LiteralPath $StateDir)) { New-Item -ItemType Directory -Path $StateDir -Force -ErrorAction SilentlyContinue | Out-Null }
    Set-Content -Path (Join-Path $StateDir "postconfig_verify.done") -Value (Get-Date -Format "o") -Encoding UTF8 -Force
} catch { $null = $_ }

Set-PostConfigProgress -Percent 100.0 -StatusText "Completed: Post-configuration verification & Sample Site ready"
Write-PostConfigLog "Post-configuration service verification and sample site startup completed successfully." "Success"
return $true
