<#
.SYNOPSIS
    SharePoint (2010 - Subscription Edition) & SQL Server Accounts, Active Directory, NTLM & Kerberos Configuration and Verification GUI.
.DESCRIPTION
    Detects Active Directory domain membership and domain name dynamically (without hardcoded domain names),
    configures all SharePoint and SQL Server service accounts, allows choosing NTLM vs Kerberos for both
    SharePoint and SQL Server, verifies all AD/NTLM/Kerberos requirements (accounts, permissions, LoopbackCheck,
    KDS Root Key, SQL/HTTP SPNs, duplicate SPNs, Kerberos delegation, live SQL auth_scheme), and provisions
    accounts and SPNs for Single-Server Farm (Mode 3) and Complete Farm (Mode 1).
#>
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', '')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingUsernameAndPasswordParams', '')]
param(
    [ValidateSet("1", "2", "3")]
    [string]$InstallMode = "3",
    [string]$ProjectRoot = "",
    [Alias("Lang", "Language")]
    [string]$UiLanguage = "",
    [switch]$ReturnResultOnly
)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
    $ProjectRoot = if ($PSScriptRoot) { Split-Path -Parent $PSScriptRoot } else { (Get-Location).Path }
}

foreach ($_modName in @("SPInstaller.Core.ps1", "SPInstaller.Catalog.ps1", "SPInstaller.SqlDiagnostics.ps1")) {
    $_modCandidate = Join-Path $ProjectRoot "scripts\modules\$_modName"
    if (Test-Path -LiteralPath $_modCandidate) {
        . $_modCandidate
    }
}

function Get-SPDomainDetectionInfo {
    [CmdletBinding()]
    param()

    $isDomainJoined = $false
    $domainFqdn = ""
    $domainNetBios = ""
    $dcName = ""
    $domainRole = 0
    $compName = [string]$env:COMPUTERNAME

    try {
        $cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
        $isDomainJoined = [bool]$cs.PartOfDomain
        $domainRole = [int]$cs.DomainRole
        if ($isDomainJoined -and -not [string]::IsNullOrWhiteSpace($cs.Domain)) {
            $domainFqdn = [string]$cs.Domain
        }
    } catch {
        try {
            $csWmi = Get-WmiObject -Class Win32_ComputerSystem -ErrorAction Stop
            $isDomainJoined = [bool]$csWmi.PartOfDomain
            $domainRole = [int]$csWmi.DomainRole
            if ($isDomainJoined -and -not [string]::IsNullOrWhiteSpace($csWmi.Domain)) {
                $domainFqdn = [string]$csWmi.Domain
            }
        } catch {}
    }

    if ($isDomainJoined) {
        try {
            $adDom = [System.DirectoryServices.ActiveDirectory.Domain]::GetCurrentDomain()
            if ($adDom) {
                if ([string]::IsNullOrWhiteSpace($domainFqdn)) {
                    $domainFqdn = [string]$adDom.Name
                }
                try {
                    $dcObj = $adDom.FindDomainController()
                    if ($dcObj) { $dcName = [string]$dcObj.Name }
                } catch {}
            }
        } catch {}

        if (-not [string]::IsNullOrWhiteSpace($env:USERDOMAIN) -and
            ($env:USERDOMAIN -ine $compName) -and
            ($env:USERDOMAIN -notin @("NT AUTHORITY", "BUILTIN", "WORKGROUP", ".", "IIS APPPOOL", "NT SERVICE"))) {
            $domainNetBios = [string]$env:USERDOMAIN
        }
        if ([string]::IsNullOrWhiteSpace($domainNetBios) -and (Get-Command Get-ADDomain -ErrorAction SilentlyContinue)) {
            try {
                $adInfo = Get-ADDomain -ErrorAction Stop
                if ($adInfo -and $adInfo.NetBIOSName) {
                    $domainNetBios = [string]$adInfo.NetBIOSName
                }
            } catch {}
        }
        if ([string]::IsNullOrWhiteSpace($domainNetBios) -and -not [string]::IsNullOrWhiteSpace($domainFqdn)) {
            try {
                $ntDom = Get-CimInstance -ClassName Win32_NTDomain -ErrorAction Stop | Where-Object {
                    $_.DnsForestName -ieq $domainFqdn -or $_.DomainName -ieq ($domainFqdn.Split('.')[0])
                } | Select-Object -First 1
                if ($ntDom -and $ntDom.DomainName) {
                    $domainNetBios = [string]$ntDom.DomainName
                }
            } catch {}
        }
        if ([string]::IsNullOrWhiteSpace($domainNetBios) -and -not [string]::IsNullOrWhiteSpace($domainFqdn)) {
            $domainNetBios = ($domainFqdn.Split('.')[0]).ToUpperInvariant()
        }
        if ([string]::IsNullOrWhiteSpace($dcName) -and -not [string]::IsNullOrWhiteSpace($env:LOGONSERVER)) {
            $dcName = $env:LOGONSERVER.TrimStart('\')
        }
    }

    return [PSCustomObject]@{
        IsDomainJoined     = $isDomainJoined
        DomainFqdn         = $domainFqdn
        DomainNetBios      = $domainNetBios
        DomainController   = $dcName
        IsDomainController = ($domainRole -ge 4)
        DomainRole         = $domainRole
        ComputerName       = $compName
        CurrentUser        = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
    }
}

function Get-SPAccountsConfigPath {
    param([string]$RootPath)
    $stateDir = if (Get-Command Resolve-SPStateDirectory -ErrorAction SilentlyContinue) {
        Resolve-SPStateDirectory -ProjectRoot $RootPath
    } else {
        $st = Join-Path $RootPath "config\state"
        if (-not (Test-Path -LiteralPath $st)) {
            $null = New-Item -ItemType Directory -Path $st -Force -ErrorAction SilentlyContinue
        }
        $st
    }
    return (Join-Path $stateDir "sp_accounts_config.json")
}

# ConvertFrom-SPPlainTextValue is provided by scripts/modules/SPInstaller.Shell.ps1

function Get-SPAccountsConfiguration {
    param(
        [string]$RootPath,
        [string]$Mode = "3"
    )
    $domInfo = Get-SPDomainDetectionInfo
    $cfgPath = Get-SPAccountsConfigPath -RootPath $RootPath
    $saved = $null
    $needsSelfHeal = $false
    if (Test-Path -LiteralPath $cfgPath) {
        try {
            $saved = Get-Content -LiteralPath $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($saved) {
                foreach ($propName in @("InstallMode", "DomainFqdn", "DomainNetBios", "SharePointAdOu", "SqlAdOu", "InstallAccount", "FarmAccount", "AppPoolAccount", "ServicesAccount", "SearchAccount", "CrawlAccount", "SqlEngineAccount", "SqlAgentAccount", "AccountPassword", "SafeModePassword", "FarmPassphrase", "SpAuthMode", "SqlAuthMode", "SqlServerInstance", "SpWebHost")) {
                    if ($saved.PSObject.Properties[$propName] -and $null -ne $saved.$propName) {
                        $rawProp = $saved.$propName
                        $cleanProp = ConvertFrom-SPPlainTextValue -RawValue $rawProp
                        if (($rawProp -isnot [string]) -or ($cleanProp -cne [string]$rawProp)) {
                            $saved.$propName = $cleanProp
                            $needsSelfHeal = $true
                        }
                    }
                }
            }
        } catch {}
    }

    $effFqdn = if ($domInfo.IsDomainJoined -and $domInfo.DomainFqdn) {
        $domInfo.DomainFqdn
    } elseif ($saved -and $saved.DomainFqdn) {
        ConvertFrom-SPPlainTextValue -RawValue $saved.DomainFqdn
    } else {
        "spfarm.local"
    }

    $effNetBios = if ($domInfo.IsDomainJoined -and $domInfo.DomainNetBios) {
        $domInfo.DomainNetBios
    } elseif ($saved -and $saved.DomainNetBios) {
        ConvertFrom-SPPlainTextValue -RawValue $saved.DomainNetBios
    } else {
        ($effFqdn.Split('.')[0]).ToUpperInvariant()
    }
    $compName = if ($env:COMPUTERNAME) { $env:COMPUTERNAME } else { "SPSERVER" }
    if ((-not $domInfo.IsDomainJoined) -and $effNetBios -ieq $compName) {
        $compShortNb = ($compName -replace '[^A-Za-z0-9]', '').ToUpperInvariant()
        if ($compShortNb.Length -gt 11) { $compShortNb = $compShortNb.Substring($compShortNb.Length - 11) }
        $effNetBios = "${compShortNb}DOM"
        $effFqdn = "$($effNetBios.ToLowerInvariant()).local"
    }

    $stateDirCfg = Split-Path -Parent $cfgPath
    $fallbackPwd = ""
    $fallbackPhrase = ""
    if (-not $saved -and $stateDirCfg) {
        $modeTxtCfg = Join-Path $stateDirCfg "install_mode.txt"
        if (Test-Path -LiteralPath $modeTxtCfg) {
            try {
                # Use [System.IO.File]::ReadAllLines so plain System.String values are returned without Get-Content PSPath/ReadCount NoteProperties
                $mLinesCfg = [System.IO.File]::ReadAllLines($modeTxtCfg, [System.Text.Encoding]::UTF8)
                if ($mLinesCfg.Count -ge 4 -and -not [string]::IsNullOrWhiteSpace($mLinesCfg[3])) {
                    $fallbackPwd = ConvertFrom-SPPlainTextValue -RawValue $mLinesCfg[3]
                }
                if ($mLinesCfg.Count -ge 5 -and -not [string]::IsNullOrWhiteSpace($mLinesCfg[4])) {
                    $fallbackPhrase = ConvertFrom-SPPlainTextValue -RawValue $mLinesCfg[4]
                }
            } catch {}
        }
    }

    $replacePrefixIfMismatch = {
        param([string]$AcctValue, [string]$DefaultShortName)
        if ([string]::IsNullOrWhiteSpace($AcctValue)) {
            return "$effNetBios\$DefaultShortName"
        }
        if ($AcctValue -match '^([^\\]+)\\(.+)$') {
            $oldDom = $matches[1]
            $usrPart = $matches[2]
            if ($domInfo.IsDomainController -and $oldDom -ine "NT AUTHORITY" -and $oldDom -ine "BUILTIN" -and $oldDom -ine $effNetBios) {
                return "$effNetBios\$usrPart"
            }
            if ($domInfo.IsDomainJoined -and $oldDom -ine $effNetBios -and $oldDom -ne "." -and $oldDom -ine "NT AUTHORITY" -and $oldDom -ine "BUILTIN") {
                return "$effNetBios\$usrPart"
            }
            if (-not $domInfo.IsDomainJoined -and ($oldDom -eq "." -or $oldDom -ieq $compName)) {
                return "$effNetBios\$usrPart"
            }
            return $AcctValue
        }
        return "$effNetBios\$AcctValue"
    }

    $defaultSqlInst = if ($saved -and $saved.SqlServerInstance) { ConvertFrom-SPPlainTextValue -RawValue $saved.SqlServerInstance } else { "$compName\SHAREPOINT" }

    $resultCfg = [PSCustomObject]@{
        InstallMode        = if ($saved -and $saved.InstallMode) { ConvertFrom-SPPlainTextValue -RawValue $saved.InstallMode } else { [string]$Mode }
        IsDomainJoined     = $domInfo.IsDomainJoined
        IsDomainController = $domInfo.IsDomainController
        DomainFqdn         = [string]$effFqdn
        DomainNetBios      = [string]$effNetBios
        DomainController   = [string]$domInfo.DomainController
        SharePointAdOu     = if ($saved -and $saved.PSObject.Properties['SharePointAdOu'] -and -not [string]::IsNullOrWhiteSpace([string]$saved.SharePointAdOu)) { ConvertFrom-SPPlainTextValue -RawValue $saved.SharePointAdOu } else { "OU=SharePoint,OU=ServiceAccounts" }
        SqlAdOu            = if ($saved -and $saved.PSObject.Properties['SqlAdOu'] -and -not [string]::IsNullOrWhiteSpace([string]$saved.SqlAdOu)) { ConvertFrom-SPPlainTextValue -RawValue $saved.SqlAdOu } else { "OU=SQL,OU=ServiceAccounts" }
        PromoteToDcInMode3     = if ($null -ne $saved -and $null -ne $saved.PromoteToDcInMode3) { [bool]$saved.PromoteToDcInMode3 } else { (-not $domInfo.IsDomainJoined) }
        RelaxLabPasswordPolicy = if ($null -ne $saved -and $saved.PSObject.Properties['RelaxLabPasswordPolicy'] -and $null -ne $saved.RelaxLabPasswordPolicy) { [bool]$saved.RelaxLabPasswordPolicy } else { $false }
        InstallAccount         = & $replacePrefixIfMismatch ($saved.InstallAccount) "sp-install"
        FarmAccount        = & $replacePrefixIfMismatch ($saved.FarmAccount) "sp-farm"
        AppPoolAccount     = & $replacePrefixIfMismatch ($saved.AppPoolAccount) "sp-apppool"
        ServicesAccount    = & $replacePrefixIfMismatch ($saved.ServicesAccount) "sp-services"
        SearchAccount      = & $replacePrefixIfMismatch ($saved.SearchAccount) "sp-search"
        CrawlAccount       = & $replacePrefixIfMismatch ($saved.CrawlAccount) "sp-crawl"
        SqlEngineAccount   = & $replacePrefixIfMismatch ($saved.SqlEngineAccount) "sql-engine"
        SqlAgentAccount    = & $replacePrefixIfMismatch ($saved.SqlAgentAccount) "sql-agent"
        UseSqlGmsa         = if ($null -ne $saved -and $null -ne $saved.UseSqlGmsa) { [bool]$saved.UseSqlGmsa } else { $false }
        AccountPassword    = if ($saved -and $saved.AccountPassword) { ConvertFrom-SPPlainTextValue -RawValue $saved.AccountPassword } elseif ($fallbackPwd) { [string]$fallbackPwd } else { 'Pa$$w0rd' }
        SafeModePassword   = if ($saved -and $saved.SafeModePassword) { ConvertFrom-SPPlainTextValue -RawValue $saved.SafeModePassword } else { 'Pa$$w0rd' }
        FarmPassphrase     = if ($saved -and $saved.FarmPassphrase) { ConvertFrom-SPPlainTextValue -RawValue $saved.FarmPassphrase } elseif ($fallbackPhrase) { [string]$fallbackPhrase } else { 'Pa$$w0rd' }
        SpAuthMode         = if ($saved -and $saved.SpAuthMode) { ConvertFrom-SPPlainTextValue -RawValue $saved.SpAuthMode } else { "NTLM" }
        SqlAuthMode        = if ($saved -and $saved.SqlAuthMode) { ConvertFrom-SPPlainTextValue -RawValue $saved.SqlAuthMode } else { "NTLM" }
        SqlServerInstance  = [string]$defaultSqlInst
        SqlTcpPort         = if ($saved -and $saved.SqlTcpPort) { [int]$saved.SqlTcpPort } else { 1433 }
        SpWebHost          = if ($saved -and $saved.SpWebHost) { ConvertFrom-SPPlainTextValue -RawValue $saved.SpWebHost } else { [string]$compName }
        LastVerifiedUtc    = if ($saved -and $saved.LastVerifiedUtc) { ConvertFrom-SPPlainTextValue -RawValue $saved.LastVerifiedUtc } else { "" }
        LastVerifiedPassed = if ($null -ne $saved -and $null -ne $saved.LastVerifiedPassed) { [bool]$saved.LastVerifiedPassed } else { $false }
    }
    if ($needsSelfHeal) {
        try { $null = Save-SPAccountsConfiguration -RootPath $RootPath -ConfigObject $resultCfg } catch {}
    }
    return $resultCfg
}

function Save-SPAccountsConfiguration {
    param(
        [string]$RootPath = "",
        [Parameter(Mandatory = $true)]
        [Alias("Config")]
        $ConfigObject,
        [string]$Path = ""
    )
    $cfgPath = if (-not [string]::IsNullOrWhiteSpace($Path)) { $Path } else { Get-SPAccountsConfigPath -RootPath $RootPath }
    $parent = Split-Path -Parent $cfgPath
    if (-not (Test-Path -LiteralPath $parent)) {
        $null = New-Item -ItemType Directory -Path $parent -Force -ErrorAction SilentlyContinue
    }
    # Strip any Get-Content NoteProperties (PSPath/ReadCount) before ConvertTo-Json so strings never serialize as @{value=...; PSPath=...} objects
    $cleanMap = [ordered]@{}
    foreach ($p in $ConfigObject.PSObject.Properties) {
        $val = $p.Value
        if ($val -is [string] -or ($null -ne $val -and $val.PSObject -and $val.PSObject.Properties['value'] -and $val.PSObject.Properties['PSPath'])) {
            $cleanMap[$p.Name] = [string](ConvertFrom-SPPlainTextValue -RawValue $val)
        } else {
            $cleanMap[$p.Name] = $val
        }
    }
    $json = ([PSCustomObject]$cleanMap) | ConvertTo-Json -Depth 6
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    if (Get-Command Set-SPDirectoryAdminOnlyAcl -ErrorAction SilentlyContinue) {
        Set-SPDirectoryAdminOnlyAcl -DirectoryPath $parent
    }
    [System.IO.File]::WriteAllText($cfgPath, $json, $utf8Bom)
    if (Get-Command Set-SPPrivateStateFileAcl -ErrorAction SilentlyContinue) {
        Set-SPPrivateStateFileAcl -FilePath $cfgPath
    }
    return $cfgPath
}

function Test-SPWindowsAccountCredential {
    param(
        [string]$DomainAndUser,
        [string]$Password
    )
    if ([string]::IsNullOrWhiteSpace($DomainAndUser)) { return $false }
    if ($DomainAndUser.EndsWith('$')) {
        # gMSA or machine account does not use interactive password logon
        return $true
    }
    $dom = "."
    return (Test-SPWindowsCredentials -Account $DomainAndUser -Password $Password -LogonType 3)
}

function ConvertTo-SPLdapFilterValue {
    param([string]$Value)
    if ($null -eq $Value) { return "" }
    $nulStr = [string][char]0
    return ($Value.Replace('\', '\5c').Replace('*', '\2a').Replace('(', '\28').Replace(')', '\29').Replace($nulStr, '\00'))
}

function Resolve-SPAdContainerDn {
    param(
        [string]$OuPath,
        [string]$DomainDn,
        [string]$DefaultRelative = "OU=SharePoint,OU=ServiceAccounts"
    )
    $raw = if ([string]::IsNullOrWhiteSpace($OuPath)) { $DefaultRelative } else { $OuPath.Trim() }
    if ($raw -ieq $DomainDn) { return $DomainDn }
    if ($raw -notmatch '^(?i)(OU|CN)=') {
        $segs = @($raw -split '[\\/]+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        if ($segs.Count -gt 0) {
            [array]::Reverse($segs)
            $rdns = foreach ($seg in $segs) {
                $t = $seg.Trim()
                if ($t -match '^(?i)(OU|CN)=') { $t } else { "OU=$t" }
            }
            $raw = ($rdns -join ",")
        } else {
            $raw = $DefaultRelative
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($DomainDn) -and $raw -notmatch '(?i)(^|,)DC=') {
        return "$raw,$DomainDn"
    }
    return $raw
}

function Ensure-SPAdOrganizationalUnitPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$TargetDn,
        [Parameter(Mandatory = $true)]
        [string]$DomainDn,
        [System.Collections.Generic.List[string]]$LogOut = $null
    )
    $useAdCmdlets = [bool]((Get-Command Get-ADObject -ErrorAction SilentlyContinue) -and (Get-Command New-ADOrganizationalUnit -ErrorAction SilentlyContinue))
    $testAdDnExists = {
        param([string]$DnToTest)
        if ($useAdCmdlets) {
            try {
                $null = Get-ADObject -Identity $DnToTest -ErrorAction Stop
                return $true
            } catch {
                return $false
            }
        }
        try {
            return [System.DirectoryServices.DirectoryEntry]::Exists("LDAP://$DnToTest")
        } catch {
            return $false
        }
    }
    if (& $testAdDnExists $TargetDn) {
        return $TargetDn
    }
    $relPart = $TargetDn
    $escapedDom = [regex]::Escape(",$DomainDn")
    if ($relPart -match "(?i)$escapedDom$") {
        $relPart = $relPart -replace "(?i)$escapedDom$", ""
    }
    if ([string]::IsNullOrWhiteSpace($relPart)) {
        return $DomainDn
    }
    $rdns = @([regex]::Split($relPart, '(?<!\\),') | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    [array]::Reverse($rdns)
    $curParent = $DomainDn
    foreach ($rdn in $rdns) {
        $rdnTrim = $rdn.Trim()
        $candDn = "$rdnTrim,$curParent"
        if (-not (& $testAdDnExists $candDn)) {
            if ($rdnTrim -match '^(?i)OU=(.+)$') {
                $ouLeafName = $matches[1].Replace('\,', ',')
                if ($useAdCmdlets) {
                    $null = New-ADOrganizationalUnit -Name $ouLeafName -Path $curParent -ProtectedFromAccidentalDeletion:$false -ErrorAction Stop
                } else {
                    $parentDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$curParent")
                    $newOu = $null
                    try {
                        $newOu = $parentDe.Children.Add($rdnTrim, "organizationalUnit")
                        $newOu.CommitChanges()
                    } finally {
                        if ($newOu) { try { $newOu.Dispose() } catch {} }
                        if ($parentDe) { try { $parentDe.Dispose() } catch {} }
                    }
                }
                if ($null -ne $LogOut) { $LogOut.Add(("[OK] Created Active Directory OU: {0}" -f $candDn)) }
            } else {
                if ($null -ne $LogOut) { $LogOut.Add(("[WARN] AD container '{0}' does not exist and cannot be auto-created as OU; using parent '{1}'." -f $candDn, $curParent)) }
                return $curParent
            }
        }
        $curParent = $candDn
    }
    return $curParent
}

function Test-SPAccountInLocalAdministrators {
    param(
        [string]$ShortUser,
        [bool]$IsDomainController = $false
    )
    if ([string]::IsNullOrWhiteSpace($ShortUser)) { return $false }

    if ($IsDomainController -and (Get-Command Get-ADGroupMember -ErrorAction SilentlyContinue)) {
        try {
            $admGrpDc = Get-ADGroup -Filter "SID -eq 'S-1-5-32-544'" -ErrorAction SilentlyContinue
            if ($admGrpDc) {
                $dcMembers = @(Get-ADGroupMember -Identity $admGrpDc -Recursive -ErrorAction SilentlyContinue | ForEach-Object { [string]$_.SamAccountName })
                if ($dcMembers -contains $ShortUser) { return $true }
                return $false
            }
        } catch {}
    }

    # Member server / non-DC: evaluate nested AD security groups recursively via PrincipalContext + GetAuthorizationGroups()
    try {
        Add-Type -AssemblyName System.DirectoryServices.AccountManagement -ErrorAction Stop
        $domCtx = New-Object System.DirectoryServices.AccountManagement.PrincipalContext([System.DirectoryServices.AccountManagement.ContextType]::Domain)
        $machCtx = New-Object System.DirectoryServices.AccountManagement.PrincipalContext([System.DirectoryServices.AccountManagement.ContextType]::Machine)
        try {
            $usrPrinc = [System.DirectoryServices.AccountManagement.UserPrincipal]::FindByIdentity($domCtx, $ShortUser)
            $admGrp   = [System.DirectoryServices.AccountManagement.GroupPrincipal]::FindByIdentity($machCtx, [System.DirectoryServices.AccountManagement.IdentityType]::Sid, "S-1-5-32-544")
            if ($usrPrinc -and $admGrp) {
                $userSids = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
                if ($usrPrinc.Sid) { $null = $userSids.Add($usrPrinc.Sid.Value) }
                try {
                    foreach ($authGrp in $usrPrinc.GetAuthorizationGroups()) {
                        if ($authGrp -and $authGrp.Sid) { $null = $userSids.Add($authGrp.Sid.Value) }
                    }
                } catch {}
                foreach ($mem in $admGrp.Members) {
                    if ($mem -and $mem.Sid -and $userSids.Contains($mem.Sid.Value)) {
                        return $true
                    }
                }
                return $false
            }
        } finally {
            if ($domCtx) { $domCtx.Dispose() }
            if ($machCtx) { $machCtx.Dispose() }
        }
    } catch {}

    # Final fallback: direct local Administrators member check
    try {
        $locAdmName = try { ((New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value -split '\\')[-1] } catch { "Administrators" }
        $adminGroup = [ADSI]"WinNT://$env:COMPUTERNAME/$locAdmName,group"
        $members = @($adminGroup.Invoke("Members") | ForEach-Object {
            [string](New-Object System.DirectoryServices.DirectoryEntry($_)).Name
        })
        if ($members -contains $ShortUser) { return $true }
    } catch {}

    return $false
}

function Invoke-SPAccountsAndAuthVerification {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Config
    )

    $results = New-Object System.Collections.Generic.List[object]
    $addCheck = {
        param([string]$Category, [string]$Item, [string]$Status, [string]$Detail)
        $results.Add([PSCustomObject]@{
            Category = $Category
            Item     = $Item
            Status   = $Status # PASS, WARN, FAIL, INFO
            Detail   = $Detail
        })
    }

    $domInfo = Get-SPDomainDetectionInfo

    if ($Config.InstallMode -eq "2") {
        $edMode2 = if ($Config.PSObject.Properties['EditionCode'] -and -not [string]::IsNullOrWhiteSpace([string]$Config.EditionCode)) { ([string]$Config.EditionCode).Trim().ToUpperInvariant() } else { "SPF2013" }
        $isSqlFullMode2 = ($edMode2 -notmatch '^SPF')
        $netSvcMode2 = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\NETWORK SERVICE" }
        & $addCheck "Stand-alone (Mode 2)" "Informational Mode" "INFO" "Mode 2 (Stand-alone) automatically uses built-in Windows/SQL accounts — Active Directory accounts, passwords, gMSA, and Kerberos SPNs are not required."
        if ($domInfo.IsDomainJoined) {
            & $addCheck "AD & Domain" "Domain Status" "INFO" ("Machine '{0}' is joined to '{1}' ({2}), but Mode 2 runs locally with {3}." -f $domInfo.ComputerName, $domInfo.DomainFqdn, $domInfo.DomainNetBios, $netSvcMode2)
        } else {
            & $addCheck "AD & Domain" "Domain Status" "PASS" ("Machine '{0}' is in WORKGROUP (fully supported by Mode 2 Stand-alone)." -f $domInfo.ComputerName)
        }
        & $addCheck "Accounts" "Setup Account" "PASS" ("Current installing account: '{0}'." -f $domInfo.CurrentUser)
        & $addCheck "Accounts" "SharePoint Services & AppPools" "INFO" ("Farm, IIS AppPools, Services, and Search automatically use built-in '{0}' (no password required)." -f $netSvcMode2)
        if ($isSqlFullMode2) {
            & $addCheck "Accounts" "SQL Server Full & Agent (SHAREPOINT)" "INFO" ("Edition {0} installs SQL Server Full: both SQL Engine (MSSQL`$SHAREPOINT) and SQL Agent (SQLAgent`$SHAREPOINT, Automatic) are configured under '{1}'." -f $edMode2, $netSvcMode2)
        } else {
            & $addCheck "Accounts" "SQL Server Express (SHAREPOINT)" "INFO" ("Edition {0} installs SQL Server Express: SQL Engine (MSSQL`$SHAREPOINT) is configured under '{1}'. SQL Server Agent is not available in SQL Express." -f $edMode2, $netSvcMode2)
        }
        try {
            $dlb2 = (Get-ItemProperty -LiteralPath "HKLM:\SYSTEM\CurrentControlSet\Control\Lsa" -Name "DisableLoopbackCheck" -ErrorAction SilentlyContinue).DisableLoopbackCheck
            if ($dlb2 -eq 1) {
                & $addCheck "NTLM & Local Auth" "DisableLoopbackCheck" "PASS" "HKLM:\...\Lsa\DisableLoopbackCheck is set to 1."
            } else {
                & $addCheck "NTLM & Local Auth" "DisableLoopbackCheck" "INFO" "DisableLoopbackCheck is not set yet (will be configured automatically during installation)."
            }
        } catch {}
        $sqlConnStr2 = if (Get-Command New-SPSqlSafeConnectionString -ErrorAction SilentlyContinue) {
            New-SPSqlSafeConnectionString -ServerInstance "localhost\SHAREPOINT" -Database "master" -ConnectTimeout 3
        } else {
            "Server=localhost\SHAREPOINT;Database=master;Integrated Security=SSPI;Connection Timeout=3"
        }
        $sqlConn2 = New-Object System.Data.SqlClient.SqlConnection($sqlConnStr2)
        try {
            $sqlConn2.Open()
            $cmd2 = $sqlConn2.CreateCommand()
            $rdr2 = $null
            try {
                $cmd2.CommandText = "SELECT auth_scheme, net_transport FROM sys.dm_exec_connections WHERE session_id = @@SPID;"
                $rdr2 = $cmd2.ExecuteReader()
                if ($rdr2.Read()) {
                    & $addCheck "SQL Server" "Local Instance (localhost\SHAREPOINT)" "PASS" ("Connected to local SQL instance (Transport: {0}, Auth: {1})." -f [string]$rdr2["net_transport"], [string]$rdr2["auth_scheme"])
                }
            } finally {
                if ($rdr2) { try { $rdr2.Close(); $rdr2.Dispose() } catch {} }
                if ($cmd2) { try { $cmd2.Dispose() } catch {} }
            }
            $sqlConn2.Close()
        } catch {
            & $addCheck "SQL Server" "Local Instance (localhost\SHAREPOINT)" "INFO" "Local SQL Server instance 'localhost\SHAREPOINT' is not installed/running yet (it will be installed automatically in Stand-alone mode)."
        } finally {
            if ($sqlConn2.State -ne [System.Data.ConnectionState]::Closed) { $sqlConn2.Close() }
            $sqlConn2.Dispose()
        }
        return $results
    }

    $spWantsKerberos  = ($Config.SpAuthMode -match 'Kerberos|Negotiate')
    $sqlWantsKerberos = ($Config.SqlAuthMode -match 'Kerberos')

    # 1. Domain & AD Environment Checks
    if ($domInfo.IsDomainJoined) {
        & $addCheck "AD & Domain" "Domain Membership" "PASS" ("Machine '{0}' is joined to domain '{1}' (NetBIOS: {2}, DC: {3})." -f $domInfo.ComputerName, $domInfo.DomainFqdn, $domInfo.DomainNetBios, $domInfo.DomainController)
        try {
            $dnsRes = [System.Net.Dns]::GetHostEntry($domInfo.DomainFqdn)
            if ($dnsRes -and $dnsRes.AddressList.Count -gt 0) {
                & $addCheck "AD & Domain" "DNS Resolution" "PASS" ("Resolved '{0}' -> {1}" -f $domInfo.DomainFqdn, (($dnsRes.AddressList | ForEach-Object { $_.IPAddressToString }) -join ", "))
            } else {
                & $addCheck "AD & Domain" "DNS Resolution" "WARN" ("Could not resolve IP addresses for '{0}'." -f $domInfo.DomainFqdn)
            }
        } catch {
            & $addCheck "AD & Domain" "DNS Resolution" "FAIL" ("DNS lookup failed for '{0}': {1}" -f $domInfo.DomainFqdn, $_.Exception.Message)
        }
    } else {
        if ($Config.InstallMode -eq "3") {
            & $addCheck "AD & Domain" "Domain Membership" "WARN" ("Machine is currently in WORKGROUP. Mode 3 will promote this server to AD Forest '{0}' (NetBIOS: {1}) or click 'Prepare / Provision AD & Accounts' to configure." -f $Config.DomainFqdn, $Config.DomainNetBios)
        } else {
            & $addCheck "AD & Domain" "Domain Membership" "FAIL" "Machine is NOT joined to an Active Directory domain. Mode 1 (Complete) requires an Active Directory domain."
        }
    }

    if ($Config.InstallMode -eq "3") {
        if (Get-Command Get-WindowsFeature -ErrorAction SilentlyContinue) {
            try {
                $fAd = Get-WindowsFeature -Name AD-Domain-Services -ErrorAction SilentlyContinue
                $fDns = Get-WindowsFeature -Name DNS -ErrorAction SilentlyContinue
                if ($fAd -and $fAd.Installed -and $fDns -and $fDns.Installed) {
                    & $addCheck "AD & Domain" "AD DS & DNS Features" "PASS" "Windows Features AD-Domain-Services and DNS are installed."
                } else {
                    $adSt = if ($fAd) { [string]$fAd.InstallState } else { "Unknown" }
                    & $addCheck "AD & Domain" "AD DS & DNS Features" "WARN" ("AD-Domain-Services state: {0}. Will be installed during Mode 3 preparation/installation." -f $adSt)
                }
            } catch {}
        }

        if ($Config.UseSqlGmsa -or $domInfo.IsDomainController) {
            if (Get-Command Get-KdsRootKey -ErrorAction SilentlyContinue) {
                try {
                    $kds = @(Get-KdsRootKey -ErrorAction Stop)
                    if ($kds.Count -gt 0) {
                        & $addCheck "AD & Domain" "KDS Root Key (gMSA)" "PASS" ("KDS Root Key is present ({0} key(s))." -f $kds.Count)
                    } else {
                        $st = if ($Config.UseSqlGmsa) { "FAIL" } else { "WARN" }
                        & $addCheck "AD & Domain" "KDS Root Key (gMSA)" $st "No KDS Root Key found. Run 'Prepare / Provision' or Add-KdsRootKey -EffectiveTime ((Get-Date).AddHours(-10))."
                    }
                } catch {
                    & $addCheck "AD & Domain" "KDS Root Key (gMSA)" "WARN" ("Could not query KDS Root Key: {0}" -f $_.Exception.Message)
                }
            }
        }
    }

    # 2. Accounts Existence & Password Verification
    $accountList = @(
        @{ Role = "Setup Account (sp-install)";        Name = [string]$Config.InstallAccount;  CheckAdmin = $true;  CheckNonAdmin = $false }
        @{ Role = "Farm Account (sp-farm)";            Name = [string]$Config.FarmAccount;     CheckAdmin = $false; CheckNonAdmin = $false }
        @{ Role = "AppPool Account (sp-apppool)";      Name = [string]$Config.AppPoolAccount;  CheckAdmin = $false; CheckNonAdmin = $false }
        @{ Role = "Services Account (sp-services)";    Name = [string]$Config.ServicesAccount; CheckAdmin = $false; CheckNonAdmin = $false }
        @{ Role = "Search Service Account (sp-search)";Name = [string]$Config.SearchAccount;   CheckAdmin = $false; CheckNonAdmin = $false }
        @{ Role = "Search Crawler Account (sp-crawl)"; Name = [string]$Config.CrawlAccount;    CheckAdmin = $false; CheckNonAdmin = $true  }
        @{ Role = "SQL Engine Account (sql-engine)";   Name = [string]$Config.SqlEngineAccount;CheckAdmin = $false; CheckNonAdmin = $false }
        @{ Role = "SQL Agent Account (sql-agent)";     Name = [string]$Config.SqlAgentAccount; CheckAdmin = $false; CheckNonAdmin = $false }
    )

    foreach ($acc in $accountList) {
        $accName = $acc.Name
        if ([string]::IsNullOrWhiteSpace($accName)) {
            & $addCheck "Accounts" $acc.Role "FAIL" "Account name is empty."
            continue
        }
        $shortUser = if ($accName -match '^[^\\]+\\(.+)$') { $matches[1] } else { $accName }
        $isGmsaAcct = $shortUser.EndsWith('$')

        if (-not $domInfo.IsDomainJoined) {
            & $addCheck "Accounts" $acc.Role "WARN" ("Configured as '{0}' (will be created after AD Domain '{1}' is promoted)." -f $accName, $Config.DomainFqdn)
            continue
        }

        $adFound = $false
        $adEnabled = $true
        $adSpns = @()
        $adUac = 0
        $adParentOu = ""
        try {
            $searcher = New-Object System.DirectoryServices.DirectorySearcher
            $searcher.SearchScope = [System.DirectoryServices.SearchScope]::Subtree
            $samEsc = ConvertTo-SPLdapFilterValue -Value $shortUser
            $searcher.Filter = "(&(sAMAccountName=$samEsc)(|(objectCategory=person)(objectClass=msDS-GroupManagedServiceAccount)(objectClass=msDS-ManagedServiceAccount)))"
            $null = $searcher.PropertiesToLoad.Add("sAMAccountName")
            $null = $searcher.PropertiesToLoad.Add("distinguishedName")
            $null = $searcher.PropertiesToLoad.Add("userAccountControl")
            $null = $searcher.PropertiesToLoad.Add("servicePrincipalName")
            $null = $searcher.PropertiesToLoad.Add("msDS-SupportedEncryptionTypes")
            $sr = $searcher.FindOne()
            if ($sr) {
                $adFound = $true
                if ($sr.Properties["distinguishedname"] -and $sr.Properties["distinguishedname"].Count -gt 0) {
                    $fullDn = [string]$sr.Properties["distinguishedname"][0]
                    if ($fullDn -match '^[^,]+,(.+)$') { $adParentOu = $matches[1] } else { $adParentOu = $fullDn }
                }
                if ($sr.Properties["useraccountcontrol"] -and $sr.Properties["useraccountcontrol"].Count -gt 0) {
                    $adUac = [int]$sr.Properties["useraccountcontrol"][0]
                    if (($adUac -band 2) -ne 0) { $adEnabled = $false }
                }
                if ($sr.Properties["serviceprincipalname"]) {
                    foreach ($s in $sr.Properties["serviceprincipalname"]) { $adSpns += [string]$s }
                }
            }
        } catch {}

        $ouSuffix = if (-not [string]::IsNullOrWhiteSpace($adParentOu)) { " [$adParentOu]" } else { "" }
        if (-not $adFound) {
            & $addCheck "Accounts" $acc.Role "FAIL" ("Account '{0}' was NOT found in Active Directory (subtree search). Use 'Prepare / Provision' to create it." -f $accName)
        } elseif (-not $adEnabled) {
            & $addCheck "Accounts" $acc.Role "FAIL" ("Account '{0}' exists in AD{1} but is DISABLED." -f $accName, $ouSuffix)
        } else {
            if ($isGmsaAcct) {
                & $addCheck "Accounts" $acc.Role "PASS" ("gMSA/Service Account '{0}' exists and is enabled in AD{1}." -f $accName, $ouSuffix)
            } else {
                $credOk = Test-SPWindowsAccountCredential -DomainAndUser $accName -Password $Config.AccountPassword
                if ($credOk) {
                    & $addCheck "Accounts" $acc.Role "PASS" ("Account '{0}' exists in AD{1} and password authentication succeeded." -f $accName, $ouSuffix)
                } else {
                    & $addCheck "Accounts" $acc.Role "FAIL" ("Account '{0}' exists in AD{1}, but LogonUser failed with the provided password." -f $accName, $ouSuffix)
                }
            }
        }

        if ($acc.CheckAdmin -and $adFound) {
            $isMemberAdmin = Test-SPAccountInLocalAdministrators -ShortUser $shortUser -IsDomainController $domInfo.IsDomainController
            if ($isMemberAdmin) {
                & $addCheck "Accounts" "Local Administrators (sp-install)" "PASS" ("'{0}' has local Administrator privileges (direct or via nested AD group)." -f $accName)
            } else {
                & $addCheck "Accounts" "Local Administrators (sp-install)" "WARN" ("'{0}' is not a member of local Administrators (directly or via nested AD group). Click 'Prepare / Provision' to grant local Admin." -f $accName)
            }
        }
        if ($acc.CheckNonAdmin -and $adFound) {
            $isCrawlAdmin = Test-SPAccountInLocalAdministrators -ShortUser $shortUser -IsDomainController $domInfo.IsDomainController
            if ($isCrawlAdmin) {
                & $addCheck "Accounts" "Least Privilege (sp-crawl)" "WARN" ("'{0}' is a member of Administrators (direct or via nested AD group). Microsoft best practice: Search Crawler should be a standard domain user (Full Read policy only)." -f $accName)
            } else {
                & $addCheck "Accounts" "Least Privilege (sp-crawl)" "PASS" ("'{0}' is a standard non-admin domain account (recommended for Search Content Access / Crawler)." -f $accName)
            }
        }
    }

    # 3. NTLM & Loopback Verification
    try {
        $lsaPath = "HKLM:\SYSTEM\CurrentControlSet\Control\Lsa"
        $dlb = (Get-ItemProperty -LiteralPath $lsaPath -Name "DisableLoopbackCheck" -ErrorAction SilentlyContinue).DisableLoopbackCheck
        if ($dlb -eq 1) {
            & $addCheck "NTLM & Local Auth" "DisableLoopbackCheck" "PASS" "HKLM:\...\Lsa\DisableLoopbackCheck is set to 1 (prevents local HTTP 401.1 NTLM/Kerberos loopback prompts)."
        } else {
            & $addCheck "NTLM & Local Auth" "DisableLoopbackCheck" "WARN" "DisableLoopbackCheck is not set to 1. Local browser requests to SharePoint may fail with 401.1. Click 'Prepare / Provision' to set it."
        }
    } catch {}

    # 4. SQL Server Connectivity, Roles & SQL NTLM/Kerberos Verification
    $sqlInst = [string]$Config.SqlServerInstance
    if ([string]::IsNullOrWhiteSpace($sqlInst)) { $sqlInst = "localhost\SHAREPOINT" }
    $sqlHostPart = ($sqlInst -split '\\')[0]
    $sqlInstName = if ($sqlInst -match '\\(.+)$') { $matches[1] } else { "MSSQLSERVER" }
    if ($sqlHostPart -eq "." -or $sqlHostPart -eq "localhost") {
        $sqlHostPart = $domInfo.ComputerName
    }
    $sqlFqdn = if ($domInfo.IsDomainJoined -and $domInfo.DomainFqdn -and $sqlHostPart -notmatch '\.') {
        "$sqlHostPart.$($domInfo.DomainFqdn)"
    } else {
        $sqlHostPart
    }

    # Check SQL SPNs if SQL Auth Mode is Kerberos
    if ($sqlWantsKerberos) {
        if (-not $domInfo.IsDomainJoined) {
            & $addCheck "SQL Kerberos" "Domain Requirement" "FAIL" "SQL Server Kerberos authentication requires Active Directory domain membership."
        } else {
            $expectedSqlSpns = @(
                "MSSQLSvc/${sqlFqdn}:$($Config.SqlTcpPort)",
                "MSSQLSvc/${sqlHostPart}:$($Config.SqlTcpPort)"
            )
            if ($sqlInstName -ne "MSSQLSERVER") {
                $expectedSqlSpns += "MSSQLSvc/${sqlFqdn}:${sqlInstName}"
                $expectedSqlSpns += "MSSQLSvc/${sqlHostPart}:${sqlInstName}"
            }

            $sqlEngShort = if ($Config.SqlEngineAccount -match '^[^\\]+\\(.+)$') { $matches[1] } else { $Config.SqlEngineAccount }
            $regSpns = @()
            try {
                $sOut = & setspn.exe -L $sqlEngShort 2>&1
                foreach ($line in $sOut) {
                    $t = ([string]$line).Trim()
                    if ($t -match '^MSSQLSvc/') { $regSpns += $t }
                }
            } catch {}

            $missingSqlSpns = @()
            foreach ($exp in $expectedSqlSpns) {
                $foundMatch = $false
                foreach ($r in $regSpns) {
                    if ($r -ieq $exp) { $foundMatch = $true; break }
                }
                if (-not $foundMatch) { $missingSqlSpns += $exp }
            }

            if ($missingSqlSpns.Count -eq 0 -and $expectedSqlSpns.Count -gt 0) {
                & $addCheck "SQL Kerberos" "MSSQLSvc SPNs" "PASS" ("All required SQL SPNs are registered on '{0}': {1}" -f $Config.SqlEngineAccount, ($expectedSqlSpns -join ", "))
            } else {
                & $addCheck "SQL Kerberos" "MSSQLSvc SPNs" "FAIL" ("Missing SQL SPNs on '{0}': {1}. Click 'Prepare / Provision' to register them." -f $Config.SqlEngineAccount, ($missingSqlSpns -join ", "))
            }
        }
    } else {
        & $addCheck "SQL NTLM" "Protocol Selection" "INFO" "SQL Server is configured for NTLM authentication (no MSSQLSvc SPNs strictly required, though SPNs must not conflict)."
    }

    # Check live SQL connection & auth_scheme if SQL is running
    $sqlConnStr = if (Get-Command New-SPSqlSafeConnectionString -ErrorAction SilentlyContinue) {
        New-SPSqlSafeConnectionString -ServerInstance $sqlInst -Database "master" -ConnectTimeout 4
    } else {
        $scbV = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
        $scbV["Data Source"] = $sqlInst
        $scbV["Initial Catalog"] = "master"
        $scbV["Integrated Security"] = $true
        $scbV["Connect Timeout"] = 4
        $scbV.ConnectionString
    }
    $sqlConn = New-Object System.Data.SqlClient.SqlConnection($sqlConnStr)
    try {
        $sqlConn.Open()
        $cmd = $sqlConn.CreateCommand()
        $rdr = $null
        try {
            $cmd.CommandText = "SELECT auth_scheme, net_transport, ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) AS IsSysAdmin, ISNULL(IS_SRVROLEMEMBER('securityadmin'), 0) AS IsSecAdmin, ISNULL(IS_SRVROLEMEMBER('dbcreator'), 0) AS IsDbCreator FROM sys.dm_exec_connections WHERE session_id = @@SPID;"
            $rdr = $cmd.ExecuteReader()
            if ($rdr.Read()) {
                $liveScheme = [string]$rdr["auth_scheme"]
                $liveTrans  = [string]$rdr["net_transport"]
                $isSys      = ([int]$rdr["IsSysAdmin"] -eq 1)
                $isSec      = ([int]$rdr["IsSecAdmin"] -eq 1)
                $isDbc      = ([int]$rdr["IsDbCreator"] -eq 1)

                & $addCheck "SQL Server" "Instance Connectivity" "PASS" ("Connected to '{0}' (Transport: {1}, Active Auth Scheme: {2})." -f $sqlInst, $liveTrans, $liveScheme)

                if ($isSys -or ($isSec -and $isDbc)) {
                    & $addCheck "SQL Server" "Server Roles (dbcreator/securityadmin)" "PASS" ("Current user has required SQL Server roles (sysadmin={0}, securityadmin={1}, dbcreator={2})." -f $isSys, $isSec, $isDbc)
                } else {
                    & $addCheck "SQL Server" "Server Roles (dbcreator/securityadmin)" "FAIL" "Current login lacks 'dbcreator' and 'securityadmin' (or 'sysadmin') roles on SQL Server."
                }

                if ($sqlWantsKerberos) {
                    if ($liveScheme -ieq "KERBEROS") {
                        & $addCheck "SQL Kerberos" "Live SQL Auth Scheme" "PASS" "SQL Server connection verified active KERBEROS authentication!"
                    } elseif ($liveTrans -ieq "Shared memory" -or $liveTrans -ieq "Named pipe") {
                        & $addCheck "SQL Kerberos" "Live SQL Auth Scheme" "WARN" ("Connected locally via '{0}' (Auth: {1}). Note: Kerberos requires TCP/IP transport and connecting to FQDN/Hostname with registered MSSQLSvc SPNs." -f $liveTrans, $liveScheme)
                    } else {
                        & $addCheck "SQL Kerberos" "Live SQL Auth Scheme" "WARN" ("Connected via TCP, but SQL reported auth_scheme='{0}' instead of KERBEROS. Verify MSSQLSvc SPNs on '{1}' and restart SQL Server service." -f $liveScheme, $Config.SqlEngineAccount)
                    }
                } else {
                    & $addCheck "SQL NTLM" "Live SQL Auth Scheme" "PASS" ("SQL Server connection active with '{0}' over '{1}'." -f $liveScheme, $liveTrans)
                }
            }
        } finally {
            if ($rdr) { try { $rdr.Close(); $rdr.Dispose() } catch {} }
            if ($cmd) { try { $cmd.Dispose() } catch {} }
        }
        $sqlConn.Close()
    } catch {
        $st = if ($Config.InstallMode -eq "3") { "WARN" } else { "FAIL" }
        & $addCheck "SQL Server" "Instance Connectivity" $st ("SQL Server '{0}' is not reachable yet ({1}). In Mode 3, SQL Server is installed during Step 2." -f $sqlInst, $_.Exception.Message)
    } finally {
        if ($sqlConn.State -ne [System.Data.ConnectionState]::Closed) { $sqlConn.Close() }
        $sqlConn.Dispose()
    }

    # 5. SharePoint HTTP Kerberos SPNs & Duplicate SPN Check
    if ($spWantsKerberos) {
        if (-not $domInfo.IsDomainJoined) {
            & $addCheck "SharePoint Kerberos" "Domain Requirement" "FAIL" "SharePoint Kerberos authentication requires Active Directory domain membership."
        } else {
            $rawWebHost = if ([string]::IsNullOrWhiteSpace($Config.SpWebHost)) { $domInfo.ComputerName } else { $Config.SpWebHost.Trim() }
            $webShort = ($rawWebHost -split '\.')[0]
            $webFqdn  = if ($rawWebHost -match '\.') { $rawWebHost } elseif ($domInfo.DomainFqdn) { "$webShort.$($domInfo.DomainFqdn)" } else { $webShort }
            $expectedHttpSpns = @("HTTP/$webShort", "HTTP/$webFqdn") | Select-Object -Unique

            $appShort = if ($Config.AppPoolAccount -match '^[^\\]+\\(.+)$') { $matches[1] } else { $Config.AppPoolAccount }
            $farmShort = if ($Config.FarmAccount -match '^[^\\]+\\(.+)$') { $matches[1] } else { $Config.FarmAccount }

            $httpReg = @()
            try {
                $sOut1 = & setspn.exe -L $appShort 2>&1
                $sOut2 = & setspn.exe -L $farmShort 2>&1
                foreach ($line in @($sOut1) + @($sOut2)) {
                    $t = ([string]$line).Trim()
                    if ($t -match '^HTTP/') { $httpReg += $t }
                }
            } catch {}

            $missingHttp = @()
            foreach ($exp in $expectedHttpSpns) {
                $foundMatch = $false
                foreach ($r in $httpReg) {
                    if ($r -ieq $exp) { $foundMatch = $true; break }
                }
                if (-not $foundMatch) { $missingHttp += $exp }
            }

            if ($missingHttp.Count -eq 0) {
                & $addCheck "SharePoint Kerberos" "HTTP SPNs" "PASS" ("Required HTTP SPNs ({0}) are registered." -f ($expectedHttpSpns -join ", "))
            } else {
                & $addCheck "SharePoint Kerberos" "HTTP SPNs" "FAIL" ("Missing HTTP SPNs: {0}. Click 'Prepare / Provision' to register them on '{1}'." -f ($missingHttp -join ", "), $Config.AppPoolAccount)
            }
        }
    } else {
        & $addCheck "SharePoint NTLM" "Protocol Selection" "PASS" "SharePoint Central Admin & Web Applications configured for NTLM authentication."
    }

    # Check duplicate SPNs in AD Forest when either SharePoint or SQL uses Kerberos
    if (($spWantsKerberos -or $sqlWantsKerberos) -and $domInfo.IsDomainJoined) {
        try {
            $dupOut = & setspn.exe -X 2>&1
            $dupText = ($dupOut | Out-String)
            if ($dupText -match 'found 0 group') {
                & $addCheck "Kerberos Forest" "Duplicate SPN Check (setspn -X)" "PASS" "No duplicate SPNs detected in Active Directory forest."
            } else {
                & $addCheck "Kerberos Forest" "Duplicate SPN Check (setspn -X)" "WARN" ("setspn -X output: {0}" -f $dupText.Trim())
            }
        } catch {}
    }

    return $results
}

function Invoke-SPProvisionAccountsAndSpns {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Config,
        [string]$StateDir = "",
        [scriptblock]$OnLog
    )

    $writeLog = {
        param([string]$Msg, [string]$Level = "INFO")
        if ($OnLog) {
            & $OnLog $Msg $Level
        } else {
            Write-Output $Msg
        }
    }

    & $writeLog "Starting preparation of Active Directory accounts, local policies, NTLM and Kerberos SPNs..." "INFO"

    # 1. Configure Local Registry for NTLM & Kerberos Loopback
    try {
        $lsaPath = "HKLM:\SYSTEM\CurrentControlSet\Control\Lsa"
        Set-ItemProperty -LiteralPath $lsaPath -Name "DisableLoopbackCheck" -Value 1 -Type DWord -Force -ErrorAction Stop
        $lanmanParams = "HKLM:\SYSTEM\CurrentControlSet\Services\LanmanServer\Parameters"
        if (Test-Path -LiteralPath $lanmanParams) {
            Set-ItemProperty -LiteralPath $lanmanParams -Name "DisableStrictNameChecking" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
        }
        & $writeLog "[OK] Configured DisableLoopbackCheck=1 and DisableStrictNameChecking=1." "PASS"
    } catch {
        & $writeLog ("[WARN] Could not update LoopbackCheck registry: {0}" -f $_.Exception.Message) "WARN"
    }

    $domInfo = Get-SPDomainDetectionInfo
    if (-not $domInfo.IsDomainJoined) {
        & $writeLog ("[WARN] Machine is not yet joined to a domain. Saved configuration for domain '{0}' (NetBIOS: '{1}'). In Mode 3, Step 1 ('install-adds-environment') will install AD DS, promote the server to a Domain Controller, and provision these accounts and SPNs automatically." -f $Config.DomainFqdn, $Config.DomainNetBios) "WARN"
        return $true
    }

    # 2. Ensure immediately-effective KDS Root Key & Automatic KdsSvc if DC or gMSA enabled
    if ($Config.UseSqlGmsa -or $domInfo.IsDomainController) {
        if ($domInfo.IsDomainController) {
            try {
                $kdsSvcObj = Get-Service -Name "KdsSvc" -ErrorAction SilentlyContinue
                if ($kdsSvcObj) {
                    $kdsDeps = New-Object 'System.Collections.Generic.List[string]'
                    foreach ($kd in @("RpcSs", "NTDS", "Netlogon", "DNS", "Kdc")) {
                        if (Get-Service -Name $kd -ErrorAction SilentlyContinue) { $kdsDeps.Add($kd) }
                    }
                    $kdsDepArg = ($kdsDeps -join "/")
                    if (-not [string]::IsNullOrWhiteSpace($kdsDepArg)) {
                        & sc.exe config KdsSvc start= auto depend= $kdsDepArg 2>&1 | Out-Null
                    } else {
                        & sc.exe config KdsSvc start= auto 2>&1 | Out-Null
                    }
                    & sc.exe failure KdsSvc reset= 86400 actions= restart/5000/restart/10000/restart/30000 2>&1 | Out-Null
                    if ($kdsSvcObj.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
                        Start-Service -Name "KdsSvc" -ErrorAction Stop
                    }
                    & $writeLog "[OK] Configured Microsoft Key Distribution Service (KdsSvc) to Automatic (depend=$kdsDepArg, auto-restart) and verified Running (KB4294429)." "PASS"
                }
            } catch {
                & $writeLog ("[WARN] Could not configure/start KdsSvc: {0}" -f $_.Exception.Message) "WARN"
            }
        }
        if (Get-Command Get-KdsRootKey -ErrorAction SilentlyContinue) {
            try {
                $existingKds = @(Get-KdsRootKey -ErrorAction SilentlyContinue | Where-Object { $null -ne $_ })
                $effectiveKds = @($existingKds | Where-Object { $_.PSObject.Properties['EffectiveTime'] -and $_.EffectiveTime -le (Get-Date) })
                if ($effectiveKds.Count -eq 0) {
                    $null = Add-KdsRootKey -EffectiveTime ((Get-Date).AddHours(-10)) -ErrorAction Stop
                    & $writeLog "[OK] Created immediately-effective KDS Root Key for Group Managed Service Accounts (gMSA)." "PASS"
                } else {
                    & $writeLog ("[OK] Active KDS Root Key already exists (effective since {0})." -f $effectiveKds[0].EffectiveTime) "PASS"
                }
            } catch {
                & $writeLog ("[WARN] KDS Root Key check/creation note: {0}" -f $_.Exception.Message) "WARN"
            }
        }
    }

    # 3. Provision Active Directory OU and Service Accounts
    $hasAdModule = $false
    try {
        if (Get-Module -ListAvailable -Name ActiveDirectory) {
            Import-Module ActiveDirectory -ErrorAction Stop
            $hasAdModule = $true
        }
    } catch {}

    $plainPwdRaw = [string]$Config.AccountPassword
    $secPass = $null
    if (-not [string]::IsNullOrEmpty($plainPwdRaw)) {
        $secPass = ConvertTo-SecureString $plainPwdRaw -AsPlainText -Force
    }
    $edCfg = if ($Config.PSObject.Properties['EditionCode'] -and -not [string]::IsNullOrWhiteSpace([string]$Config.EditionCode)) { ([string]$Config.EditionCode).Trim().ToUpperInvariant() } else { "" }
    $skipSqlAgentAcct = ($edCfg -in @("SPF2010", "SPF2013"))
    $stdAccounts = @(
        @{ Role = "SharePoint Setup Account";          Full = $Config.InstallAccount;   AllowDelegation = $true;  OuCategory = "SharePoint" }
        @{ Role = "SharePoint Farm Account";           Full = $Config.FarmAccount;      AllowDelegation = $true;  OuCategory = "SharePoint" }
        @{ Role = "SharePoint AppPool Account";        Full = $Config.AppPoolAccount;   AllowDelegation = $true;  OuCategory = "SharePoint" }
        @{ Role = "SharePoint Services Account";       Full = $Config.ServicesAccount;  AllowDelegation = $true;  OuCategory = "SharePoint" }
        @{ Role = "SharePoint Search Service Account"; Full = $Config.SearchAccount;    AllowDelegation = $true;  OuCategory = "SharePoint" }
        @{ Role = "SharePoint Search Crawler Account"; Full = $Config.CrawlAccount;     AllowDelegation = $false; OuCategory = "SharePoint" }
        @{ Role = "SQL Server Engine Account";         Full = $Config.SqlEngineAccount; AllowDelegation = $true;  OuCategory = "SQL"        }
    )
    if (-not $skipSqlAgentAcct -and -not [string]::IsNullOrWhiteSpace([string]$Config.SqlAgentAccount)) {
        $stdAccounts += @{ Role = "SQL Server Agent Account"; Full = $Config.SqlAgentAccount; AllowDelegation = $true; OuCategory = "SQL" }
    }

    if ($hasAdModule) {
        try {
            $adDom = Get-ADDomain -ErrorAction Stop
            $plainPwd = [string]$Config.AccountPassword
            $allowRelaxPolicy = ($Config.InstallMode -eq "3") -and $domInfo.IsDomainController -and ($Config.PSObject.Properties['RelaxLabPasswordPolicy'] -and [bool]$Config.RelaxLabPasswordPolicy)
            if ($allowRelaxPolicy -and ($plainPwd.Length -lt 8 -or $plainPwd -notmatch '[A-Z]' -or $plainPwd -notmatch '[a-z]' -or $plainPwd -notmatch '\d')) {
                try {
                    Set-ADDefaultDomainPasswordPolicy -Identity $adDom.DNSRoot -ComplexityEnabled:$false -MinPasswordLength 0 -PasswordHistoryCount 0 -MinPasswordAge ([TimeSpan]::Zero) -ErrorAction Stop
                    & $writeLog ("[OK] Relaxed Default Domain Password Policy on local Mode 3 DC '{0}' (explicit opt-in enabled)." -f $adDom.DNSRoot) "PASS"
                } catch {
                    & $writeLog ("[WARN] Could not relax Default Domain Password Policy: {0}" -f $_.Exception.Message) "WARN"
                }
            }
            $spOuRaw  = if ($Config.PSObject.Properties['SharePointAdOu']) { [string]$Config.SharePointAdOu } else { "" }
            $sqlOuRaw = if ($Config.PSObject.Properties['SqlAdOu'])        { [string]$Config.SqlAdOu }        else { "" }
            $spOuTargetDn  = Resolve-SPAdContainerDn -OuPath $spOuRaw  -DomainDn $adDom.DistinguishedName -DefaultRelative "OU=SharePoint,OU=ServiceAccounts"
            $sqlOuTargetDn = Resolve-SPAdContainerDn -OuPath $sqlOuRaw -DomainDn $adDom.DistinguishedName -DefaultRelative "OU=SQL,OU=ServiceAccounts"
            $ensuredOus = @{}

            # Build scoped gMSA host principals list (only this server + target SQL host, never broad Domain Computers)
            $gmsaPrincipals = New-Object System.Collections.Generic.List[string]
            $localCompPrincipal = "$($env:COMPUTERNAME)`$"
            $gmsaPrincipals.Add($localCompPrincipal)
            $sqlInstHost = if (-not [string]::IsNullOrWhiteSpace([string]$Config.SqlServerInstance)) { (([string]$Config.SqlServerInstance).Trim() -split '[\\,:]')[0] } else { "" }
            if (-not [string]::IsNullOrWhiteSpace($sqlInstHost) -and ($sqlInstHost -notin @(".", "localhost", "127.0.0.1", $env:COMPUTERNAME))) {
                $sqlHostShort = ($sqlInstHost -split '\.')[0]
                if (-not [string]::IsNullOrWhiteSpace($sqlHostShort)) {
                    $sqlHostPrincipal = "$sqlHostShort`$"
                    if (-not $gmsaPrincipals.Contains($sqlHostPrincipal)) { $gmsaPrincipals.Add($sqlHostPrincipal) }
                }
            }

            foreach ($entry in $stdAccounts) {
                $fullAcc = [string]$entry.Full
                if ([string]::IsNullOrWhiteSpace($fullAcc)) { continue }
                $shortAcc = if ($fullAcc -match '^[^\\]+\\(.+)$') { $matches[1] } else { $fullAcc }
                $desiredOuDn = if ($entry.OuCategory -eq "SQL") { $sqlOuTargetDn } else { $spOuTargetDn }
                try {
                    if ($shortAcc.EndsWith('$')) {
                        $gmsaBase = $shortAcc.TrimEnd('$')
                        $safeGmsaFilter = $gmsaBase.Replace("'", "''")
                        $existingGmsa = Get-ADServiceAccount -Filter "Name -eq '$safeGmsaFilter'" -ErrorAction SilentlyContinue
                        if (-not $existingGmsa) {
                            if (-not $ensuredOus.ContainsKey($desiredOuDn)) {
                                $ouLogsG = New-Object 'System.Collections.Generic.List[string]'
                                $ensuredOus[$desiredOuDn] = Ensure-SPAdOrganizationalUnitPath -TargetDn $desiredOuDn -DomainDn $adDom.DistinguishedName -LogOut $ouLogsG
                                foreach ($ol in $ouLogsG) { & $writeLog $ol $(if ($ol -match '^\[WARN\]') { "WARN" } else { "PASS" }) }
                            }
                            $actualOuDn = [string]$ensuredOus[$desiredOuDn]
                            $dnsHost = "$gmsaBase.$($adDom.DNSRoot)"
                            $null = New-ADServiceAccount -Name $gmsaBase -DNSHostName $dnsHost -PrincipalsAllowedToRetrieveManagedPassword $gmsaPrincipals.ToArray() -Enabled:$true -Path $actualOuDn -ErrorAction Stop
                            & $writeLog ("[OK] Created AD gMSA account: {0} ({1}, principals: {2})" -f $fullAcc, $actualOuDn, ($gmsaPrincipals -join ', ')) "PASS"
                        } else {
                            & $writeLog ("[OK] AD gMSA account already exists: {0} ({1})" -f $fullAcc, $existingGmsa.DistinguishedName) "PASS"
                        }
                        if ($Config.SqlAuthMode -match 'Kerberos' -or $Config.SpAuthMode -match 'Kerberos') {
                            try { Set-ADServiceAccount -Identity $gmsaBase -KerberosEncryptionType @('AES128','AES256') -ErrorAction SilentlyContinue } catch {}
                        }
                        if (Get-Command Install-ADServiceAccount -ErrorAction SilentlyContinue) {
                            try {
                                Install-ADServiceAccount -Identity $gmsaBase -ErrorAction Stop
                                $gmsaTestOk = if (Get-Command Test-ADServiceAccount -ErrorAction SilentlyContinue) { try { [bool](Test-ADServiceAccount -Identity $gmsaBase -ErrorAction SilentlyContinue) } catch { $false } } else { $true }
                                & $writeLog ("[OK] Installed AD gMSA '{0}' locally (Test-ADServiceAccount={1})." -f $fullAcc, $gmsaTestOk) "PASS"
                            } catch {
                                & $writeLog ("[WARN] Install-ADServiceAccount for '{0}': {1}" -f $fullAcc, $_.Exception.Message) "WARN"
                            }
                        }
                    } else {
                        $safeUserFilter = $shortAcc.Replace("'", "''")
                        $existingUsr = Get-ADUser -Filter "SamAccountName -eq '$safeUserFilter'" -ErrorAction SilentlyContinue
                        if (-not $existingUsr) {
                            if ($null -eq $secPass) {
                                & $writeLog ("[ERR] Cannot create AD user '{0}': AccountPassword is empty." -f $fullAcc) "FAIL"
                                continue
                            }
                            if (-not $ensuredOus.ContainsKey($desiredOuDn)) {
                                $ouLogsU = New-Object 'System.Collections.Generic.List[string]'
                                $ensuredOus[$desiredOuDn] = Ensure-SPAdOrganizationalUnitPath -TargetDn $desiredOuDn -DomainDn $adDom.DistinguishedName -LogOut $ouLogsU
                                foreach ($ol in $ouLogsU) { & $writeLog $ol $(if ($ol -match '^\[WARN\]') { "WARN" } else { "PASS" }) }
                            }
                            $actualOuDn = [string]$ensuredOus[$desiredOuDn]
                            $null = New-ADUser -Name $shortAcc -SamAccountName $shortAcc -UserPrincipalName ("$shortAcc@$($adDom.DNSRoot)") `
                                -Description $entry.Role -Path $actualOuDn -AccountPassword $secPass -Enabled:$true `
                                -PasswordNeverExpires:$true -CannotChangePassword:$true -ErrorAction Stop
                            & $writeLog ("[OK] Created AD User: {0} ({1})" -f $fullAcc, $actualOuDn) "PASS"
                        } else {
                            if ($domInfo.IsDomainController -and $null -ne $secPass) {
                                Set-ADAccountPassword -Identity $existingUsr.DistinguishedName -NewPassword $secPass -Reset -ErrorAction SilentlyContinue
                                Enable-ADAccount -Identity $existingUsr.DistinguishedName -ErrorAction SilentlyContinue
                                Set-ADUser -Identity $existingUsr.DistinguishedName -PasswordNeverExpires:$true -ErrorAction SilentlyContinue
                                & $writeLog ("[OK] Verified/Updated AD User: {0} ({1})" -f $fullAcc, $existingUsr.DistinguishedName) "PASS"
                            } else {
                                & $writeLog ("[OK] Existing AD User found: {0} ({1}) — kept in current OU." -f $fullAcc, $existingUsr.DistinguishedName) "PASS"
                            }
                        }

                        if ($entry.AllowDelegation -and ($Config.SpAuthMode -match 'Kerberos' -or $Config.SqlAuthMode -match 'Kerberos')) {
                            try {
                                $idForSet = if ($existingUsr) { $existingUsr.DistinguishedName } else { $shortAcc }
                                Set-ADUser -Identity $idForSet -TrustedForDelegation:$true -KerberosEncryptionType @('AES128','AES256') -ErrorAction SilentlyContinue
                            } catch {}
                        }
                    }
                } catch {
                    & $writeLog ("[ERR] Failed provisioning AD account '{0}' ({1}): {2}" -f $fullAcc, $entry.Role, $_.Exception.Message) "FAIL"
                }
            }
        } catch {
            & $writeLog ("[WARN] ActiveDirectory module provisioning warning: {0}" -f $_.Exception.Message) "WARN"
        }
    } else {
        & $writeLog "[INFO] ActiveDirectory PowerShell module not loaded locally; provisioning/verifying AD OUs and accounts via ADSI LDAP..." "INFO"
        try {
            $rootDse = New-Object System.DirectoryServices.DirectoryEntry("LDAP://RootDSE")
            $adDomDn = ""
            try {
                $adDomDn = [string]$rootDse.Properties["defaultNamingContext"].Value
            } finally {
                if ($rootDse) { try { $rootDse.Dispose() } catch {} }
            }
            if ([string]::IsNullOrWhiteSpace($adDomDn)) {
                throw "Could not resolve defaultNamingContext from LDAP://RootDSE."
            }
            $adDomFqdn = if (-not [string]::IsNullOrWhiteSpace([string]$domInfo.DomainFqdn)) {
                [string]$domInfo.DomainFqdn
            } else {
                ($adDomDn -replace '(?i)DC=', '' -replace ',', '.')
            }

            $spOuRaw  = if ($Config.PSObject.Properties['SharePointAdOu']) { [string]$Config.SharePointAdOu } else { "" }
            $sqlOuRaw = if ($Config.PSObject.Properties['SqlAdOu'])        { [string]$Config.SqlAdOu }        else { "" }
            $spOuTargetDn  = Resolve-SPAdContainerDn -OuPath $spOuRaw  -DomainDn $adDomDn -DefaultRelative "OU=SharePoint,OU=ServiceAccounts"
            $sqlOuTargetDn = Resolve-SPAdContainerDn -OuPath $sqlOuRaw -DomainDn $adDomDn -DefaultRelative "OU=SQL,OU=ServiceAccounts"
            $ensuredOus = @{}
            $wantsKerb = ($Config.SpAuthMode -match 'Kerberos' -or $Config.SqlAuthMode -match 'Kerberos')

            foreach ($entry in $stdAccounts) {
                $fullAcc = [string]$entry.Full
                if ([string]::IsNullOrWhiteSpace($fullAcc)) { continue }
                $shortAcc = if ($fullAcc -match '^[^\\]+\\(.+)$') { $matches[1] } else { $fullAcc }
                $desiredOuDn = if ($entry.OuCategory -eq "SQL") { $sqlOuTargetDn } else { $spOuTargetDn }
                $safeLdapSam = ConvertTo-SPLdapFilterValue -Value $shortAcc
                try {
                    $searchRoot = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$adDomDn")
                    $searcher = New-Object System.DirectoryServices.DirectorySearcher($searchRoot)
                    $searcher.SearchScope = [System.DirectoryServices.SearchScope]::Subtree
                    $null = $searcher.PropertiesToLoad.Add("distinguishedName")
                    $null = $searcher.PropertiesToLoad.Add("userAccountControl")
                    $null = $searcher.PropertiesToLoad.Add("msDS-SupportedEncryptionTypes")
                    $sr = $null
                    try {
                        if ($shortAcc.EndsWith('$')) {
                            $searcher.Filter = "(&(objectClass=msDS-GroupManagedServiceAccount)(sAMAccountName=$safeLdapSam))"
                            $sr = $searcher.FindOne()
                            if (-not $sr) {
                                $searcher.Filter = "(sAMAccountName=$safeLdapSam)"
                                $sr = $searcher.FindOne()
                            }
                        } else {
                            $searcher.Filter = "(&(objectCategory=person)(objectClass=user)(sAMAccountName=$safeLdapSam))"
                            $sr = $searcher.FindOne()
                        }
                    } finally {
                        $searcher.Dispose()
                        $searchRoot.Dispose()
                    }

                    if ($shortAcc.EndsWith('$')) {
                        if ($sr) {
                            $foundDn = if ($sr.Properties["distinguishedname"].Count -gt 0) { [string]$sr.Properties["distinguishedname"][0] } else { $sr.Path }
                            & $writeLog ("[OK] Existing AD gMSA found via ADSI: {0} ({1})" -f $fullAcc, $foundDn) "PASS"
                        } else {
                            & $writeLog ("[WARN] AD gMSA '{0}' not found in directory; creating new gMSA requires RSAT-AD-PowerShell or running on a Domain Controller." -f $fullAcc) "WARN"
                        }
                    } else {
                        if (-not $sr) {
                            if ([string]::IsNullOrEmpty($plainPwdRaw)) {
                                & $writeLog ("[ERR] Cannot create AD user '{0}': AccountPassword is empty." -f $fullAcc) "FAIL"
                                continue
                            }
                            if (-not $ensuredOus.ContainsKey($desiredOuDn)) {
                                $ouLogsU = New-Object 'System.Collections.Generic.List[string]'
                                $ensuredOus[$desiredOuDn] = Ensure-SPAdOrganizationalUnitPath -TargetDn $desiredOuDn -DomainDn $adDomDn -LogOut $ouLogsU
                                foreach ($ol in $ouLogsU) { & $writeLog $ol $(if ($ol -match '^\[WARN\]') { "WARN" } else { "PASS" }) }
                            }
                            $actualOuDn = [string]$ensuredOus[$desiredOuDn]
                            $ouDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$actualOuDn")
                            $uDe = $null
                            try {
                                $cnEsc = $shortAcc.Replace(',', '\,')
                                $uDe = $ouDe.Children.Add("CN=$cnEsc", "user")
                                $uDe.Properties["sAMAccountName"].Value = $shortAcc
                                $uDe.Properties["userPrincipalName"].Value = "$shortAcc@$adDomFqdn"
                                if (-not [string]::IsNullOrWhiteSpace([string]$entry.Role)) {
                                    $uDe.Properties["description"].Value = [string]$entry.Role
                                }
                                $uDe.CommitChanges()
                                $uDe.Invoke("SetPassword", @([string]$plainPwdRaw))
                                # 0x200 (NORMAL_ACCOUNT) | 0x10000 (DONT_EXPIRE_PASSWORD) = 0x10200
                                $uacVal = 0x10200
                                if ($entry.AllowDelegation -and $wantsKerb) {
                                    $uacVal = $uacVal -bor 0x80000 # TRUSTED_FOR_DELEGATION
                                    $uDe.Properties["msDS-SupportedEncryptionTypes"].Value = [int]24 # AES128 | AES256
                                }
                                $uDe.Properties["userAccountControl"].Value = [int]$uacVal
                                $uDe.CommitChanges()
                                & $writeLog ("[OK] Created AD User via ADSI: {0} ({1})" -f $fullAcc, $actualOuDn) "PASS"
                            } finally {
                                if ($uDe) { try { $uDe.Dispose() } catch {} }
                                if ($ouDe) { try { $ouDe.Dispose() } catch {} }
                            }
                        } else {
                            $foundDn = if ($sr.Properties["distinguishedname"].Count -gt 0) { [string]$sr.Properties["distinguishedname"][0] } else { $sr.Path }
                            & $writeLog ("[OK] Existing AD User found via ADSI: {0} ({1}) — kept in current OU." -f $fullAcc, $foundDn) "PASS"
                            if ($entry.AllowDelegation -and $wantsKerb) {
                                $exDe = $null
                                try {
                                    $exDe = New-Object System.DirectoryServices.DirectoryEntry($sr.Path)
                                    $curUac = if ($exDe.Properties["userAccountControl"].Count -gt 0) { [int]$exDe.Properties["userAccountControl"].Value } else { 0x10200 }
                                    $newUac = ($curUac -band (-bnot 0x2)) -bor 0x80000
                                    $curEnc = if ($exDe.Properties["msDS-SupportedEncryptionTypes"].Count -gt 0) { [int]$exDe.Properties["msDS-SupportedEncryptionTypes"].Value } else { 0 }
                                    $newEnc = $curEnc -bor 24
                                    if ($newUac -ne $curUac -or $newEnc -ne $curEnc) {
                                        $exDe.Properties["userAccountControl"].Value = [int]$newUac
                                        $exDe.Properties["msDS-SupportedEncryptionTypes"].Value = [int]$newEnc
                                        $exDe.CommitChanges()
                                    }
                                } catch {} finally {
                                    if ($exDe) { try { $exDe.Dispose() } catch {} }
                                }
                            }
                        }
                    }
                } catch {
                    & $writeLog ("[ERR] Failed provisioning AD account via ADSI '{0}' ({1}): {2}" -f $fullAcc, $entry.Role, $_.Exception.Message) "FAIL"
                }
            }
        } catch {
            & $writeLog ("[WARN] ADSI LDAP provisioning warning: {0}" -f $_.Exception.Message) "WARN"
        }
    }

    # 4. Least-privilege Local Administrators: in Mode 1 only sp-install (never sp-farm); in Mode 3 sp-install + sp-farm if local DC
    $localAdminTargets = if ($Config.InstallMode -eq "1") {
        @($Config.InstallAccount)
    } else {
        @($Config.InstallAccount, $Config.FarmAccount)
    }
    foreach ($admCand in $localAdminTargets) {
        if ([string]::IsNullOrWhiteSpace($admCand)) { continue }
        $addedViaAd = $false
        if ($hasAdModule -and $domInfo.IsDomainController) {
            try {
                $admShort = if ($admCand -match '^[^\\]+\\(.+)$') { $matches[1] } else { $admCand }
                $builtinAdmGrp = Get-ADGroup -Filter "SID -eq 'S-1-5-32-544'" -ErrorAction SilentlyContinue
                if ($builtinAdmGrp) {
                    Add-ADGroupMember -Identity $builtinAdmGrp -Members $admShort -ErrorAction Stop
                    $addedViaAd = $true
                    & $writeLog ("[OK] Added '{0}' to Builtin Administrators group via ActiveDirectory." -f $admCand) "PASS"
                }
            } catch {
                if ($_.Exception.Message -match '1378|already a member') {
                    $addedViaAd = $true
                    & $writeLog ("[OK] '{0}' is already a member of Builtin Administrators." -f $admCand) "PASS"
                }
            }
        }
        if (-not $addedViaAd) {
            $admGrp = $null
            try {
                $locAdmGrpName = try { ((New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value -split '\\')[-1] } catch { "Administrators" }
                $admGrp = [ADSI]"WinNT://$env:COMPUTERNAME/$locAdmGrpName,group"
                $adsiPath = "WinNT://" + ($admCand -replace '\\', '/')
                $admGrp.Add($adsiPath)
                & $writeLog ("[OK] Added '{0}' to Local Administrators group." -f $admCand) "PASS"
            } catch {
                if ($_.Exception.Message -match '1378|already a member') {
                    & $writeLog ("[OK] '{0}' is already a member of Local Administrators." -f $admCand) "PASS"
                } else {
                    & $writeLog ("[INFO] Local Administrators note for '{0}': {1}" -f $admCand, $_.Exception.Message) "INFO"
                }
            } finally {
                if ($admGrp) { try { $admGrp.Dispose() } catch {} }
            }
        }
    }

    # Ensure SharePoint service accounts are added to WSS_WPG / WSS_ADMIN_WPG if those groups already exist (sp-crawl excluded by design)
    foreach ($wpgGrp in @("WSS_WPG", "WSS_ADMIN_WPG")) {
        $targetWpgAccounts = if ($wpgGrp -eq "WSS_ADMIN_WPG") {
            @($Config.InstallAccount, $Config.FarmAccount)
        } else {
            @($Config.InstallAccount, $Config.FarmAccount, $Config.AppPoolAccount, $Config.ServicesAccount, $Config.SearchAccount)
        }
        foreach ($wAcc in $targetWpgAccounts) {
            if ([string]::IsNullOrWhiteSpace($wAcc)) { continue }
            if ($hasAdModule -and $domInfo.IsDomainController) {
                try {
                    $wShort = if ($wAcc -match '^[^\\]+\\(.+)$') { $matches[1] } else { $wAcc }
                    $safeWpg = $wpgGrp.Replace("'", "''")
                    $adWpg = Get-ADGroup -Filter "Name -eq '$safeWpg'" -ErrorAction SilentlyContinue
                    if ($adWpg) {
                        Add-ADGroupMember -Identity $adWpg -Members $wShort -ErrorAction SilentlyContinue
                    }
                } catch {}
            } else {
                try { & net.exe localgroup "$wpgGrp" "$wAcc" /add 2>&1 | Out-Null } catch {}
            }
        }
    }

    # 5. Register SQL & SharePoint Kerberos SPNs
    $sqlInst = [string]$Config.SqlServerInstance
    if ([string]::IsNullOrWhiteSpace($sqlInst)) { $sqlInst = "$($domInfo.ComputerName)\SHAREPOINT" }
    $sqlHostPart = ($sqlInst -split '\\')[0]
    if ($sqlHostPart -eq "." -or $sqlHostPart -eq "localhost") { $sqlHostPart = $domInfo.ComputerName }
    $sqlInstName = if ($sqlInst -match '\\(.+)$') { $matches[1] } else { "MSSQLSERVER" }
    $sqlFqdn = if ($domInfo.DomainFqdn -and $sqlHostPart -notmatch '\.') { "$sqlHostPart.$($domInfo.DomainFqdn)" } else { $sqlHostPart }

    if ($Config.SqlAuthMode -match 'Kerberos') {
        $sqlEngShort = if ($Config.SqlEngineAccount -match '^[^\\]+\\(.+)$') { $matches[1] } else { $Config.SqlEngineAccount }
        $sqlSpns = @(
            "MSSQLSvc/${sqlFqdn}:$($Config.SqlTcpPort)",
            "MSSQLSvc/${sqlHostPart}:$($Config.SqlTcpPort)"
        )
        if ($sqlInstName -ne "MSSQLSERVER") {
            $sqlSpns += "MSSQLSvc/${sqlFqdn}:${sqlInstName}"
            $sqlSpns += "MSSQLSvc/${sqlHostPart}:${sqlInstName}"
        }
        foreach ($spn in ($sqlSpns | Select-Object -Unique)) {
            try {
                $out = & setspn.exe -S $spn $sqlEngShort 2>&1
                if ($LASTEXITCODE -eq 0) {
                    & $writeLog ("[OK] Registered SQL SPN '{0}' -> '{1}'" -f $spn, $Config.SqlEngineAccount) "PASS"
                } elseif ($hasAdModule -and $sqlEngShort.EndsWith('$')) {
                    try {
                        Set-ADServiceAccount -Identity ($sqlEngShort.TrimEnd('$')) -ServicePrincipalNames @{ Add = $spn } -ErrorAction Stop
                        & $writeLog ("[OK] Registered SQL SPN '{0}' -> '{1}' (via Set-ADServiceAccount)" -f $spn, $Config.SqlEngineAccount) "PASS"
                    } catch {
                        & $writeLog ("[WARN] Failed to register SQL SPN '{0}' on gMSA '{1}': {2}" -f $spn, $Config.SqlEngineAccount, $_.Exception.Message) "WARN"
                    }
                } else {
                    & $writeLog ("[WARN] setspn -S '{0}' exited with code {1}: {2}" -f $spn, $LASTEXITCODE, (($out | Out-String).Trim())) "WARN"
                }
            } catch {
                & $writeLog ("[WARN] Failed to register SQL SPN '{0}': {1}" -f $spn, $_.Exception.Message) "WARN"
            }
        }
    }

    if ($Config.SpAuthMode -match 'Kerberos|Negotiate') {
        $rawWebHostP = if ([string]::IsNullOrWhiteSpace($Config.SpWebHost)) { $domInfo.ComputerName } else { $Config.SpWebHost.Trim() }
        $webShortP = ($rawWebHostP -split '\.')[0]
        $webFqdnP  = if ($rawWebHostP -match '\.') { $rawWebHostP } elseif ($domInfo.DomainFqdn) { "$webShortP.$($domInfo.DomainFqdn)" } else { $webShortP }
        $appShort = if ($Config.AppPoolAccount -match '^[^\\]+\\(.+)$') { $matches[1] } else { $Config.AppPoolAccount }
        foreach ($spn in (@("HTTP/$webShortP", "HTTP/$webFqdnP") | Select-Object -Unique)) {
            try {
                $out = & setspn.exe -S $spn $appShort 2>&1
                if ($LASTEXITCODE -eq 0) {
                    & $writeLog ("[OK] Registered SharePoint HTTP SPN '{0}' -> '{1}'" -f $spn, $Config.AppPoolAccount) "PASS"
                } else {
                    & $writeLog ("[WARN] setspn -S '{0}' exited with code {1}: {2}" -f $spn, $LASTEXITCODE, (($out | Out-String).Trim())) "WARN"
                }
            } catch {
                & $writeLog ("[WARN] Failed to register HTTP SPN '{0}': {1}" -f $spn, $_.Exception.Message) "WARN"
            }
        }
    }

    # 6. Configure Least-Privilege SQL Server Logins & Roles if SQL Instance is reachable
    $sqlConnStr = if (Get-Command New-SPSqlSafeConnectionString -ErrorAction SilentlyContinue) {
        New-SPSqlSafeConnectionString -ServerInstance $sqlInst -Database "master" -ConnectTimeout 4
    } else {
        $scb = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
        $scb["Data Source"] = $sqlInst
        $scb["Initial Catalog"] = "master"
        $scb["Integrated Security"] = $true
        $scb["Connect Timeout"] = 4
        $scb.ConnectionString
    }
    $sqlConn = New-Object System.Data.SqlClient.SqlConnection($sqlConnStr)
    try {
        $sqlConn.Open()
        # Least-privilege SQL across BOTH Mode 1 and Mode 3:
        # InstallAccount gets sysadmin ONLY on local Mode 3 SQL (dbcreator+securityadmin in Mode 1);
        # FarmAccount gets dbcreator+securityadmin only; AppPool/Services/Search get CONNECT SQL login only!
        $roleSpecs = @(
            @{ Account = $Config.InstallAccount;  GrantSetupRoles = $true;  GrantSysAdmin = ($Config.InstallMode -eq "3") },
            @{ Account = $Config.FarmAccount;     GrantSetupRoles = $true;  GrantSysAdmin = $false },
            @{ Account = $Config.AppPoolAccount;  GrantSetupRoles = $false; GrantSysAdmin = $false },
            @{ Account = $Config.ServicesAccount; GrantSetupRoles = $false; GrantSysAdmin = $false },
            @{ Account = $Config.SearchAccount;   GrantSetupRoles = $false; GrantSysAdmin = $false }
        )
        foreach ($spec in $roleSpecs) {
            $loginAcc = [string]$spec.Account
            if ([string]::IsNullOrWhiteSpace($loginAcc)) { continue }
            $escapedLiteral = $loginAcc.Replace("'", "''")
            $escapedIdent   = $loginAcc.Replace("]", "]]")
            $roleSql = ""
            if ($spec.GrantSetupRoles) {
                $roleSql += @"

IF ISNULL(IS_SRVROLEMEMBER('dbcreator', N'$escapedLiteral'), 0) <> 1
BEGIN
    BEGIN TRY ALTER SERVER ROLE [dbcreator] ADD MEMBER [$escapedIdent]; END TRY
    BEGIN CATCH EXEC sp_addsrvrolemember @loginame = N'$escapedLiteral', @rolename = N'dbcreator'; END CATCH
END
IF ISNULL(IS_SRVROLEMEMBER('securityadmin', N'$escapedLiteral'), 0) <> 1
BEGIN
    BEGIN TRY ALTER SERVER ROLE [securityadmin] ADD MEMBER [$escapedIdent]; END TRY
    BEGIN CATCH EXEC sp_addsrvrolemember @loginame = N'$escapedLiteral', @rolename = N'securityadmin'; END CATCH
END
"@
            }
            if ($spec.GrantSysAdmin) {
                $roleSql += @"

IF ISNULL(IS_SRVROLEMEMBER('sysadmin', N'$escapedLiteral'), 0) <> 1
BEGIN
    BEGIN TRY ALTER SERVER ROLE [sysadmin] ADD MEMBER [$escapedIdent]; END TRY
    BEGIN CATCH EXEC sp_addsrvrolemember @loginame = N'$escapedLiteral', @rolename = N'sysadmin'; END CATCH
END
"@
            }
            $sqlCmd = $sqlConn.CreateCommand()
            try {
                $sqlCmd.CommandText = @"
IF NOT EXISTS (SELECT 1 FROM sys.server_principals WHERE name = N'$escapedLiteral')
BEGIN
    CREATE LOGIN [$escapedIdent] FROM WINDOWS WITH DEFAULT_DATABASE=[master];
END$roleSql
"@
                $null = $sqlCmd.ExecuteNonQuery()
            } finally {
                $sqlCmd.Dispose()
            }
            $grantedDesc = if ($spec.GrantSysAdmin) { "sysadmin, dbcreator, securityadmin" } elseif ($spec.GrantSetupRoles) { "dbcreator, securityadmin" } else { "CONNECT SQL" }
            & $writeLog ("[OK] Configured SQL Server login ({0}) for '{1}'." -f $grantedDesc, $loginAcc) "PASS"
        }
        $sqlConn.Close()
    } catch {
        & $writeLog ("[INFO] SQL Server '{0}' is not yet active ({1}); SQL logins will be applied when SQL Server is installed/configured." -f $sqlInst, $_.Exception.Message) "INFO"
    } finally {
        if ($sqlConn.State -ne [System.Data.ConnectionState]::Closed) { $sqlConn.Close() }
        $sqlConn.Dispose()
    }

    if (-not [string]::IsNullOrWhiteSpace($StateDir)) {
        try {
            if (-not (Test-Path -LiteralPath $StateDir)) {
                $null = New-Item -ItemType Directory -Path $StateDir -Force -ErrorAction SilentlyContinue
            }
            $stateCfgFile = Join-Path $StateDir "sp_accounts_config.json"
            $null = Save-SPAccountsConfiguration -Config $Config -Path $stateCfgFile
            & $writeLog ("[OK] Saved Active Directory accounts configuration to '{0}'." -f $stateCfgFile) "PASS"
        } catch {
            & $writeLog ("[WARN] Could not save sp_accounts_config.json: {0}" -f $_.Exception.Message) "WARN"
        }
    }

    & $writeLog "Preparation completed." "PASS"
    return $true
}

function Show-SPAccountsKerberosDialog {
    [CmdletBinding()]
    param(
        [ValidateSet("1", "2", "3")]
        [string]$InstallMode = "3",
        [string]$ProjectRoot = "",
        [Alias("Lang", "Language")]
        [string]$UiLanguage = "",
        [string]$EditionCode = "",
        [System.Windows.Forms.Form]$OwnerForm = $null
    )

    if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
        $ProjectRoot = if ($PSScriptRoot) { Split-Path -Parent $PSScriptRoot } else { (Get-Location).Path }
    }

    $cfg = Get-SPAccountsConfiguration -RootPath $ProjectRoot -Mode $InstallMode
    $domInfo = Get-SPDomainDetectionInfo

    $stateDir = Split-Path -Parent (Get-SPAccountsConfigPath -RootPath $ProjectRoot)
    if ([string]::IsNullOrWhiteSpace($EditionCode)) {
        $edFileAcc = Join-Path $stateDir "selected_sp_edition.txt"
        if (Test-Path -LiteralPath $edFileAcc) {
            try { $EditionCode = (Get-Content -LiteralPath $edFileAcc -Raw -Encoding UTF8).Trim() } catch {}
        }
    }
    if ([string]::IsNullOrWhiteSpace($EditionCode)) { $EditionCode = "SPF2013" }
    $EditionCode = $EditionCode.Trim().ToUpperInvariant()
    if (Get-Command Resolve-SPUiLanguage -ErrorAction SilentlyContinue) {
        $UiLanguage = Resolve-SPUiLanguage -ExplicitLanguage $UiLanguage -StateDir $stateDir -DefaultCulture "en-US"
    } elseif ([string]::IsNullOrWhiteSpace($UiLanguage)) {
        $langFile = Join-Path $stateDir "install_language.txt"
        if (Test-Path -LiteralPath $langFile) {
            try { $UiLanguage = (Get-Content -LiteralPath $langFile -Raw -Encoding UTF8).Trim() } catch {}
        }
    }
    if ([string]::IsNullOrWhiteSpace($UiLanguage)) { $UiLanguage = "en-US" }
    $langStrings = if (Get-Command Get-SPLanguageStrings -ErrorAction SilentlyContinue) {
        Get-SPLanguageStrings -Culture $UiLanguage
    } else {
        $loTmp = if (Get-Command Get-SPLanguageObject -ErrorAction SilentlyContinue) { Get-SPLanguageObject -Culture $UiLanguage } else { $null }
        if ($loTmp -and $loTmp.PSObject.Properties["strings"]) { $loTmp.strings } else { $null }
    }
    $T = {
        param([string]$Key, [string]$Default)
        if ($langStrings -and $langStrings.PSObject.Properties[$Key] -and -not [string]::IsNullOrWhiteSpace([string]$langStrings.$Key)) {
            return [string]$langStrings.$Key
        }
        return $Default
    }

    $regularFont = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Regular)
    $boldFont    = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $subHdrFont  = New-Object System.Drawing.Font("Segoe UI", 8.5, [System.Drawing.FontStyle]::Bold)

    $form = New-Object System.Windows.Forms.Form
    $form.Text = (& $T "AccKerbTitle" "SharePoint & SQL Accounts, AD & NTLM/Kerberos Configuration")
    $form.Size = New-Object System.Drawing.Size(880, 742)
    $form.StartPosition = if ($OwnerForm) { [System.Windows.Forms.FormStartPosition]::CenterParent } else { [System.Windows.Forms.FormStartPosition]::CenterScreen }
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.Font = $regularFont

    $headerTitleFont = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
    $headerSubFont   = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $monoFont        = New-Object System.Drawing.Font("Consolas", 9)

    # --- HEADER BANNER ---
    $pnlHeader = New-Object System.Windows.Forms.Panel
    $pnlHeader.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlHeader.Height = 56
    $pnlHeader.BackColor = [System.Drawing.Color]::FromArgb(0, 82, 147)

    $lblHeaderTitle = New-Object System.Windows.Forms.Label
    $lblHeaderTitle.Text = (& $T "AccKerbBannerTitle" "Active Directory Accounts, SQL Service Logins & NTLM / Kerberos Verification")
    $lblHeaderTitle.Font = $headerTitleFont
    $lblHeaderTitle.ForeColor = [System.Drawing.Color]::White
    $lblHeaderTitle.Location = New-Object System.Drawing.Point(16, 6)
    $lblHeaderTitle.Size = New-Object System.Drawing.Size(830, 23)
    $pnlHeader.Controls.Add($lblHeaderTitle)

    $isStandaloneView = ($InstallMode -eq "2")

    $lblHeaderSub = New-Object System.Windows.Forms.Label
    $domBannerText = if ($isStandaloneView) {
        (& $T "AccKerbBannerStandalone" "Mode 2 (Stand-alone — informational read-only view): SharePoint uses built-in NT AUTHORITY\NetworkService and local SQL (no AD/Kerberos).")
    } elseif ($domInfo.IsDomainJoined) {
        $subFmt = (& $T "AccKerbBannerSubFmt" "Detected AD Environment: {0} | DC: {1}")
        $dcLabel = if ($domInfo.DomainController) { "$($domInfo.DomainController) | $($domInfo.CurrentUser)" } else { $domInfo.CurrentUser }
        ($subFmt -f "$($domInfo.DomainFqdn) ($($domInfo.DomainNetBios))", $dcLabel)
    } else {
        (& $T "LblCompleteNoDomain" "Domain Status: WORKGROUP (Not Joined). Mode 1 (Complete) is blocked. Mode 3 (Single-Server Farm) can install AD DS & promote the server.")
    }
    $lblHeaderSub.Text = $domBannerText
    $lblHeaderSub.Font = $headerSubFont
    $lblHeaderSub.ForeColor = if ($isStandaloneView) { [System.Drawing.Color]::FromArgb(255, 238, 185) } elseif ($domInfo.IsDomainJoined) { [System.Drawing.Color]::FromArgb(215, 238, 255) } else { [System.Drawing.Color]::FromArgb(255, 230, 160) }
    $lblHeaderSub.Location = New-Object System.Drawing.Point(16, 31)
    $lblHeaderSub.Size = New-Object System.Drawing.Size(835, 19)
    $pnlHeader.Controls.Add($lblHeaderSub)
    $form.Controls.Add($pnlHeader)

    # --- SECTION: ACTIVE DIRECTORY DOMAIN & OU CONTAINERS ---
    $grpDomain = New-Object System.Windows.Forms.GroupBox
    $grpDomain.Text = (& $T "AccKerbGrpDom" "Active Directory Domain & OU Containers")
    $grpDomain.Location = New-Object System.Drawing.Point(14, 62)
    $grpDomain.Size = New-Object System.Drawing.Size(840, 110)

    $lblDomFqdn = New-Object System.Windows.Forms.Label
    $lblDomFqdn.Text = (& $T "AccKerbLblDomFqdn" "AD Forest / DNS Domain:")
    $lblDomFqdn.Location = New-Object System.Drawing.Point(12, 24)
    $lblDomFqdn.Size = New-Object System.Drawing.Size(185, 20)
    $grpDomain.Controls.Add($lblDomFqdn)

    $txtDomFqdn = New-Object System.Windows.Forms.TextBox
    $txtDomFqdn.Text = $cfg.DomainFqdn
    $txtDomFqdn.ReadOnly = $domInfo.IsDomainJoined
    $txtDomFqdn.Location = New-Object System.Drawing.Point(200, 21)
    $txtDomFqdn.Size = New-Object System.Drawing.Size(205, 23)
    $grpDomain.Controls.Add($txtDomFqdn)

    $lblDomNetBios = New-Object System.Windows.Forms.Label
    $lblDomNetBios.Text = (& $T "AccKerbLblDomNetBios" "Domain NetBIOS:")
    $lblDomNetBios.Location = New-Object System.Drawing.Point(425, 24)
    $lblDomNetBios.Size = New-Object System.Drawing.Size(185, 20)
    $grpDomain.Controls.Add($lblDomNetBios)

    $txtDomNetBios = New-Object System.Windows.Forms.TextBox
    $txtDomNetBios.Text = $cfg.DomainNetBios
    $txtDomNetBios.ReadOnly = $domInfo.IsDomainJoined
    $txtDomNetBios.Location = New-Object System.Drawing.Point(615, 21)
    $txtDomNetBios.Size = New-Object System.Drawing.Size(210, 23)
    $grpDomain.Controls.Add($txtDomNetBios)

    $chkPromoteDc = New-Object System.Windows.Forms.CheckBox
    $chkPromoteDc.Text = (& $T "AccKerbChkLocalAd" "Install AD DS & Promote Server to Domain Controller if not in domain (Mode 3)")
    $chkPromoteDc.Checked = [bool]$cfg.PromoteToDcInMode3
    $chkPromoteDc.Enabled = (-not $domInfo.IsDomainJoined)
    $chkPromoteDc.Location = New-Object System.Drawing.Point(15, 51)
    $chkPromoteDc.Size = New-Object System.Drawing.Size(510, 22)
    $grpDomain.Controls.Add($chkPromoteDc)

    $lblSafePass = New-Object System.Windows.Forms.Label
    $lblSafePass.Text = (& $T "AccKerbLblSafeModePass" "DSRM SafeMode Password:")
    $lblSafePass.Location = New-Object System.Drawing.Point(530, 53)
    $lblSafePass.Size = New-Object System.Drawing.Size(160, 20)
    $grpDomain.Controls.Add($lblSafePass)

    $txtSafePass = New-Object System.Windows.Forms.TextBox
    $txtSafePass.Text = $cfg.SafeModePassword
    $txtSafePass.UseSystemPasswordChar = $true
    $txtSafePass.Location = New-Object System.Drawing.Point(695, 50)
    $txtSafePass.Size = New-Object System.Drawing.Size(130, 23)
    $grpDomain.Controls.Add($txtSafePass)

    $lblSpOu = New-Object System.Windows.Forms.Label
    $lblSpOu.Text = (& $T "AccKerbLblSpOu" "SharePoint AD OU:")
    $lblSpOu.Location = New-Object System.Drawing.Point(12, 82)
    $lblSpOu.Size = New-Object System.Drawing.Size(185, 20)
    $grpDomain.Controls.Add($lblSpOu)

    $txtSpOu = New-Object System.Windows.Forms.TextBox
    $txtSpOu.Text = [string]$cfg.SharePointAdOu
    $txtSpOu.Location = New-Object System.Drawing.Point(200, 79)
    $txtSpOu.Size = New-Object System.Drawing.Size(205, 23)
    $grpDomain.Controls.Add($txtSpOu)

    $lblSqlOu = New-Object System.Windows.Forms.Label
    $lblSqlOu.Text = (& $T "AccKerbLblSqlOu" "SQL Server AD OU:")
    $lblSqlOu.Location = New-Object System.Drawing.Point(425, 82)
    $lblSqlOu.Size = New-Object System.Drawing.Size(185, 20)
    $grpDomain.Controls.Add($lblSqlOu)

    $txtSqlOu = New-Object System.Windows.Forms.TextBox
    $txtSqlOu.Text = [string]$cfg.SqlAdOu
    $txtSqlOu.Location = New-Object System.Drawing.Point(615, 79)
    $txtSqlOu.Size = New-Object System.Drawing.Size(210, 23)
    $grpDomain.Controls.Add($txtSqlOu)
    $form.Controls.Add($grpDomain)

    # --- SECTION: SHAREPOINT & SQL SERVICE ACCOUNTS ---
    $grpAccounts = New-Object System.Windows.Forms.GroupBox
    $grpAccounts.Text = (& $T "AccKerbGrpAcc" "SharePoint & SQL Server Service Accounts")
    $grpAccounts.Location = New-Object System.Drawing.Point(14, 178)
    $grpAccounts.Size = New-Object System.Drawing.Size(840, 252)

    $lblSubSp = New-Object System.Windows.Forms.Label
    $lblSubSp.Text = (& $T "AccKerbSubSharePoint" "SharePoint Accounts")
    $lblSubSp.Font = $subHdrFont
    $lblSubSp.Tag = "KeepFont"
    $lblSubSp.ForeColor = [System.Drawing.Color]::FromArgb(0, 82, 147)
    $lblSubSp.Location = New-Object System.Drawing.Point(12, 20)
    $lblSubSp.Size = New-Object System.Drawing.Size(400, 18)
    $grpAccounts.Controls.Add($lblSubSp)

    $lblInstAcc = New-Object System.Windows.Forms.Label
    $lblInstAcc.Text = (& $T "AccKerbRoleInstall" "Setup Account (sp-install):")
    $lblInstAcc.Location = New-Object System.Drawing.Point(12, 43)
    $lblInstAcc.Size = New-Object System.Drawing.Size(185, 20)
    $grpAccounts.Controls.Add($lblInstAcc)

    $txtInstAcc = New-Object System.Windows.Forms.TextBox
    $txtInstAcc.Text = $cfg.InstallAccount
    $txtInstAcc.Location = New-Object System.Drawing.Point(200, 40)
    $txtInstAcc.Size = New-Object System.Drawing.Size(205, 23)
    $grpAccounts.Controls.Add($txtInstAcc)

    $lblFarmAcc = New-Object System.Windows.Forms.Label
    $lblFarmAcc.Text = (& $T "AccKerbRoleFarm" "Farm Account (sp-farm):")
    $lblFarmAcc.Location = New-Object System.Drawing.Point(425, 43)
    $lblFarmAcc.Size = New-Object System.Drawing.Size(185, 20)
    $grpAccounts.Controls.Add($lblFarmAcc)

    $txtFarmAcc = New-Object System.Windows.Forms.TextBox
    $txtFarmAcc.Text = $cfg.FarmAccount
    $txtFarmAcc.Location = New-Object System.Drawing.Point(615, 40)
    $txtFarmAcc.Size = New-Object System.Drawing.Size(210, 23)
    $grpAccounts.Controls.Add($txtFarmAcc)

    $lblAppAcc = New-Object System.Windows.Forms.Label
    $lblAppAcc.Text = (& $T "AccKerbRolePool" "Web AppPool (sp-apppool):")
    $lblAppAcc.Location = New-Object System.Drawing.Point(12, 71)
    $lblAppAcc.Size = New-Object System.Drawing.Size(185, 20)
    $grpAccounts.Controls.Add($lblAppAcc)

    $txtAppAcc = New-Object System.Windows.Forms.TextBox
    $txtAppAcc.Text = $cfg.AppPoolAccount
    $txtAppAcc.Location = New-Object System.Drawing.Point(200, 68)
    $txtAppAcc.Size = New-Object System.Drawing.Size(205, 23)
    $grpAccounts.Controls.Add($txtAppAcc)

    $lblSvcAcc = New-Object System.Windows.Forms.Label
    $lblSvcAcc.Text = (& $T "AccKerbRoleSvc" "Service Apps (sp-services):")
    $lblSvcAcc.Location = New-Object System.Drawing.Point(425, 71)
    $lblSvcAcc.Size = New-Object System.Drawing.Size(185, 20)
    $grpAccounts.Controls.Add($lblSvcAcc)

    $txtSvcAcc = New-Object System.Windows.Forms.TextBox
    $txtSvcAcc.Text = $cfg.ServicesAccount
    $txtSvcAcc.Location = New-Object System.Drawing.Point(615, 68)
    $txtSvcAcc.Size = New-Object System.Drawing.Size(210, 23)
    $grpAccounts.Controls.Add($txtSvcAcc)

    $lblSearchAcc = New-Object System.Windows.Forms.Label
    $lblSearchAcc.Text = (& $T "AccKerbRoleSearch" "Search Service (sp-search):")
    $lblSearchAcc.Location = New-Object System.Drawing.Point(12, 99)
    $lblSearchAcc.Size = New-Object System.Drawing.Size(185, 20)
    $grpAccounts.Controls.Add($lblSearchAcc)

    $txtSearchAcc = New-Object System.Windows.Forms.TextBox
    $txtSearchAcc.Text = $cfg.SearchAccount
    $txtSearchAcc.Location = New-Object System.Drawing.Point(200, 96)
    $txtSearchAcc.Size = New-Object System.Drawing.Size(205, 23)
    $grpAccounts.Controls.Add($txtSearchAcc)

    $lblCrawlAcc = New-Object System.Windows.Forms.Label
    $lblCrawlAcc.Text = (& $T "AccKerbRoleCrawl" "Search Crawler (sp-crawl):")
    $lblCrawlAcc.Location = New-Object System.Drawing.Point(425, 99)
    $lblCrawlAcc.Size = New-Object System.Drawing.Size(185, 20)
    $grpAccounts.Controls.Add($lblCrawlAcc)

    $txtCrawlAcc = New-Object System.Windows.Forms.TextBox
    $txtCrawlAcc.Text = $cfg.CrawlAccount
    $txtCrawlAcc.Location = New-Object System.Drawing.Point(615, 96)
    $txtCrawlAcc.Size = New-Object System.Drawing.Size(210, 23)
    $grpAccounts.Controls.Add($txtCrawlAcc)

    $lblSubSql = New-Object System.Windows.Forms.Label
    $lblSubSql.Text = (& $T "AccKerbSubSql" "SQL Server Accounts")
    $lblSubSql.Font = $subHdrFont
    $lblSubSql.Tag = "KeepFont"
    $lblSubSql.ForeColor = [System.Drawing.Color]::FromArgb(0, 82, 147)
    $lblSubSql.Location = New-Object System.Drawing.Point(12, 123)
    $lblSubSql.Size = New-Object System.Drawing.Size(400, 18)
    $grpAccounts.Controls.Add($lblSubSql)

    $lblSqlEng = New-Object System.Windows.Forms.Label
    $lblSqlEng.Text = (& $T "AccKerbRoleSqlEng" "SQL Engine (sql-engine):")
    $lblSqlEng.Location = New-Object System.Drawing.Point(12, 146)
    $lblSqlEng.Size = New-Object System.Drawing.Size(185, 20)
    $grpAccounts.Controls.Add($lblSqlEng)

    $txtSqlEng = New-Object System.Windows.Forms.TextBox
    $txtSqlEng.Text = $cfg.SqlEngineAccount
    $txtSqlEng.Location = New-Object System.Drawing.Point(200, 143)
    $txtSqlEng.Size = New-Object System.Drawing.Size(205, 23)
    $grpAccounts.Controls.Add($txtSqlEng)

    $lblSqlAgt = New-Object System.Windows.Forms.Label
    $lblSqlAgt.Text = (& $T "AccKerbRoleSqlAgt" "SQL Agent (sql-agent):")
    $lblSqlAgt.Location = New-Object System.Drawing.Point(425, 146)
    $lblSqlAgt.Size = New-Object System.Drawing.Size(185, 20)
    $grpAccounts.Controls.Add($lblSqlAgt)

    $txtSqlAgt = New-Object System.Windows.Forms.TextBox
    $txtSqlAgt.Text = $cfg.SqlAgentAccount
    $txtSqlAgt.Location = New-Object System.Drawing.Point(615, 143)
    $txtSqlAgt.Size = New-Object System.Drawing.Size(210, 23)
    $grpAccounts.Controls.Add($txtSqlAgt)

    $lblAccPass = New-Object System.Windows.Forms.Label
    $lblAccPass.Text = (& $T "AccKerbLblPassword" "Accounts Password:")
    $lblAccPass.Location = New-Object System.Drawing.Point(12, 175)
    $lblAccPass.Size = New-Object System.Drawing.Size(185, 20)
    $grpAccounts.Controls.Add($lblAccPass)

    $txtAccPass = New-Object System.Windows.Forms.TextBox
    $txtAccPass.Text = $cfg.AccountPassword
    $txtAccPass.UseSystemPasswordChar = $true
    $txtAccPass.Location = New-Object System.Drawing.Point(200, 172)
    $txtAccPass.Size = New-Object System.Drawing.Size(205, 23)
    $grpAccounts.Controls.Add($txtAccPass)

    $lblFarmPhrase = New-Object System.Windows.Forms.Label
    $lblFarmPhrase.Text = (& $T "AccKerbLblPassphrase" "Farm Passphrase:")
    $lblFarmPhrase.Location = New-Object System.Drawing.Point(425, 175)
    $lblFarmPhrase.Size = New-Object System.Drawing.Size(185, 20)
    $grpAccounts.Controls.Add($lblFarmPhrase)

    $txtFarmPhrase = New-Object System.Windows.Forms.TextBox
    $txtFarmPhrase.Text = $cfg.FarmPassphrase
    $txtFarmPhrase.UseSystemPasswordChar = $true
    $txtFarmPhrase.Location = New-Object System.Drawing.Point(615, 172)
    $txtFarmPhrase.Size = New-Object System.Drawing.Size(210, 23)
    $grpAccounts.Controls.Add($txtFarmPhrase)

    $ComputeNetBiosFromFqdn = {
        param([string]$Fqdn)
        $t = if ($Fqdn) { $Fqdn.Trim() } else { "" }
        if ([string]::IsNullOrWhiteSpace($t)) { return "" }
        $first = ($t.Split('.')[0] -replace '[^A-Za-z0-9\-]', '').ToUpperInvariant()
        if ($first.Length -gt 15) { $first = $first.Substring(0, 15) }
        return $first
    }

    $ApplyNetBiosPrefixToAccounts = {
        param([string]$NetBios)
        $nb = if ($NetBios) { $NetBios.Trim() } else { "" }
        if ([string]::IsNullOrWhiteSpace($nb)) { return }
        foreach ($tb in @($txtInstAcc, $txtFarmAcc, $txtAppAcc, $txtSvcAcc, $txtSearchAcc, $txtCrawlAcc, $txtSqlEng, $txtSqlAgt)) {
            $cur = $tb.Text.Trim()
            $short = if ($cur -match '^[^\\]+\\(.*)$') { $matches[1] } else { $cur }
            $newVal = "$nb\$short"
            if ($tb.Text -cne $newVal) {
                $tb.Text = $newVal
            }
        }
    }

    $script:SyncingDomainFields = $false
    $initDerivedNb = & $ComputeNetBiosFromFqdn $txtDomFqdn.Text
    $script:LastAutoNetBios = if ($txtDomNetBios.Text.Trim() -ieq $initDerivedNb) { $initDerivedNb } else { "__CUSTOM__" }

    $txtDomFqdn.add_TextChanged({
        if ($script:SyncingDomainFields) { return }
        $script:SyncingDomainFields = $true
        try {
            $derived = & $ComputeNetBiosFromFqdn $txtDomFqdn.Text
            $curNb = $txtDomNetBios.Text.Trim()
            if ([string]::IsNullOrWhiteSpace($curNb) -or $curNb -ieq $script:LastAutoNetBios) {
                $script:LastAutoNetBios = $derived
                if ($txtDomNetBios.Text -cne $derived) {
                    $txtDomNetBios.Text = $derived
                }
                & $ApplyNetBiosPrefixToAccounts $derived
            }
        } finally {
            $script:SyncingDomainFields = $false
        }
    })

    $txtDomNetBios.add_TextChanged({
        if ($script:SyncingDomainFields) { return }
        $script:SyncingDomainFields = $true
        try {
            $curNb = $txtDomNetBios.Text.Trim()
            $derived = & $ComputeNetBiosFromFqdn $txtDomFqdn.Text
            if ([string]::IsNullOrWhiteSpace($curNb) -or $curNb -ieq $derived) {
                $script:LastAutoNetBios = $derived
            } else {
                $script:LastAutoNetBios = "__CUSTOM__"
            }
            & $ApplyNetBiosPrefixToAccounts $curNb
        } finally {
            $script:SyncingDomainFields = $false
        }
    })

    $chkUseGmsa = New-Object System.Windows.Forms.CheckBox
    $chkUseGmsa.Text = (& $T "AccKerbChkGmsa" "Use Group Managed Service Accounts (gMSA: sql-engine$, sql-agent$) for SQL Server")
    $chkUseGmsa.Checked = [bool]$cfg.UseSqlGmsa
    $chkUseGmsa.Location = New-Object System.Drawing.Point(15, 200)
    $chkUseGmsa.Size = New-Object System.Drawing.Size(580, 22)
    $chkUseGmsa.add_CheckedChanged({
        if ($isStandaloneView -or $script:SyncingDomainFields) { return }
        $nb = $txtDomNetBios.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($nb)) {
            $nb = & $ComputeNetBiosFromFqdn $txtDomFqdn.Text
        }
        if ($chkUseGmsa.Checked) {
            $engShort = if ($txtSqlEng.Text.Trim() -match '^[^\\]+\\(.+)$') { $matches[1] } else { $txtSqlEng.Text.Trim() }
            $agtShort = if ($txtSqlAgt.Text.Trim() -match '^[^\\]+\\(.+)$') { $matches[1] } else { $txtSqlAgt.Text.Trim() }
            if ([string]::IsNullOrWhiteSpace($engShort)) { $engShort = "sql-engine" }
            if ([string]::IsNullOrWhiteSpace($agtShort)) { $agtShort = "sql-agent" }
            if (-not $engShort.EndsWith('$')) { $engShort += '$' }
            if (-not $agtShort.EndsWith('$')) { $agtShort += '$' }
            $txtSqlEng.Text = if ($nb) { "$nb\$engShort" } else { $engShort }
            $txtSqlAgt.Text = if ($nb) { "$nb\$agtShort" } else { $agtShort }
        } else {
            $txtSqlEng.Text = $txtSqlEng.Text.TrimEnd('$')
            $txtSqlAgt.Text = $txtSqlAgt.Text.TrimEnd('$')
        }
    })
    $grpAccounts.Controls.Add($chkUseGmsa)

    $chkShowSecrets = New-Object System.Windows.Forms.CheckBox
    $chkShowSecrets.Text = (& $T "AccKerbChkShowPass" "Show passwords")
    $chkShowSecrets.Location = New-Object System.Drawing.Point(615, 200)
    $chkShowSecrets.Size = New-Object System.Drawing.Size(210, 22)
    $chkShowSecrets.add_CheckedChanged({
        $hide = (-not $chkShowSecrets.Checked)
        $txtAccPass.UseSystemPasswordChar = $hide
        $txtFarmPhrase.UseSystemPasswordChar = $hide
        $txtSafePass.UseSystemPasswordChar = $hide
    })
    $grpAccounts.Controls.Add($chkShowSecrets)

    $chkRelaxPwdPolicy = New-Object System.Windows.Forms.CheckBox
    $chkRelaxPwdPolicy.Text = if ($UiLanguage -like "pl*") {
        (& $T "AccKerbChkRelaxPwd" "Tryb 3 (Lab DC): zezw$([char]0x00F3)l na z$([char]0x0142)agodzenie polityki hase$([char]0x0142) lokalnego kontrolera domeny dla kr$([char]0x00F3)tkich hase$([char]0x0142) testowych")
    } else {
        (& $T "AccKerbChkRelaxPwd" "Mode 3 (Lab DC): allow relaxing local DC password policy for short lab service passwords")
    }
    $chkRelaxPwdPolicy.Checked = ($InstallMode -eq "3") -and ($cfg.PSObject.Properties['RelaxLabPasswordPolicy'] -and [bool]$cfg.RelaxLabPasswordPolicy)
    $chkRelaxPwdPolicy.Enabled = ($InstallMode -eq "3") -and (-not $isStandaloneView)
    $chkRelaxPwdPolicy.Location = New-Object System.Drawing.Point(15, 224)
    $chkRelaxPwdPolicy.Size = New-Object System.Drawing.Size(810, 22)
    $grpAccounts.Controls.Add($chkRelaxPwdPolicy)
    $form.Controls.Add($grpAccounts)

    # --- SECTION: AUTHENTICATION PROTOCOL (NTLM vs KERBEROS) FOR SHAREPOINT & SQL ---
    $grpAuth = New-Object System.Windows.Forms.GroupBox
    $grpAuth.Text = (& $T "AccKerbGrpAuth" "Authentication Protocol (NTLM vs Kerberos) & SPNs")
    $grpAuth.Location = New-Object System.Drawing.Point(14, 436)
    $grpAuth.Size = New-Object System.Drawing.Size(840, 84)

    $lblSpAuth = New-Object System.Windows.Forms.Label
    $lblSpAuth.Text = (& $T "AccKerbLblSpAuth" "SharePoint Auth Mode:")
    $lblSpAuth.Location = New-Object System.Drawing.Point(12, 25)
    $lblSpAuth.Size = New-Object System.Drawing.Size(185, 20)
    $grpAuth.Controls.Add($lblSpAuth)

    $cmbSpAuth = New-Object System.Windows.Forms.ComboBox
    $cmbSpAuth.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $null = $cmbSpAuth.Items.Add("NTLM")
    $null = $cmbSpAuth.Items.Add("Kerberos (Negotiate)")
    $cmbSpAuth.SelectedIndex = if ($cfg.SpAuthMode -match 'Kerberos|Negotiate') { 1 } else { 0 }
    $cmbSpAuth.Location = New-Object System.Drawing.Point(200, 22)
    $cmbSpAuth.Size = New-Object System.Drawing.Size(205, 23)
    $grpAuth.Controls.Add($cmbSpAuth)

    $lblSqlAuth = New-Object System.Windows.Forms.Label
    $lblSqlAuth.Text = (& $T "AccKerbLblSqlAuth" "SQL Server Auth Mode:")
    $lblSqlAuth.Location = New-Object System.Drawing.Point(425, 25)
    $lblSqlAuth.Size = New-Object System.Drawing.Size(185, 20)
    $grpAuth.Controls.Add($lblSqlAuth)

    $cmbSqlAuth = New-Object System.Windows.Forms.ComboBox
    $cmbSqlAuth.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $null = $cmbSqlAuth.Items.Add("NTLM")
    $null = $cmbSqlAuth.Items.Add("Kerberos")
    $cmbSqlAuth.SelectedIndex = if ($cfg.SqlAuthMode -match 'Kerberos') { 1 } else { 0 }
    $cmbSqlAuth.Location = New-Object System.Drawing.Point(615, 22)
    $cmbSqlAuth.Size = New-Object System.Drawing.Size(210, 23)
    $grpAuth.Controls.Add($cmbSqlAuth)

    $lblSqlInst = New-Object System.Windows.Forms.Label
    $lblSqlInst.Text = (& $T "AccKerbLblSqlInst" "SQL Server Instance:")
    $lblSqlInst.Location = New-Object System.Drawing.Point(12, 55)
    $lblSqlInst.Size = New-Object System.Drawing.Size(185, 20)
    $grpAuth.Controls.Add($lblSqlInst)

    $txtSqlInst = New-Object System.Windows.Forms.TextBox
    $txtSqlInst.Text = $cfg.SqlServerInstance
    $txtSqlInst.Location = New-Object System.Drawing.Point(200, 52)
    $txtSqlInst.Size = New-Object System.Drawing.Size(205, 23)
    $grpAuth.Controls.Add($txtSqlInst)

    $lblWebHost = New-Object System.Windows.Forms.Label
    $lblWebHost.Text = (& $T "AccKerbLblWebHost" "SharePoint Host / FQDN:")
    $lblWebHost.Location = New-Object System.Drawing.Point(425, 55)
    $lblWebHost.Size = New-Object System.Drawing.Size(185, 20)
    $grpAuth.Controls.Add($lblWebHost)

    $txtWebHost = New-Object System.Windows.Forms.TextBox
    $txtWebHost.Text = $cfg.SpWebHost
    $txtWebHost.Location = New-Object System.Drawing.Point(615, 52)
    $txtWebHost.Size = New-Object System.Drawing.Size(210, 23)
    $grpAuth.Controls.Add($txtWebHost)
    $form.Controls.Add($grpAuth)

    # --- SECTION: VERIFICATION & PROVISIONING DIAGNOSTICS ---
    $grpVerify = New-Object System.Windows.Forms.GroupBox
    $grpVerify.Text = (& $T "AccKerbGrpVerify" "AD, Accounts, SQL Permissions, NTLM & Kerberos (SPN) Verification")
    $grpVerify.Location = New-Object System.Drawing.Point(14, 526)
    $grpVerify.Size = New-Object System.Drawing.Size(840, 122)

    $rtbVerify = New-Object System.Windows.Forms.RichTextBox
    $rtbVerify.Location = New-Object System.Drawing.Point(12, 20)
    $rtbVerify.Size = New-Object System.Drawing.Size(816, 94)
    $rtbVerify.ReadOnly = $true
    $rtbVerify.BackColor = [System.Drawing.Color]::FromArgb(20, 24, 32)
    $rtbVerify.ForeColor = [System.Drawing.Color]::FromArgb(220, 228, 240)
    $rtbVerify.Font = $monoFont
    $rtbVerify.Tag = "KeepFont"
    $grpVerify.Controls.Add($rtbVerify)
    $form.Controls.Add($grpVerify)

    # Bold GroupBox titles only; keep child inputs and labels regular (except tagged sub-headers & monospace log)
    foreach ($grpBox in @($grpDomain, $grpAccounts, $grpAuth, $grpVerify)) {
        $grpBox.Font = $boldFont
        foreach ($childCtrl in $grpBox.Controls) {
            if ($childCtrl.Tag -ne "KeepFont") {
                $childCtrl.Font = $regularFont
            }
        }
    }

    # In Mode 2 (Stand-alone), populate built-in/empty informational values and render all inputs grayed-out read-only (keeping hover tooltips active)
    if ($isStandaloneView) {
        $script:SyncingDomainFields = $true
        try {
            $isStandaloneSqlFull = ($EditionCode -notmatch '^SPF')
            $netSvcStandalone = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\NETWORK SERVICE" }
            $txtDomFqdn.Text    = if ($domInfo.IsDomainJoined) { [string]$domInfo.DomainFqdn } else { "" }
            $txtDomNetBios.Text = if ($domInfo.IsDomainJoined) { [string]$domInfo.DomainNetBios } else { "" }
            $chkPromoteDc.Checked = $false
            $txtSafePass.Text   = ""
            $txtSpOu.Text       = ""
            $txtSqlOu.Text      = ""
            $txtInstAcc.Text    = [string]$domInfo.CurrentUser
            $txtFarmAcc.Text    = $netSvcStandalone
            $txtAppAcc.Text     = $netSvcStandalone
            $txtSvcAcc.Text     = $netSvcStandalone
            $txtSearchAcc.Text  = $netSvcStandalone
            $txtCrawlAcc.Text   = $netSvcStandalone
            $txtSqlEng.Text     = $netSvcStandalone
            $txtSqlAgt.Text     = if ($isStandaloneSqlFull) { $netSvcStandalone } else { "" }
            $txtAccPass.Text    = ""
            $txtFarmPhrase.Text = ""
            $chkUseGmsa.Checked     = $false
            $chkShowSecrets.Checked = $false
            $cmbSpAuth.SelectedIndex  = 0
            $cmbSqlAuth.SelectedIndex = 0
            $txtSqlInst.Text    = "localhost\SHAREPOINT"
            $txtWebHost.Text    = [string]$domInfo.ComputerName

            $roBg = [System.Drawing.Color]::FromArgb(241, 245, 249)
            $roFg = [System.Drawing.Color]::FromArgb(100, 116, 139)
            foreach ($tbRo in @($txtDomFqdn, $txtDomNetBios, $txtSafePass, $txtSpOu, $txtSqlOu, $txtInstAcc, $txtFarmAcc, $txtAppAcc, $txtSvcAcc, $txtSearchAcc, $txtCrawlAcc, $txtSqlEng, $txtSqlAgt, $txtAccPass, $txtFarmPhrase, $txtSqlInst, $txtWebHost)) {
                $tbRo.ReadOnly  = $true
                $tbRo.BackColor = $roBg
                $tbRo.ForeColor = $roFg
                $tbRo.TabStop   = $false
            }
            foreach ($cbDis in @($chkPromoteDc, $chkUseGmsa, $chkShowSecrets, $chkRelaxPwdPolicy, $cmbSpAuth, $cmbSqlAuth)) {
                $cbDis.Enabled = $false
            }
        } finally {
            $script:SyncingDomainFields = $false
        }
    }

    # Rich hover tooltips for every fillable/selectable field and paired label
    $accTip = $null
    if (Get-Command New-SPFieldToolTip -ErrorAction SilentlyContinue) {
        $accTip = New-SPFieldToolTip
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtDomFqdn, $lblDomFqdn)     -Key "AdDomainFqdn"        -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtDomNetBios, $lblDomNetBios) -Key "AdDomainNetBios"   -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($chkPromoteDc)                -Key "AdPromoteDc"         -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtSafePass, $lblSafePass)   -Key "AdDsrmPassword"      -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtSpOu, $lblSpOu)           -Key "SharePointAdOu"      -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtSqlOu, $lblSqlOu)         -Key "SqlAdOu"             -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtInstAcc, $lblInstAcc)     -Key "AccInstall"          -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtFarmAcc, $lblFarmAcc)     -Key "FarmAccount"         -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtAppAcc, $lblAppAcc)       -Key "AccAppPool"          -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtSvcAcc, $lblSvcAcc)       -Key "AccServices"         -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtSearchAcc, $lblSearchAcc) -Key "AccSearch"           -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtCrawlAcc, $lblCrawlAcc)   -Key "AccCrawl"            -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtSqlEng, $lblSqlEng)       -Key "AccSqlEngine"        -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtSqlAgt, $lblSqlAgt)       -Key "AccSqlAgent"         -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtAccPass, $lblAccPass)     -Key "AccountsPassword"    -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtFarmPhrase, $lblFarmPhrase) -Key "FarmPassphrase"    -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($chkUseGmsa)                  -Key "UseSqlGmsa"          -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($chkShowSecrets)              -Key "ShowPasswords"       -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($chkRelaxPwdPolicy)           -Key "AccKerbChkRelaxPwd"  -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($cmbSpAuth, $lblSpAuth)       -Key "SpAuthMode"          -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($cmbSqlAuth, $lblSqlAuth)     -Key "SqlAuthMode"         -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtSqlInst, $lblSqlInst)     -Key "SqlSpnInstance"      -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($txtWebHost, $lblWebHost)     -Key "SpWebHostSpn"        -Language $UiLanguage
    }

    $BuildCurrentConfig = {
        $spAuthStr = if ($cmbSpAuth.SelectedIndex -eq 1) { "Kerberos" } else { "NTLM" }
        $sqlAuthStr = if ($cmbSqlAuth.SelectedIndex -eq 1) { "Kerberos" } else { "NTLM" }
        $preservedPort = if ($cfg.PSObject.Properties['SqlTcpPort'] -and [int]$cfg.SqlTcpPort -ge 1 -and [int]$cfg.SqlTcpPort -le 65535) { [int]$cfg.SqlTcpPort } else { 1433 }
        return [PSCustomObject]@{
            InstallMode            = $InstallMode
            EditionCode            = $EditionCode
            IsDomainJoined         = $domInfo.IsDomainJoined
            IsDomainController     = $domInfo.IsDomainController
            DomainFqdn             = $txtDomFqdn.Text.Trim()
            DomainNetBios          = $txtDomNetBios.Text.Trim()
            DomainController       = $domInfo.DomainController
            SharePointAdOu         = $txtSpOu.Text.Trim()
            SqlAdOu                = $txtSqlOu.Text.Trim()
            PromoteToDcInMode3     = [bool]$chkPromoteDc.Checked
            RelaxLabPasswordPolicy = ($InstallMode -eq "3") -and [bool]$chkRelaxPwdPolicy.Checked
            InstallAccount         = $txtInstAcc.Text.Trim()
            FarmAccount            = $txtFarmAcc.Text.Trim()
            AppPoolAccount         = $txtAppAcc.Text.Trim()
            ServicesAccount        = $txtSvcAcc.Text.Trim()
            SearchAccount          = $txtSearchAcc.Text.Trim()
            CrawlAccount           = $txtCrawlAcc.Text.Trim()
            SqlEngineAccount       = $txtSqlEng.Text.Trim()
            SqlAgentAccount        = $txtSqlAgt.Text.Trim()
            UseSqlGmsa             = [bool]$chkUseGmsa.Checked
            AccountPassword        = $txtAccPass.Text
            SafeModePassword       = $txtSafePass.Text
            FarmPassphrase         = $txtFarmPhrase.Text
            SpAuthMode             = $spAuthStr
            SqlAuthMode            = $sqlAuthStr
            SqlServerInstance      = $txtSqlInst.Text.Trim()
            SqlTcpPort             = $preservedPort
            SpWebHost              = $txtWebHost.Text.Trim()
            LastVerifiedUtc        = (Get-Date).ToUniversalTime().ToString("o")
            LastVerifiedPassed     = $script:LastVerificationPassed
        }
    }

    $AppendRtbLine = {
        param([string]$Text, [System.Drawing.Color]$Color)
        $rtbVerify.SelectionStart = $rtbVerify.TextLength
        $rtbVerify.SelectionLength = 0
        $rtbVerify.SelectionColor = $Color
        $rtbVerify.AppendText($Text + [Environment]::NewLine)
        $rtbVerify.ScrollToCaret()
    }

    $script:LastVerificationPassed = [bool]$cfg.LastVerifiedPassed
    $RunVerificationAction = {
        $rtbVerify.Clear()
        $curCfg = & $BuildCurrentConfig
        & $AppendRtbLine ("=== NTLM & Kerberos Verification ({0} | SharePoint: {1} | SQL: {2}) ===" -f (Get-Date -Format "HH:mm:ss"), $curCfg.SpAuthMode, $curCfg.SqlAuthMode) ([System.Drawing.Color]::FromArgb(130, 200, 255))
        $checks = Invoke-SPAccountsAndAuthVerification -Config $curCfg
        $failCount = 0
        $warnCount = 0
        foreach ($c in $checks) {
            $clr = switch ($c.Status) {
                "PASS" { [System.Drawing.Color]::FromArgb(110, 235, 140) }
                "WARN" { $warnCount++; [System.Drawing.Color]::FromArgb(255, 210, 100) }
                "FAIL" { $failCount++; [System.Drawing.Color]::FromArgb(255, 110, 110) }
                default { [System.Drawing.Color]::FromArgb(190, 205, 225) }
            }
            & $AppendRtbLine ("[{0}] [{1}] {2}: {3}" -f $c.Status, $c.Category, $c.Item, $c.Detail) $clr
        }
        $script:LastVerificationPassed = ($failCount -eq 0)
        $sumClr = if ($failCount -eq 0) { [System.Drawing.Color]::FromArgb(110, 235, 140) } else { [System.Drawing.Color]::FromArgb(255, 110, 110) }
        & $AppendRtbLine ("=== Summary: {0} failed, {1} warnings ===" -f $failCount, $warnCount) $sumClr
    }

    # --- FOOTER ACTION BUTTONS ---
    $btnVerify = New-Object System.Windows.Forms.Button
    $btnVerify.Text = (& $T "AccKerbBtnVerify" "Verify All (NTLM & Kerberos)")
    $btnVerify.Font = $boldFont
    $btnVerify.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 255)
    $btnVerify.Location = New-Object System.Drawing.Point(14, 656)
    $btnVerify.Size = New-Object System.Drawing.Size(225, 36)
    $btnVerify.add_Click($RunVerificationAction)
    $form.Controls.Add($btnVerify)

    $btnProvision = New-Object System.Windows.Forms.Button
    $btnProvision.Text = (& $T "AccKerbBtnProvision" "Prepare / Provision AD, SPNs & SQL")
    $btnProvision.Font = $boldFont
    $btnProvision.BackColor = [System.Drawing.Color]::FromArgb(225, 248, 230)
    $btnProvision.Location = New-Object System.Drawing.Point(248, 656)
    $btnProvision.Size = New-Object System.Drawing.Size(265, 36)
    $btnProvision.add_Click({
        $btnVerify.Enabled    = $false
        $btnProvision.Enabled = $false
        $btnSave.Enabled      = $false
        $form.UseWaitCursor   = $true
        try {
            $rtbVerify.Clear()
            $curCfg = & $BuildCurrentConfig
            $null = Save-SPAccountsConfiguration -RootPath $ProjectRoot -ConfigObject $curCfg
            $logCb = {
                param([string]$Msg, [string]$Level)
                $clr = switch ($Level) {
                    "PASS" { [System.Drawing.Color]::FromArgb(110, 235, 140) }
                    "WARN" { [System.Drawing.Color]::FromArgb(255, 210, 100) }
                    "FAIL" { [System.Drawing.Color]::FromArgb(255, 110, 110) }
                    default { [System.Drawing.Color]::FromArgb(190, 215, 245) }
                }
                & $AppendRtbLine $Msg $clr
                [System.Windows.Forms.Application]::DoEvents()
            }
            $null = Invoke-SPProvisionAccountsAndSpns -Config $curCfg -StateDir $stateDir -OnLog $logCb
            & $AppendRtbLine "" ([System.Drawing.Color]::White)
            $checks = Invoke-SPAccountsAndAuthVerification -Config $curCfg
            $failCount = 0
            foreach ($c in $checks) {
                if ($c.Status -eq "FAIL") { $failCount++ }
                $clr = switch ($c.Status) {
                    "PASS" { [System.Drawing.Color]::FromArgb(110, 235, 140) }
                    "WARN" { [System.Drawing.Color]::FromArgb(255, 210, 100) }
                    "FAIL" { [System.Drawing.Color]::FromArgb(255, 110, 110) }
                    default { [System.Drawing.Color]::FromArgb(190, 205, 225) }
                }
                & $AppendRtbLine ("[{0}] [{1}] {2}: {3}" -f $c.Status, $c.Category, $c.Item, $c.Detail) $clr
            }
            $script:LastVerificationPassed = ($failCount -eq 0)
        } finally {
            $form.UseWaitCursor   = $false
            $btnVerify.Enabled    = $true
            $btnProvision.Enabled = (-not $isStandaloneView)
            $btnSave.Enabled      = (-not $isStandaloneView)
        }
    })
    $form.Controls.Add($btnProvision)

    $script:SavedConfigResult = $null
    $btnSave = New-Object System.Windows.Forms.Button
    $btnSave.Text = (& $T "AccKerbBtnSave" "Save & Apply")
    $btnSave.Font = $boldFont
    $btnSave.Location = New-Object System.Drawing.Point(525, 656)
    $btnSave.Size = New-Object System.Drawing.Size(205, 36)
    $btnSave.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $btnSave.add_Click({
        $curCfg = & $BuildCurrentConfig
        $null = Save-SPAccountsConfiguration -RootPath $ProjectRoot -ConfigObject $curCfg
        $script:SavedConfigResult = $curCfg
    })
    $form.Controls.Add($btnSave)

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text = (& $T "AccKerbBtnCancel" "Close")
    $btnClose.Location = New-Object System.Drawing.Point(740, 656)
    $btnClose.Size = New-Object System.Drawing.Size(114, 36)
    $btnClose.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $form.Controls.Add($btnClose)

    if ($isStandaloneView) {
        $btnProvision.Enabled   = $false
        $btnProvision.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
        $btnSave.Enabled        = $false
        $btnSave.BackColor      = [System.Drawing.Color]::FromArgb(241, 245, 249)
    }

    if ($accTip -and (Get-Command Set-SPFieldToolTip -ErrorAction SilentlyContinue)) {
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($btnVerify)    -Key "AccKerbBtnVerify"    -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($btnProvision) -Key "AccKerbBtnProvision" -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($btnSave)      -Key "AccKerbBtnSave"      -Language $UiLanguage
        Set-SPFieldToolTip -ToolTip $accTip -Controls @($btnClose)     -Key "AccKerbBtnCancel"    -Language $UiLanguage
        if (Get-Command Enable-SPDisabledControlToolTips -ErrorAction SilentlyContinue) {
            $null = Enable-SPDisabledControlToolTips -RootControl $form -SourceToolTip $accTip
        }
    }

    $form.add_Load({
        try {
            $scr = if ($OwnerForm) { [System.Windows.Forms.Screen]::FromControl($OwnerForm) } else { [System.Windows.Forms.Screen]::PrimaryScreen }
            $wa = $scr.WorkingArea
            if ($form.Height -gt $wa.Height) {
                $shrink = [Math]::Min($form.Height - $wa.Height + 6, 48)
                $grpVerify.Height = [Math]::Max(74, $grpVerify.Height - $shrink)
                $rtbVerify.Height = [Math]::Max(46, $rtbVerify.Height - $shrink)
                foreach ($fb in @($btnVerify, $btnProvision, $btnSave, $btnClose)) {
                    $fb.Top = $grpVerify.Bottom + 8
                }
                $form.Height = [Math]::Min($wa.Height, $form.Height - $shrink)
            }
            $newX = [Math]::Max($wa.Left, [Math]::Min($form.Left, $wa.Right - $form.Width))
            $newY = [Math]::Max($wa.Top,  [Math]::Min($form.Top,  $wa.Bottom - $form.Height))
            $form.Location = New-Object System.Drawing.Point($newX, $newY)
        } catch {}
    })

    $form.add_Shown({
        & $RunVerificationAction
    })

    $dlgRes = [System.Windows.Forms.DialogResult]::Cancel
    try {
        $dlgRes = if ($OwnerForm) { $form.ShowDialog($OwnerForm) } else { $form.ShowDialog() }
    } finally {
        $form.Dispose()
        if ($accTip)          { $accTip.Dispose() }
        if ($regularFont)     { $regularFont.Dispose() }
        if ($boldFont)        { $boldFont.Dispose() }
        if ($subHdrFont)      { $subHdrFont.Dispose() }
        if ($headerTitleFont) { $headerTitleFont.Dispose() }
        if ($headerSubFont)   { $headerSubFont.Dispose() }
        if ($monoFont)        { $monoFont.Dispose() }
    }
    if ($dlgRes -eq [System.Windows.Forms.DialogResult]::OK -and $script:SavedConfigResult) {
        return $script:SavedConfigResult
    }
    return $null
}

if ($MyInvocation.InvocationName -ne '.' -and -not $ReturnResultOnly) {
    $null = Show-SPAccountsKerberosDialog -InstallMode $InstallMode -ProjectRoot $ProjectRoot -UiLanguage $UiLanguage
}
