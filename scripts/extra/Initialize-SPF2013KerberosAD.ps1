<#
.SYNOPSIS
    Creates Active Directory OUs, service accounts, AES128/256 encryption, Kerberos SPNs,
    optional SQL gMSA accounts, and optional Constrained Delegation for a 2-server
    SharePoint Foundation 2013 (WFE + Dedicated Search) farm.

.DESCRIPTION
    Idempotently provisions all Active Directory prerequisites required for a Kerberos-enabled
    SharePoint Foundation 2013 farm with a dedicated Search server and remote SQL Server:
      1. Nested Organizational Units (SharePoint OU and optional SQL OU).
      2. Six dedicated SharePoint service accounts:
           - Setup / Install account        (default: sp-install)
           - Farm / Timer / CA account      (default: sp-farm — intentionally NO HTTP SPN so CA :8080 stays NTLM!)
           - Web Application Pool account   (default: sp-apppool — receives HTTP/<WFE> and HTTP/<WFE>.<domain> SPNs)
           - Service Applications account   (default: sp-services)
           - Search Service account         (default: sp-search — OSearch15 & SPSearchHostController)
           - Search Crawler account         (default: sp-crawl — AccountNotDelegated=$true, Full Read only)
      3. Optional SQL Server account:
           - Group Managed Service Account (gMSA, -UseSqlGmsa) with KDS Root Key verification, OR
           - Standard domain service account (-SqlEngineAccount)
           - Registers MSSQLSvc/<SqlHost>:<Port> and MSSQLSvc/<SqlFqdn>:<Port> SPNs.
      4. Kerberos hardening:
           - msDS-SupportedEncryptionTypes = 24 (AES128 | AES256) on all accounts.
           - PasswordNeverExpires = $true and CannotChangePassword = $true.
           - Optional Kerberos Constrained Delegation (-ConfigureConstrainedDelegation) scoped strictly
             to target SQL/HTTP SPNs (never broad Unconstrained Delegation).
      5. Global duplicate SPN audit via setspn.exe -X (verifies 0 duplicate groups).

    Works natively with the RSAT ActiveDirectory module AND automatically falls back to
    ADSI LDAP (System.DirectoryServices) when RSAT-AD-PowerShell is not installed.

.PARAMETER SharePointOu
    Relative OU path (without DC=... suffix) or full DN for SharePoint service accounts.
    Default: "OU=SP2013,OU=SharePoint,OU=ServiceAccounts".

.PARAMETER SqlOu
    Relative OU path or full DN for SQL Server service accounts (used when provisioning SQL accounts).
    Default: "OU=SQL,OU=SharePoint,OU=ServiceAccounts".

.PARAMETER AccountPrefix
    Prefix applied to default SharePoint account names (e.g., "sp-" or "sp13-"). Default: "sp-".

.PARAMETER InstallAccount
    Optional override for the SharePoint setup/install account name.

.PARAMETER FarmAccount
    Optional override for the SharePoint farm / Central Administration account name.

.PARAMETER AppPoolAccount
    Optional override for the SharePoint Web Application Pool (Kerberos HTTP SPN) account name.

.PARAMETER ServicesAccount
    Optional override for the SharePoint Service Applications pool account name.

.PARAMETER SearchAccount
    Optional override for the SharePoint Search service (OSearch15) account name.

.PARAMETER CrawlAccount
    Optional override for the SharePoint Default Content Access (crawler) account name.

.PARAMETER Password
    [SecureString] password for newly created standard AD user accounts.
    If omitted during live execution, prompts interactively with Read-Host -AsSecureString.

.PARAMETER WfeHostNames
    One or more WFE server hostnames (short or FQDN) hosting SharePoint Web Applications on port 80/443.
    SPNs HTTP/<short> and HTTP/<fqdn> are registered on the AppPool account.

.PARAMETER AdditionalWebHosts
    Optional additional host-header DNS names (e.g., "intranet", "portal.contoso.local")
    for which HTTP SPNs will also be registered on the AppPool account.

.PARAMETER SearchHostNames
    Optional dedicated Search server hostnames (recorded in summary and firewall checklist).

.PARAMETER SqlServerHost
    Optional SQL Server hostname (short or FQDN) for MSSQLSvc SPN registration and gMSA authorization.

.PARAMETER SqlPort
    TCP port of the SQL Server instance. Default: 1433.

.PARAMETER SqlInstanceName
    Optional SQL Server named instance (leave empty for the default MSSQLSERVER instance).

.PARAMETER UseSqlGmsa
    Creates (or updates) a Group Managed Service Account (gMSA) for SQL Server instead of a standard user.
    Requires the ActiveDirectory module and a valid KDS Root Key (created automatically on a DC if missing).

.PARAMETER SqlEngineAccount
    SQL Server Engine service account name (without trailing '$' for gMSA).
    If provided (or when -UseSqlGmsa is set), the script creates/verifies the account and registers MSSQLSvc SPNs.

.PARAMETER SqlAgentAccount
    Optional SQL Server Agent service account name (leave empty if not needed for SPF2013).

.PARAMETER ConfigureConstrainedDelegation
    Configures Kerberos Constrained Delegation (msDS-AllowedToDelegateTo) on the AppPool and Services accounts
    strictly toward the registered SQL MSSQLSvc SPNs (required only for double-hop scenarios like BDC/external SQL).

.PARAMETER UseProtocolTransition
    When combined with -ConfigureConstrainedDelegation, enables Protocol Transition (S4U2Self / TrustedToAuthForDelegation)
    for claims-to-Windows token delegation scenarios.

.PARAMETER ResetExistingPasswords
    If specified, resets passwords on already-existing SharePoint user accounts to -Password.
    By default existing accounts keep their current password.

.PARAMETER SkipSpnDuplicateCheck
    Skips the final setspn.exe -X duplicate SPN audit.

.EXAMPLE
    .\scripts\extra\Initialize-SPF2013KerberosAD.ps1 `
        -WfeHostNames "SP13-WFE" `
        -SearchHostNames "SP13-SRCH" `
        -SqlServerHost "SQL01" `
        -UseSqlGmsa `
        -SqlEngineAccount "sql_engine"

.EXAMPLE
    .\scripts\extra\Initialize-SPF2013KerberosAD.ps1 `
        -SharePointOu "OU=SP2013,OU=SharePoint,OU=ServiceAccounts" `
        -AccountPrefix "sp13-" `
        -WfeHostNames "SP13-WFE01","SP13-WFE02" `
        -AdditionalWebHosts "intranet" `
        -SearchHostNames "SP13-SRCH01" `
        -SqlServerHost "SQL01" `
        -SqlEngineAccount "sql-engine" `
        -ConfigureConstrainedDelegation `
        -WhatIf

.NOTES
    File Name: Initialize-SPF2013KerberosAD.ps1
    Requires:  Domain-joined Windows host (Domain Admin or delegated OU/SPN rights), PowerShell 5.1+
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [string]$SharePointOu = "OU=SP2013,OU=SharePoint,OU=ServiceAccounts",
    [string]$SqlOu = "OU=SQL,OU=SharePoint,OU=ServiceAccounts",
    [string]$AccountPrefix = "sp-",
    [string]$InstallAccount = "",
    [string]$FarmAccount = "",
    [string]$AppPoolAccount = "",
    [string]$ServicesAccount = "",
    [string]$SearchAccount = "",
    [string]$CrawlAccount = "",
    [SecureString]$Password,
    [Parameter(Mandatory = $true)]
    [string[]]$WfeHostNames,
    [string[]]$AdditionalWebHosts = @(),
    [string[]]$SearchHostNames = @(),
    [string]$SqlServerHost = "",
    [ValidateRange(1, 65535)]
    [int]$SqlPort = 1433,
    [string]$SqlInstanceName = "",
    [switch]$UseSqlGmsa,
    [string]$SqlEngineAccount = "",
    [string]$SqlAgentAccount = "",
    [switch]$ConfigureConstrainedDelegation,
    [switch]$UseProtocolTransition,
    [switch]$ResetExistingPasswords,
    [switch]$SkipSpnDuplicateCheck
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# ---------------------------------------------------------------------------
# Helper functions (self-contained — no external module dependency required)
# ---------------------------------------------------------------------------
function Write-StepLog {
    param(
        [string]$Message,
        [ValidateSet("INFO", "OK", "WARN", "ERR")]
        [string]$Level = "INFO"
    )
    $color = switch ($Level) {
        "OK"   { "Green" }
        "WARN" { "Yellow" }
        "ERR"  { "Red" }
        default { "Cyan" }
    }
    Write-Host ("[{0}] {1}" -f $Level, $Message) -ForegroundColor $color
}

function ConvertTo-LdapFilterEscaped {
    param([string]$Value)
    if ([string]::IsNullOrEmpty($Value)) { return "" }
    return ($Value -replace '\\', '\5c' -replace '\*', '\2a' -replace '\(', '\28' -replace '\)', '\29' -replace "`0", '\00')
}

function Resolve-AdTargetDn {
    param(
        [string]$OuPath,
        [string]$DomainDn
    )
    $clean = if ($null -ne $OuPath) { $OuPath.Trim().Trim(',') } else { "" }
    if ([string]::IsNullOrWhiteSpace($clean)) { return $DomainDn }
    if ($clean -match '(?i)DC=') { return $clean }
    return "$clean,$DomainDn"
}

function Split-HostShortAndFqdn {
    param(
        [string]$HostEntry,
        [string]$DomainDns
    )
    $raw = ($HostEntry.Trim() -replace '^https?://', '' -replace '/.*$', '' -replace ':\d+$', '').Trim()
    if ([string]::IsNullOrWhiteSpace($raw)) { return $null }
    if ($raw -like '*.*') {
        $short = ($raw -split '\.')[0]
        $fqdn  = $raw
    } else {
        $short = $raw
        $fqdn  = "$raw.$DomainDns"
    }
    return [PSCustomObject]@{
        Short = $short.ToUpperInvariant()
        Fqdn  = $fqdn.ToLowerInvariant()
    }
}

function ConvertFrom-SecureStringToPlain {
    param([SecureString]$Secret)
    if ($null -eq $Secret) { return "" }
    $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($Secret)
    try {
        return [System.Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr)
    } finally {
        if ($bstr -ne [IntPtr]::Zero) {
            [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
        }
    }
}

function Ensure-AdOuHierarchy {
    param(
        [string]$TargetDn,
        [string]$DomainDn,
        [bool]$UseAdModule
    )
    if ($TargetDn -ieq $DomainDn) { return $DomainDn }
    $suffixPattern = "(?i),?" + [regex]::Escape($DomainDn) + "$"
    $relPath = ($TargetDn -replace $suffixPattern, "").Trim(",")
    if ([string]::IsNullOrWhiteSpace($relPath)) { return $DomainDn }

    $parts = @($relPath -split ',' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    [array]::Reverse($parts)

    $currentParent = $DomainDn
    foreach ($rdn in $parts) {
        $rdnTrim = $rdn.Trim()
        if ($rdnTrim -notmatch '^(?i)OU=(.+)$') {
            $currentParent = "$rdnTrim,$currentParent"
            continue
        }
        $ouName = $matches[1].Trim()
        $nextDn = "OU=$ouName,$currentParent"

        $exists = $false
        if ($UseAdModule) {
            try {
                $null = Get-ADOrganizationalUnit -Identity $nextDn -ErrorAction Stop
                $exists = $true
            } catch { $exists = $false }
        } else {
            $exists = [System.DirectoryServices.DirectoryEntry]::Exists("LDAP://$nextDn")
        }

        if (-not $exists) {
            if ($PSCmdlet.ShouldProcess($nextDn, "Create Active Directory Organizational Unit")) {
                if ($UseAdModule) {
                    $null = New-ADOrganizationalUnit -Name $ouName -Path $currentParent -ProtectedFromAccidentalDeletion:$true -ErrorAction Stop
                } else {
                    $parentDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$currentParent")
                    try {
                        $child = $parentDe.Children.Add("OU=$ouName", "organizationalUnit")
                        $child.CommitChanges()
                        $child.Dispose()
                    } finally {
                        $parentDe.Dispose()
                    }
                }
                Write-StepLog "Created OU: $nextDn" "OK"
            }
        } else {
            Write-StepLog "OU already exists: $nextDn" "INFO"
        }
        $currentParent = $nextDn
    }
    return $currentParent
}

function Add-SpnIdempotent {
    param(
        [string]$Spn,
        [string]$TargetSam,
        [string]$TargetDn,
        [bool]$IsGmsa,
        [bool]$UseAdModule,
        [string]$DomainDn
    )
    # Check if this SPN is already registered anywhere in the domain (prevents duplicate SPNs!)
    $safeSpn = ConvertTo-LdapFilterEscaped -Value $Spn
    $rootDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$DomainDn")
    $searcher = New-Object System.DirectoryServices.DirectorySearcher($rootDe)
    $searcher.SearchScope = [System.DirectoryServices.SearchScope]::Subtree
    $searcher.Filter = "(servicePrincipalName=$safeSpn)"
    $null = $searcher.PropertiesToLoad.Add("sAMAccountName")
    $null = $searcher.PropertiesToLoad.Add("distinguishedName")
    $existingOwners = @()
    try {
        $hits = $searcher.FindAll()
        try {
            foreach ($h in $hits) {
                $samHit = if ($h.Properties["samaccountname"].Count -gt 0) { [string]$h.Properties["samaccountname"][0] } else { "" }
                $dnHit  = if ($h.Properties["distinguishedname"].Count -gt 0) { [string]$h.Properties["distinguishedname"][0] } else { "" }
                $existingOwners += [PSCustomObject]@{ Sam = $samHit; Dn = $dnHit }
            }
        } finally {
            $hits.Dispose()
        }
    } finally {
        $searcher.Dispose()
        $rootDe.Dispose()
    }

    $expectedSam = if ($IsGmsa -and -not $TargetSam.EndsWith('$')) { "$TargetSam$" } else { $TargetSam }
    if ($existingOwners.Count -gt 0) {
        $ownedByTarget = @($existingOwners | Where-Object { $_.Sam -ieq $expectedSam -or $_.Dn -ieq $TargetDn })
        $otherOwners   = @($existingOwners | Where-Object { $_.Sam -ine $expectedSam -and $_.Dn -ine $TargetDn })
        if ($otherOwners.Count -gt 0) {
            $otherStr = ($otherOwners | ForEach-Object { "$($_.Sam) ($($_.Dn))" }) -join ", "
            Write-StepLog "SPN CONFLICT: '$Spn' is ALREADY owned by $otherStr (skipping add on '$expectedSam' to avoid Kerberos failure!)." "ERR"
            return $false
        }
        if ($ownedByTarget.Count -gt 0) {
            Write-StepLog "SPN already present on '$expectedSam': $Spn" "INFO"
            return $true
        }
    }

    if (-not $PSCmdlet.ShouldProcess($expectedSam, "Register Kerberos SPN '$Spn'")) {
        return $true
    }

    if ($UseAdModule) {
        if ($IsGmsa) {
            Set-ADServiceAccount -Identity ($expectedSam.TrimEnd('$')) -ServicePrincipalNames @{ Add = $Spn } -ErrorAction Stop
        } else {
            Set-ADUser -Identity $TargetDn -ServicePrincipalNames @{ Add = $Spn } -ErrorAction Stop
        }
    } else {
        $de = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$TargetDn")
        try {
            $null = $de.Properties["servicePrincipalName"].Add($Spn)
            $de.CommitChanges()
        } finally {
            $de.Dispose()
        }
    }
    Write-StepLog "Registered SPN '$Spn' on '$expectedSam'." "OK"
    return $true
}

# ---------------------------------------------------------------------------
# 1. Pre-flight: domain check & engine selection (RSAT ActiveDirectory vs ADSI)
# ---------------------------------------------------------------------------
Write-Host "========================================================================" -ForegroundColor Cyan
Write-Host " SharePoint Foundation 2013 + Dedicated Search — Active Directory Setup" -ForegroundColor Cyan
Write-Host " (OUs, Service Accounts, AES128/AES256, Kerberos SPNs & SQL gMSA)      " -ForegroundColor Cyan
Write-Host "========================================================================" -ForegroundColor Cyan

$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    Write-StepLog "Running without local Administrator elevation. Domain Admin or delegated AD rights are required." "WARN"
}

function Import-ModuleQuiet {
    param([string]$Name)
    $prevWi = $WhatIfPreference
    try {
        $WhatIfPreference = $false
        Import-Module -Name $Name -ErrorAction Stop
    } finally {
        $WhatIfPreference = $prevWi
    }
}

try { Import-ModuleQuiet -Name "CimCmdlets" } catch {}
$cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
if (-not $cs.PartOfDomain) {
    Write-StepLog "This computer is not joined to an Active Directory domain. Aborting." "ERR"
    exit 1
}

$domainDns = [string]$cs.Domain
$isDc = ($cs.DomainRole -in @(4, 5))

$useAdModule = $false
if (Get-Module -ListAvailable -Name ActiveDirectory) {
    try {
        Import-ModuleQuiet -Name "ActiveDirectory"
        $useAdModule = $true
    } catch {
        Write-StepLog "Could not import ActiveDirectory module ($($_.Exception.Message)); falling back to ADSI LDAP." "WARN"
    }
}

$domainDn = ""
$domainNetBios = ""
if ($useAdModule) {
    $adDom = Get-ADDomain -ErrorAction Stop
    $domainDn = [string]$adDom.DistinguishedName
    $domainNetBios = [string]$adDom.NetBIOSName
    $domainDns = [string]$adDom.DNSRoot
} else {
    $rootDse = New-Object System.DirectoryServices.DirectoryEntry("LDAP://RootDSE")
    try {
        $domainDn = [string]$rootDse.Properties["defaultNamingContext"].Value
    } finally {
        $rootDse.Dispose()
    }
    $domainNetBios = ($domainDns -split '\.')[0].ToUpperInvariant()
    Write-StepLog "RSAT ActiveDirectory module not installed — using native ADSI LDAP engine." "INFO"
}

Write-StepLog "Domain: $domainDns (NetBIOS: $domainNetBios, DN: $domainDn, Engine: $(if ($useAdModule) { 'RSAT ActiveDirectory' } else { 'ADSI LDAP' }))" "INFO"

if ($UseSqlGmsa -and -not $useAdModule) {
    Write-StepLog "-UseSqlGmsa requires the RSAT ActiveDirectory PowerShell module (run on a DC or install RSAT-AD-PowerShell)." "ERR"
    exit 1
}

# Resolve account names
$p = $AccountPrefix.Trim()
$acctInstall  = if ($InstallAccount)  { $InstallAccount.Trim() }  else { "${p}install" }
$acctFarm     = if ($FarmAccount)     { $FarmAccount.Trim() }     else { "${p}farm" }
$acctAppPool  = if ($AppPoolAccount)  { $AppPoolAccount.Trim() }  else { "${p}apppool" }
$acctServices = if ($ServicesAccount) { $ServicesAccount.Trim() } else { "${p}services" }
$acctSearch   = if ($SearchAccount)   { $SearchAccount.Trim() }   else { "${p}search" }
$acctCrawl    = if ($CrawlAccount)    { $CrawlAccount.Trim() }    else { "${p}crawl" }

if ($UseSqlGmsa -and [string]::IsNullOrWhiteSpace($SqlEngineAccount)) {
    $SqlEngineAccount = "sql_engine"
}
$sqlEngineClean = $SqlEngineAccount.Trim().TrimEnd('$')
$sqlAgentClean  = $SqlAgentAccount.Trim().TrimEnd('$')

# Prompt securely for password if not supplied and we are not in -WhatIf mode
if ($null -eq $Password -and -not $WhatIfPreference) {
    $p1 = Read-Host -Prompt "Enter password for newly created SharePoint AD service accounts" -AsSecureString
    $p2 = Read-Host -Prompt "Confirm password" -AsSecureString
    $s1 = ConvertFrom-SecureStringToPlain -Secret $p1
    $s2 = ConvertFrom-SecureStringToPlain -Secret $p2
    if ([string]::IsNullOrEmpty($s1) -or ($s1 -cne $s2)) {
        Write-StepLog "Passwords were empty or did not match. Aborting." "ERR"
        exit 1
    }
    $Password = $p1
}

# ---------------------------------------------------------------------------
# 2. Ensure OU hierarchy
# ---------------------------------------------------------------------------
$spOuDn  = Resolve-AdTargetDn -OuPath $SharePointOu -DomainDn $domainDn
$sqlOuDn = Resolve-AdTargetDn -OuPath $SqlOu -DomainDn $domainDn

$spOuDn = Ensure-AdOuHierarchy -TargetDn $spOuDn -DomainDn $domainDn -UseAdModule $useAdModule
if (-not [string]::IsNullOrWhiteSpace($sqlEngineClean) -or -not [string]::IsNullOrWhiteSpace($sqlAgentClean)) {
    $sqlOuDn = Ensure-AdOuHierarchy -TargetDn $sqlOuDn -DomainDn $domainDn -UseAdModule $useAdModule
}

# ---------------------------------------------------------------------------
# 3. Provision SharePoint Foundation 2013 + Dedicated Search User Accounts
# ---------------------------------------------------------------------------
$spAccounts = @(
    [PSCustomObject]@{ Sam = $acctInstall;  Role = "SharePoint 2013 Setup & PSConfig Account";                 NoDeleg = $false; Ou = $spOuDn }
    [PSCustomObject]@{ Sam = $acctFarm;     Role = "SharePoint 2013 Farm & Central Admin (:8080 NTLM) Account"; NoDeleg = $false; Ou = $spOuDn }
    [PSCustomObject]@{ Sam = $acctAppPool;  Role = "SharePoint 2013 Web AppPool (Kerberos HTTP SPN) Account";  NoDeleg = $false; Ou = $spOuDn }
    [PSCustomObject]@{ Sam = $acctServices; Role = "SharePoint 2013 Service Applications Pool Account";        NoDeleg = $false; Ou = $spOuDn }
    [PSCustomObject]@{ Sam = $acctSearch;   Role = "SharePoint 2013 Dedicated Search Service (OSearch15)";     NoDeleg = $false; Ou = $spOuDn }
    [PSCustomObject]@{ Sam = $acctCrawl;    Role = "SharePoint 2013 Search Content Access (Crawl Full Read)";  NoDeleg = $true;  Ou = $spOuDn }
)

if (-not $UseSqlGmsa -and -not [string]::IsNullOrWhiteSpace($sqlEngineClean)) {
    $spAccounts += [PSCustomObject]@{ Sam = $sqlEngineClean; Role = "SQL Server Database Engine (Kerberos MSSQLSvc)"; NoDeleg = $false; Ou = $sqlOuDn }
}
if (-not $UseSqlGmsa -and -not [string]::IsNullOrWhiteSpace($sqlAgentClean)) {
    $spAccounts += [PSCustomObject]@{ Sam = $sqlAgentClean; Role = "SQL Server Agent Service Account"; NoDeleg = $false; Ou = $sqlOuDn }
}

$resolvedDns = @{}
$plainPwdForAdsi = if (-not $useAdModule -and $null -ne $Password) { ConvertFrom-SecureStringToPlain -Secret $Password } else { "" }

foreach ($acct in $spAccounts) {
    $sam = $acct.Sam
    $upn = "$sam@$domainDns"
    $dn  = ""

    if ($useAdModule) {
        $safeSam = $sam.Replace("'", "''")
        $existing = Get-ADUser -Filter "SamAccountName -eq '$safeSam'" -Properties msDS-SupportedEncryptionTypes, AccountNotDelegated -ErrorAction SilentlyContinue
        if (-not $existing) {
            if ($PSCmdlet.ShouldProcess("$domainNetBios\$sam ($($acct.Ou))", "Create AD service user ($($acct.Role))")) {
                $null = New-ADUser -Name $sam -SamAccountName $sam -UserPrincipalName $upn `
                    -Description $acct.Role -Path $acct.Ou -AccountPassword $Password `
                    -Enabled:$true -PasswordNeverExpires:$true -CannotChangePassword:$true `
                    -AccountNotDelegated:([bool]$acct.NoDeleg) -ErrorAction Stop
                $existing = Get-ADUser -Identity $sam -ErrorAction Stop
                Write-StepLog "Created AD user '$domainNetBios\$sam' in $($acct.Ou)" "OK"
            } else {
                $dn = "CN=$sam,$($acct.Ou)"
            }
        } else {
            Write-StepLog "AD user '$domainNetBios\$sam' already exists ($($existing.DistinguishedName))." "INFO"
            if ($ResetExistingPasswords -and $null -ne $Password -and $PSCmdlet.ShouldProcess($existing.DistinguishedName, "Reset password")) {
                Set-ADAccountPassword -Identity $existing.DistinguishedName -NewPassword $Password -Reset -ErrorAction Stop
                Write-StepLog "Reset password on '$domainNetBios\$sam'." "OK"
            }
        }
        if ($existing) {
            $dn = [string]$existing.DistinguishedName
            if ($PSCmdlet.ShouldProcess($dn, "Configure AES128/AES256 Kerberos encryption & account flags")) {
                Set-ADUser -Identity $dn -Enabled:$true -PasswordNeverExpires:$true -CannotChangePassword:$true `
                    -AccountNotDelegated:([bool]$acct.NoDeleg) `
                    -KerberosEncryptionType @("AES128", "AES256") -ErrorAction Stop
            }
        }
    } else {
        # Native ADSI LDAP fallback
        $rootDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$domainDn")
        $searcher = New-Object System.DirectoryServices.DirectorySearcher($rootDe)
        $searcher.SearchScope = [System.DirectoryServices.SearchScope]::Subtree
        $searcher.Filter = "(&(objectCategory=person)(objectClass=user)(sAMAccountName=$(ConvertTo-LdapFilterEscaped $sam)))"
        $null = $searcher.PropertiesToLoad.Add("distinguishedName")
        $hit = $null
        try { $hit = $searcher.FindOne() } finally { $searcher.Dispose(); $rootDe.Dispose() }

        if (-not $hit) {
            if ($PSCmdlet.ShouldProcess("$domainNetBios\$sam ($($acct.Ou))", "Create AD service user via ADSI LDAP")) {
                $ouDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$($acct.Ou)")
                try {
                    $u = $ouDe.Children.Add("CN=$sam", "user")
                    $u.Properties["sAMAccountName"].Value = $sam
                    $u.Properties["userPrincipalName"].Value = $upn
                    $u.Properties["description"].Value = $acct.Role
                    $u.CommitChanges()
                    $null = $u.Invoke("SetPassword", @($plainPwdForAdsi))
                    # NORMAL_ACCOUNT (0x200) | DONT_EXPIRE_PASSWORD (0x10000) | PASSWD_CANT_CHANGE (0x40) [+ NOT_DELEGATED (0x100000)]
                    $uac = 0x10240
                    if ($acct.NoDeleg) { $uac = $uac -bor 0x100000 }
                    $u.Properties["userAccountControl"].Value = $uac
                    $u.Properties["msDS-SupportedEncryptionTypes"].Value = 24
                    $u.CommitChanges()
                    $dn = [string]$u.Properties["distinguishedName"].Value
                    $u.Dispose()
                    Write-StepLog "Created AD user via ADSI: '$domainNetBios\$sam' ($dn)" "OK"
                } finally {
                    $ouDe.Dispose()
                }
            } else {
                $dn = "CN=$sam,$($acct.Ou)"
            }
        } else {
            $dn = [string]$hit.Properties["distinguishedname"][0]
            Write-StepLog "AD user '$domainNetBios\$sam' already exists ($dn)." "INFO"
            if ($PSCmdlet.ShouldProcess($dn, "Ensure AES128/AES256 & account flags via ADSI")) {
                $uDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$dn")
                try {
                    if ($ResetExistingPasswords -and -not [string]::IsNullOrEmpty($plainPwdForAdsi)) {
                        $null = $uDe.Invoke("SetPassword", @($plainPwdForAdsi))
                    }
                    $curUac = [int]$uDe.Properties["userAccountControl"].Value
                    $newUac = (($curUac -band (-bnot 2)) -bor 0x10000) # Enable + PasswordNeverExpires
                    if ($acct.NoDeleg) { $newUac = $newUac -bor 0x100000 }
                    $uDe.Properties["userAccountControl"].Value = $newUac
                    $uDe.Properties["msDS-SupportedEncryptionTypes"].Value = 24
                    $uDe.CommitChanges()
                } finally {
                    $uDe.Dispose()
                }
            }
        }
    }
    $resolvedDns[$sam] = $dn
}

# ---------------------------------------------------------------------------
# 4. Optional SQL Server gMSA provisioning (KDS Root Key + sql_engine$ / sql_agent$)
# ---------------------------------------------------------------------------
if ($UseSqlGmsa) {
    if ([string]::IsNullOrWhiteSpace($SqlServerHost)) {
        Write-StepLog "-UseSqlGmsa requires -SqlServerHost so gMSA password retrieval is scoped strictly to the SQL host." "ERR"
        exit 1
    }
    if (Get-Command Get-KdsRootKey -ErrorAction SilentlyContinue) {
        try { Import-ModuleQuiet -Name "Kds" } catch {}
        $effKds = @(Get-KdsRootKey -ErrorAction SilentlyContinue | ForEach-Object { $_ } | Where-Object { $_.EffectiveTime -le (Get-Date) })
        if ($effKds.Count -eq 0) {
            if ($PSCmdlet.ShouldProcess($domainDns, "Create immediately-effective KDS Root Key for gMSA")) {
                $null = Add-KdsRootKey -EffectiveTime ((Get-Date).AddHours(-10)) -ErrorAction Stop
                Write-StepLog "Created immediately-effective KDS Root Key." "OK"
            }
        } else {
            Write-StepLog ("Active KDS Root Key verified (effective since {0})." -f ($effKds | Sort-Object EffectiveTime | Select-Object -First 1 -ExpandProperty EffectiveTime)) "INFO"
        }
    } elseif ($isDc) {
        Write-StepLog "Kds cmdlets not found on DC; ensure KDS Root Key exists before using gMSA." "WARN"
    }

    $sqlHostParsed = Split-HostShortAndFqdn -HostEntry $SqlServerHost -DomainDns $domainDns
    $sqlCompPrincipal = "$($sqlHostParsed.Short)`$"

    foreach ($gmsaName in @($sqlEngineClean, $sqlAgentClean)) {
        if ([string]::IsNullOrWhiteSpace($gmsaName)) { continue }
        $safeG = $gmsaName.Replace("'", "''")
        $existingG = Get-ADServiceAccount -Filter "Name -eq '$safeG'" -ErrorAction SilentlyContinue
        if (-not $existingG) {
            if ($PSCmdlet.ShouldProcess("$domainNetBios\$gmsaName`$", "Create SQL gMSA (principal: $sqlCompPrincipal)")) {
                $null = New-ADServiceAccount -Name $gmsaName -DNSHostName "$gmsaName.$domainDns" `
                    -PrincipalsAllowedToRetrieveManagedPassword @($sqlCompPrincipal) `
                    -Enabled:$true -Path $sqlOuDn -ErrorAction Stop
                $existingG = Get-ADServiceAccount -Identity $gmsaName -ErrorAction Stop
                Write-StepLog "Created SQL gMSA '$domainNetBios\$gmsaName`$' (authorized host: $sqlCompPrincipal)." "OK"
            }
        } else {
            Write-StepLog "SQL gMSA '$domainNetBios\$gmsaName`$' already exists ($($existingG.DistinguishedName))." "INFO"
        }
        if ($existingG) {
            if ($PSCmdlet.ShouldProcess($existingG.DistinguishedName, "Ensure AES128/AES256 on SQL gMSA")) {
                Set-ADServiceAccount -Identity $gmsaName -KerberosEncryptionType @("AES128", "AES256") -ErrorAction Stop
            }
            $resolvedDns["$gmsaName`$"] = [string]$existingG.DistinguishedName
        }
    }
}

# ---------------------------------------------------------------------------
# 5. Register Kerberos SPNs (HTTP on sp-apppool ONLY; MSSQLSvc on SQL Engine)
# ---------------------------------------------------------------------------
$registeredHttpSpns = New-Object 'System.Collections.Generic.List[string]'
$registeredSqlSpns  = New-Object 'System.Collections.Generic.List[string]'
$spnConflicts = 0

$allWebHosts = @($WfeHostNames) + @($AdditionalWebHosts)
foreach ($wh in $allWebHosts) {
    $parsed = Split-HostShortAndFqdn -HostEntry $wh -DomainDns $domainDns
    if ($null -eq $parsed) { continue }
    foreach ($spn in @("HTTP/$($parsed.Short)", "HTTP/$($parsed.Fqdn)")) {
        if (-not $registeredHttpSpns.Contains($spn)) {
            $ok = Add-SpnIdempotent -Spn $spn -TargetSam $acctAppPool -TargetDn $resolvedDns[$acctAppPool] -IsGmsa $false -UseAdModule $useAdModule -DomainDn $domainDn
            if ($ok) { $registeredHttpSpns.Add($spn) } else { $spnConflicts++ }
        }
    }
}

if (-not [string]::IsNullOrWhiteSpace($SqlServerHost) -and -not [string]::IsNullOrWhiteSpace($sqlEngineClean)) {
    $sqlParsed = Split-HostShortAndFqdn -HostEntry $SqlServerHost -DomainDns $domainDns
    $sqlKey = if ($UseSqlGmsa) { "$sqlEngineClean`$" } else { $sqlEngineClean }
    $sqlDn  = if ($resolvedDns.ContainsKey($sqlKey)) { $resolvedDns[$sqlKey] } else { "" }
    $sqlCandidates = New-Object 'System.Collections.Generic.List[string]'
    $sqlCandidates.Add("MSSQLSvc/$($sqlParsed.Short):$SqlPort")
    $sqlCandidates.Add("MSSQLSvc/$($sqlParsed.Fqdn):$SqlPort")
    if ([string]::IsNullOrWhiteSpace($SqlInstanceName)) {
        if ($SqlPort -eq 1433) {
            $sqlCandidates.Add("MSSQLSvc/$($sqlParsed.Short)")
            $sqlCandidates.Add("MSSQLSvc/$($sqlParsed.Fqdn)")
        }
    } else {
        $inst = $SqlInstanceName.Trim()
        $sqlCandidates.Add("MSSQLSvc/$($sqlParsed.Short):$inst")
        $sqlCandidates.Add("MSSQLSvc/$($sqlParsed.Fqdn):$inst")
    }
    foreach ($spn in $sqlCandidates) {
        if (-not $registeredSqlSpns.Contains($spn)) {
            $ok = Add-SpnIdempotent -Spn $spn -TargetSam $sqlEngineClean -TargetDn $sqlDn -IsGmsa ([bool]$UseSqlGmsa) -UseAdModule $useAdModule -DomainDn $domainDn
            if ($ok) { $registeredSqlSpns.Add($spn) } else { $spnConflicts++ }
        }
    }
}

# ---------------------------------------------------------------------------
# 6. Optional Kerberos Constrained Delegation (msDS-AllowedToDelegateTo)
# ---------------------------------------------------------------------------
if ($ConfigureConstrainedDelegation) {
    if ($registeredSqlSpns.Count -eq 0) {
        Write-StepLog "-ConfigureConstrainedDelegation specified, but no MSSQLSvc target SPNs were provided (-SqlServerHost / -SqlEngineAccount)." "WARN"
    } else {
        foreach ($delegAcct in @($acctAppPool, $acctServices)) {
            $dDn = $resolvedDns[$delegAcct]
            if ([string]::IsNullOrWhiteSpace($dDn)) { continue }
            if ($PSCmdlet.ShouldProcess("$domainNetBios\$delegAcct", "Configure Kerberos Constrained Delegation to: $($registeredSqlSpns -join ', ')")) {
                if ($useAdModule) {
                    Set-ADUser -Identity $dDn -TrustedForDelegation:$false -TrustedToAuthForDelegation:([bool]$UseProtocolTransition) -ErrorAction Stop
                    Set-ADObject -Identity $dDn -Add @{ "msDS-AllowedToDelegateTo" = $registeredSqlSpns.ToArray() } -ErrorAction SilentlyContinue
                } else {
                    $de = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$dDn")
                    try {
                        $uac = [int]$de.Properties["userAccountControl"].Value
                        $uac = $uac -band (-bnot 0x80000) # Explicitly clear Unconstrained Delegation!
                        if ($UseProtocolTransition) { $uac = $uac -bor 0x1000000 } else { $uac = $uac -band (-bnot 0x1000000) }
                        $de.Properties["userAccountControl"].Value = $uac
                        foreach ($tSpn in $registeredSqlSpns) {
                            if (-not $de.Properties["msDS-AllowedToDelegateTo"].Contains($tSpn)) {
                                $null = $de.Properties["msDS-AllowedToDelegateTo"].Add($tSpn)
                            }
                        }
                        $de.CommitChanges()
                    } finally {
                        $de.Dispose()
                    }
                }
                Write-StepLog "Configured Kerberos Constrained Delegation on '$domainNetBios\$delegAcct' (ProtocolTransition=$([bool]$UseProtocolTransition)) -> $($registeredSqlSpns -join ', ')" "OK"
            }
        }
    }
}

# ---------------------------------------------------------------------------
# 7. Global Duplicate SPN Audit (setspn.exe -X) & Summary
# ---------------------------------------------------------------------------
if (-not $SkipSpnDuplicateCheck -and -not $WhatIfPreference) {
    Write-StepLog "Running domain-wide duplicate SPN check (setspn.exe -X)..." "INFO"
    $spnOut = (& setspn.exe -X 2>&1) -join "`n"
    if ($spnOut -match 'found (\d+) group') {
        $dupCount = [int]$matches[1]
        if ($dupCount -eq 0) {
            Write-StepLog "setspn -X passed: 0 duplicate SPN groups found." "OK"
        } else {
            Write-StepLog "setspn -X detected $dupCount duplicate SPN group(s)! Resolve before enabling Kerberos:`n$spnOut" "ERR"
            $spnConflicts += $dupCount
        }
    } else {
        Write-StepLog "setspn -X output: $($spnOut.Trim())" "INFO"
    }
}

Write-Host ""
Write-Host "========================================================================" -ForegroundColor Green
Write-Host " Active Directory Provisioning Summary (SPF2013 + Dedicated Search)" -ForegroundColor Green
Write-Host "========================================================================" -ForegroundColor Green
Write-Host ("  Domain / OU (SP) : {0} | {1}" -f $domainDns, $spOuDn)
Write-Host ("  Setup Account    : {0}\{1}" -f $domainNetBios, $acctInstall)
Write-Host ("  Farm / CA (:8080): {0}\{1}  (NTLM — intentionally NO HTTP SPN)" -f $domainNetBios, $acctFarm)
Write-Host ("  Web AppPool (:80): {0}\{1}  (Kerberos SPNs: {2})" -f $domainNetBios, $acctAppPool, ($registeredHttpSpns -join ", "))
Write-Host ("  Service Apps     : {0}\{1}" -f $domainNetBios, $acctServices)
Write-Host ("  Search (OSearch) : {0}\{1}" -f $domainNetBios, $acctSearch)
Write-Host ("  Crawler Account  : {0}\{1}  (AccountNotDelegated=True; grant Full Read in User Policy)" -f $domainNetBios, $acctCrawl)
if (-not [string]::IsNullOrWhiteSpace($sqlEngineClean)) {
    $sqlDisp = if ($UseSqlGmsa) { "$domainNetBios\$sqlEngineClean`$ (gMSA)" } else { "$domainNetBios\$sqlEngineClean" }
    Write-Host ("  SQL Engine       : {0}  (SPNs: {1})" -f $sqlDisp, ($registeredSqlSpns -join ", "))
}
if ($SearchHostNames.Count -gt 0) {
    Write-Host ("  Dedicated Search : {0}  (open TCP 32843-32845, 16500-16519, 22233-22236, 808 + ICMPv4)" -f ($SearchHostNames -join ", "))
}
Write-Host ""
Write-Host "Next manual GUI steps (see doc\KERBEROS-SPF2013-SEARCH-GUI.pl.md):" -ForegroundColor Yellow
Write-Host "  1. IIS Manager on WFE -> 'SharePoint - 80' -> Windows Auth: Negotiate first, useAppPoolCredentials = True."
Write-Host "  2. Central Admin -> Authentication Providers -> 'SharePoint - 80' Default Zone -> Negotiate (Kerberos); keep CA on NTLM."
Write-Host "  3. Central Admin -> Alternate Access Mappings -> Add FQDN Internal URL in Default zone."
Write-Host "  4. Central Admin -> User Policy ('SharePoint - 80') -> Grant Full Read to $domainNetBios\$acctCrawl."
Write-Host "  5. SQL Server -> Grant dbcreator + securityadmin to $domainNetBios\$acctInstall, set MAXDOP=1, TCP port $SqlPort."

if ($spnConflicts -gt 0) {
    exit 1
}
exit 0
