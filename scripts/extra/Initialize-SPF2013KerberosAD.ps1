<#
.SYNOPSIS
    Single-file Active Directory & Kerberos Provisioning Tool (GUI + CLI) for SharePoint Foundation 2013
    (Windows Server 2016+ Domain Controller or domain-joined management host).

.DESCRIPTION
    Self-contained single PowerShell script with an embedded WinForms GUI (bilingual PL / EN) and full
    CLI automation parity. Idempotently provisions all Active Directory prerequisites required for a
    Kerberos-enabled SharePoint Foundation 2013 farm (WFE, HNSC / Host Headers, Dedicated Search, SQL):
      1. Nested Organizational Units (SharePoint OU and optional SQL OU) with interactive OU picker in GUI.
      2. Six dedicated SharePoint service accounts:
           - Setup / Installer account      (default: sp-installer)
           - Farm / Timer / CA account      (default: sp-farm — intentionally NO HTTP SPN so CA :8080 stays NTLM!)
           - Web Application Pool account   (default: sp-apppool — receives HTTP/<WFE> and HNSC HTTP SPNs)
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
             to target SQL MSSQLSvc SPNs (never broad Unconstrained Delegation).
      5. Global duplicate SPN audit via setspn.exe -X (verifies 0 duplicate groups) + read-only AD/SPN Audit tab.

    GUI Mode (default when launched on a DC without -WfeHostNames, or when -Gui is passed):
      Copy this single .ps1 file to a Windows Server 2016+ Domain Controller and run it directly.
      Supports dry-run simulation (-WhatIf), read-only AD/SPN audit, interactive OU browser, strong password
      generator, masked CLI command preview, and log export.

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
    If omitted during live CLI execution and new accounts must be created, prompts with Read-Host -AsSecureString.
    Not required when all selected accounts already exist and -ResetExistingPasswords is not set.

.PARAMETER WfeHostNames
    One or more WFE server hostnames (short or FQDN) hosting SharePoint Web Applications on port 80/443.
    SPNs HTTP/<short> and HTTP/<fqdn> are registered on the AppPool account.
    If omitted in an interactive session (and -NoGui is not set), opens the graphical wizard automatically.

.PARAMETER AdditionalWebHosts
    Optional additional host-header / HNSC DNS names (e.g., "biuro.pgg.pl", "hr.pgg.pl", "podatki.pgg.pl")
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

.PARAMETER Gui
    Explicitly launches the built-in WinForms GUI (pre-filled with any parameters passed on the command line).

.PARAMETER NoGui
    Forces headless CLI execution (never opens a GUI window).

.PARAMETER Lang
    GUI language: "Auto" (matches Windows UI culture), "PL", or "EN". Default: "Auto".

.EXAMPLE
    .\Initialize-SPF2013KerberosAD.ps1
    Launches the single-file GUI directly on a Windows Server 2016+ Domain Controller.

.EXAMPLE
    .\scripts\extra\Initialize-SPF2013KerberosAD.ps1 `
        -WfeHostNames "SP13-WFE" `
        -AdditionalWebHosts "biuro.pgg.pl","hr.pgg.pl","podatki.pgg.pl" `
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
    Requires:  Windows Server 2016+ (PowerShell 5.1+, .NET Framework 4.6.2+), Domain Admin or delegated AD rights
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
    [SecureString]$SqlPassword,
    [string[]]$WfeHostNames = @(),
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
    [switch]$SkipSpnDuplicateCheck,
    [switch]$CreateKdsRootKey,
    [switch]$DelegateSpnToGroup,
    [string]$SpnDelegateGroup = "",
    [ValidateSet("AppPool", "SharePointOu")]
    [string]$SpnDelegateScope = "AppPool",
    [switch]$SkipOuCreation,
    [switch]$SkipAccountCreation,
    [switch]$SkipHttpSpns,
    [switch]$SkipSqlProvisioning,
    [switch]$Gui,
    [switch]$NoGui,
    [switch]$ReturnSpec,
    [object]$OwnerForm = $null,
    [ValidateSet("Auto", "PL", "EN")]
    [string]$Lang = "Auto"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# ---------------------------------------------------------------------------
# Self-contained helper functions (zero external module dependency required)
# ---------------------------------------------------------------------------
function Write-StepLog {
    param(
        [string]$Message,
        [ValidateSet("INFO", "OK", "WARN", "ERR", "WHATIF")]
        [string]$Level = "INFO",
        [scriptblock]$OnLog = $null
    )
    if ($null -ne $OnLog) {
        & $OnLog $Message $Level
        return
    }
    $color = switch ($Level) {
        "OK"     { "Green" }
        "WARN"   { "Yellow" }
        "ERR"    { "Red" }
        "WHATIF" { "Magenta" }
        default  { "Cyan" }
    }
    Write-Host ("[{0}] {1}" -f $Level, $Message) -ForegroundColor $color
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
    if ([string]::IsNullOrWhiteSpace($HostEntry)) { return $null }
    $raw = ($HostEntry.Trim() -replace '^https?://', '' -replace '/.*$', '' -replace ':\d+$', '').Trim()
    if ([string]::IsNullOrWhiteSpace($raw)) { return $null }
    if ($raw -like '*.*') {
        $short = ($raw -split '\.')[0]
        $fqdn  = $raw
    } else {
        $short = $raw
        $fqdn  = if (-not [string]::IsNullOrWhiteSpace($DomainDns)) { "$raw.$DomainDns" } else { $raw }
    }
    return [PSCustomObject]@{
        Short = $short.ToUpperInvariant()
        Fqdn  = $fqdn.ToLowerInvariant()
    }
}

function Split-SPF2013HostList {
    param([string[]]$RawItems)
    $out = New-Object 'System.Collections.Generic.List[string]'
    foreach ($item in @($RawItems)) {
        if ([string]::IsNullOrWhiteSpace($item)) { continue }
        foreach ($tok in ($item -split '[,;\r\n]+')) {
            $t = $tok.Trim()
            if (-not [string]::IsNullOrWhiteSpace($t) -and (-not $out.Contains($t))) {
                $out.Add($t)
            }
        }
    }
    return $out.ToArray()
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

function Format-SPF2013ToolTipText {
    param(
        [string]$Text,
        [int]$MaxLineChars = 76
    )
    if ([string]::IsNullOrEmpty($Text)) { return "" }
    $norm = $Text.Replace([char]0x201E, "'").Replace([char]0x201D, "'").Replace([char]0x201C, "'")
    $outLines = New-Object 'System.Collections.Generic.List[string]'
    foreach ($rawLine in ($norm -split "`r?`n")) {
        if ($rawLine.Length -le $MaxLineChars) {
            $outLines.Add($rawLine)
            continue
        }
        $indent = ""
        if ($rawLine -match '^(\s*(?:•\s*)?)') {
            $mPref = $matches[1]
            if ($mPref.Contains("•")) { $indent = "    " } else { $indent = " " * $mPref.Length }
        }
        $words = $rawLine -split ' '
        $cur = ""
        foreach ($w in $words) {
            if ([string]::IsNullOrEmpty($cur)) {
                $cur = $w
            } elseif (($cur.Length + 1 + $w.Length) -le $MaxLineChars) {
                $cur = "$cur $w"
            } else {
                $outLines.Add($cur)
                $cur = "$indent$w"
            }
        }
        if (-not [string]::IsNullOrEmpty($cur)) {
            $outLines.Add($cur)
        }
    }
    return ($outLines.ToArray() -join "`r`n")
}

function New-SPF2013RandomPassword {
    param([int]$Length = 16)
    if ($Length -lt 12) { $Length = 12 }
    $upper  = "ABCDEFGHJKLMNPQRSTUVWXYZ"
    $lower  = "abcdefghijkmnopqrstuvwxyz"
    $digits = "23456789"
    $syms   = "!@#%^&*-_+="
    $all    = $upper + $lower + $digits + $syms

    $rng = New-Object System.Security.Cryptography.RNGCryptoServiceProvider
    try {
        $getChar = {
            param([string]$Pool)
            $buf = New-Object byte[] 4
            $rng.GetBytes($buf)
            $idx = [int]([BitConverter]::ToUInt32($buf, 0) % [uint32]$Pool.Length)
            return $Pool[$idx]
        }
        $chars = New-Object 'System.Collections.Generic.List[char]'
        $chars.Add((& $getChar $upper))
        $chars.Add((& $getChar $upper))
        $chars.Add((& $getChar $lower))
        $chars.Add((& $getChar $lower))
        $chars.Add((& $getChar $digits))
        $chars.Add((& $getChar $digits))
        $chars.Add((& $getChar $syms))
        while ($chars.Count -lt $Length) {
            $chars.Add((& $getChar $all))
        }
        for ($i = $chars.Count - 1; $i -gt 0; $i--) {
            $buf = New-Object byte[] 4
            $rng.GetBytes($buf)
            $j = [int]([BitConverter]::ToUInt32($buf, 0) % [uint32]($i + 1))
            $tmp = $chars[$i]
            $chars[$i] = $chars[$j]
            $chars[$j] = $tmp
        }
        return (-join $chars)
    } finally {
        $rng.Dispose()
    }
}

function Build-SPF2013KerberosAdCliPreview {
    param([hashtable]$Spec)
    $q = {
        param([string]$Val)
        return '"' + ($Val -replace '"', '`"') + '"'
    }
    $incOus   = if ($Spec.ContainsKey('IncludeOus'))      { [bool]$Spec.IncludeOus }      else { $true }
    $incAccts = if ($Spec.ContainsKey('IncludeAccounts')) { [bool]$Spec.IncludeAccounts } else { $true }
    $incHttp  = if ($Spec.ContainsKey('IncludeHttpSpns')) { [bool]$Spec.IncludeHttpSpns } else { $true }
    $delSpn   = ($Spec.ContainsKey('DelegateSpnToGroup') -and [bool]$Spec.DelegateSpnToGroup)
    $delGrp   = if ($Spec.ContainsKey('SpnDelegateGroup') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SpnDelegateGroup)) { ([string]$Spec.SpnDelegateGroup).Trim() } else { "" }
    $delScope = if ($Spec.ContainsKey('SpnDelegateScope') -and [string]$Spec.SpnDelegateScope -eq 'SharePointOu') { "SharePointOu" } else { "AppPool" }
    $hasSqlVal = ($Spec.ContainsKey('SqlServerHost') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SqlServerHost)) -or
                 ($Spec.ContainsKey('UseSqlGmsa') -and [bool]$Spec.UseSqlGmsa) -or
                 ($Spec.ContainsKey('SqlEngineAccount') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SqlEngineAccount)) -or
                 ($Spec.ContainsKey('SqlAgentAccount') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SqlAgentAccount))
    $incSql   = if ($Spec.ContainsKey('IncludeSql'))      { [bool]$Spec.IncludeSql }      else { $hasSqlVal }

    $parts = New-Object 'System.Collections.Generic.List[string]'
    $parts.Add(".\Initialize-SPF2013KerberosAD.ps1")
    $parts.Add("-NoGui")
    if (-not $incOus)   { $parts.Add("-SkipOuCreation") }
    if (-not $incAccts) { $parts.Add("-SkipAccountCreation") }
    if (-not $incHttp)  { $parts.Add("-SkipHttpSpns") }
    if (-not $incSql)   { $parts.Add("-SkipSqlProvisioning") }

    if (($incOus -or $incAccts -or ($delSpn -and $delScope -eq "SharePointOu")) -and $Spec.ContainsKey('SharePointOu') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SharePointOu)) {
        $parts.Add("-SharePointOu $(& $q ([string]$Spec.SharePointOu))")
    }
    if ($incSql -and $Spec.ContainsKey('SqlOu') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SqlOu)) {
        $parts.Add("-SqlOu $(& $q ([string]$Spec.SqlOu))")
    }
    if (($incAccts -or $incHttp) -and $Spec.ContainsKey('AccountPrefix') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.AccountPrefix)) {
        $parts.Add("-AccountPrefix $(& $q ([string]$Spec.AccountPrefix))")
    }
    $p = if ($Spec.ContainsKey('AccountPrefix') -and $Spec.AccountPrefix) { ([string]$Spec.AccountPrefix).Trim() } else { "sp-" }
    $acctKeys = if ($incAccts) {
        @(
            @{ Key = 'InstallAccount';  Def = "${p}installer" },
            @{ Key = 'FarmAccount';     Def = "${p}farm" },
            @{ Key = 'AppPoolAccount';  Def = "${p}apppool" },
            @{ Key = 'ServicesAccount'; Def = "${p}services" },
            @{ Key = 'SearchAccount';   Def = "${p}search" },
            @{ Key = 'CrawlAccount';    Def = "${p}crawl" }
        )
    } elseif ($incHttp -or $delSpn -or ($incSql -and $Spec.ContainsKey('ConfigureConstrainedDelegation') -and [bool]$Spec.ConfigureConstrainedDelegation)) {
        @(
            @{ Key = 'AppPoolAccount';  Def = "${p}apppool" },
            @{ Key = 'ServicesAccount'; Def = "${p}services" }
        )
    } else { @() }
    foreach ($acctKey in $acctKeys) {
        $v = if ($Spec.ContainsKey($acctKey.Key) -and $Spec[$acctKey.Key]) { ([string]$Spec[$acctKey.Key]).Trim() } else { "" }
        if (-not [string]::IsNullOrWhiteSpace($v) -and ($v -cne $acctKey.Def)) {
            $parts.Add("-$($acctKey.Key) $(& $q $v)")
        }
    }
    if ($incHttp) {
        $wfes = @(Split-SPF2013HostList -RawItems $(if ($Spec.ContainsKey('WfeHostNames')) { @($Spec.WfeHostNames) } else { @() }))
        if ($wfes.Count -gt 0) {
            $parts.Add("-WfeHostNames " + (($wfes | ForEach-Object { & $q $_ }) -join ", "))
        }
        $adds = @(Split-SPF2013HostList -RawItems $(if ($Spec.ContainsKey('AdditionalWebHosts')) { @($Spec.AdditionalWebHosts) } else { @() }))
        if ($adds.Count -gt 0) {
            $parts.Add("-AdditionalWebHosts " + (($adds | ForEach-Object { & $q $_ }) -join ", "))
        }
        $srchs = @(Split-SPF2013HostList -RawItems $(if ($Spec.ContainsKey('SearchHostNames')) { @($Spec.SearchHostNames) } else { @() }))
        if ($srchs.Count -gt 0) {
            $parts.Add("-SearchHostNames " + (($srchs | ForEach-Object { & $q $_ }) -join ", "))
        }
    }
    if ($incSql) {
        if ($Spec.ContainsKey('SqlServerHost') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SqlServerHost)) {
            $parts.Add("-SqlServerHost $(& $q (([string]$Spec.SqlServerHost).Trim()))")
            $sPort = if ($Spec.ContainsKey('SqlPort') -and [int]$Spec.SqlPort -gt 0) { [int]$Spec.SqlPort } else { 1433 }
            if ($sPort -ne 1433) { $parts.Add("-SqlPort $sPort") }
            if ($Spec.ContainsKey('SqlInstanceName') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SqlInstanceName)) {
                $parts.Add("-SqlInstanceName $(& $q (([string]$Spec.SqlInstanceName).Trim()))")
            }
        }
        if ($Spec.ContainsKey('UseSqlGmsa') -and [bool]$Spec.UseSqlGmsa) { $parts.Add("-UseSqlGmsa") }
        if ($Spec.ContainsKey('SqlEngineAccount') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SqlEngineAccount)) {
            $parts.Add("-SqlEngineAccount $(& $q (([string]$Spec.SqlEngineAccount).Trim()))")
        }
        if ($Spec.ContainsKey('SqlAgentAccount') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SqlAgentAccount)) {
            $parts.Add("-SqlAgentAccount $(& $q (([string]$Spec.SqlAgentAccount).Trim()))")
        }
        if ($Spec.ContainsKey('ConfigureConstrainedDelegation') -and [bool]$Spec.ConfigureConstrainedDelegation) {
            $parts.Add("-ConfigureConstrainedDelegation")
            if ($Spec.ContainsKey('UseProtocolTransition') -and [bool]$Spec.UseProtocolTransition) {
                $parts.Add("-UseProtocolTransition")
            }
        }
    }
    if ($Spec.ContainsKey('CreateKdsRootKey') -and [bool]$Spec.CreateKdsRootKey) { $parts.Add("-CreateKdsRootKey") }
    if ($delSpn) {
        $parts.Add("-DelegateSpnToGroup")
        $effDelGrp = if (-not [string]::IsNullOrWhiteSpace($delGrp)) { $delGrp } else { "${p}admins" }
        $parts.Add("-SpnDelegateGroup $(& $q $effDelGrp)")
        if ($delScope -ne "AppPool") {
            $parts.Add("-SpnDelegateScope $(& $q $delScope)")
        }
    }
    if ($incAccts -and $Spec.ContainsKey('ResetExistingPasswords') -and [bool]$Spec.ResetExistingPasswords) { $parts.Add("-ResetExistingPasswords") }
    if ($Spec.ContainsKey('SkipSpnDuplicateCheck') -and [bool]$Spec.SkipSpnDuplicateCheck) { $parts.Add("-SkipSpnDuplicateCheck") }
    if ($Spec.ContainsKey('SimulateOnly') -and [bool]$Spec.SimulateOnly) { $parts.Add("-WhatIf") }
    return ($parts -join " ")
}

function Build-SPF2013KerberosAdManualScript {
    param(
        [hashtable]$Spec,
        [PSCustomObject]$EnvInfo = $null,
        [bool]$IsPl = $true
    )
    $q = {
        param([string]$Val)
        return '"' + ($Val -replace '"', '`"') + '"'
    }
    $domainDns = if ($EnvInfo -and -not [string]::IsNullOrWhiteSpace([string]$EnvInfo.DomainDns)) { [string]$EnvInfo.DomainDns } else { "corp.local" }
    $domainNetBios = if ($EnvInfo -and -not [string]::IsNullOrWhiteSpace([string]$EnvInfo.DomainNetBios)) { [string]$EnvInfo.DomainNetBios } else { "CORP" }
    $domainDn = if ($EnvInfo -and -not [string]::IsNullOrWhiteSpace([string]$EnvInfo.DomainDn)) { [string]$EnvInfo.DomainDn } else { "DC=corp,DC=local" }

    $p = if ($Spec.ContainsKey('AccountPrefix') -and $Spec.AccountPrefix) { ([string]$Spec.AccountPrefix).Trim() } else { "sp-" }
    $acctInstall  = if ($Spec.ContainsKey('InstallAccount')  -and $Spec.InstallAccount)  { ([string]$Spec.InstallAccount).Trim() }  else { "${p}installer" }
    $acctFarm     = if ($Spec.ContainsKey('FarmAccount')     -and $Spec.FarmAccount)     { ([string]$Spec.FarmAccount).Trim() }     else { "${p}farm" }
    $acctAppPool  = if ($Spec.ContainsKey('AppPoolAccount')  -and $Spec.AppPoolAccount)  { ([string]$Spec.AppPoolAccount).Trim() }  else { "${p}apppool" }
    $acctServices = if ($Spec.ContainsKey('ServicesAccount') -and $Spec.ServicesAccount) { ([string]$Spec.ServicesAccount).Trim() } else { "${p}services" }
    $acctSearch   = if ($Spec.ContainsKey('SearchAccount')   -and $Spec.SearchAccount)   { ([string]$Spec.SearchAccount).Trim() }   else { "${p}search" }
    $acctCrawl    = if ($Spec.ContainsKey('CrawlAccount')    -and $Spec.CrawlAccount)    { ([string]$Spec.CrawlAccount).Trim() }    else { "${p}crawl" }

    $spOuRel  = if ($Spec.ContainsKey('SharePointOu') -and $Spec.SharePointOu) { ([string]$Spec.SharePointOu).Trim() } else { "OU=SP2013,OU=SharePoint,OU=ServiceAccounts" }
    $sqlOuRel = if ($Spec.ContainsKey('SqlOu') -and $Spec.SqlOu) { ([string]$Spec.SqlOu).Trim() } else { "OU=SQL,OU=SharePoint,OU=ServiceAccounts" }
    $spOuDn   = Resolve-AdTargetDn -OuPath $spOuRel -DomainDn $domainDn
    $sqlOuDn  = Resolve-AdTargetDn -OuPath $sqlOuRel -DomainDn $domainDn

    $wfeList  = @(Split-SPF2013HostList -RawItems $(if ($Spec.ContainsKey('WfeHostNames')) { @($Spec.WfeHostNames) } else { @() }))
    $addList  = @(Split-SPF2013HostList -RawItems $(if ($Spec.ContainsKey('AdditionalWebHosts')) { @($Spec.AdditionalWebHosts) } else { @() }))
    $sqlHost  = if ($Spec.ContainsKey('SqlServerHost') -and $Spec.SqlServerHost) { ([string]$Spec.SqlServerHost).Trim() } else { "" }
    $sqlPort  = if ($Spec.ContainsKey('SqlPort') -and [int]$Spec.SqlPort -ge 1 -and [int]$Spec.SqlPort -le 65535) { [int]$Spec.SqlPort } else { 1433 }
    $sqlInst  = if ($Spec.ContainsKey('SqlInstanceName') -and $Spec.SqlInstanceName) { ([string]$Spec.SqlInstanceName).Trim() } else { "" }
    $useGmsa  = ($Spec.ContainsKey('UseSqlGmsa') -and [bool]$Spec.UseSqlGmsa)
    $sqlEngRaw = if ($Spec.ContainsKey('SqlEngineAccount') -and $Spec.SqlEngineAccount) { ([string]$Spec.SqlEngineAccount).Trim() } else { "" }
    if ($useGmsa -and [string]::IsNullOrWhiteSpace($sqlEngRaw)) { $sqlEngRaw = "sql_engine" }
    $sqlEngClean = $sqlEngRaw.TrimEnd('$')
    $sqlAgtClean = if ($Spec.ContainsKey('SqlAgentAccount') -and $Spec.SqlAgentAccount) { ([string]$Spec.SqlAgentAccount).Trim().TrimEnd('$') } else { "" }
    $resetPw  = ($Spec.ContainsKey('ResetExistingPasswords') -and [bool]$Spec.ResetExistingPasswords)
    $cfgDeleg = ($Spec.ContainsKey('ConfigureConstrainedDelegation') -and [bool]$Spec.ConfigureConstrainedDelegation)
    $useProto = ($Spec.ContainsKey('UseProtocolTransition') -and [bool]$Spec.UseProtocolTransition)

    $incOus   = if ($Spec.ContainsKey('IncludeOus'))      { [bool]$Spec.IncludeOus }      else { $true }
    $incAccts = if ($Spec.ContainsKey('IncludeAccounts')) { [bool]$Spec.IncludeAccounts } else { $true }
    $incHttp  = if ($Spec.ContainsKey('IncludeHttpSpns')) { [bool]$Spec.IncludeHttpSpns } else { $true }
    $incSql   = if ($Spec.ContainsKey('IncludeSql'))      { [bool]$Spec.IncludeSql }      else { (-not [string]::IsNullOrWhiteSpace($sqlHost) -or $useGmsa -or -not [string]::IsNullOrWhiteSpace($sqlEngClean) -or -not [string]::IsNullOrWhiteSpace($sqlAgtClean)) }
    $delSpn   = ($Spec.ContainsKey('DelegateSpnToGroup') -and [bool]$Spec.DelegateSpnToGroup)
    $delGrp   = if ($Spec.ContainsKey('SpnDelegateGroup') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SpnDelegateGroup)) { ([string]$Spec.SpnDelegateGroup).Trim() } else { "${p}admins" }
    $delScope = if ($Spec.ContainsKey('SpnDelegateScope') -and [string]$Spec.SpnDelegateScope -eq 'SharePointOu') { "SharePointOu" } else { "AppPool" }

    $sb = New-Object System.Text.StringBuilder
    $addLine = { param([string]$Txt = "") $null = $sb.AppendLine($Txt) }

    & $addLine "# =============================================================================="
    if ($IsPl) {
        & $addLine "# SharePoint Foundation 2013 — Ręczne polecenia PowerShell (OU, Konta AD, SPN)"
        & $addLine "# Skopiuj i wklej w oknie PowerShell (Administrator) na Kontrolerze Domeny."
        & $addLine "# Domena: $domainDns ($domainNetBios) | DN: $domainDn"
    } else {
        & $addLine "# SharePoint Foundation 2013 — Manual PowerShell Commands (OUs, AD Accounts, SPNs)"
        & $addLine "# Copy and paste into an elevated PowerShell console on a Domain Controller."
        & $addLine "# Domain: $domainDns ($domainNetBios) | DN: $domainDn"
    }
    & $addLine "# =============================================================================="
    if ($incOus -or $incAccts -or $incSql -or $delSpn) {
        & $addLine "Import-Module ActiveDirectory"
        & $addLine ""
    }

    # 1. OUs (top-down, deduplicated)
    if ($incOus) {
        & $addLine $(if ($IsPl) { "# --- 1. Utworzenie kontenerów OU (istniejące OU zostaną bezpiecznie pominięte) ---" } else { "# --- 1. Create Organizational Units (existing OUs are safely skipped) ---" })
        $emittedOus = New-Object 'System.Collections.Generic.List[string]'
        $ouTargets = @($spOuDn)
        if ($incSql -and (-not [string]::IsNullOrWhiteSpace($sqlEngClean) -or -not [string]::IsNullOrWhiteSpace($sqlAgtClean))) {
            $ouTargets += $sqlOuDn
        }
        $suffixPattern = "(?i),?" + [regex]::Escape($domainDn) + "$"
        foreach ($tDn in $ouTargets) {
            if ($tDn -ieq $domainDn) { continue }
            $rel = ($tDn -replace $suffixPattern, "").Trim(",")
            if ([string]::IsNullOrWhiteSpace($rel)) { continue }
            $parts = @($rel -split ',' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
            [array]::Reverse($parts)
            $curParent = $domainDn
            foreach ($rdn in $parts) {
                $rdnT = $rdn.Trim()
                if ($rdnT -match '^(?i)OU=(.+)$') {
                    $ouNm = $matches[1].Trim()
                    $nextDn = "OU=$ouNm,$curParent"
                    if (-not $emittedOus.Contains($nextDn)) {
                        $emittedOus.Add($nextDn)
                        & $addLine "New-ADOrganizationalUnit -Name $(& $q $ouNm) -Path $(& $q $curParent) -ProtectedFromAccidentalDeletion `$true -ErrorAction SilentlyContinue"
                    }
                    $curParent = $nextDn
                } else {
                    $curParent = "$rdnT,$curParent"
                }
            }
        }
        & $addLine ""
    }

    # 2 & 3. Password + SharePoint / Standard SQL Accounts
    $spAcctDefs = @()
    if ($incAccts) {
        $spAcctDefs += @(
            @{ Sam = $acctInstall;  Ou = $spOuDn; NoDeleg = $false; Desc = "SharePoint 2013 Setup & PSConfig Account (SQL Kerberos/NTLM)"; NotePl = "Setup/Install (SQL Kerberos/NTLM, dbcreator+securityadmin, bez HTTP SPN)"; NoteEn = "Setup/Install (SQL Kerberos/NTLM, dbcreator+securityadmin, no HTTP SPN)" },
            @{ Sam = $acctFarm;     Ou = $spOuDn; NoDeleg = $false; Desc = "SharePoint 2013 Farm & Central Admin (:8080 NTLM) Account"; NotePl = "Farm / CA :8080 (NTLM — celowo BEZ HTTP SPN!)"; NoteEn = "Farm / CA :8080 (NTLM — intentionally NO HTTP SPN!)" },
            @{ Sam = $acctAppPool;  Ou = $spOuDn; NoDeleg = $false; Desc = "SharePoint 2013 Web AppPool (Kerberos HTTP SPN) Account"; NotePl = "Web AppPool (Kerberos — tu trafiają wszystkie HTTP SPN)"; NoteEn = "Web AppPool (Kerberos — owns all HTTP SPNs)" },
            @{ Sam = $acctServices; Ou = $spOuDn; NoDeleg = $false; Desc = "SharePoint 2013 Service Applications Pool (Kerberos)"; NotePl = "Service Applications Pool (Kerberos, bez HTTP SPN)"; NoteEn = "Service Applications Pool (Kerberos, no HTTP SPN)" },
            @{ Sam = $acctSearch;   Ou = $spOuDn; NoDeleg = $false; Desc = "SharePoint 2013 Search Service (OSearch15, Kerberos)"; NotePl = "Search Service / OSearch15 (Kerberos, bez HTTP SPN)"; NoteEn = "Search Service / OSearch15 (Kerberos, no HTTP SPN)" },
            @{ Sam = $acctCrawl;    Ou = $spOuDn; NoDeleg = $true;  Desc = "SharePoint 2013 Search Crawler (NTLM/Kerberos, NoDeleg)"; NotePl = "Crawler / Content Access (NTLM/Kerberos, AccountNotDelegated=True)"; NoteEn = "Crawler / Content Access (NTLM/Kerberos, AccountNotDelegated=True)" }
        )
    }
    $sqlAcctDefs = @()
    if ($incSql -and (-not $useGmsa) -and (-not [string]::IsNullOrWhiteSpace($sqlEngClean))) {
        $sqlAcctDefs += @{ Sam = $sqlEngClean; Ou = $sqlOuDn; NoDeleg = $false; Desc = "SQL Server Database Engine (Kerberos MSSQLSvc)"; NotePl = "SQL Server Engine (zwykłe konto domenowe — ustaw w SQL Config Manager na serwerze SQL)"; NoteEn = "SQL Server Engine (standard domain user — assign in SQL Config Manager on SQL host)" }
    }
    if ($incSql -and (-not $useGmsa) -and (-not [string]::IsNullOrWhiteSpace($sqlAgtClean))) {
        $sqlAcctDefs += @{ Sam = $sqlAgtClean; Ou = $sqlOuDn; NoDeleg = $false; Desc = "SQL Server Agent Service Account"; NotePl = "SQL Server Agent (zwykłe konto domenowe)"; NoteEn = "SQL Server Agent (standard domain account)" }
    }

    if ($spAcctDefs.Count -gt 0) {
        & $addLine $(if ($IsPl) { "# --- 2. Hasło dla nowych kont usługowych SharePoint (pomiń, jeśli konta już istnieją) ---" } else { "# --- 2. Password for new SharePoint service accounts (skip if accounts already exist) ---" })
        $pwdPrompt = if ($IsPl) { "Podaj haslo dla nowych kont uslugowych SharePoint" } else { "Enter password for new SharePoint service accounts" }
        & $addLine "`$pwd = Read-Host -Prompt $(& $q $pwdPrompt) -AsSecureString"
        & $addLine ""

        & $addLine $(if ($IsPl) { "# --- 3. Utworzenie kont usługowych SharePoint (AES128/AES256) ---" } else { "# --- 3. Create SharePoint Service Accounts (AES128/AES256) ---" })
        foreach ($a in $spAcctDefs) {
            $sam = $a.Sam
            $upn = "$sam@$domainDns"
            $noDelTxt = if ($a.NoDeleg) { "`$true" } else { "`$false" }
            & $addLine ("# {0}\{1} — {2}" -f $domainNetBios, $sam, $(if ($IsPl) { $a.NotePl } else { $a.NoteEn }))
            & $addLine ("New-ADUser -Name {0} -SamAccountName {0} -UserPrincipalName {1} -Description {2} -Path {3} -AccountPassword `$pwd -Enabled `$true -PasswordNeverExpires `$true -CannotChangePassword `$true -AccountNotDelegated {4}" -f (& $q $sam), (& $q $upn), (& $q $a.Desc), (& $q $a.Ou), $noDelTxt)
            & $addLine ("Set-ADUser -Identity {0} -KerberosEncryptionType @(`"AES128`", `"AES256`")" -f (& $q $sam))
            if ($resetPw) {
                & $addLine ("Set-ADAccountPassword -Identity {0} -NewPassword `$pwd -Reset" -f (& $q $sam))
            }
        }
        & $addLine ""
    }

    if ($sqlAcctDefs.Count -gt 0) {
        & $addLine $(if ($IsPl) { "# --- 3b. Zwykłe konta domenowe SQL Server (bez gMSA — wymagają hasła) ---" } else { "# --- 3b. Standard SQL Server Domain Accounts (non-gMSA — password required) ---" })
        $sqlPwdPrompt = if ($IsPl) { "Podaj haslo dla konta SQL Server" } else { "Enter password for SQL Server account" }
        & $addLine "`$sqlPwd = Read-Host -Prompt $(& $q $sqlPwdPrompt) -AsSecureString"
        foreach ($a in $sqlAcctDefs) {
            $sam = $a.Sam
            $upn = "$sam@$domainDns"
            & $addLine ("# {0}\{1} — {2}" -f $domainNetBios, $sam, $(if ($IsPl) { $a.NotePl } else { $a.NoteEn }))
            & $addLine ("New-ADUser -Name {0} -SamAccountName {0} -UserPrincipalName {1} -Description {2} -Path {3} -AccountPassword `$sqlPwd -Enabled `$true -PasswordNeverExpires `$true -CannotChangePassword `$true" -f (& $q $sam), (& $q $upn), (& $q $a.Desc), (& $q $a.Ou))
            & $addLine ("Set-ADUser -Identity {0} -KerberosEncryptionType @(`"AES128`", `"AES256`")" -f (& $q $sam))
        }
        & $addLine ""
    }

    $createKdsSpec = if ($Spec.ContainsKey('CreateKdsRootKey')) { [bool]$Spec.CreateKdsRootKey } else { $false }
    if ($createKdsSpec) {
        & $addLine $(if ($IsPl) { "# --- KDS Root Key (wymagany do kont gMSA; bezpieczny gdy klucz już istnieje) ---" } else { "# --- KDS Root Key (required for gMSA accounts; safe if key already exists) ---" })
        & $addLine "if (-not (Get-KdsRootKey)) { Add-KdsRootKey -EffectiveTime ((Get-Date).AddHours(-10)) }"
        & $addLine ""
    }

    if ($incSql -and $useGmsa -and (-not [string]::IsNullOrWhiteSpace($sqlEngClean) -or -not [string]::IsNullOrWhiteSpace($sqlAgtClean))) {
        & $addLine $(if ($IsPl) { "# --- 3b. Konta SQL Server gMSA (bezhasłowe — wymaga aktywnego KDS Root Key na DC) ---" } else { "# --- 3b. SQL Server gMSA Accounts (passwordless — requires active KDS Root Key on DC) ---" })
        if (-not $createKdsSpec) {
            if (-not $Spec.ContainsKey('CreateKdsRootKey')) {
                & $addLine "if (-not (Get-KdsRootKey)) { Add-KdsRootKey -EffectiveTime ((Get-Date).AddHours(-10)) }"
            } else {
                & $addLine $(if ($IsPl) { "# Uwaga: opcja 'Utwórz klucz KDS' jest odznaczona — upewnij się, że w lesie AD istnieje już aktywny KDS Root Key." } else { "# Note: 'Create KDS Root Key' is unchecked — ensure an active KDS Root Key already exists in the AD forest." })
            }
        }
        $sqlCompPrinc = if (-not [string]::IsNullOrWhiteSpace($sqlHost)) {
            $spTmp = Split-HostShortAndFqdn -HostEntry $sqlHost -DomainDns $domainDns
            "$($spTmp.Short)`$"
        } else {
            "SQL01`$"
        }
        foreach ($gName in @($sqlEngClean, $sqlAgtClean)) {
            if ([string]::IsNullOrWhiteSpace($gName)) { continue }
            & $addLine ("New-ADServiceAccount -Name {0} -DNSHostName {1} -PrincipalsAllowedToRetrieveManagedPassword @({2}) -Enabled `$true -Path {3}" -f (& $q $gName), (& $q "$gName.$domainDns"), (& $q $sqlCompPrinc), (& $q $sqlOuDn))
            & $addLine ("Set-ADServiceAccount -Identity {0} -KerberosEncryptionType @(`"AES128`", `"AES256`")" -f (& $q $gName))
        }
        & $addLine $(if ($IsPl) { "# Następnie na SERWERZE SQL (NIE na serwerze SharePoint!) uruchom jako Administrator:" } else { "# Next, on the SQL SERVER host (NOT on SharePoint!) run as Administrator:" })
        foreach ($gName in @($sqlEngClean, $sqlAgtClean)) {
            if ([string]::IsNullOrWhiteSpace($gName)) { continue }
            & $addLine ("#   Install-ADServiceAccount -Identity {0}; Test-ADServiceAccount -Identity {0}" -f (& $q $gName))
        }
        & $addLine $(if ($IsPl) { "# W SQL Server Configuration Manager wpisz login z '$' na końcu (np. $domainNetBios\$sqlEngClean`$) i puste hasło." } else { "# In SQL Server Configuration Manager enter login with trailing '$' (e.g. $domainNetBios\$sqlEngClean`$) and blank password." })
        & $addLine ""
    }

    # 4. Kerberos SPNs one under another (setspn.exe -S)
    $httpSpns = New-Object 'System.Collections.Generic.List[string]'
    $sqlSpns  = New-Object 'System.Collections.Generic.List[string]'
    $sqlTargetSam = ""

    if ($incHttp -or ($incSql -and -not [string]::IsNullOrWhiteSpace($sqlHost) -and -not [string]::IsNullOrWhiteSpace($sqlEngClean))) {
        & $addLine $(if ($IsPl) { "# --- 4. Rejestracja SPN Kerberos (jeden pod drugim; setspn -S chroni przed duplikatami) ---" } else { "# --- 4. Register Kerberos SPNs (one per line; setspn -S prevents duplicates) ---" })
    }
    if ($incHttp) {
        & $addLine $(if ($IsPl) { "# HTTP SPN przypisane wyłącznie do Web AppPool ($domainNetBios\$acctAppPool) — NIE do $acctFarm!" } else { "# HTTP SPNs assigned ONLY to Web AppPool ($domainNetBios\$acctAppPool) — NEVER to $acctFarm!" })
        $allWebHosts = @($wfeList) + @($addList)
        foreach ($wh in $allWebHosts) {
            $parsed = Split-HostShortAndFqdn -HostEntry $wh -DomainDns $domainDns
            if ($null -eq $parsed) { continue }
            foreach ($spn in @("HTTP/$($parsed.Short)", "HTTP/$($parsed.Fqdn)")) {
                if (-not $httpSpns.Contains($spn)) {
                    $httpSpns.Add($spn)
                    & $addLine ("setspn.exe -S {0} {1}" -f (& $q $spn), (& $q "$domainNetBios\$acctAppPool"))
                }
            }
        }
        if ($httpSpns.Count -eq 0) {
            & $addLine $(if ($IsPl) { "# (Wpisz serwery WFE lub hosty HNSC w Zakładce 1, aby wygenerować konkretne polecenia setspn -S HTTP/...)" } else { "# (Enter WFE servers or HNSC hosts on Tab 1 to generate concrete setspn -S HTTP/... lines)" })
            & $addLine ("# setspn.exe -S `"HTTP/SP13-WFE01`" {0}" -f (& $q "$domainNetBios\$acctAppPool"))
            & $addLine ("# setspn.exe -S `"HTTP/sp13-wfe01.$domainDns`" {0}" -f (& $q "$domainNetBios\$acctAppPool"))
        }
    }

    if ($incSql -and (-not [string]::IsNullOrWhiteSpace($sqlHost)) -and (-not [string]::IsNullOrWhiteSpace($sqlEngClean))) {
        $sqlTargetSam = if ($useGmsa) { "$sqlEngClean`$" } else { $sqlEngClean }
        $sqlParsed = Split-HostShortAndFqdn -HostEntry $sqlHost -DomainDns $domainDns
        $sqlCands = New-Object 'System.Collections.Generic.List[string]'
        $sqlCands.Add("MSSQLSvc/$($sqlParsed.Short):$sqlPort")
        $sqlCands.Add("MSSQLSvc/$($sqlParsed.Fqdn):$sqlPort")
        if ([string]::IsNullOrWhiteSpace($sqlInst)) {
            if ($sqlPort -eq 1433) {
                $sqlCands.Add("MSSQLSvc/$($sqlParsed.Short)")
                $sqlCands.Add("MSSQLSvc/$($sqlParsed.Fqdn)")
            }
        } else {
            $sqlCands.Add("MSSQLSvc/$($sqlParsed.Short):$sqlInst")
            $sqlCands.Add("MSSQLSvc/$($sqlParsed.Fqdn):$sqlInst")
        }
        if ($incHttp) { & $addLine "" }
        & $addLine $(if ($IsPl) { "# SQL MSSQLSvc SPN dla konta silnika SQL ($domainNetBios\$sqlTargetSam):" } else { "# SQL MSSQLSvc SPNs for SQL Engine account ($domainNetBios\$sqlTargetSam):" })
        foreach ($spn in $sqlCands) {
            if (-not $sqlSpns.Contains($spn)) {
                $sqlSpns.Add($spn)
                & $addLine ("setspn.exe -S {0} {1}" -f (& $q $spn), (& $q "$domainNetBios\$sqlTargetSam"))
            }
        }
    }

    # 5. Optional Kerberos Constrained Delegation
    if ($incSql -and $cfgDeleg -and $sqlSpns.Count -gt 0) {
        & $addLine ""
        & $addLine $(if ($IsPl) { "# --- 5. Opcjonalnie: Kerberos Constrained Delegation (msDS-AllowedToDelegateTo -> SQL) ---" } else { "# --- 5. Optional: Kerberos Constrained Delegation (msDS-AllowedToDelegateTo -> SQL) ---" })
        $spnArrayLit = "@(" + (($sqlSpns | ForEach-Object { & $q $_ }) -join ", ") + ")"
        $protoLit = if ($useProto) { "`$true" } else { "`$false" }
        foreach ($dAcct in @($acctAppPool, $acctServices)) {
            & $addLine ("Set-ADUser -Identity {0} -TrustedForDelegation `$false -TrustedToAuthForDelegation {1}" -f (& $q $dAcct), $protoLit)
            & $addLine ("Set-ADObject -Identity (Get-ADUser -Identity {0}).DistinguishedName -Add @{{ `"msDS-AllowedToDelegateTo`" = {1} }}" -f (& $q $dAcct), $spnArrayLit)
        }
    }

    # 5B. Optional SPN Write Delegation (dsacls RPWP;servicePrincipalName) for SharePoint Admins group
    if ($delSpn) {
        & $addLine ""
        & $addLine $(if ($IsPl) { "# --- 5B. Delegacja uprawnień zapisu SPN (servicePrincipalName) dla grupy administratorów SharePoint ---" } else { "# --- 5B. Delegate Write servicePrincipalName permission to SharePoint Admins AD group ---" })
        $delGrpSq = $delGrp -replace "'", "''"
        & $addLine ("if (-not (Get-ADGroup -Filter `"SamAccountName -eq '{0}'`" -ErrorAction SilentlyContinue)) {{" -f $delGrpSq)
        & $addLine ("    New-ADGroup -Name {0} -SamAccountName {0} -GroupCategory Security -GroupScope Global -Path {1} -Description `"SharePoint Administrators (delegated SPN write)`"" -f (& $q $delGrp), (& $q $spOuDn))
        & $addLine ("    try {{ Add-ADGroupMember -Identity {0} -Members {1} -ErrorAction SilentlyContinue }} catch {{}}" -f (& $q $delGrp), (& $q $acctInstall))
        & $addLine "}"
        if ($delScope -eq "SharePointOu") {
            & $addLine $(if ($IsPl) { "# Zakres: wszystkie konta użytkowników w OU SharePoint (Descendant User objects — obecne i przyszłe pule)" } else { "# Scope: all User accounts in SharePoint OU (Descendant User objects — current and future AppPool accounts)" })
            & $addLine ("dsacls.exe {0} /I:S /G {1}" -f (& $q $spOuDn), (& $q "$domainNetBios\${delGrp}:RPWP;servicePrincipalName;user"))
        } else {
            & $addLine $(if ($IsPl) { "# Zakres: wyłącznie konto puli aplikacji Web ($acctAppPool — najbezpieczniejsze, This object only)" } else { "# Scope: Web AppPool account only ($acctAppPool — least privilege, This object only)" })
            & $addLine ("`$spAppPoolDn = (Get-ADUser -Identity {0}).DistinguishedName" -f (& $q $acctAppPool))
            & $addLine ("dsacls.exe `$spAppPoolDn /G {0}" -f (& $q "$domainNetBios\${delGrp}:RPWP;servicePrincipalName"))
        }
    }

    # 6. Verification
    if ($incHttp -or (-not [string]::IsNullOrWhiteSpace($sqlTargetSam))) {
        & $addLine ""
        & $addLine $(if ($IsPl) { "# --- 6. Weryfikacja zarejestrowanych SPN oraz test duplikatów w domenie ---" } else { "# --- 6. Verify registered SPNs and run domain-wide duplicate SPN check ---" })
        if ($incHttp) {
            & $addLine ("setspn.exe -L {0}" -f (& $q "$domainNetBios\$acctAppPool"))
        }
        if (-not [string]::IsNullOrWhiteSpace($sqlTargetSam)) {
            & $addLine ("setspn.exe -L {0}" -f (& $q "$domainNetBios\$sqlTargetSam"))
        }
        & $addLine "setspn.exe -X"
    } elseif (-not $incOus -and -not $incAccts -and -not $incHttp -and -not $incSql -and -not $delSpn) {
        & $addLine $(if ($IsPl) { "# Brak zaznaczonych grup (1–5) w Zakładce 1." } else { "# No groups (1–5) selected on Tab 1." })
    }

    return $sb.ToString().TrimEnd()
}

function Get-SPF2013KerberosAdEnvironment {
    $envInfo = [ordered]@{
        PartOfDomain      = $false
        IsDc              = $false
        IsAdmin           = $false
        CurrentUser       = ""
        ComputerName      = $env:COMPUTERNAME
        DomainDns         = ""
        DomainNetBios     = ""
        DomainDn          = ""
        UseAdModule       = $false
        KdsChecked        = $false
        KdsActive         = $false
        KdsEffectiveSince = ""
        ErrorMessage      = ""
    }

    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        $envInfo.CurrentUser = [string]$id.Name
        $envInfo.IsAdmin = ([Security.Principal.WindowsPrincipal]$id).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch {}

    try { Import-ModuleQuiet -Name "CimCmdlets" } catch {}
    $cs = $null
    try {
        if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) {
            $cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
        } else {
            $cs = Get-WmiObject -Class Win32_ComputerSystem -ErrorAction Stop
        }
    } catch {
        $envInfo.ErrorMessage = [string]$_.Exception.Message
        return [PSCustomObject]$envInfo
    }

    if ($null -eq $cs -or (-not [bool]$cs.PartOfDomain)) {
        $envInfo.ErrorMessage = "This computer is not joined to an Active Directory domain."
        return [PSCustomObject]$envInfo
    }

    $envInfo.PartOfDomain = $true
    $envInfo.DomainDns = [string]$cs.Domain
    $envInfo.IsDc = ([int]$cs.DomainRole -in @(4, 5))

    if (Get-Module -ListAvailable -Name ActiveDirectory -ErrorAction SilentlyContinue) {
        try {
            Import-ModuleQuiet -Name "ActiveDirectory"
            $envInfo.UseAdModule = $true
        } catch {
            $envInfo.UseAdModule = $false
        }
    }

    try {
        if ($envInfo.UseAdModule) {
            $adDom = Get-ADDomain -ErrorAction Stop
            $envInfo.DomainDn      = [string]$adDom.DistinguishedName
            $envInfo.DomainNetBios = [string]$adDom.NetBIOSName
            $envInfo.DomainDns     = [string]$adDom.DNSRoot
        } else {
            $rootDse = New-Object System.DirectoryServices.DirectoryEntry("LDAP://RootDSE")
            try {
                $envInfo.DomainDn = [string]$rootDse.Properties["defaultNamingContext"].Value
            } finally {
                $rootDse.Dispose()
            }
            $envInfo.DomainNetBios = ($envInfo.DomainDns -split '\.')[0].ToUpperInvariant()
        }
    } catch {
        $envInfo.ErrorMessage = [string]$_.Exception.Message
    }

    if (Get-Command Get-KdsRootKey -ErrorAction SilentlyContinue) {
        $envInfo.KdsChecked = $true
        try {
            try { Import-ModuleQuiet -Name "Kds" } catch {}
            $effKds = @(Get-KdsRootKey -ErrorAction SilentlyContinue | Where-Object { $_.EffectiveTime -le (Get-Date) })
            if ($effKds.Count -gt 0) {
                $envInfo.KdsActive = $true
                $firstEff = $effKds | Sort-Object EffectiveTime | Select-Object -First 1 -ExpandProperty EffectiveTime
                $envInfo.KdsEffectiveSince = ([datetime]$firstEff).ToString("yyyy-MM-dd HH:mm")
            }
        } catch {}
    }

    return [PSCustomObject]$envInfo
}

function Get-SPF2013AdUserLookup {
    param(
        [string]$SamAccountName,
        [string]$DomainDn,
        [bool]$UseAdModule
    )
    if ([string]::IsNullOrWhiteSpace($SamAccountName)) { return $null }
    if ($UseAdModule) {
        try {
            $safeSam = $SamAccountName.Replace("'", "''")
            $u = Get-ADUser -Filter "SamAccountName -eq '$safeSam'" -Properties "msDS-SupportedEncryptionTypes", "AccountNotDelegated", "PasswordNeverExpires", "ServicePrincipalName", "Enabled" -ErrorAction SilentlyContinue
            if ($u) {
                $enc = if ($null -ne $u.'msDS-SupportedEncryptionTypes') { [int]$u.'msDS-SupportedEncryptionTypes' } else { 0 }
                return [PSCustomObject]@{
                    Exists               = $true
                    Sam                  = [string]$u.SamAccountName
                    Dn                   = [string]$u.DistinguishedName
                    Enabled              = [bool]$u.Enabled
                    EncTypes             = $enc
                    AesOk                = (($enc -band 24) -eq 24)
                    PasswordNeverExpires = [bool]$u.PasswordNeverExpires
                    AccountNotDelegated  = [bool]$u.AccountNotDelegated
                    Spns                 = @($u.ServicePrincipalName)
                }
            }
        } catch {}
        return $null
    }

    try {
        $rootDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$DomainDn")
        $searcher = New-Object System.DirectoryServices.DirectorySearcher($rootDe)
        $searcher.SearchScope = [System.DirectoryServices.SearchScope]::Subtree
        $searcher.Filter = "(&(objectCategory=person)(objectClass=user)(sAMAccountName=$(ConvertTo-LdapFilterEscaped -Value $SamAccountName)))"
        foreach ($prop in @("sAMAccountName", "distinguishedName", "userAccountControl", "msDS-SupportedEncryptionTypes", "servicePrincipalName")) {
            $null = $searcher.PropertiesToLoad.Add($prop)
        }
        try {
            $hit = $searcher.FindOne()
            if ($hit) {
                $uac = if ($hit.Properties["useraccountcontrol"].Count -gt 0) { [int]$hit.Properties["useraccountcontrol"][0] } else { 0 }
                $enc = if ($hit.Properties["msds-supportedencryptiontypes"].Count -gt 0) { [int]$hit.Properties["msds-supportedencryptiontypes"][0] } else { 0 }
                $spns = @()
                if ($hit.Properties["serviceprincipalname"].Count -gt 0) {
                    foreach ($s in $hit.Properties["serviceprincipalname"]) { $spns += [string]$s }
                }
                return [PSCustomObject]@{
                    Exists               = $true
                    Sam                  = [string]$hit.Properties["samaccountname"][0]
                    Dn                   = [string]$hit.Properties["distinguishedname"][0]
                    Enabled              = (($uac -band 2) -eq 0)
                    EncTypes             = $enc
                    AesOk                = (($enc -band 24) -eq 24)
                    PasswordNeverExpires = (($uac -band 0x10000) -ne 0)
                    AccountNotDelegated  = (($uac -band 0x100000) -ne 0)
                    Spns                 = $spns
                }
            }
        } finally {
            $searcher.Dispose()
            $rootDe.Dispose()
        }
    } catch {}
    return $null
}

function Find-SPF2013SpnOwners {
    param(
        [string]$Spn,
        [string]$DomainDn
    )
    $owners = @()
    if ([string]::IsNullOrWhiteSpace($Spn) -or [string]::IsNullOrWhiteSpace($DomainDn)) { return $owners }
    $safeSpn = ConvertTo-LdapFilterEscaped -Value $Spn
    $rootDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$DomainDn")
    $searcher = New-Object System.DirectoryServices.DirectorySearcher($rootDe)
    $searcher.SearchScope = [System.DirectoryServices.SearchScope]::Subtree
    $searcher.Filter = "(servicePrincipalName=$safeSpn)"
    $null = $searcher.PropertiesToLoad.Add("sAMAccountName")
    $null = $searcher.PropertiesToLoad.Add("distinguishedName")
    try {
        $hits = $searcher.FindAll()
        try {
            foreach ($h in $hits) {
                $samHit = if ($h.Properties["samaccountname"].Count -gt 0) { [string]$h.Properties["samaccountname"][0] } else { "" }
                $dnHit  = if ($h.Properties["distinguishedname"].Count -gt 0) { [string]$h.Properties["distinguishedname"][0] } else { "" }
                $owners += [PSCustomObject]@{ Sam = $samHit; Dn = $dnHit }
            }
        } finally {
            $hits.Dispose()
        }
    } finally {
        $searcher.Dispose()
        $rootDe.Dispose()
    }
    return $owners
}

function Get-SPF2013DomainOus {
    param(
        [string]$DomainDn,
        [bool]$UseAdModule
    )
    $list = New-Object 'System.Collections.Generic.List[string]'
    if ([string]::IsNullOrWhiteSpace($DomainDn)) { return @() }
    $suffixPattern = "(?i),?" + [regex]::Escape($DomainDn) + "$"
    try {
        if ($UseAdModule) {
            foreach ($ou in @(Get-ADOrganizationalUnit -Filter * -SearchBase $DomainDn -ErrorAction Stop)) {
                $rel = ([string]$ou.DistinguishedName -replace $suffixPattern, "").Trim(",")
                if (-not [string]::IsNullOrWhiteSpace($rel) -and (-not $list.Contains($rel))) {
                    $list.Add($rel)
                }
            }
        } else {
            $rootDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$DomainDn")
            $searcher = New-Object System.DirectoryServices.DirectorySearcher($rootDe)
            $searcher.SearchScope = [System.DirectoryServices.SearchScope]::Subtree
            $searcher.Filter = "(objectClass=organizationalUnit)"
            $searcher.PageSize = 500
            $null = $searcher.PropertiesToLoad.Add("distinguishedName")
            try {
                $hits = $searcher.FindAll()
                try {
                    foreach ($h in $hits) {
                        if ($h.Properties["distinguishedname"].Count -gt 0) {
                            $rel = ([string]$h.Properties["distinguishedname"][0] -replace $suffixPattern, "").Trim(",")
                            if (-not [string]::IsNullOrWhiteSpace($rel) -and (-not $list.Contains($rel))) {
                                $list.Add($rel)
                            }
                        }
                    }
                } finally {
                    $hits.Dispose()
                }
            } finally {
                $searcher.Dispose()
                $rootDe.Dispose()
            }
        }
    } catch {}
    return @($list | Sort-Object)
}

function Ensure-AdOuHierarchy {
    param(
        [string]$TargetDn,
        [string]$DomainDn,
        [bool]$UseAdModule,
        [bool]$SimulateOnly = $false,
        [scriptblock]$OnLog = $null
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
            if ($SimulateOnly) {
                Write-StepLog "Would create OU: $nextDn" "WHATIF" $OnLog
            } else {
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
                Write-StepLog "Created OU: $nextDn" "OK" $OnLog
            }
        } else {
            Write-StepLog "OU already exists: $nextDn" "INFO" $OnLog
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
        [string]$DomainDn,
        [bool]$SimulateOnly = $false,
        [scriptblock]$OnLog = $null
    )
    $existingOwners = @(Find-SPF2013SpnOwners -Spn $Spn -DomainDn $DomainDn)

    $expectedSam = if ($IsGmsa -and -not $TargetSam.EndsWith('$')) { "$TargetSam$" } else { $TargetSam }
    if ($existingOwners.Count -gt 0) {
        $ownedByTarget = @($existingOwners | Where-Object { $_.Sam -ieq $expectedSam -or ($TargetDn -and $_.Dn -ieq $TargetDn) })
        $otherOwners   = @($existingOwners | Where-Object { $_.Sam -ine $expectedSam -and ((-not $TargetDn) -or $_.Dn -ine $TargetDn) })
        if ($otherOwners.Count -gt 0) {
            $otherStr = ($otherOwners | ForEach-Object { "$($_.Sam) ($($_.Dn))" }) -join ", "
            Write-StepLog "SPN CONFLICT: '$Spn' is ALREADY owned by $otherStr (skipping add on '$expectedSam' to avoid Kerberos failure!)." "ERR" $OnLog
            return $false
        }
        if ($ownedByTarget.Count -gt 0) {
            Write-StepLog "SPN already present on '$expectedSam': $Spn" "INFO" $OnLog
            return $true
        }
    }

    if ($SimulateOnly) {
        Write-StepLog "Would register SPN '$Spn' on '$expectedSam'." "WHATIF" $OnLog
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
    Write-StepLog "Registered SPN '$Spn' on '$expectedSam'." "OK" $OnLog
    return $true
}

function Get-SPF2013KerberosAdAudit {
    param(
        [hashtable]$Spec,
        [PSCustomObject]$EnvInfo
    )
    $rows = New-Object 'System.Collections.Generic.List[object]'
    if ($null -eq $EnvInfo -or (-not $EnvInfo.PartOfDomain)) {
        $rows.Add([PSCustomObject]@{ Category = "AD"; Target = $env:COMPUTERNAME; State = "ERR"; Details = "Not joined to an Active Directory domain." })
        return $rows.ToArray()
    }

    $domainDn  = [string]$EnvInfo.DomainDn
    $domainDns = [string]$EnvInfo.DomainDns
    $useAdMod  = [bool]$EnvInfo.UseAdModule

    $p = if ($Spec.AccountPrefix) { ([string]$Spec.AccountPrefix).Trim() } else { "sp-" }
    $acctInstall  = if ($Spec.InstallAccount)  { ([string]$Spec.InstallAccount).Trim() }  else { "${p}installer" }
    $acctFarm     = if ($Spec.FarmAccount)     { ([string]$Spec.FarmAccount).Trim() }     else { "${p}farm" }
    $acctAppPool  = if ($Spec.AppPoolAccount)  { ([string]$Spec.AppPoolAccount).Trim() }  else { "${p}apppool" }
    $acctServices = if ($Spec.ServicesAccount) { ([string]$Spec.ServicesAccount).Trim() } else { "${p}services" }
    $acctSearch   = if ($Spec.SearchAccount)   { ([string]$Spec.SearchAccount).Trim() }   else { "${p}search" }
    $acctCrawl    = if ($Spec.CrawlAccount)    { ([string]$Spec.CrawlAccount).Trim() }    else { "${p}crawl" }
    $useGmsa      = [bool]$Spec.UseSqlGmsa
    $sqlEngRaw    = if ($Spec.SqlEngineAccount) { ([string]$Spec.SqlEngineAccount).Trim().TrimEnd('$') } else { "" }
    if ($useGmsa -and [string]::IsNullOrWhiteSpace($sqlEngRaw)) { $sqlEngRaw = "sql_engine" }
    $sqlAgtRaw    = if ($Spec.SqlAgentAccount)  { ([string]$Spec.SqlAgentAccount).Trim().TrimEnd('$') }  else { "" }
    $sqlHost      = if ($Spec.SqlServerHost)    { ([string]$Spec.SqlServerHost).Trim() } else { "" }

    $incOus   = if ($Spec.ContainsKey('IncludeOus'))      { [bool]$Spec.IncludeOus }      else { $true }
    $incAccts = if ($Spec.ContainsKey('IncludeAccounts')) { [bool]$Spec.IncludeAccounts } else { $true }
    $incHttp  = if ($Spec.ContainsKey('IncludeHttpSpns')) { [bool]$Spec.IncludeHttpSpns } else { $true }
    $incSql   = if ($Spec.ContainsKey('IncludeSql'))      { [bool]$Spec.IncludeSql }      else { (-not [string]::IsNullOrWhiteSpace($sqlHost) -or $useGmsa -or -not [string]::IsNullOrWhiteSpace($sqlEngRaw) -or -not [string]::IsNullOrWhiteSpace($sqlAgtRaw)) }

    # 1. OUs
    $spOuDn  = Resolve-AdTargetDn -OuPath ([string]$Spec.SharePointOu) -DomainDn $domainDn
    $sqlOuDn = Resolve-AdTargetDn -OuPath ([string]$Spec.SqlOu) -DomainDn $domainDn
    if ($incOus) {
        foreach ($ouItem in @(
            @{ Label = "SharePoint OU"; Dn = $spOuDn; Needed = $true },
            @{ Label = "SQL OU"; Dn = $sqlOuDn; Needed = ($incSql -and (-not [string]::IsNullOrWhiteSpace($sqlEngRaw) -or -not [string]::IsNullOrWhiteSpace($sqlAgtRaw))) }
        )) {
            if (-not $ouItem.Needed) { continue }
            $ouExists = $false
            if ($useAdMod) {
                try { $null = Get-ADOrganizationalUnit -Identity $ouItem.Dn -ErrorAction Stop; $ouExists = $true } catch {}
            } else {
                $ouExists = [System.DirectoryServices.DirectoryEntry]::Exists("LDAP://$($ouItem.Dn)")
            }
            $rows.Add([PSCustomObject]@{
                Category = "OU"
                Target   = $ouItem.Label
                State    = $(if ($ouExists) { "OK" } else { "CREATE" })
                Details  = $(if ($ouExists) { "Exists: $($ouItem.Dn)" } else { "Will be created: $($ouItem.Dn)" })
            })
        }
    }

    # 2. KDS Root Key (if SQL + gMSA enabled)
    if ($incSql -and $useGmsa) {
        $rows.Add([PSCustomObject]@{
            Category = "KDS"
            Target   = "KDS Root Key (gMSA)"
            State    = $(if ($EnvInfo.KdsActive) { "OK" } else { "WARN" })
            Details  = $(if ($EnvInfo.KdsActive) { "Active since $($EnvInfo.KdsEffectiveSince)" } elseif ($EnvInfo.IsDc) { "Not found — will be created on DC (effective immediately)" } else { "Cannot verify off-DC; run on a DC to auto-create if missing" })
        })
    }

    # 3. 6 SharePoint Accounts (+ standard SQL accounts)
    $acctList = @()
    if ($incAccts) {
        $acctList += @(
            @{ Sam = $acctInstall;  Role = "Setup/Install (SQL Kerberos/NTLM)"; NoDeleg = $false },
            @{ Sam = $acctFarm;     Role = "Farm / CA (:8080 NTLM)"; NoDeleg = $false },
            @{ Sam = $acctAppPool;  Role = "Web AppPool (Kerberos HTTP SPN)"; NoDeleg = $false },
            @{ Sam = $acctServices; Role = "Service Apps (Kerberos)"; NoDeleg = $false },
            @{ Sam = $acctSearch;   Role = "Search (OSearch15, Kerberos)"; NoDeleg = $false },
            @{ Sam = $acctCrawl;    Role = "Crawler (NTLM/Kerberos, NoDeleg)"; NoDeleg = $true }
        )
    }
    if ($incSql -and (-not $useGmsa) -and (-not [string]::IsNullOrWhiteSpace($sqlEngRaw))) {
        $acctList += @{ Sam = $sqlEngRaw; Role = "SQL Engine (Standard)"; NoDeleg = $false }
    }
    if ($incSql -and (-not $useGmsa) -and (-not [string]::IsNullOrWhiteSpace($sqlAgtRaw))) {
        $acctList += @{ Sam = $sqlAgtRaw; Role = "SQL Agent (Standard)"; NoDeleg = $false }
    }

    foreach ($a in $acctList) {
        $u = Get-SPF2013AdUserLookup -SamAccountName $a.Sam -DomainDn $domainDn -UseAdModule $useAdMod
        if ($u) {
            $flags = @()
            $flags += if ($u.AesOk) { "AES128/256=OK" } else { "AES=MISSING($($u.EncTypes))" }
            $flags += if ($u.PasswordNeverExpires) { "PwdNeverExp=OK" } else { "PwdNeverExp=NO" }
            if ($a.NoDeleg) {
                $flags += if ($u.AccountNotDelegated) { "NotDelegated=OK" } else { "NotDelegated=NO" }
            }
            $needFix = (-not $u.Enabled) -or (-not $u.AesOk) -or (-not $u.PasswordNeverExpires) -or ($a.NoDeleg -and (-not $u.AccountNotDelegated))
            $spnCnt = @($u.Spns).Count
            $rows.Add([PSCustomObject]@{
                Category = "ACCOUNT"
                Target   = "$($a.Sam) [$($a.Role)]"
                State    = $(if ($needFix) { "WARN" } else { "OK" })
                Details  = "Exists ($($flags -join ', '), SPNs=$spnCnt) | $($u.Dn)"
            })
        } else {
            $rows.Add([PSCustomObject]@{
                Category = "ACCOUNT"
                Target   = "$($a.Sam) [$($a.Role)]"
                State    = "CREATE"
                Details  = "Not found in AD — will be created (requires password)"
            })
        }
    }

    # 4. SQL gMSA accounts (if enabled)
    if ($incSql -and $useGmsa -and $useAdMod) {
        foreach ($gName in @($sqlEngRaw, $sqlAgtRaw)) {
            if ([string]::IsNullOrWhiteSpace($gName)) { continue }
            $safeG = $gName.Replace("'", "''")
            $exG = try { Get-ADServiceAccount -Filter "Name -eq '$safeG'" -ErrorAction SilentlyContinue } catch { $null }
            $rows.Add([PSCustomObject]@{
                Category = "gMSA"
                Target   = "$gName`$"
                State    = $(if ($exG) { "OK" } else { "CREATE" })
                Details  = $(if ($exG) { "Exists: $($exG.DistinguishedName)" } else { "Will be created as SQL gMSA in $sqlOuDn" })
            })
        }
    }

    # 5. Planned HTTP SPNs (WFE + AdditionalWebHosts / HNSC)
    $seenSpns = New-Object 'System.Collections.Generic.List[string]'
    if ($incHttp) {
        $allWebHosts = @(Split-SPF2013HostList -RawItems @($Spec.WfeHostNames)) + @(Split-SPF2013HostList -RawItems @($Spec.AdditionalWebHosts))
        foreach ($wh in $allWebHosts) {
            $parsed = Split-HostShortAndFqdn -HostEntry $wh -DomainDns $domainDns
            if ($null -eq $parsed) { continue }
            foreach ($spn in @("HTTP/$($parsed.Short)", "HTTP/$($parsed.Fqdn)")) {
                if ($seenSpns.Contains($spn)) { continue }
                $seenSpns.Add($spn)
                $owners = @(Find-SPF2013SpnOwners -Spn $spn -DomainDn $domainDn)
                if ($owners.Count -eq 0) {
                    $rows.Add([PSCustomObject]@{ Category = "SPN (HTTP)"; Target = $spn; State = "CREATE"; Details = "Free — will register on '$acctAppPool'" })
                } else {
                    $others = @($owners | Where-Object { $_.Sam -ine $acctAppPool })
                    if ($others.Count -gt 0) {
                        $oTxt = ($others | ForEach-Object { $_.Sam }) -join ", "
                        $rows.Add([PSCustomObject]@{ Category = "SPN (HTTP)"; Target = $spn; State = "ERR"; Details = "CONFLICT: already owned by $oTxt (expected '$acctAppPool')!" })
                    } else {
                        $rows.Add([PSCustomObject]@{ Category = "SPN (HTTP)"; Target = $spn; State = "OK"; Details = "Already registered on '$acctAppPool'" })
                    }
                }
            }
        }
    }

    # 6. Planned MSSQLSvc SPNs
    if ($incSql -and (-not [string]::IsNullOrWhiteSpace($sqlHost)) -and (-not [string]::IsNullOrWhiteSpace($sqlEngRaw))) {
        $sqlParsed = Split-HostShortAndFqdn -HostEntry $sqlHost -DomainDns $domainDns
        $sPort = if ($Spec.SqlPort -and [int]$Spec.SqlPort -gt 0) { [int]$Spec.SqlPort } else { 1433 }
        $sInst = if ($Spec.SqlInstanceName) { ([string]$Spec.SqlInstanceName).Trim() } else { "" }
        $expSqlSam = if ($useGmsa) { "$sqlEngRaw`$" } else { $sqlEngRaw }
        $sqlCands = New-Object 'System.Collections.Generic.List[string]'
        $sqlCands.Add("MSSQLSvc/$($sqlParsed.Short):$sPort")
        $sqlCands.Add("MSSQLSvc/$($sqlParsed.Fqdn):$sPort")
        if ([string]::IsNullOrWhiteSpace($sInst)) {
            if ($sPort -eq 1433) {
                $sqlCands.Add("MSSQLSvc/$($sqlParsed.Short)")
                $sqlCands.Add("MSSQLSvc/$($sqlParsed.Fqdn)")
            }
        } else {
            $sqlCands.Add("MSSQLSvc/$($sqlParsed.Short):$sInst")
            $sqlCands.Add("MSSQLSvc/$($sqlParsed.Fqdn):$sInst")
        }
        foreach ($spn in $sqlCands) {
            if ($seenSpns.Contains($spn)) { continue }
            $seenSpns.Add($spn)
            $owners = @(Find-SPF2013SpnOwners -Spn $spn -DomainDn $domainDn)
            if ($owners.Count -eq 0) {
                $rows.Add([PSCustomObject]@{ Category = "SPN (SQL)"; Target = $spn; State = "CREATE"; Details = "Free — will register on '$expSqlSam'" })
            } else {
                $others = @($owners | Where-Object { $_.Sam -ine $expSqlSam })
                if ($others.Count -gt 0) {
                    $oTxt = ($others | ForEach-Object { $_.Sam }) -join ", "
                    $rows.Add([PSCustomObject]@{ Category = "SPN (SQL)"; Target = $spn; State = "ERR"; Details = "CONFLICT: already owned by $oTxt (expected '$expSqlSam')!" })
                } else {
                    $rows.Add([PSCustomObject]@{ Category = "SPN (SQL)"; Target = $spn; State = "OK"; Details = "Already registered on '$expSqlSam'" })
                }
            }
        }
    }

    # 7. Global setspn -X check
    if (-not [bool]$Spec.SkipSpnDuplicateCheck) {
        try {
            $spnOut = (& setspn.exe -X 2>&1) -join "`n"
            if ($spnOut -match 'found (\d+) group') {
                $dc = [int]$matches[1]
                $rows.Add([PSCustomObject]@{
                    Category = "SPN AUDIT"
                    Target   = "setspn.exe -X (domain-wide)"
                    State    = $(if ($dc -eq 0) { "OK" } else { "ERR" })
                    Details  = $(if ($dc -eq 0) { "0 duplicate SPN groups found in domain." } else { "Found $dc duplicate SPN group(s) — resolve before enabling Kerberos!" })
                })
            }
        } catch {}
    }

    return $rows.ToArray()
}

function Invoke-SPF2013KerberosAdProvisioning {
    [CmdletBinding()]
    param(
        [hashtable]$Spec,
        [SecureString]$AccountPassword = $null,
        [SecureString]$SqlAccountPassword = $null,
        [bool]$SimulateOnly = $false,
        [bool]$AllowConsolePasswordPrompt = $false,
        [scriptblock]$OnLog = $null,
        [scriptblock]$OnProgress = $null
    )

    $reportStep = {
        param([int]$Pct, [string]$Text)
        if ($null -ne $OnProgress) { & $OnProgress $Pct $Text }
    }

    Write-StepLog "========================================================================" "INFO" $OnLog
    Write-StepLog " SharePoint Foundation 2013 + Dedicated Search — Active Directory Setup" "INFO" $OnLog
    Write-StepLog " (OUs, Service Accounts, AES128/AES256, Kerberos SPNs & SQL gMSA)" "INFO" $OnLog
    if ($SimulateOnly) {
        Write-StepLog " MODE: DRY-RUN SIMULATION (-WhatIf) — NO CHANGES WILL BE WRITTEN TO AD" "WHATIF" $OnLog
    }
    Write-StepLog "========================================================================" "INFO" $OnLog

    & $reportStep 8 "Checking AD domain & engine..."
    $envInfo = Get-SPF2013KerberosAdEnvironment
    if (-not $envInfo.IsAdmin) {
        Write-StepLog "Running without local Administrator elevation. Domain Admin or delegated AD rights are required." "WARN" $OnLog
    }
    if (-not $envInfo.PartOfDomain) {
        Write-StepLog "This computer is not joined to an Active Directory domain. Aborting." "ERR" $OnLog
        return [PSCustomObject]@{ Success = $false; SpnConflicts = 1; Summary = "Not domain-joined." }
    }

    $domainDns     = $envInfo.DomainDns
    $domainDn      = $envInfo.DomainDn
    $domainNetBios = $envInfo.DomainNetBios
    $useAdModule   = [bool]$envInfo.UseAdModule
    $isDc          = [bool]$envInfo.IsDc

    if (-not $useAdModule) {
        Write-StepLog "RSAT ActiveDirectory module not installed — using native ADSI LDAP engine." "INFO" $OnLog
    }
    Write-StepLog "Domain: $domainDns (NetBIOS: $domainNetBios, DN: $domainDn, Engine: $(if ($useAdModule) { 'RSAT ActiveDirectory' } else { 'ADSI LDAP' }))" "INFO" $OnLog

    $useGmsa = [bool]$Spec.UseSqlGmsa
    $sqlServerHost = if ($Spec.SqlServerHost) { ([string]$Spec.SqlServerHost).Trim() } else { "" }
    $sqlPort = if ($Spec.SqlPort -and [int]$Spec.SqlPort -ge 1 -and [int]$Spec.SqlPort -le 65535) { [int]$Spec.SqlPort } else { 1433 }
    $sqlInst = if ($Spec.SqlInstanceName) { ([string]$Spec.SqlInstanceName).Trim() } else { "" }
    $sqlEngRaw = if ($Spec.SqlEngineAccount) { ([string]$Spec.SqlEngineAccount).Trim() } else { "" }
    if ($useGmsa -and [string]::IsNullOrWhiteSpace($sqlEngRaw)) { $sqlEngRaw = "sql_engine" }
    $sqlEngineClean = $sqlEngRaw.TrimEnd('$')
    $sqlAgentClean  = if ($Spec.SqlAgentAccount) { ([string]$Spec.SqlAgentAccount).Trim().TrimEnd('$') } else { "" }

    $incOus    = if ($Spec.ContainsKey('IncludeOus'))       { [bool]$Spec.IncludeOus }       else { $true }
    $incAccts  = if ($Spec.ContainsKey('IncludeAccounts'))  { [bool]$Spec.IncludeAccounts }  else { $true }
    $incHttp   = if ($Spec.ContainsKey('IncludeHttpSpns'))  { [bool]$Spec.IncludeHttpSpns }  else { $true }
    $incSql    = if ($Spec.ContainsKey('IncludeSql'))       { [bool]$Spec.IncludeSql }       else { (-not [string]::IsNullOrWhiteSpace($sqlServerHost) -or $useGmsa -or -not [string]::IsNullOrWhiteSpace($sqlEngineClean) -or -not [string]::IsNullOrWhiteSpace($sqlAgentClean)) }
    $createKds = if ($Spec.ContainsKey('CreateKdsRootKey')) { [bool]$Spec.CreateKdsRootKey } else { $false }
    $delSpn    = if ($Spec.ContainsKey('DelegateSpnToGroup')) { [bool]$Spec.DelegateSpnToGroup } else { $false }
    $delScope  = if ($Spec.ContainsKey('SpnDelegateScope') -and [string]$Spec.SpnDelegateScope -eq 'SharePointOu') { "SharePointOu" } else { "AppPool" }

    if (-not $incOus -and -not $incAccts -and -not $incHttp -and -not $incSql -and -not $createKds -and -not $delSpn) {
        Write-StepLog "No provisioning groups (1-5) or KDS Root Key option were selected. Nothing to do." "WARN" $OnLog
        return [PSCustomObject]@{ Success = $false; SpnConflicts = 0; Summary = "No groups selected." }
    }

    if ($incSql -and $useGmsa -and -not $useAdModule) {
        Write-StepLog "-UseSqlGmsa requires the RSAT ActiveDirectory PowerShell module (run on a DC or install RSAT-AD-PowerShell)." "ERR" $OnLog
        return [PSCustomObject]@{ Success = $false; SpnConflicts = 0; Summary = "gMSA requires RSAT ActiveDirectory module." }
    }

    $wfeList  = @(Split-SPF2013HostList -RawItems @($Spec.WfeHostNames))
    $addList  = @(Split-SPF2013HostList -RawItems @($Spec.AdditionalWebHosts))
    $srchList = @(Split-SPF2013HostList -RawItems @($Spec.SearchHostNames))
    if ($incHttp -and $wfeList.Count -eq 0 -and $addList.Count -eq 0) {
        Write-StepLog "Group 3 (HTTP SPNs) is enabled, so at least one WFE hostname or additional HTTP host must be specified." "ERR" $OnLog
        return [PSCustomObject]@{ Success = $false; SpnConflicts = 0; Summary = "Missing WFE/HTTP hostnames." }
    }

    $p = if ($Spec.AccountPrefix) { ([string]$Spec.AccountPrefix).Trim() } else { "sp-" }
    $acctInstall  = if ($Spec.InstallAccount)  { ([string]$Spec.InstallAccount).Trim() }  else { "${p}installer" }
    $acctFarm     = if ($Spec.FarmAccount)     { ([string]$Spec.FarmAccount).Trim() }     else { "${p}farm" }
    $acctAppPool  = if ($Spec.AppPoolAccount)  { ([string]$Spec.AppPoolAccount).Trim() }  else { "${p}apppool" }
    $acctServices = if ($Spec.ServicesAccount) { ([string]$Spec.ServicesAccount).Trim() } else { "${p}services" }
    $acctSearch   = if ($Spec.SearchAccount)   { ([string]$Spec.SearchAccount).Trim() }   else { "${p}search" }
    $acctCrawl    = if ($Spec.CrawlAccount)    { ([string]$Spec.CrawlAccount).Trim() }    else { "${p}crawl" }

    $resetPw = [bool]$Spec.ResetExistingPasswords
    $cfgDeleg = $incSql -and [bool]$Spec.ConfigureConstrainedDelegation
    $useProtoTrans = [bool]$Spec.UseProtocolTransition
    $skipDupCheck = [bool]$Spec.SkipSpnDuplicateCheck

    # 2. Ensure OU hierarchy
    $spOuDn  = Resolve-AdTargetDn -OuPath ([string]$Spec.SharePointOu) -DomainDn $domainDn
    $sqlOuDn = Resolve-AdTargetDn -OuPath ([string]$Spec.SqlOu) -DomainDn $domainDn
    if ($incOus) {
        & $reportStep 20 "Ensuring OU hierarchy..."
        $spOuDn = Ensure-AdOuHierarchy -TargetDn $spOuDn -DomainDn $domainDn -UseAdModule $useAdModule -SimulateOnly $SimulateOnly -OnLog $OnLog
        if ($incSql -and (-not [string]::IsNullOrWhiteSpace($sqlEngineClean) -or -not [string]::IsNullOrWhiteSpace($sqlAgentClean))) {
            $sqlOuDn = Ensure-AdOuHierarchy -TargetDn $sqlOuDn -DomainDn $domainDn -UseAdModule $useAdModule -SimulateOnly $SimulateOnly -OnLog $OnLog
        }
    } else {
        Write-StepLog "Group 1 (OU creation) unchecked — skipping OU creation (existing OU paths will be used)." "INFO" $OnLog
    }

    # 3. Prepare standard AD account list & verify passwords only if needed
    $spAccounts = @()
    if ($incAccts) {
        $spAccounts += @(
            [PSCustomObject]@{ Sam = $acctInstall;  Role = "SharePoint 2013 Setup & PSConfig Account";                 NoDeleg = $false; Ou = $spOuDn;  IsSql = $false }
            [PSCustomObject]@{ Sam = $acctFarm;     Role = "SharePoint 2013 Farm & Central Admin (:8080 NTLM) Account"; NoDeleg = $false; Ou = $spOuDn;  IsSql = $false }
            [PSCustomObject]@{ Sam = $acctAppPool;  Role = "SharePoint 2013 Web AppPool (Kerberos HTTP SPN) Account";  NoDeleg = $false; Ou = $spOuDn;  IsSql = $false }
            [PSCustomObject]@{ Sam = $acctServices; Role = "SharePoint 2013 Service Applications Pool Account";        NoDeleg = $false; Ou = $spOuDn;  IsSql = $false }
            [PSCustomObject]@{ Sam = $acctSearch;   Role = "SharePoint 2013 Dedicated Search Service (OSearch15)";     NoDeleg = $false; Ou = $spOuDn;  IsSql = $false }
            [PSCustomObject]@{ Sam = $acctCrawl;    Role = "SharePoint 2013 Search Content Access (Crawl Full Read)";  NoDeleg = $true;  Ou = $spOuDn;  IsSql = $false }
        )
    } else {
        Write-StepLog "Group 2 (SharePoint accounts) unchecked — skipping creation/modification of SharePoint AD accounts." "INFO" $OnLog
    }
    if ($incSql -and (-not $useGmsa) -and (-not [string]::IsNullOrWhiteSpace($sqlEngineClean))) {
        $spAccounts += [PSCustomObject]@{ Sam = $sqlEngineClean; Role = "SQL Server Database Engine (Kerberos MSSQLSvc)"; NoDeleg = $false; Ou = $sqlOuDn; IsSql = $true }
    }
    if ($incSql -and (-not $useGmsa) -and (-not [string]::IsNullOrWhiteSpace($sqlAgentClean))) {
        $spAccounts += [PSCustomObject]@{ Sam = $sqlAgentClean; Role = "SQL Server Agent Service Account"; NoDeleg = $false; Ou = $sqlOuDn; IsSql = $true }
    }

    if ($spAccounts.Count -gt 0 -and (-not $SimulateOnly)) {
        $missingSp  = @()
        $missingSql = @()
        foreach ($aChk in $spAccounts) {
            if (-not (Get-SPF2013AdUserLookup -SamAccountName $aChk.Sam -DomainDn $domainDn -UseAdModule $useAdModule)) {
                if ($aChk.IsSql) { $missingSql += $aChk.Sam } else { $missingSp += $aChk.Sam }
            }
        }
        $needSpPwd  = ($missingSp.Count -gt 0) -or ($incAccts -and $resetPw)
        $needSqlPwd = ($missingSql.Count -gt 0) -and ($null -eq $SqlAccountPassword) -and ((-not $AllowConsolePasswordPrompt) -or ($null -eq $AccountPassword))

        if ($needSpPwd -and $null -eq $AccountPassword) {
            if ($AllowConsolePasswordPrompt) {
                $p1 = Read-Host -Prompt "Enter password for newly created SharePoint AD service accounts" -AsSecureString
                $p2 = Read-Host -Prompt "Confirm password" -AsSecureString
                $s1 = ConvertFrom-SecureStringToPlain -Secret $p1
                $s2 = ConvertFrom-SecureStringToPlain -Secret $p2
                if ([string]::IsNullOrEmpty($s1) -or ($s1 -cne $s2)) {
                    Write-StepLog "Passwords were empty or did not match. Aborting." "ERR" $OnLog
                    return [PSCustomObject]@{ Success = $false; SpnConflicts = 0; Summary = "Password mismatch." }
                }
                $AccountPassword = $p1
            } else {
                $missTxt = if ($missingSp.Count -gt 0) { "Missing SharePoint accounts: $($missingSp -join ', ')" } else { "ResetExistingPasswords is enabled" }
                Write-StepLog "A SharePoint password is required in Group 2 ($missTxt)." "ERR" $OnLog
                return [PSCustomObject]@{ Success = $false; SpnConflicts = 0; Summary = "SharePoint password required." }
            }
        }
        if ($needSqlPwd) {
            if ($AllowConsolePasswordPrompt) {
                $sp1 = Read-Host -Prompt "Enter password for newly created SQL Server AD service account(s)" -AsSecureString
                $sp2 = Read-Host -Prompt "Confirm SQL password" -AsSecureString
                $ss1 = ConvertFrom-SecureStringToPlain -Secret $sp1
                $ss2 = ConvertFrom-SecureStringToPlain -Secret $sp2
                if ([string]::IsNullOrEmpty($ss1) -or ($ss1 -cne $ss2)) {
                    Write-StepLog "SQL passwords were empty or did not match. Aborting." "ERR" $OnLog
                    return [PSCustomObject]@{ Success = $false; SpnConflicts = 0; Summary = "SQL password mismatch." }
                }
                $SqlAccountPassword = $sp1
            } else {
                Write-StepLog "A SQL account password is required in Group 4 (missing standard SQL account(s): $($missingSql -join ', ')). Enter SQL password in Group 4 or check 'Use SQL gMSA'." "ERR" $OnLog
                return [PSCustomObject]@{ Success = $false; SpnConflicts = 0; Summary = "SQL password required (or enable gMSA)." }
            }
        }
        if (-not $needSpPwd -and $missingSql.Count -eq 0) {
            Write-StepLog "All selected AD user accounts already exist and password reset is off — existing passwords preserved." "INFO" $OnLog
        }
    }

    # Provision accounts
    & $reportStep 42 "Provisioning SharePoint & SQL AD accounts..."
    $resolvedDns = @{}
    $plainSpPwdForAdsi  = if (-not $useAdModule -and $null -ne $AccountPassword)    { ConvertFrom-SecureStringToPlain -Secret $AccountPassword }    else { "" }
    $plainSqlPwdForAdsi = if (-not $useAdModule -and $null -ne $SqlAccountPassword) { ConvertFrom-SecureStringToPlain -Secret $SqlAccountPassword } else { $plainSpPwdForAdsi }

    foreach ($acct in $spAccounts) {
        $sam = $acct.Sam
        $upn = "$sam@$domainDns"
        $dn  = ""
        $acctSecPwd   = if ($acct.IsSql -and $null -ne $SqlAccountPassword) { $SqlAccountPassword } else { $AccountPassword }
        $acctPlainPwd = if ($acct.IsSql) { $plainSqlPwdForAdsi } else { $plainSpPwdForAdsi }

        if ($useAdModule) {
            $safeSam = $sam.Replace("'", "''")
            $existing = Get-ADUser -Filter "SamAccountName -eq '$safeSam'" -Properties "msDS-SupportedEncryptionTypes", "AccountNotDelegated" -ErrorAction SilentlyContinue
            if (-not $existing) {
                if ($SimulateOnly) {
                    Write-StepLog "Would create AD user '$domainNetBios\$sam' in $($acct.Ou) [$($acct.Role)] (AES128/256, PwdNeverExpires, NoDeleg=$($acct.NoDeleg))" "WHATIF" $OnLog
                    $dn = "CN=$sam,$($acct.Ou)"
                } else {
                    $null = New-ADUser -Name $sam -SamAccountName $sam -UserPrincipalName $upn `
                        -Description $acct.Role -Path $acct.Ou -AccountPassword $acctSecPwd `
                        -Enabled:$true -PasswordNeverExpires:$true -CannotChangePassword:$true `
                        -AccountNotDelegated:([bool]$acct.NoDeleg) -ErrorAction Stop
                    $existing = Get-ADUser -Identity $sam -ErrorAction Stop
                    Write-StepLog "Created AD user '$domainNetBios\$sam' in $($acct.Ou)" "OK" $OnLog
                }
            } else {
                Write-StepLog "AD user '$domainNetBios\$sam' already exists ($($existing.DistinguishedName))." "INFO" $OnLog
                if ((-not $acct.IsSql) -and $resetPw -and $null -ne $acctSecPwd) {
                    if ($SimulateOnly) {
                        Write-StepLog "Would reset password on '$domainNetBios\$sam'." "WHATIF" $OnLog
                    } else {
                        Set-ADAccountPassword -Identity $existing.DistinguishedName -NewPassword $acctSecPwd -Reset -ErrorAction Stop
                        Write-StepLog "Reset password on '$domainNetBios\$sam'." "OK" $OnLog
                    }
                }
            }
            if ($existing) {
                $dn = [string]$existing.DistinguishedName
                if ($SimulateOnly) {
                    Write-StepLog "Would ensure AES128/AES256, Enabled, PasswordNeverExpires, AccountNotDelegated=$($acct.NoDeleg) on '$domainNetBios\$sam'." "WHATIF" $OnLog
                } else {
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
            $searcher.Filter = "(&(objectCategory=person)(objectClass=user)(sAMAccountName=$(ConvertTo-LdapFilterEscaped -Value $sam)))"
            $null = $searcher.PropertiesToLoad.Add("distinguishedName")
            $hit = $null
            try { $hit = $searcher.FindOne() } finally { $searcher.Dispose(); $rootDe.Dispose() }

            if (-not $hit) {
                if ($SimulateOnly) {
                    Write-StepLog "Would create AD user via ADSI: '$domainNetBios\$sam' in $($acct.Ou) [$($acct.Role)]" "WHATIF" $OnLog
                    $dn = "CN=$sam,$($acct.Ou)"
                } else {
                    $ouDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$($acct.Ou)")
                    try {
                        $u = $ouDe.Children.Add("CN=$sam", "user")
                        $u.Properties["sAMAccountName"].Value = $sam
                        $u.Properties["userPrincipalName"].Value = $upn
                        $u.Properties["description"].Value = $acct.Role
                        $u.CommitChanges()
                        $null = $u.Invoke("SetPassword", @($acctPlainPwd))
                        $uac = 0x10240
                        if ($acct.NoDeleg) { $uac = $uac -bor 0x100000 }
                        $u.Properties["userAccountControl"].Value = $uac
                        $u.Properties["msDS-SupportedEncryptionTypes"].Value = 24
                        $u.CommitChanges()
                        $dn = [string]$u.Properties["distinguishedName"].Value
                        $u.Dispose()
                        Write-StepLog "Created AD user via ADSI: '$domainNetBios\$sam' ($dn)" "OK" $OnLog
                    } finally {
                        $ouDe.Dispose()
                    }
                }
            } else {
                $dn = [string]$hit.Properties["distinguishedname"][0]
                Write-StepLog "AD user '$domainNetBios\$sam' already exists ($dn)." "INFO" $OnLog
                if ($SimulateOnly) {
                    Write-StepLog "Would ensure AES128/AES256 & account flags via ADSI on '$domainNetBios\$sam'." "WHATIF" $OnLog
                } else {
                    $uDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$dn")
                    try {
                        if ((-not $acct.IsSql) -and $resetPw -and -not [string]::IsNullOrEmpty($acctPlainPwd)) {
                            $null = $uDe.Invoke("SetPassword", @($acctPlainPwd))
                        }
                        $curUac = [int]$uDe.Properties["userAccountControl"].Value
                        $newUac = (($curUac -band (-bnot 2)) -bor 0x10000)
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

    # 3b. Optional explicit KDS Root Key creation (for gMSA accounts)
    $kdsEnsuredNow = $false
    if ($createKds) {
        & $reportStep 56 "Checking / creating KDS Root Key (for gMSA)..."
        if ($isDc -and (-not $SimulateOnly)) {
            try {
                $kdsSvc = Get-Service -Name "KdsSvc" -ErrorAction SilentlyContinue
                if ($kdsSvc) {
                    if ($kdsSvc.StartType -ne 'Automatic') { Set-Service -Name "KdsSvc" -StartupType Automatic -ErrorAction SilentlyContinue }
                    if ($kdsSvc.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) { Start-Service -Name "KdsSvc" -ErrorAction SilentlyContinue }
                }
            } catch {}
        }
        if (Get-Command Get-KdsRootKey -ErrorAction SilentlyContinue) {
            try { Import-ModuleQuiet -Name "Kds" } catch {}
            $effKds = @(Get-KdsRootKey -ErrorAction SilentlyContinue | Where-Object { $_.EffectiveTime -le (Get-Date) })
            if ($effKds.Count -eq 0) {
                if ($SimulateOnly) {
                    Write-StepLog "Would create immediately-effective KDS Root Key (Add-KdsRootKey -EffectiveTime (Get-Date).AddHours(-10)) in $domainDns." "WHATIF" $OnLog
                } else {
                    $null = Add-KdsRootKey -EffectiveTime ((Get-Date).AddHours(-10)) -ErrorAction Stop
                    Write-StepLog "Created immediately-effective KDS Root Key in $domainDns." "OK" $OnLog
                }
            } else {
                Write-StepLog ("Active KDS Root Key already exists (effective since {0}) — skipping creation." -f ($effKds | Sort-Object EffectiveTime | Select-Object -First 1 -ExpandProperty EffectiveTime)) "INFO" $OnLog
            }
            $kdsEnsuredNow = $true
        } else {
            Write-StepLog "Kds PowerShell cmdlets (Get-KdsRootKey / Add-KdsRootKey) are not available on this host. Run KDS creation on a Domain Controller (Windows Server 2012+)." "WARN" $OnLog
        }
    }

    # 4. Optional SQL Server gMSA provisioning
    if ($incSql -and $useGmsa) {
        & $reportStep 60 "Configuring SQL Server gMSA..."
        if ([string]::IsNullOrWhiteSpace($sqlServerHost)) {
            Write-StepLog "-UseSqlGmsa requires -SqlServerHost so gMSA password retrieval is scoped strictly to the SQL host." "ERR" $OnLog
            return [PSCustomObject]@{ Success = $false; SpnConflicts = 0; Summary = "gMSA requires SqlServerHost." }
        }
        if ((-not $kdsEnsuredNow) -and (Get-Command Get-KdsRootKey -ErrorAction SilentlyContinue)) {
            try { Import-ModuleQuiet -Name "Kds" } catch {}
            $effKds = @(Get-KdsRootKey -ErrorAction SilentlyContinue | Where-Object { $_.EffectiveTime -le (Get-Date) })
            if ($effKds.Count -eq 0) {
                if (-not $Spec.ContainsKey('CreateKdsRootKey')) {
                    if ($SimulateOnly) {
                        Write-StepLog "Would create immediately-effective KDS Root Key in $domainDns." "WHATIF" $OnLog
                    } else {
                        $null = Add-KdsRootKey -EffectiveTime ((Get-Date).AddHours(-10)) -ErrorAction Stop
                        Write-StepLog "Created immediately-effective KDS Root Key." "OK" $OnLog
                    }
                } else {
                    Write-StepLog "No active KDS Root Key found and 'Create KDS Root Key' is unchecked — New-ADServiceAccount may fail unless a KDS Root Key already exists in the forest." "WARN" $OnLog
                }
            } else {
                Write-StepLog ("Active KDS Root Key verified (effective since {0})." -f ($effKds | Sort-Object EffectiveTime | Select-Object -First 1 -ExpandProperty EffectiveTime)) "INFO" $OnLog
            }
        } elseif ((-not $kdsEnsuredNow) -and $isDc) {
            Write-StepLog "Kds cmdlets not found on DC; ensure KDS Root Key exists before using gMSA." "WARN" $OnLog
        }

        $sqlHostParsed = Split-HostShortAndFqdn -HostEntry $sqlServerHost -DomainDns $domainDns
        $sqlCompPrincipal = "$($sqlHostParsed.Short)`$"

        foreach ($gmsaName in @($sqlEngineClean, $sqlAgentClean)) {
            if ([string]::IsNullOrWhiteSpace($gmsaName)) { continue }
            $safeG = $gmsaName.Replace("'", "''")
            $existingG = Get-ADServiceAccount -Filter "Name -eq '$safeG'" -ErrorAction SilentlyContinue
            if (-not $existingG) {
                if ($SimulateOnly) {
                    Write-StepLog "Would create SQL gMSA '$domainNetBios\$gmsaName`$' (authorized host: $sqlCompPrincipal) in $sqlOuDn." "WHATIF" $OnLog
                    $resolvedDns["$gmsaName`$"] = "CN=$gmsaName,$sqlOuDn"
                } else {
                    $null = New-ADServiceAccount -Name $gmsaName -DNSHostName "$gmsaName.$domainDns" `
                        -PrincipalsAllowedToRetrieveManagedPassword @($sqlCompPrincipal) `
                        -Enabled:$true -Path $sqlOuDn -ErrorAction Stop
                    $existingG = Get-ADServiceAccount -Identity $gmsaName -ErrorAction Stop
                    Write-StepLog "Created SQL gMSA '$domainNetBios\$gmsaName`$' (authorized host: $sqlCompPrincipal)." "OK" $OnLog
                }
            } else {
                Write-StepLog "SQL gMSA '$domainNetBios\$gmsaName`$' already exists ($($existingG.DistinguishedName))." "INFO" $OnLog
            }
            if ($existingG) {
                if ($SimulateOnly) {
                    Write-StepLog "Would ensure AES128/AES256 on SQL gMSA '$domainNetBios\$gmsaName`$'." "WHATIF" $OnLog
                } else {
                    Set-ADServiceAccount -Identity $gmsaName -KerberosEncryptionType @("AES128", "AES256") -ErrorAction Stop
                }
                $resolvedDns["$gmsaName`$"] = [string]$existingG.DistinguishedName
            }
        }
    }

    # 5. Register Kerberos SPNs
    & $reportStep 75 "Registering Kerberos HTTP & MSSQLSvc SPNs..."
    $registeredHttpSpns = New-Object 'System.Collections.Generic.List[string]'
    $registeredSqlSpns  = New-Object 'System.Collections.Generic.List[string]'
    $spnConflicts = 0

    if (-not $incAccts) {
        foreach ($lookupSam in @($acctAppPool, $acctServices)) {
            if (-not $resolvedDns.ContainsKey($lookupSam)) {
                $lu = Get-SPF2013AdUserLookup -SamAccountName $lookupSam -DomainDn $domainDn -UseAdModule $useAdModule
                if ($lu) { $resolvedDns[$lookupSam] = $lu.Dn }
            }
        }
    }

    if ($incHttp) {
        $appPoolDn = if ($resolvedDns.ContainsKey($acctAppPool)) { [string]$resolvedDns[$acctAppPool] } else { "" }
        if ([string]::IsNullOrWhiteSpace($appPoolDn) -and (-not $SimulateOnly)) {
            Write-StepLog "Target AppPool account '$domainNetBios\$acctAppPool' was not found in AD. Enable Group 2 to create it first, or verify the account name." "ERR" $OnLog
            return [PSCustomObject]@{ Success = $false; SpnConflicts = 1; Summary = "AppPool account '$acctAppPool' not found in AD." }
        }
        $allWebHosts = @($wfeList) + @($addList)
        foreach ($wh in $allWebHosts) {
            $parsed = Split-HostShortAndFqdn -HostEntry $wh -DomainDns $domainDns
            if ($null -eq $parsed) { continue }
            foreach ($spn in @("HTTP/$($parsed.Short)", "HTTP/$($parsed.Fqdn)")) {
                if (-not $registeredHttpSpns.Contains($spn)) {
                    $ok = Add-SpnIdempotent -Spn $spn -TargetSam $acctAppPool -TargetDn $appPoolDn -IsGmsa $false -UseAdModule $useAdModule -DomainDn $domainDn -SimulateOnly $SimulateOnly -OnLog $OnLog
                    if ($ok) { $registeredHttpSpns.Add($spn) } else { $spnConflicts++ }
                }
            }
        }
    } else {
        Write-StepLog "Group 3 (HTTP SPNs) unchecked — skipping HTTP SPN registration." "INFO" $OnLog
    }

    if ($incSql -and (-not [string]::IsNullOrWhiteSpace($sqlServerHost)) -and (-not [string]::IsNullOrWhiteSpace($sqlEngineClean))) {
        $sqlParsed = Split-HostShortAndFqdn -HostEntry $sqlServerHost -DomainDns $domainDns
        $sqlKey = if ($useGmsa) { "$sqlEngineClean`$" } else { $sqlEngineClean }
        $sqlDn  = if ($resolvedDns.ContainsKey($sqlKey)) { $resolvedDns[$sqlKey] } else { "" }
        $sqlCandidates = New-Object 'System.Collections.Generic.List[string]'
        $sqlCandidates.Add("MSSQLSvc/$($sqlParsed.Short):$sqlPort")
        $sqlCandidates.Add("MSSQLSvc/$($sqlParsed.Fqdn):$sqlPort")
        if ([string]::IsNullOrWhiteSpace($sqlInst)) {
            if ($sqlPort -eq 1433) {
                $sqlCandidates.Add("MSSQLSvc/$($sqlParsed.Short)")
                $sqlCandidates.Add("MSSQLSvc/$($sqlParsed.Fqdn)")
            }
        } else {
            $sqlCandidates.Add("MSSQLSvc/$($sqlParsed.Short):$sqlInst")
            $sqlCandidates.Add("MSSQLSvc/$($sqlParsed.Fqdn):$sqlInst")
        }
        foreach ($spn in $sqlCandidates) {
            if (-not $registeredSqlSpns.Contains($spn)) {
                $ok = Add-SpnIdempotent -Spn $spn -TargetSam $sqlEngineClean -TargetDn $sqlDn -IsGmsa $useGmsa -UseAdModule $useAdModule -DomainDn $domainDn -SimulateOnly $SimulateOnly -OnLog $OnLog
                if ($ok) { $registeredSqlSpns.Add($spn) } else { $spnConflicts++ }
            }
        }
    } elseif (-not $incSql) {
        Write-StepLog "Group 4 (SQL Server / gMSA / Delegation) unchecked — skipping SQL provisioning." "INFO" $OnLog
    }

    # 6. Optional Kerberos Constrained Delegation
    if ($incSql -and $cfgDeleg) {
        & $reportStep 86 "Configuring Kerberos Constrained Delegation..."
        if ($registeredSqlSpns.Count -eq 0) {
            Write-StepLog "-ConfigureConstrainedDelegation specified, but no MSSQLSvc target SPNs were provided (-SqlServerHost / -SqlEngineAccount)." "WARN" $OnLog
        } else {
            foreach ($delegAcct in @($acctAppPool, $acctServices)) {
                $dDn = if ($resolvedDns.ContainsKey($delegAcct)) { [string]$resolvedDns[$delegAcct] } else { "" }
                if ([string]::IsNullOrWhiteSpace($dDn)) { continue }
                if ($SimulateOnly) {
                    Write-StepLog "Would configure Constrained Delegation on '$domainNetBios\$delegAcct' (ProtocolTransition=$useProtoTrans) -> $($registeredSqlSpns -join ', ')" "WHATIF" $OnLog
                } else {
                    if ($useAdModule) {
                        Set-ADUser -Identity $dDn -TrustedForDelegation:$false -TrustedToAuthForDelegation:$useProtoTrans -ErrorAction Stop
                        Set-ADObject -Identity $dDn -Add @{ "msDS-AllowedToDelegateTo" = $registeredSqlSpns.ToArray() } -ErrorAction SilentlyContinue
                    } else {
                        $de = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$dDn")
                        try {
                            $uac = [int]$de.Properties["userAccountControl"].Value
                            $uac = $uac -band (-bnot 0x80000)
                            if ($useProtoTrans) { $uac = $uac -bor 0x1000000 } else { $uac = $uac -band (-bnot 0x1000000) }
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
                    Write-StepLog "Configured Kerberos Constrained Delegation on '$domainNetBios\$delegAcct' (ProtocolTransition=$useProtoTrans) -> $($registeredSqlSpns -join ', ')" "OK" $OnLog
                }
            }
        }
    }

    # 6B. Optional SPN Write Delegation (RPWP;servicePrincipalName) to SharePoint Admins group
    if ($delSpn) {
        & $reportStep 90 "Configuring AD SPN write delegation..."
        $delGrp = if ($Spec.ContainsKey('SpnDelegateGroup') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SpnDelegateGroup)) { ([string]$Spec.SpnDelegateGroup).Trim() } else { "${p}admins" }
        $grpDn = ""
        try {
            $gSearch = New-Object System.DirectoryServices.DirectorySearcher([ADSI]"LDAP://$domainDn")
            $gSearch.Filter = "(&(objectClass=group)(sAMAccountName=$(ConvertTo-LdapFilterEscaped $delGrp)))"
            [void]$gSearch.PropertiesToLoad.Add("distinguishedName")
            $gHit = $gSearch.FindOne()
            if ($gHit -and $gHit.Properties["distinguishedname"].Count -gt 0) {
                $grpDn = [string]$gHit.Properties["distinguishedname"][0]
            }
        } catch {}

        if ([string]::IsNullOrWhiteSpace($grpDn)) {
            if ($SimulateOnly) {
                Write-StepLog "Would create Global Security Group '$domainNetBios\$delGrp' in '$spOuDn' and add '$acctInstall' as member." "WHATIF" $OnLog
            } else {
                if ($useAdModule) {
                    $null = New-ADGroup -Name $delGrp -SamAccountName $delGrp -GroupCategory Security -GroupScope Global -Path $spOuDn -Description "SharePoint Administrators (delegated SPN write)" -ErrorAction Stop
                    $grpDn = "CN=$delGrp,$spOuDn"
                    if (-not [string]::IsNullOrWhiteSpace($acctInstall)) {
                        try { Add-ADGroupMember -Identity $delGrp -Members $acctInstall -ErrorAction SilentlyContinue } catch {}
                    }
                } else {
                    $ouDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$spOuDn")
                    try {
                        $newGrp = $ouDe.Children.Add("CN=$delGrp", "group")
                        $newGrp.Properties["sAMAccountName"].Value = $delGrp
                        $newGrp.Properties["groupType"].Value = [int]-2147483646  # Global Security Group (0x80000002)
                        $newGrp.Properties["description"].Value = "SharePoint Administrators (delegated SPN write)"
                        $newGrp.CommitChanges()
                        $grpDn = [string]$newGrp.Properties["distinguishedName"].Value
                        $instDn = if ($resolvedDns.ContainsKey($acctInstall)) { [string]$resolvedDns[$acctInstall] } else { (Get-SPF2013AdUserLookup -SamAccountName $acctInstall -DomainDn $domainDn).DistinguishedName }
                        if (-not [string]::IsNullOrWhiteSpace($instDn)) {
                            try { $newGrp.Properties["member"].Add($instDn) | Out-Null; $newGrp.CommitChanges() } catch {}
                        }
                        $newGrp.Dispose()
                    } finally {
                        $ouDe.Dispose()
                    }
                }
                Write-StepLog "Created AD Security Group '$domainNetBios\$delGrp' in '$spOuDn' (initial member: $acctInstall)." "OK" $OnLog
            }
        } else {
            Write-StepLog "SPN delegation group '$domainNetBios\$delGrp' already exists ($grpDn)." "OK" $OnLog
        }

        $delegTargetDn = ""
        if ($delScope -eq "SharePointOu") {
            $delegTargetDn = $spOuDn
        } else {
            $delegTargetDn = if ($resolvedDns.ContainsKey($acctAppPool)) { [string]$resolvedDns[$acctAppPool] } else { (Get-SPF2013AdUserLookup -SamAccountName $acctAppPool -DomainDn $domainDn).DistinguishedName }
            if ([string]::IsNullOrWhiteSpace($delegTargetDn) -and $SimulateOnly) {
                $delegTargetDn = "CN=$acctAppPool,$spOuDn"
            }
        }

        if ([string]::IsNullOrWhiteSpace($delegTargetDn)) {
            Write-StepLog "Cannot delegate SPN write: target AppPool account '$acctAppPool' was not found in AD." "ERR" $OnLog
            $spnConflicts++
        } else {
            $dsPermArg = if ($delScope -eq "SharePointOu") { "${domainNetBios}\${delGrp}:RPWP;servicePrincipalName;user" } else { "${domainNetBios}\${delGrp}:RPWP;servicePrincipalName" }
            $dsCmdDesc = if ($delScope -eq "SharePointOu") { "dsacls.exe `"$delegTargetDn`" /I:S /G `"$dsPermArg`"" } else { "dsacls.exe `"$delegTargetDn`" /G `"$dsPermArg`"" }
            if ($SimulateOnly) {
                Write-StepLog "Would delegate Write servicePrincipalName (Scope=$delScope): $dsCmdDesc" "WHATIF" $OnLog
            } else {
                $dsaclsCmd = Get-Command "dsacls.exe" -ErrorAction SilentlyContinue
                $delegApplied = $false
                if ($dsaclsCmd) {
                    $dsArgs = if ($delScope -eq "SharePointOu") { @($delegTargetDn, "/I:S", "/G", $dsPermArg) } else { @($delegTargetDn, "/G", $dsPermArg) }
                    $dsOut = (& $dsaclsCmd.Source @dsArgs 2>&1) -join "`n"
                    if ($LASTEXITCODE -eq 0) {
                        $delegApplied = $true
                        Write-StepLog "Delegated Write servicePrincipalName (Scope=$delScope) to '$domainNetBios\$delGrp' on '$delegTargetDn'." "OK" $OnLog
                    } else {
                        Write-StepLog "dsacls.exe exited with code $LASTEXITCODE (falling back to .NET ActiveDirectorySecurity): $($dsOut.Trim())" "WARN" $OnLog
                    }
                }
                if (-not $delegApplied) {
                    try {
                        $spnAttrGuid = New-Object Guid("f3a64788-5306-11d1-a9c5-0000f80367c1") # servicePrincipalName schemaIDGUID
                        $userClsGuid = New-Object Guid("bf967aba-0de6-11d0-a285-00aa003049e2") # user class schemaIDGUID
                        $ntAcct = New-Object System.Security.Principal.NTAccount($domainNetBios, $delGrp)
                        $sid = $ntAcct.Translate([System.Security.Principal.SecurityIdentifier])
                        $rights = [System.DirectoryServices.ActiveDirectoryRights]::ReadProperty -bor [System.DirectoryServices.ActiveDirectoryRights]::WriteProperty
                        $allow  = [System.Security.AccessControl.AccessControlType]::Allow
                        $rule = if ($delScope -eq "SharePointOu") {
                            New-Object System.DirectoryServices.ActiveDirectoryAccessRule($sid, $rights, $allow, $spnAttrGuid, [System.DirectoryServices.ActiveDirectorySecurityInheritance]::Descendents, $userClsGuid)
                        } else {
                            New-Object System.DirectoryServices.ActiveDirectoryAccessRule($sid, $rights, $allow, $spnAttrGuid, [System.DirectoryServices.ActiveDirectorySecurityInheritance]::None)
                        }
                        $tDe = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$delegTargetDn")
                        try {
                            $tDe.ObjectSecurity.AddAccessRule($rule)
                            $tDe.CommitChanges()
                        } finally {
                            $tDe.Dispose()
                        }
                        Write-StepLog "Delegated Write servicePrincipalName via .NET AD ACL (Scope=$delScope) to '$domainNetBios\$delGrp' on '$delegTargetDn'." "OK" $OnLog
                    } catch {
                        Write-StepLog "Failed to delegate Write servicePrincipalName to '$domainNetBios\$delGrp' on '$delegTargetDn': $($_.Exception.Message)" "ERR" $OnLog
                        $spnConflicts++
                    }
                }
            }
        }
    }

    # 7. Global Duplicate SPN Audit & Summary
    if (-not $skipDupCheck -and -not $SimulateOnly) {
        & $reportStep 94 "Running global duplicate SPN audit (setspn -X)..."
        Write-StepLog "Running domain-wide duplicate SPN check (setspn.exe -X)..." "INFO" $OnLog
        $spnOut = (& setspn.exe -X 2>&1) -join "`n"
        if ($spnOut -match 'found (\d+) group') {
            $dupCount = [int]$matches[1]
            if ($dupCount -eq 0) {
                Write-StepLog "setspn -X passed: 0 duplicate SPN groups found." "OK" $OnLog
            } else {
                Write-StepLog "setspn -X detected $dupCount duplicate SPN group(s)! Resolve before enabling Kerberos:`n$spnOut" "ERR" $OnLog
                $spnConflicts += $dupCount
            }
        } else {
            Write-StepLog "setspn -X output: $($spnOut.Trim())" "INFO" $OnLog
        }
    }

    & $reportStep 100 "Completed."
    Write-StepLog "" "INFO" $OnLog
    Write-StepLog "========================================================================" "OK" $OnLog
    Write-StepLog " Active Directory Provisioning Summary (SPF2013 + Dedicated Search)" "OK" $OnLog
    Write-StepLog "========================================================================" "OK" $OnLog
    Write-StepLog ("  Domain / OU (SP) : {0} | {1}" -f $domainDns, $spOuDn) "INFO" $OnLog
    Write-StepLog ("  Setup Account    : {0}\{1}" -f $domainNetBios, $acctInstall) "INFO" $OnLog
    Write-StepLog ("  Farm / CA (:8080): {0}\{1}  (NTLM — intentionally NO HTTP SPN)" -f $domainNetBios, $acctFarm) "INFO" $OnLog
    Write-StepLog ("  Web AppPool (:80): {0}\{1}  (Kerberos SPNs: {2})" -f $domainNetBios, $acctAppPool, ($registeredHttpSpns -join ", ")) "INFO" $OnLog
    Write-StepLog ("  Service Apps     : {0}\{1}" -f $domainNetBios, $acctServices) "INFO" $OnLog
    Write-StepLog ("  Search (OSearch) : {0}\{1}" -f $domainNetBios, $acctSearch) "INFO" $OnLog
    Write-StepLog ("  Crawler Account  : {0}\{1}  (AccountNotDelegated=True; grant Full Read in User Policy)" -f $domainNetBios, $acctCrawl) "INFO" $OnLog
    if ($incSql -and -not [string]::IsNullOrWhiteSpace($sqlEngineClean)) {
        $sqlDisp = if ($useGmsa) { "$domainNetBios\$sqlEngineClean`$ (gMSA)" } else { "$domainNetBios\$sqlEngineClean" }
        Write-StepLog ("  SQL Engine       : {0}  (SPNs: {1})" -f $sqlDisp, ($registeredSqlSpns -join ", ")) "INFO" $OnLog
    }
    if ($incHttp -and $srchList.Count -gt 0) {
        Write-StepLog ("  Dedicated Search : {0}  (open TCP 32843-32845, 16500-16519, 22233-22236, 808 + ICMPv4)" -f ($srchList -join ", ")) "INFO" $OnLog
    }
    Write-StepLog "" "INFO" $OnLog
    Write-StepLog "Next manual GUI steps (see doc\KERBEROS-SPF2013-SEARCH-GUI.pl.md):" "WARN" $OnLog
    Write-StepLog "  1. IIS Manager on WFE -> 'SharePoint - 80' -> Windows Auth: Negotiate first, useAppPoolCredentials = True." "INFO" $OnLog
    Write-StepLog "  2. Central Admin -> Authentication Providers -> 'SharePoint - 80' Default Zone -> Negotiate (Kerberos); keep CA on NTLM." "INFO" $OnLog
    Write-StepLog "  3. Central Admin -> Alternate Access Mappings (or Set-SPSiteUrl for HNSC) -> Verify FQDN URLs." "INFO" $OnLog
    Write-StepLog "  4. Central Admin -> User Policy ('SharePoint - 80') -> Grant Full Read to $domainNetBios\$acctCrawl." "INFO" $OnLog
    Write-StepLog "  5. SQL Server -> Grant dbcreator + securityadmin to $domainNetBios\$acctInstall, set MAXDOP=1, TCP port $sqlPort." "INFO" $OnLog
    if ($incSql -and $useGmsa -and -not [string]::IsNullOrWhiteSpace($sqlEngineClean)) {
        Write-StepLog "  6. SQL Server gMSA (ON SQL SERVER ONLY — NOT on SharePoint!): run 'Install-ADServiceAccount -Identity $sqlEngineClean' & 'Test-ADServiceAccount -Identity $sqlEngineClean', then assign '$domainNetBios\$sqlEngineClean`$' (blank password) in SQL Server Configuration Manager." "WARN" $OnLog
    }

    return [PSCustomObject]@{
        Success            = ($spnConflicts -eq 0)
        SpnConflicts       = $spnConflicts
        RegisteredHttpSpns = $registeredHttpSpns.ToArray()
        RegisteredSqlSpns  = $registeredSqlSpns.ToArray()
        Summary            = $(if ($spnConflicts -eq 0) { "Completed with 0 SPN conflicts." } else { "Completed with $spnConflicts SPN conflict(s)." })
    }
}

# ---------------------------------------------------------------------------
# Embedded WinForms GUI (Single-file, zero external dependencies, PL / EN)
# ---------------------------------------------------------------------------
function Show-SPF2013KerberosAdOuPicker {
    param(
        [System.Windows.Forms.Form]$Owner,
        [string]$DomainDn,
        [bool]$UseAdModule,
        [string]$CurrentOu,
        [bool]$IsPl
    )
    $ous = @(Get-SPF2013DomainOus -DomainDn $DomainDn -UseAdModule $UseAdModule)
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = if ($IsPl) { "Wybierz kontener OU w Active Directory" } else { "Select Active Directory OU" }
    $dlg.Size = New-Object System.Drawing.Size(560, 440)
    $dlg.MinimumSize = New-Object System.Drawing.Size(440, 340)
    $dlg.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $dlg.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $dlg.BackColor = [System.Drawing.Color]::FromArgb(248, 250, 252)

    $lblF = New-Object System.Windows.Forms.Label
    $lblF.Text = if ($IsPl) { "Filtruj OU (lub wpisz nową ścieżkę w głównym oknie):" } else { "Filter OUs (or type a new path directly in the main window):" }
    $lblF.Location = New-Object System.Drawing.Point(12, 10)
    $lblF.Size = New-Object System.Drawing.Size(520, 20)
    $dlg.Controls.Add($lblF)

    $txtF = New-Object System.Windows.Forms.TextBox
    $txtF.Location = New-Object System.Drawing.Point(12, 32)
    $txtF.Size = New-Object System.Drawing.Size(520, 24)
    $txtF.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $dlg.Controls.Add($txtF)

    $lb = New-Object System.Windows.Forms.ListBox
    $lb.Location = New-Object System.Drawing.Point(12, 62)
    $lb.Size = New-Object System.Drawing.Size(520, 290)
    $lb.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $lb.Font = New-Object System.Drawing.Font("Consolas", 9)
    $dlg.Controls.Add($lb)

    $populate = {
        param([string]$Filt)
        $lb.BeginUpdate()
        $lb.Items.Clear()
        foreach ($o in $ous) {
            if ([string]::IsNullOrWhiteSpace($Filt) -or ($o -like "*$Filt*")) {
                $null = $lb.Items.Add($o)
            }
        }
        if ($lb.Items.Count -gt 0) {
            $idx = $lb.FindStringExact($CurrentOu)
            if ($idx -ge 0) { $lb.SelectedIndex = $idx }
        }
        $lb.EndUpdate()
    }
    & $populate ""
    $txtF.add_TextChanged({ & $populate $txtF.Text.Trim() })
    $lb.add_DoubleClick({
        if ($lb.SelectedItem) {
            $dlg.Tag = [string]$lb.SelectedItem
            $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $dlg.Close()
        }
    })

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = if ($IsPl) { "Wybierz" } else { "Select" }
    $btnOk.Size = New-Object System.Drawing.Size(100, 30)
    $btnOk.Location = New-Object System.Drawing.Point(324, 360)
    $btnOk.Anchor = ([System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnOk.BackColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
    $btnOk.ForeColor = [System.Drawing.Color]::White
    $btnOk.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnOk.FlatAppearance.BorderSize = 0
    $btnOk.add_Click({
        if ($lb.SelectedItem) {
            $dlg.Tag = [string]$lb.SelectedItem
            $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $dlg.Close()
        }
    })
    $dlg.Controls.Add($btnOk)

    $btnCan = New-Object System.Windows.Forms.Button
    $btnCan.Text = if ($IsPl) { "Anuluj" } else { "Cancel" }
    $btnCan.Size = New-Object System.Drawing.Size(100, 30)
    $btnCan.Location = New-Object System.Drawing.Point(432, 360)
    $btnCan.Anchor = ([System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnCan.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dlg.Controls.Add($btnCan)

    $dlg.AcceptButton = $btnOk
    $dlg.CancelButton = $btnCan

    $chosen = $null
    if ($dlg.ShowDialog($Owner) -eq [System.Windows.Forms.DialogResult]::OK -and $dlg.Tag) {
        $chosen = [string]$dlg.Tag
    }
    $dlg.Dispose()
    return $chosen
}

function Show-SPF2013KerberosAdGui {
    param(
        [hashtable]$InitialSpec,
        [SecureString]$InitialPassword = $null,
        [SecureString]$InitialSqlPassword = $null,
        [string]$InitialLang = "Auto",
        [object]$OwnerForm = $null,
        [switch]$ReturnSpec
    )

    # Pause StrictMode while pumping WinForms UI messages so background timers/events on a parent WinForms host
    # (e.g. Show-SPInstallerGUI.ps1 when launched modally from Show-SPConfigWizard.ps1) never throw VariableIsUndefined.
    Set-StrictMode -Off
    try {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $isPl = switch ($InitialLang) {
        "PL" { $true }
        "EN" { $false }
        default {
            $uiCult = try { [System.Globalization.CultureInfo]::InstalledUICulture.Name } catch { "en-US" }
            ($uiCult -like "pl*")
        }
    }
    $script:KerberosGuiIsPl = $isPl
    $script:KerberosGuiBusy = $false
    $script:KerberosGuiEnv  = Get-SPF2013KerberosAdEnvironment
    $script:KerberosGuiLastPrefix = if ($InitialSpec.AccountPrefix) { ([string]$InitialSpec.AccountPrefix).Trim() } else { "sp-" }

    $Loc = {
        param([string]$Pl, [string]$En)
        if ($script:KerberosGuiIsPl) { return $Pl }
        return $En
    }

    $form = New-Object System.Windows.Forms.Form
    $form.Size = New-Object System.Drawing.Size(980, 844)
    $form.MinimumSize = New-Object System.Drawing.Size(900, 700)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $form.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)

    $toolTip = New-Object System.Windows.Forms.ToolTip
    $toolTip.AutoPopDelay = 20000
    $toolTip.InitialDelay = 250
    $toolTip.ReshowDelay  = 150
    $toolTip.ShowAlways   = $true

    # --- HEADER ---
    $pnlHeader = New-Object System.Windows.Forms.Panel
    $pnlHeader.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlHeader.Height = 68
    $pnlHeader.BackColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $form.Controls.Add($pnlHeader)

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 13.5, [System.Drawing.FontStyle]::Bold)
    $lblTitle.ForeColor = [System.Drawing.Color]::White
    $lblTitle.UseMnemonic = $false
    $lblTitle.AutoEllipsis = $true
    $lblTitle.Location = New-Object System.Drawing.Point(16, 8)
    $lblTitle.Size = New-Object System.Drawing.Size(780, 28)
    $lblTitle.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $pnlHeader.Controls.Add($lblTitle)

    $lblEnvBar = New-Object System.Windows.Forms.Label
    $lblEnvBar.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $lblEnvBar.ForeColor = [System.Drawing.Color]::FromArgb(186, 230, 253)
    $lblEnvBar.UseMnemonic = $false
    $lblEnvBar.AutoEllipsis = $true
    $lblEnvBar.Location = New-Object System.Drawing.Point(16, 38)
    $lblEnvBar.Size = New-Object System.Drawing.Size(780, 22)
    $lblEnvBar.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $pnlHeader.Controls.Add($lblEnvBar)

    $btnLang = New-Object System.Windows.Forms.Button
    $btnLang.Size = New-Object System.Drawing.Size(110, 28)
    $btnLang.Location = New-Object System.Drawing.Point(842, 18)
    $btnLang.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnLang.BackColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $btnLang.ForeColor = [System.Drawing.Color]::White
    $btnLang.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnLang.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
    $btnLang.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlHeader.Controls.Add($btnLang)

    # --- FOOTER ---
    $pnlFooter = New-Object System.Windows.Forms.Panel
    $pnlFooter.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlFooter.Height = 56
    $pnlFooter.BackColor = [System.Drawing.Color]::White
    $form.Controls.Add($pnlFooter)

    $pnlFooterLine = New-Object System.Windows.Forms.Panel
    $pnlFooterLine.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlFooterLine.Height = 1
    $pnlFooterLine.BackColor = [System.Drawing.Color]::FromArgb(203, 213, 225)
    $pnlFooter.Controls.Add($pnlFooterLine)

    $pbMain = New-Object System.Windows.Forms.ProgressBar
    $pbMain.Location = New-Object System.Drawing.Point(14, 12)
    $pbMain.Size = New-Object System.Drawing.Size(290, 14)
    $pbMain.Minimum = 0; $pbMain.Maximum = 100; $pbMain.Value = 0
    $pnlFooter.Controls.Add($pbMain)

    $lblFooterStatus = New-Object System.Windows.Forms.Label
    $lblFooterStatus.Location = New-Object System.Drawing.Point(14, 30)
    $lblFooterStatus.Size = New-Object System.Drawing.Size(486, 20)
    $lblFooterStatus.AutoEllipsis = $true
    $lblFooterStatus.UseMnemonic = $false
    $lblFooterStatus.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $lblFooterStatus.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $lblFooterStatus.ForeColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
    $pnlFooter.Controls.Add($lblFooterStatus)

    $btnWhatIf = New-Object System.Windows.Forms.Button
    $btnWhatIf.Size = New-Object System.Drawing.Size(156, 34)
    $btnWhatIf.Location = New-Object System.Drawing.Point(512, 11)
    $btnWhatIf.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnWhatIf.BackColor = [System.Drawing.Color]::FromArgb(254, 243, 199)
    $btnWhatIf.ForeColor = [System.Drawing.Color]::FromArgb(146, 64, 14)
    $btnWhatIf.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $btnWhatIf.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnWhatIf.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(245, 158, 11)
    $btnWhatIf.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlFooter.Controls.Add($btnWhatIf)

    $btnApply = New-Object System.Windows.Forms.Button
    $btnApply.Size = New-Object System.Drawing.Size(164, 34)
    $btnApply.Location = New-Object System.Drawing.Point(676, 11)
    $btnApply.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnApply.BackColor = [System.Drawing.Color]::FromArgb(5, 150, 105)
    $btnApply.ForeColor = [System.Drawing.Color]::White
    $btnApply.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $btnApply.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnApply.FlatAppearance.BorderSize = 0
    $btnApply.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlFooter.Controls.Add($btnApply)

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Size = New-Object System.Drawing.Size(104, 34)
    $btnClose.Location = New-Object System.Drawing.Point(848, 11)
    $btnClose.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Right)
    $btnClose.BackColor = [System.Drawing.Color]::FromArgb(51, 65, 85)
    $btnClose.ForeColor = [System.Drawing.Color]::White
    $btnClose.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $btnClose.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnClose.FlatAppearance.BorderSize = 0
    $btnClose.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnClose.add_Click({ $form.Close() })
    $pnlFooter.Controls.Add($btnClose)

    # --- TAB CONTROL ---
    $tabs = New-Object System.Windows.Forms.TabControl
    $tabs.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tabs.Padding = New-Object System.Drawing.Point(14, 5)
    $form.Controls.Add($tabs)
    $tabs.BringToFront()

    $tabCfg   = New-Object System.Windows.Forms.TabPage
    $tabCfg.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $tabCfg.AutoScroll = $true
    $tabCfg.Size = New-Object System.Drawing.Size(956, 610)

    $tabLog   = New-Object System.Windows.Forms.TabPage
    $tabLog.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $tabLog.Size = New-Object System.Drawing.Size(956, 610)

    $tabAudit = New-Object System.Windows.Forms.TabPage
    $tabAudit.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $tabAudit.Size = New-Object System.Drawing.Size(956, 610)

    $null = $tabs.TabPages.Add($tabCfg)
    $null = $tabs.TabPages.Add($tabLog)
    $null = $tabs.TabPages.Add($tabAudit)

    $gw = 924

    # ========================================================================
    # TAB 1: CONFIGURATION (Groups 1-4 with Section Enable Checkboxes)
    # ========================================================================
    $initIncOus   = if ($InitialSpec.ContainsKey('IncludeOus'))      { [bool]$InitialSpec.IncludeOus }      else { $true }
    $initIncAccts = if ($InitialSpec.ContainsKey('IncludeAccounts')) { [bool]$InitialSpec.IncludeAccounts } else { $true }
    $initIncHttp  = if ($InitialSpec.ContainsKey('IncludeHttpSpns')) { [bool]$InitialSpec.IncludeHttpSpns } else { $true }
    $initIncSql   = if ($InitialSpec.ContainsKey('IncludeSql'))      { [bool]$InitialSpec.IncludeSql }      else { $false }
    $initDelSpn   = if ($InitialSpec.ContainsKey('DelegateSpnToGroup')) { [bool]$InitialSpec.DelegateSpnToGroup } else { $false }
    $initDelScope = if ($InitialSpec.ContainsKey('SpnDelegateScope') -and [string]$InitialSpec.SpnDelegateScope -eq 'SharePointOu') { "SharePointOu" } else { "AppPool" }
    $initPfxTmp   = if ($InitialSpec.ContainsKey('AccountPrefix') -and $InitialSpec.AccountPrefix) { ([string]$InitialSpec.AccountPrefix).Trim() } else { "sp-" }
    $initDelGrp   = if ($InitialSpec.ContainsKey('SpnDelegateGroup') -and -not [string]::IsNullOrWhiteSpace([string]$InitialSpec.SpnDelegateGroup)) { ([string]$InitialSpec.SpnDelegateGroup).Trim() } else { "${initPfxTmp}admins" }

    $mkGroupCheck = {
        param([int]$X, [int]$Y, [bool]$Checked)
        $cb = New-Object System.Windows.Forms.CheckBox
        $cb.Location = New-Object System.Drawing.Point($X, $Y)
        $cb.AutoSize = $true
        $cb.UseMnemonic = $false
        $cb.Checked = $Checked
        $cb.BackColor = $tabCfg.BackColor
        $cb.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
        $cb.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
        $cb.Cursor = [System.Windows.Forms.Cursors]::Hand
        $tabCfg.Controls.Add($cb)
        return $cb
    }

    # Group 1: OUs & Account Prefix
    $grpOu = New-Object System.Windows.Forms.GroupBox
    $grpOu.Text = " "
    $grpOu.Location = New-Object System.Drawing.Point(12, 12)
    $grpOu.Size = New-Object System.Drawing.Size($gw, 114)
    $grpOu.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $grpOu.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $tabCfg.Controls.Add($grpOu)
    $chkSecOus = & $mkGroupCheck 22 6 $initIncOus
    $chkSecOus.BringToFront()

    $mkLbl = {
        param([System.Windows.Forms.Control]$Parent, [int]$X, [int]$Y, [int]$W, [int]$H = 22)
        $l = New-Object System.Windows.Forms.Label
        $l.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
        $l.ForeColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
        $l.UseMnemonic = $false
        $l.Location = New-Object System.Drawing.Point($X, $Y)
        $l.Size = New-Object System.Drawing.Size($W, $H)
        $Parent.Controls.Add($l)
        return $l
    }
    $mkTxt = {
        param([System.Windows.Forms.Control]$Parent, [int]$X, [int]$Y, [int]$W, [string]$Val = "", [bool]$AnchorRight = $false)
        $tb = New-Object System.Windows.Forms.TextBox
        $tb.Font = New-Object System.Drawing.Font("Segoe UI", 9)
        $tb.Location = New-Object System.Drawing.Point($X, $Y)
        $tb.Size = New-Object System.Drawing.Size($W, 23)
        $tb.Text = $Val
        if ($AnchorRight) {
            $tb.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
        }
        $Parent.Controls.Add($tb)
        return $tb
    }

    $lblSpOu   = & $mkLbl $grpOu 14 25 145
    $txtSpOu   = & $mkTxt $grpOu 162 22 ($gw - 294) ([string]$InitialSpec.SharePointOu) $false
    $btnPickSpOu = New-Object System.Windows.Forms.Button
    $btnPickSpOu.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $btnPickSpOu.Location = New-Object System.Drawing.Point(($gw - 124), 21)
    $btnPickSpOu.Size = New-Object System.Drawing.Size(110, 25)
    $btnPickSpOu.BackColor = [System.Drawing.Color]::White
    $btnPickSpOu.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnPickSpOu.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnPickSpOu.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpOu.Controls.Add($btnPickSpOu)

    $lblSqlOu  = & $mkLbl $grpOu 14 54 145
    $txtSqlOu  = & $mkTxt $grpOu 162 51 ($gw - 294) ([string]$InitialSpec.SqlOu) $false
    $btnPickSqlOu = New-Object System.Windows.Forms.Button
    $btnPickSqlOu.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $btnPickSqlOu.Location = New-Object System.Drawing.Point(($gw - 124), 50)
    $btnPickSqlOu.Size = New-Object System.Drawing.Size(110, 25)
    $btnPickSqlOu.BackColor = [System.Drawing.Color]::White
    $btnPickSqlOu.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnPickSqlOu.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnPickSqlOu.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpOu.Controls.Add($btnPickSqlOu)

    $lblPrefix = & $mkLbl $grpOu 14 83 145
    $txtPrefix = & $mkTxt $grpOu 162 80 120 $script:KerberosGuiLastPrefix $false
    $btnApplyPrefix = New-Object System.Windows.Forms.Button
    $btnApplyPrefix.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $btnApplyPrefix.Location = New-Object System.Drawing.Point(290, 79)
    $btnApplyPrefix.Size = New-Object System.Drawing.Size(136, 25)
    $btnApplyPrefix.BackColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
    $btnApplyPrefix.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnApplyPrefix.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnApplyPrefix.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(56, 189, 248)
    $btnApplyPrefix.Cursor = [System.Windows.Forms.Cursors]::Hand
    $grpOu.Controls.Add($btnApplyPrefix)

    $lblOuHint = & $mkLbl $grpOu 436 83 ($gw - 450) 20
    $lblOuHint.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $lblOuHint.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)

    # Group 2: 6 SharePoint Service Accounts + Password
    $grpAccts = New-Object System.Windows.Forms.GroupBox
    $grpAccts.Text = " "
    $grpAccts.Location = New-Object System.Drawing.Point(12, 134)
    $grpAccts.Size = New-Object System.Drawing.Size($gw, 178)
    $grpAccts.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $grpAccts.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $tabCfg.Controls.Add($grpAccts)
    $chkSecAccts = & $mkGroupCheck 22 128 $initIncAccts
    $chkSecAccts.BringToFront()

    $initP = $script:KerberosGuiLastPrefix
    $valInstall  = if ($InitialSpec.InstallAccount)  { [string]$InitialSpec.InstallAccount }  else { "${initP}installer" }
    $valFarm     = if ($InitialSpec.FarmAccount)     { [string]$InitialSpec.FarmAccount }     else { "${initP}farm" }
    $valAppPool  = if ($InitialSpec.AppPoolAccount)  { [string]$InitialSpec.AppPoolAccount }  else { "${initP}apppool" }
    $valServices = if ($InitialSpec.ServicesAccount) { [string]$InitialSpec.ServicesAccount } else { "${initP}services" }
    $valSearch   = if ($InitialSpec.SearchAccount)   { [string]$InitialSpec.SearchAccount }   else { "${initP}search" }
    $valCrawl    = if ($InitialSpec.CrawlAccount)    { [string]$InitialSpec.CrawlAccount }    else { "${initP}crawl" }

    $lblAccInstall  = & $mkLbl $grpAccts 14 25 244
    $txtAccInstall  = & $mkTxt $grpAccts 260 22 180 $valInstall $false
    $lblAccServices = & $mkLbl $grpAccts 456 25 254
    $txtAccServices = & $mkTxt $grpAccts 712 22 190 $valServices $false

    $lblAccFarm     = & $mkLbl $grpAccts 14 53 244
    $txtAccFarm     = & $mkTxt $grpAccts 260 50 180 $valFarm $false
    $lblAccSearch   = & $mkLbl $grpAccts 456 53 254
    $txtAccSearch   = & $mkTxt $grpAccts 712 50 190 $valSearch $false

    $lblAccAppPool  = & $mkLbl $grpAccts 14 81 244
    $txtAccAppPool  = & $mkTxt $grpAccts 260 78 180 $valAppPool $false
    $lblAccCrawl    = & $mkLbl $grpAccts 456 81 254
    $txtAccCrawl    = & $mkTxt $grpAccts 712 78 190 $valCrawl $false

    $initPlainPwd = if ($null -ne $InitialPassword) { ConvertFrom-SecureStringToPlain -Secret $InitialPassword } else { "" }
    $lblPwd1 = & $mkLbl $grpAccts 14 116 145
    $txtPwd1 = & $mkTxt $grpAccts 162 113 185 $initPlainPwd $false
    $txtPwd1.UseSystemPasswordChar = $true

    $lblPwd2 = & $mkLbl $grpAccts 358 116 120
    $txtPwd2 = & $mkTxt $grpAccts 480 113 185 $initPlainPwd $false
    $txtPwd2.UseSystemPasswordChar = $true

    $chkShowPwd = New-Object System.Windows.Forms.CheckBox
    $chkShowPwd.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkShowPwd.Location = New-Object System.Drawing.Point(675, 114)
    $chkShowPwd.Size = New-Object System.Drawing.Size(102, 22)
    $chkShowPwd.add_CheckedChanged({
        $hide = (-not $chkShowPwd.Checked)
        $txtPwd1.UseSystemPasswordChar = $hide
        $txtPwd2.UseSystemPasswordChar = $hide
    })
    $grpAccts.Controls.Add($chkShowPwd)

    $btnGenPwd = New-Object System.Windows.Forms.Button
    $btnGenPwd.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $btnGenPwd.Location = New-Object System.Drawing.Point(782, 112)
    $btnGenPwd.Size = New-Object System.Drawing.Size(120, 25)
    $btnGenPwd.BackColor = [System.Drawing.Color]::White
    $btnGenPwd.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnGenPwd.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnGenPwd.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnGenPwd.add_Click({
        $gen = New-SPF2013RandomPassword -Length 16
        $txtPwd1.Text = $gen
        $txtPwd2.Text = $gen
        $chkShowPwd.Checked = $true
    })
    $grpAccts.Controls.Add($btnGenPwd)

    $chkResetPwd = New-Object System.Windows.Forms.CheckBox
    $chkResetPwd.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkResetPwd.Location = New-Object System.Drawing.Point(162, 145)
    $chkResetPwd.Size = New-Object System.Drawing.Size(270, 22)
    $chkResetPwd.Checked = [bool]$InitialSpec.ResetExistingPasswords
    $grpAccts.Controls.Add($chkResetPwd)

    $lblPwdHint = & $mkLbl $grpAccts 440 147 ($gw - 454) 22
    $lblPwdHint.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $lblPwdHint.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)

    # Group 3: WFE Hosts, Additional HTTP Hosts (HNSC / Host Headers), Search Hosts
    $grpHosts = New-Object System.Windows.Forms.GroupBox
    $grpHosts.Text = " "
    $grpHosts.Location = New-Object System.Drawing.Point(12, 320)
    $grpHosts.Size = New-Object System.Drawing.Size($gw, 130)
    $grpHosts.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $grpHosts.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $tabCfg.Controls.Add($grpHosts)
    $chkSecHttpSpns = & $mkGroupCheck 22 314 $initIncHttp
    $chkSecHttpSpns.BringToFront()

    $lblWfe  = & $mkLbl $grpHosts 14 25 220
    $txtWfe  = & $mkTxt $grpHosts 236 22 ($gw - 250) ((@($InitialSpec.WfeHostNames) -join ", ")) $false

    $lblAddH = & $mkLbl $grpHosts 14 55 220
    $txtAddH = & $mkTxt $grpHosts 236 52 ($gw - 250) ((@($InitialSpec.AdditionalWebHosts) -join ", ")) $false

    $lblSrch = & $mkLbl $grpHosts 14 85 220
    $txtSrch = & $mkTxt $grpHosts 236 82 ($gw - 250) ((@($InitialSpec.SearchHostNames) -join ", ")) $false

    $lblHostHint = & $mkLbl $grpHosts 14 108 ($gw - 28) 18
    $lblHostHint.AutoEllipsis = $true
    $lblHostHint.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $lblHostHint.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)

    # Group 4: SQL Server, gMSA & Kerberos Delegation (unchecked by default)
    $grpSql = New-Object System.Windows.Forms.GroupBox
    $grpSql.Text = " "
    $grpSql.Location = New-Object System.Drawing.Point(12, 458)
    $grpSql.Size = New-Object System.Drawing.Size($gw, 166)
    $grpSql.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $grpSql.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $tabCfg.Controls.Add($grpSql)
    $chkSecSql = & $mkGroupCheck 22 452 $initIncSql
    $chkSecSql.BringToFront()

    $lblSqlHost = & $mkLbl $grpSql 14 25 145
    $txtSqlHost = & $mkTxt $grpSql 162 22 220 ([string]$InitialSpec.SqlServerHost) $false

    $lblSqlPort = & $mkLbl $grpSql 394 25 76
    $txtSqlPort = & $mkTxt $grpSql 472 22 76 ([string]$InitialSpec.SqlPort) $false

    $lblSqlInst = & $mkLbl $grpSql 564 25 130
    $txtSqlInst = & $mkTxt $grpSql 696 22 206 ([string]$InitialSpec.SqlInstanceName) $false

    $chkGmsa = New-Object System.Windows.Forms.CheckBox
    $chkGmsa.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $chkGmsa.Location = New-Object System.Drawing.Point(16, 54)
    $chkGmsa.Size = New-Object System.Drawing.Size(270, 22)
    $chkGmsa.Checked = [bool]$InitialSpec.UseSqlGmsa
    $grpSql.Controls.Add($chkGmsa)

    $lblSqlEng = & $mkLbl $grpSql 296 55 125
    $txtSqlEng = & $mkTxt $grpSql 424 52 170 ([string]$InitialSpec.SqlEngineAccount) $false

    $lblSqlAgt = & $mkLbl $grpSql 608 55 120
    $txtSqlAgt = & $mkTxt $grpSql 730 52 172 ([string]$InitialSpec.SqlAgentAccount) $false

    # Dedicated SQL account password row (enabled ONLY when Group 4 is checked AND gMSA is unchecked)
    $initPlainSqlPwd = if ($null -ne $InitialSqlPassword) { ConvertFrom-SecureStringToPlain -Secret $InitialSqlPassword } else { "" }
    $lblSqlPwd1 = & $mkLbl $grpSql 14 86 145
    $txtSqlPwd1 = & $mkTxt $grpSql 162 83 185 $initPlainSqlPwd $false
    $txtSqlPwd1.UseSystemPasswordChar = $true

    $lblSqlPwd2 = & $mkLbl $grpSql 358 86 120
    $txtSqlPwd2 = & $mkTxt $grpSql 480 83 185 $initPlainSqlPwd $false
    $txtSqlPwd2.UseSystemPasswordChar = $true

    $chkShowSqlPwd = New-Object System.Windows.Forms.CheckBox
    $chkShowSqlPwd.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkShowSqlPwd.Location = New-Object System.Drawing.Point(675, 84)
    $chkShowSqlPwd.Size = New-Object System.Drawing.Size(102, 22)
    $chkShowSqlPwd.add_CheckedChanged({
        $hideSql = (-not $chkShowSqlPwd.Checked)
        $txtSqlPwd1.UseSystemPasswordChar = $hideSql
        $txtSqlPwd2.UseSystemPasswordChar = $hideSql
    })
    $grpSql.Controls.Add($chkShowSqlPwd)

    $btnGenSqlPwd = New-Object System.Windows.Forms.Button
    $btnGenSqlPwd.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $btnGenSqlPwd.Location = New-Object System.Drawing.Point(782, 82)
    $btnGenSqlPwd.Size = New-Object System.Drawing.Size(120, 25)
    $btnGenSqlPwd.BackColor = [System.Drawing.Color]::White
    $btnGenSqlPwd.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnGenSqlPwd.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnGenSqlPwd.Cursor = [System.Windows.Forms.Cursors]::Hand
    $btnGenSqlPwd.add_Click({
        $genSql = New-SPF2013RandomPassword -Length 16
        $txtSqlPwd1.Text = $genSql
        $txtSqlPwd2.Text = $genSql
        $chkShowSqlPwd.Checked = $true
    })
    $grpSql.Controls.Add($btnGenSqlPwd)

    $chkDeleg = New-Object System.Windows.Forms.CheckBox
    $chkDeleg.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkDeleg.Location = New-Object System.Drawing.Point(16, 115)
    $chkDeleg.Size = New-Object System.Drawing.Size(390, 22)
    $chkDeleg.Checked = [bool]$InitialSpec.ConfigureConstrainedDelegation
    $grpSql.Controls.Add($chkDeleg)

    $chkProto = New-Object System.Windows.Forms.CheckBox
    $chkProto.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkProto.Location = New-Object System.Drawing.Point(424, 115)
    $chkProto.Size = New-Object System.Drawing.Size(270, 22)
    $chkProto.Checked = [bool]$InitialSpec.UseProtocolTransition
    $chkProto.Enabled = $chkDeleg.Checked
    $grpSql.Controls.Add($chkProto)

    $lblSqlHint = & $mkLbl $grpSql 16 140 ($gw - 30) 20
    $lblSqlHint.AutoEllipsis = $true
    $lblSqlHint.Font = New-Object System.Drawing.Font("Segoe UI", 8)
    $lblSqlHint.ForeColor = [System.Drawing.Color]::FromArgb(100, 116, 139)

    # Group 5: Optional SPN Write Delegation (dsacls RPWP;servicePrincipalName) for SharePoint Admins AD Group
    $grpSpnDel = New-Object System.Windows.Forms.GroupBox
    $grpSpnDel.Text = " "
    $grpSpnDel.Location = New-Object System.Drawing.Point(12, 632)
    $grpSpnDel.Size = New-Object System.Drawing.Size($gw, 54)
    $grpSpnDel.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 9, [System.Drawing.FontStyle]::Bold)
    $grpSpnDel.ForeColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $tabCfg.Controls.Add($grpSpnDel)
    $chkDelegateSpn = & $mkGroupCheck 22 626 $initDelSpn
    $chkDelegateSpn.BringToFront()

    $lblSpnDelGrp = & $mkLbl $grpSpnDel 14 24 128
    $txtSpnDelGrp = & $mkTxt $grpSpnDel 144 21 210 $initDelGrp $false

    $lblSpnDelScope = & $mkLbl $grpSpnDel 370 24 64
    $cmbSpnDelScope = New-Object System.Windows.Forms.ComboBox
    $cmbSpnDelScope.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $cmbSpnDelScope.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmbSpnDelScope.Location = New-Object System.Drawing.Point(436, 20)
    $cmbSpnDelScope.Size = New-Object System.Drawing.Size(($gw - 450), 24)
    $null = $cmbSpnDelScope.Items.Add("AppPool")
    $null = $cmbSpnDelScope.Items.Add("SharePointOu")
    $cmbSpnDelScope.SelectedIndex = if ($initDelScope -eq "SharePointOu") { 1 } else { 0 }
    $grpSpnDel.Controls.Add($cmbSpnDelScope)

    $chkSkipDup = New-Object System.Windows.Forms.CheckBox
    $chkSkipDup.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkSkipDup.Location = New-Object System.Drawing.Point(16, 692)
    $chkSkipDup.Size = New-Object System.Drawing.Size(380, 22)
    $chkSkipDup.Checked = [bool]$InitialSpec.SkipSpnDuplicateCheck
    $tabCfg.Controls.Add($chkSkipDup)

    $chkCreateKds = New-Object System.Windows.Forms.CheckBox
    $chkCreateKds.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
    $chkCreateKds.Location = New-Object System.Drawing.Point(416, 692)
    $chkCreateKds.Size = New-Object System.Drawing.Size(500, 22)
    $chkCreateKds.Checked = if ($InitialSpec.ContainsKey('CreateKdsRootKey')) { [bool]$InitialSpec.CreateKdsRootKey } else { $false }
    $tabCfg.Controls.Add($chkCreateKds)

    # ========================================================================
    # TAB 2: EXECUTION LOG & CLI PREVIEW
    # ========================================================================
    $pnlLogTop = New-Object System.Windows.Forms.Panel
    $pnlLogTop.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlLogTop.Height = 38
    $pnlLogTop.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $tabLog.Controls.Add($pnlLogTop)

    $script:KerberosGuiShowingManualScript = $false

    $btnShowManualCmds = New-Object System.Windows.Forms.Button
    $btnShowManualCmds.Location = New-Object System.Drawing.Point(12, 6)
    $btnShowManualCmds.Size = New-Object System.Drawing.Size(236, 26)
    $btnShowManualCmds.BackColor = [System.Drawing.Color]::FromArgb(219, 234, 254)
    $btnShowManualCmds.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175)
    $btnShowManualCmds.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnShowManualCmds.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnShowManualCmds.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(59, 130, 246)
    $btnShowManualCmds.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlLogTop.Controls.Add($btnShowManualCmds)

    $btnCopyLog = New-Object System.Windows.Forms.Button
    $btnCopyLog.Location = New-Object System.Drawing.Point(256, 6)
    $btnCopyLog.Size = New-Object System.Drawing.Size(142, 26)
    $btnCopyLog.BackColor = [System.Drawing.Color]::White
    $btnCopyLog.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCopyLog.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnCopyLog.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlLogTop.Controls.Add($btnCopyLog)

    $btnSaveLog = New-Object System.Windows.Forms.Button
    $btnSaveLog.Location = New-Object System.Drawing.Point(406, 6)
    $btnSaveLog.Size = New-Object System.Drawing.Size(154, 26)
    $btnSaveLog.BackColor = [System.Drawing.Color]::White
    $btnSaveLog.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnSaveLog.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnSaveLog.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlLogTop.Controls.Add($btnSaveLog)

    $btnClearLog = New-Object System.Windows.Forms.Button
    $btnClearLog.Location = New-Object System.Drawing.Point(568, 6)
    $btnClearLog.Size = New-Object System.Drawing.Size(96, 26)
    $btnClearLog.BackColor = [System.Drawing.Color]::White
    $btnClearLog.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnClearLog.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(148, 163, 184)
    $btnClearLog.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlLogTop.Controls.Add($btnClearLog)

    $pnlCliBar = New-Object System.Windows.Forms.Panel
    $pnlCliBar.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlCliBar.Size = New-Object System.Drawing.Size(956, 76)
    $pnlCliBar.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $tabLog.Controls.Add($pnlCliBar)

    $lblCliHdr = & $mkLbl $pnlCliBar 12 4 600 18
    $lblCliHdr.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)

    $txtCliPreview = New-Object System.Windows.Forms.TextBox
    $txtCliPreview.Multiline = $true
    $txtCliPreview.ReadOnly = $true
    $txtCliPreview.WordWrap = $true
    $txtCliPreview.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    $txtCliPreview.Font = New-Object System.Drawing.Font("Consolas", 8.5)
    $txtCliPreview.BackColor = [System.Drawing.Color]::FromArgb(30, 41, 59)
    $txtCliPreview.ForeColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $txtCliPreview.Location = New-Object System.Drawing.Point(12, 24)
    $txtCliPreview.Size = New-Object System.Drawing.Size(790, 44)
    $pnlCliBar.Controls.Add($txtCliPreview)

    $btnCopyCli = New-Object System.Windows.Forms.Button
    $btnCopyCli.Location = New-Object System.Drawing.Point(810, 24)
    $btnCopyCli.Size = New-Object System.Drawing.Size(134, 44)
    $btnCopyCli.BackColor = [System.Drawing.Color]::FromArgb(224, 242, 254)
    $btnCopyCli.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
    $btnCopyCli.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.5, [System.Drawing.FontStyle]::Bold)
    $btnCopyCli.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnCopyCli.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(56, 189, 248)
    $btnCopyCli.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlCliBar.Controls.Add($btnCopyCli)

    $rtbLog = New-Object System.Windows.Forms.RichTextBox
    $rtbLog.Dock = [System.Windows.Forms.DockStyle]::Fill
    $rtbLog.ReadOnly = $true
    $rtbLog.WordWrap = $false
    $rtbLog.BackColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
    $rtbLog.ForeColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
    $rtbLog.Font = New-Object System.Drawing.Font("Consolas", 9.25)
    $rtbLog.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $tabLog.Controls.Add($rtbLog)
    $rtbLog.BringToFront()

    # ========================================================================
    # TAB 3: READ-ONLY AD & SPN AUDIT
    # ========================================================================
    $pnlAuditTop = New-Object System.Windows.Forms.Panel
    $pnlAuditTop.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlAuditTop.Height = 42
    $pnlAuditTop.BackColor = [System.Drawing.Color]::FromArgb(241, 245, 249)
    $tabAudit.Controls.Add($pnlAuditTop)

    $btnScanAudit = New-Object System.Windows.Forms.Button
    $btnScanAudit.Location = New-Object System.Drawing.Point(12, 7)
    $btnScanAudit.Size = New-Object System.Drawing.Size(210, 28)
    $btnScanAudit.BackColor = [System.Drawing.Color]::FromArgb(2, 132, 199)
    $btnScanAudit.ForeColor = [System.Drawing.Color]::White
    $btnScanAudit.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $btnScanAudit.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnScanAudit.FlatAppearance.BorderSize = 0
    $btnScanAudit.Cursor = [System.Windows.Forms.Cursors]::Hand
    $pnlAuditTop.Controls.Add($btnScanAudit)

    $lblAuditSummary = & $mkLbl $pnlAuditTop 232 11 700 22
    $lblAuditSummary.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 8.75, [System.Drawing.FontStyle]::Bold)
    $lblAuditSummary.AutoEllipsis = $true

    $lvAudit = New-Object System.Windows.Forms.ListView
    $lvAudit.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lvAudit.View = [System.Windows.Forms.View]::Details
    $lvAudit.FullRowSelect = $true
    $lvAudit.GridLines = $true
    $lvAudit.Font = New-Object System.Drawing.Font("Segoe UI", 8.75)
    $null = $lvAudit.Columns.Add("Category", 95)
    $null = $lvAudit.Columns.Add("Object / SPN", 240)
    $null = $lvAudit.Columns.Add("State", 88)
    $null = $lvAudit.Columns.Add("Details", 500)
    $tabAudit.Controls.Add($lvAudit)
    $lvAudit.BringToFront()

    # --- HELPERS INSIDE GUI ---
    $GetSpecFromUi = {
        param([bool]$Sim = $false)
        $pNum = 1433
        $null = [int]::TryParse($txtSqlPort.Text.Trim(), [ref]$pNum)
        if ($pNum -lt 1 -or $pNum -gt 65535) { $pNum = 1433 }
        return @{
            IncludeOus                     = [bool]$chkSecOus.Checked
            IncludeAccounts                = [bool]$chkSecAccts.Checked
            IncludeHttpSpns                = [bool]$chkSecHttpSpns.Checked
            IncludeSql                     = [bool]$chkSecSql.Checked
            SharePointOu                   = $txtSpOu.Text.Trim()
            SqlOu                          = $txtSqlOu.Text.Trim()
            AccountPrefix                  = $txtPrefix.Text.Trim()
            InstallAccount                 = $txtAccInstall.Text.Trim()
            FarmAccount                    = $txtAccFarm.Text.Trim()
            AppPoolAccount                 = $txtAccAppPool.Text.Trim()
            ServicesAccount                = $txtAccServices.Text.Trim()
            SearchAccount                  = $txtAccSearch.Text.Trim()
            CrawlAccount                   = $txtAccCrawl.Text.Trim()
            WfeHostNames                   = @(Split-SPF2013HostList -RawItems @($txtWfe.Text))
            AdditionalWebHosts             = @(Split-SPF2013HostList -RawItems @($txtAddH.Text))
            SearchHostNames                = @(Split-SPF2013HostList -RawItems @($txtSrch.Text))
            SqlServerHost                  = $txtSqlHost.Text.Trim()
            SqlPort                        = $pNum
            SqlInstanceName                = $txtSqlInst.Text.Trim()
            UseSqlGmsa                     = [bool]$chkGmsa.Checked
            SqlEngineAccount               = $txtSqlEng.Text.Trim()
            SqlAgentAccount                = $txtSqlAgt.Text.Trim()
            ConfigureConstrainedDelegation = [bool]$chkDeleg.Checked
            UseProtocolTransition          = [bool]$chkProto.Checked
            ResetExistingPasswords         = [bool]$chkResetPwd.Checked
            SkipSpnDuplicateCheck          = [bool]$chkSkipDup.Checked
            CreateKdsRootKey               = [bool]$chkCreateKds.Checked
            DelegateSpnToGroup             = [bool]$chkDelegateSpn.Checked
            SpnDelegateGroup               = $txtSpnDelGrp.Text.Trim()
            SpnDelegateScope               = $(if ($cmbSpnDelScope.SelectedIndex -eq 1) { "SharePointOu" } else { "AppPool" })
            SimulateOnly                   = $Sim
        }
    }

    $RefreshCliPreview = {
        $spNow = & $GetSpecFromUi $false
        $txtCliPreview.Text = Build-SPF2013KerberosAdCliPreview -Spec $spNow
    }

    $AppendLog = {
        param([string]$Msg, [string]$Lvl = "INFO")
        $clr = switch ($Lvl) {
            "OK"     { [System.Drawing.Color]::FromArgb(74, 222, 128) }
            "WARN"   { [System.Drawing.Color]::FromArgb(251, 191, 36) }
            "ERR"    { [System.Drawing.Color]::FromArgb(248, 113, 113) }
            "WHATIF" { [System.Drawing.Color]::FromArgb(192, 132, 252) }
            default  { [System.Drawing.Color]::FromArgb(125, 211, 252) }
        }
        $ts = (Get-Date).ToString("HH:mm:ss")
        $line = if ([string]::IsNullOrEmpty($Msg)) { "`r`n" } else { "[$ts][$Lvl] $Msg`r`n" }
        $rtbLog.SelectionStart = $rtbLog.TextLength
        $rtbLog.SelectionLength = 0
        $rtbLog.SelectionColor = $clr
        $rtbLog.AppendText($line)
        $rtbLog.ScrollToCaret()
        [System.Windows.Forms.Application]::DoEvents()
    }

    $RefreshHostTooltips = {
        $domNb  = if ($script:KerberosGuiEnv -and $script:KerberosGuiEnv.DomainNetBios) { [string]$script:KerberosGuiEnv.DomainNetBios } else { "DOMENA" }
        $domDns = if ($script:KerberosGuiEnv -and $script:KerberosGuiEnv.DomainDns)     { [string]$script:KerberosGuiEnv.DomainDns }     else { "pgg.pl" }
        $apAcc  = if (-not [string]::IsNullOrWhiteSpace($txtAccAppPool.Text)) { "$domNb\$($txtAccAppPool.Text.Trim())" } else { "$domNb\sp-apppool" }
        $fmAcc  = if (-not [string]::IsNullOrWhiteSpace($txtAccFarm.Text))    { "$domNb\$($txtAccFarm.Text.Trim())" }    else { "$domNb\sp-farm" }
        $srAcc  = if (-not [string]::IsNullOrWhiteSpace($txtAccSearch.Text))  { "$domNb\$($txtAccSearch.Text.Trim())" }  else { "$domNb\sp-search" }
        $crAcc  = if (-not [string]::IsNullOrWhiteSpace($txtAccCrawl.Text))   { "$domNb\$($txtAccCrawl.Text.Trim())" }   else { "$domNb\sp-crawl" }

        $tipWfe = & $Loc `
            "Wpisz TYLKO JEDNĄ nazwę na serwer WFE — krótką (np. SP13-WFE01) LUB pełną FQDN (np. sp13-wfe01.$domDns).`nNIE musisz wpisywać obu wersji! Dla każdego serwera skrypt automatycznie doda oba SPN na koncie Web AppPool: $apAcc`n  • HTTP/SP13-WFE01  (bez FQDN)`n  • HTTP/sp13-wfe01.$domDns  (z FQDN)`n(Konto farmy $fmAcc celowo NIE dostaje HTTP SPN, aby Centralna Administracja :8080 pozostała na NTLM.)`n`nPrzykłady (wiele serwerów rozdziel przecinkiem):`n  • 1 serwer: SP13-WFE01`n  • 2 serwery: SP13-WFE01, SP13-WFE02`n  • Lub w formie FQDN: sp13-wfe01.$domDns, sp13-wfe02.$domDns" `
            "Enter ONLY ONE name per WFE server — short (e.g. SP13-WFE01) OR full FQDN (e.g. sp13-wfe01.$domDns).`nDo NOT enter both forms! For each server, the script automatically registers BOTH SPNs on Web AppPool: $apAcc`n  • HTTP/SP13-WFE01  (short)`n  • HTTP/sp13-wfe01.$domDns  (FQDN)`n(Farm account $fmAcc intentionally gets NO HTTP SPN so Central Admin :8080 stays on NTLM.)`n`nExamples (comma-separated for multiple servers):`n  • 1 server: SP13-WFE01`n  • 2 servers: SP13-WFE01, SP13-WFE02`n  • Or using FQDNs: sp13-wfe01.$domDns, sp13-wfe02.$domDns"

        $tipAddH = & $Loc `
            "Wpisz TYLKO JEDNĄ nazwę na witrynę HNSC / alias DNS — krótką (np. intranet) LUB pełną FQDN (np. biuro.$domDns).`nNIE musisz wpisywać osobno wersji bez FQDN i z FQDN! Dla każdego wpisu skrypt automatycznie utworzy oba SPN na koncie Web AppPool: $apAcc`n  • HTTP/BIURO  (bez FQDN)`n  • HTTP/biuro.$domDns  (z FQDN)`n`nPrzykłady (rozdziel przecinkiem):`n  • Witryny HNSC: biuro.$domDns, hr.$domDns, podatki.$domDns`n  • Krótkie aliasy (domena .$domDns zostanie dopisana automatycznie): intranet, portal`n  • Z adresem URL (http(s):// zostanie odcięte): https://biuro.$domDns, https://hr.$domDns" `
            "Enter ONLY ONE name per HNSC site / DNS alias — short (e.g. intranet) OR full FQDN (e.g. biuro.$domDns).`nDo NOT enter both short and FQDN forms! For each entry, the script automatically registers BOTH SPNs on Web AppPool: $apAcc`n  • HTTP/BIURO  (short)`n  • HTTP/biuro.$domDns  (FQDN)`n`nExamples (comma-separated):`n  • HNSC sites: biuro.$domDns, hr.$domDns, podatki.$domDns`n  • Short aliases (.$domDns is appended automatically): intranet, portal`n  • With URL scheme (http(s):// stripped): https://biuro.$domDns, https://hr.$domDns"

        $tipSrch = & $Loc `
            "Opcjonalna lista dedykowanych serwerów Search (wystarczy 1 nazwa na serwer, np. SP13-SRCH01).`nUWAGA: Ten wiersz NIE rejestruje żadnych HTTP SPN — służy wyłącznie do podsumowania architektury oraz listy portów zapory (TCP 32843–32845, 16500–16519, 22233–22236, 808 + ICMPv4).`nUsługi Search pracują na kontach: $srAcc (OSearch15) oraz $crAcc (Crawler — bez HTTP SPN).`n`nPrzykłady:`n  • 1 serwer Search: SP13-SRCH01`n  • 2 serwery Search: SP13-SRCH01, SP13-SRCH02`n  • Farma 1-serwerowa / brak osobnego Search: pozostaw puste" `
            "Optional list of dedicated Search servers (enter 1 name per server, e.g. SP13-SRCH01).`nNOTE: This field does NOT register HTTP SPNs — it is used only for the architecture summary and firewall port checklist (TCP 32843–32845, 16500–16519, 22233–22236, 808 + ICMPv4).`nSearch services run under: $srAcc (OSearch15) and $crAcc (Crawler — no HTTP SPN).`n`nExamples:`n  • 1 Search server: SP13-SRCH01`n  • 2 Search servers: SP13-SRCH01, SP13-SRCH02`n  • Single-server farm / no dedicated Search: leave empty"

        $tipWfe  = Format-SPF2013ToolTipText -Text $tipWfe
        $tipAddH = Format-SPF2013ToolTipText -Text $tipAddH
        $tipSrch = Format-SPF2013ToolTipText -Text $tipSrch

        $toolTip.SetToolTip($lblWfe,  $tipWfe)
        $toolTip.SetToolTip($txtWfe,  $tipWfe)
        $toolTip.SetToolTip($lblAddH, $tipAddH)
        $toolTip.SetToolTip($txtAddH, $tipAddH)
        $toolTip.SetToolTip($lblSrch, $tipSrch)
        $toolTip.SetToolTip($txtSrch, $tipSrch)

        # Live detected FQDN & exact generated HTTP SPN preview inside Group 3
        $detFqdnDisp = if ($script:KerberosGuiEnv -and -not [string]::IsNullOrWhiteSpace([string]$script:KerberosGuiEnv.DomainDns)) {
            [string]$script:KerberosGuiEnv.DomainDns
        } else {
            & $Loc "(nie wykryto — host poza domeną AD)" "(not detected — not domain-joined)"
        }
        $prevSpns = New-Object 'System.Collections.Generic.List[string]'
        $allPrevHosts = @(Split-SPF2013HostList -RawItems @($txtWfe.Text)) + @(Split-SPF2013HostList -RawItems @($txtAddH.Text))
        foreach ($ph in $allPrevHosts) {
            $pp = Split-HostShortAndFqdn -HostEntry $ph -DomainDns $(if ($script:KerberosGuiEnv -and $script:KerberosGuiEnv.DomainDns) { [string]$script:KerberosGuiEnv.DomainDns } else { $domDns })
            if ($null -eq $pp) { continue }
            foreach ($pspn in @("HTTP/$($pp.Short)", "HTTP/$($pp.Fqdn)")) {
                if (-not $prevSpns.Contains($pspn)) { $prevSpns.Add($pspn) }
            }
        }
        if ($prevSpns.Count -gt 0) {
            $lblHostHint.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
            $lblHostHint.Text = & $Loc `
                "Wykryte FQDN: .$detFqdnDisp  |  Planowane SPN ($($prevSpns.Count)) na ${apAcc}: $($prevSpns -join ', ')" `
                "Detected FQDN: .$detFqdnDisp  |  Planned SPNs ($($prevSpns.Count)) on ${apAcc}: $($prevSpns -join ', ')"
            $toolTip.SetToolTip($lblHostHint, (Format-SPF2013ToolTipText -Text (& $Loc "Wykryta domena FQDN: $detFqdnDisp`nPlanowane HTTP SPN na koncie $apAcc ($($prevSpns.Count)):`n  • $($prevSpns -join "`n  • ")" "Detected FQDN domain: $detFqdnDisp`nPlanned HTTP SPNs on $apAcc ($($prevSpns.Count)):`n  • $($prevSpns -join "`n  • ")")))
        } else {
            $lblHostHint.ForeColor = [System.Drawing.Color]::FromArgb(71, 85, 105)
            $lblHostHint.Text = & $Loc `
                "Wykryte FQDN: .$detFqdnDisp  |  Wpisz 1 nazwę na serwer/witrynę (np. SP13-WFE01 -> HTTP/SP13-WFE01 + HTTP/sp13-wfe01.$domDns)" `
                "Detected FQDN: .$detFqdnDisp  |  Enter 1 name per server/site (e.g. SP13-WFE01 -> HTTP/SP13-WFE01 + HTTP/sp13-wfe01.$domDns)"
            $toolTip.SetToolTip($lblHostHint, (Format-SPF2013ToolTipText -Text (& $Loc "Wykryta domena FQDN z Active Directory: $detFqdnDisp`nGdy wpiszesz krótką nazwę (np. SP13-WFE01), skrypt automatycznie dopisze .$detFqdnDisp i utworzy oba SPN na koncie $apAcc." "Detected Active Directory FQDN domain: $detFqdnDisp`nWhen you enter a short name (e.g. SP13-WFE01), .$detFqdnDisp is appended automatically and both SPNs are registered on $apAcc.")))
        }

        # Group 4 (SQL Server, gMSA, Constrained Delegation & Protocol Transition) dynamic tooltips with examples
        $svAcc    = if (-not [string]::IsNullOrWhiteSpace($txtAccServices.Text)) { "$domNb\$($txtAccServices.Text.Trim())" } else { "$domNb\sp-services" }
        $sqlEngNm = if (-not [string]::IsNullOrWhiteSpace($txtSqlEng.Text)) { $txtSqlEng.Text.Trim().TrimEnd('$') } else { "sql_engine" }
        $sqlAccDisp = if ($chkGmsa.Checked) { "$domNb\$sqlEngNm`$" } else { "$domNb\$sqlEngNm" }

        $tipSecSql = & $Loc `
            "Włącza sekcję 4: konfiguracja konta / gMSA dla SQL Server, rejestracja SPN MSSQLSvc/... oraz opcjonalna delegacja Kerberos.`nOdznacz (domyślnie), jeśli konto SQL Server i jego SPN zostały już skonfigurowane osobno." `
            "Enables section 4: SQL Server account / gMSA provisioning, MSSQLSvc/... SPN registration, and optional Kerberos Delegation.`nLeave unchecked (default) if your SQL Server account and SPNs are already configured."

        $tipSqlHost = & $Loc `
            "Nazwa serwera SQL Server — wpisz TYLKO JEDNĄ nazwę (krótką LUB pełną FQDN; nie wpisuj obu).`nSkrypt automatycznie zarejestruje SPN na koncie SQL Engine ($sqlAccDisp):`n  • MSSQLSvc/<KRÓTKA>:<PORT>  oraz  MSSQLSvc/<fqdn>:<PORT>`n  • Dla domyślnej instancji na porcie 1433 także warianty bez portu (MSSQLSvc/<KRÓTKA>, MSSQLSvc/<fqdn>).`nPrzy gMSA ten host (<HOST>$) otrzyma uprawnienie do pobierania hasła gMSA.`n`nPrzykłady:`n  • Krótka nazwa: SQL01`n  • Pełne FQDN: sql01.$domDns`n  • Klaster / Availability Group Listener: SQLCLU01 lub sql-ag.$domDns" `
            "SQL Server hostname — enter ONLY ONE name (short OR full FQDN; do not enter both).`nThe script automatically registers SPNs on the SQL Engine account ($sqlAccDisp):`n  • MSSQLSvc/<SHORT>:<PORT>  and  MSSQLSvc/<fqdn>:<PORT>`n  • For default instance on port 1433, also portless SPNs (MSSQLSvc/<SHORT>, MSSQLSvc/<fqdn>).`nWith gMSA, this host (<HOST>$) is granted PrincipalsAllowedToRetrieveManagedPassword.`n`nExamples:`n  • Short name: SQL01`n  • Full FQDN: sql01.$domDns`n  • Failover Cluster / AG Listener: SQLCLU01 or sql-ag.$domDns"

        $tipSqlPort = & $Loc `
            "Numer portu TCP, na którym nasłuchuje SQL Server (używany w SPN MSSQLSvc/<host>:<port>).`nDla domyślnej instancji na porcie 1433 rejestrowane są także SPN bez numeru portu.`n`nPrzykłady:`n  • Instancja domyślna (MSSQLSERVER): 1433`n  • Instancja nazwana ze statycznym portem: 1434, 51433, 50000" `
            "TCP port on which SQL Server listens (used in MSSQLSvc/<host>:<port> SPNs).`nFor default instance on port 1433, portless SPNs are also registered automatically.`n`nExamples:`n  • Default instance (MSSQLSERVER): 1433`n  • Named instance with static TCP port: 1434, 51433, 50000"

        $tipSqlInst = & $Loc `
            "Opcjonalna nazwa instancji nazwanej SQL Server (np. SHAREPOINT dla SQL01\SHAREPOINT).`n• Pozostaw PUSTE dla instancji domyślnej (MSSQLSERVER).`n• Gdy wpiszesz nazwę instancji, skrypt oprócz SPN z portem zarejestruje też MSSQLSvc/<host>:<Instancja> oraz MSSQLSvc/<fqdn>:<Instancja> na koncie $sqlAccDisp.`n`nPrzykłady:`n  • Instancja domyślna: (puste)`n  • Instancja nazwana: SHAREPOINT, SP2013, INST01" `
            "Optional SQL Server named instance (e.g. SHAREPOINT for SQL01\SHAREPOINT).`n• Leave BLANK for the default instance (MSSQLSERVER).`n• When filled, in addition to port SPNs, the script also registers MSSQLSvc/<host>:<Instance> and MSSQLSvc/<fqdn>:<Instance> on $sqlAccDisp.`n`nExamples:`n  • Default instance: (blank)`n  • Named instance: SHAREPOINT, SP2013, INST01"

        $tipGmsa = Format-SPF2013ToolTipText -Text (& $Loc `
            "Tworzy bezhasłowe konto gMSA (np. $domNb\$sqlEngNm`$) zamiast zwykłego konta użytkownika w AD (hasło 240 B rotuje AD co 30 dni).`nWymaga RSAT ActiveDirectory i aktywnego KDS Root Key (utworzy automatycznie na DC).`n`nGdzie zainstalować konto gMSA po utworzeniu?`n  • NA SERWERZE SQL (TAK — wymagane!): uruchom jako Administrator:`n    Install-ADServiceAccount -Identity $sqlEngNm`n    Test-ADServiceAccount -Identity $sqlEngNm`n    Następnie w SQL Server Configuration Manager wpisz $domNb\$sqlEngNm`$ z pustym hasłem.`n  • NA SERWERZE SHAREPOINT (NIE!): SharePoint nie instaluje ani nie używa gMSA SQL — łączy się z SQL wyłącznie po sieci przez Kerberos SPN (MSSQLSvc)." `
            "Creates a passwordless gMSA (e.g. $domNb\$sqlEngNm`$) instead of a standard AD user (AD auto-rotates its 240-byte password every 30 days).`nRequires RSAT ActiveDirectory and an active KDS Root Key (auto-created on a DC).`n`nWhere must this gMSA be installed afterward?`n  • ON THE SQL SERVER (YES — required!): run as Administrator:`n    Install-ADServiceAccount -Identity $sqlEngNm`n    Test-ADServiceAccount -Identity $sqlEngNm`n    Then in SQL Server Configuration Manager enter $domNb\$sqlEngNm`$ with a blank password.`n  • ON SHAREPOINT SERVER (NO!): SharePoint does NOT install or retrieve the SQL gMSA — it connects over the network using Kerberos MSSQLSvc SPNs.")

        $tipSqlPwd = Format-SPF2013ToolTipText -Text (& $Loc `
            "Hasło dla zwykłego konta domenowego SQL (używane WYŁĄCZNIE gdy opcja 'Użyj konta gMSA dla SQL' jest ODZNACZONA).`n• Gdy gMSA jest ZAZNACZONE: pole jest nieaktywne, bo gMSA nie używa ręcznego hasła.`n• Gdy konto SQL już istnieje w AD: możesz zostawić puste (rejestruje tylko SPN).`n• Na serwerze SQL wpisz to konto + hasło w SQL Server Configuration Manager (na SharePoint nie trzeba instalować)." `
            "Password for a standard SQL domain user account (used ONLY when 'Use SQL gMSA' is UNCHECKED).`n• When gMSA is CHECKED: disabled, because gMSA is passwordless.`n• If the SQL account already exists in AD: leave blank (only registers SPNs).`n• On the SQL Server, configure this account + password in SQL Server Configuration Manager (not installed on SharePoint).")

        $tipSqlEng = Format-SPF2013ToolTipText -Text (& $Loc `
            "Nazwa konta AD uruchamiającego usługę SQL Server Database Engine (MSSQLSERVER / MSSQL`$...).`nWszystkie SPN MSSQLSvc/... zostaną przypisane WYŁĄCZNIE do tego konta ($sqlAccDisp).`nNie wpisuj znaku '$' na końcu — dla gMSA skrypt dopisze '$' automatycznie.`n`nPrzykłady:`n  • Przy gMSA: sql_engine  (utworzy $domNb\sql_engine`$)`n  • Zwykłe konto domenowe: svc-sql-engine, sp14-sql" `
            "AD account name running the SQL Server Database Engine service (MSSQLSERVER / MSSQL`$...).`nAll MSSQLSvc/... SPNs are registered ONLY on this account ($sqlAccDisp).`nDo not type a trailing '$' — for gMSA the script appends '$' automatically.`n`nExamples:`n  • With gMSA: sql_engine  (creates $domNb\sql_engine`$)`n  • Standard domain user: svc-sql-engine, sp14-sql")

        $tipSqlAgt = Format-SPF2013ToolTipText -Text (& $Loc `
            "Opcjonalne konto AD dla usługi SQL Server Agent (harmonogram zadań / backupy SQL).`nPozostaw PUSTE, jeśli nie używasz SQL Agenta lub działa na innym koncie.`nUWAGA: Konto SQL Agent NIE otrzymuje SPN MSSQLSvc (te trafiają wyłącznie na konto SQL Engine).`n`nPrzykłady:`n  • Niepotrzebne w SPF2013: (puste)`n  • Przy gMSA: sql_agent  (utworzy $domNb\sql_agent`$)`n  • Zwykłe konto: svc-sql-agent" `
            "Optional AD account for the SQL Server Agent service (scheduled jobs / SQL backups).`nLeave BLANK if SQL Agent is not needed or already uses another account.`nNOTE: SQL Agent does NOT receive MSSQLSvc SPNs (those belong strictly to SQL Engine).`n`nExamples:`n  • Not needed for SPF2013: (blank)`n  • With gMSA: sql_agent  (creates $domNb\sql_agent`$)`n  • Standard account: svc-sql-agent")

        $tipDeleg = Format-SPF2013ToolTipText -Text (& $Loc `
            "Kerberos Constrained Delegation (ograniczona delegacja — atrybut AD msDS-AllowedToDelegateTo).`nKonfiguruje delegację na kontach:`n  • $apAcc (Web AppPool)`n  • $svAcc (Service Applications)`nściśle i wyłącznie do zarejestrowanych SPN SQL (MSSQLSvc/...), wyłączając niebezpieczną Unconstrained Delegation.`n`nKiedy zaznaczyć?`n  • NIE jest wymagane dla zwykłych witryn SharePoint (samo logowanie Kerberos na AppPool działa bez delegacji).`n  • ZAZNACZ tylko przy scenariuszu 'double-hop' (podwójnego przeskoku), np. gdy BDC / raporty / aplikacja usługowa przekazuje tożsamość użytkownika dalej do zewnętrznej bazy SQL." `
            "Kerberos Constrained Delegation (AD attribute msDS-AllowedToDelegateTo).`nConfigures constrained delegation on:`n  • $apAcc (Web AppPool)`n  • $svAcc (Service Applications)`nstrictly scoped to the registered SQL SPNs (MSSQLSvc/...), while explicitly clearing unsafe Unconstrained Delegation.`n`nWhen to check?`n  • NOT required for standard SharePoint sites (normal Kerberos Web AppPool auth works without delegation).`n  • CHECK only for Kerberos double-hop scenarios (e.g. BDC / external SQL data sources passing the logged-in user's identity through to SQL Server).")

        $tipProto = Format-SPF2013ToolTipText -Text (& $Loc `
            "Protocol Transition (S4U2Self — flaga AD TrustedToAuthForDelegation / 'Use any authentication protocol').`nDostępne tylko razem z Constrained Delegation na kontach $apAcc i $svAcc.`n`nRóżnica:`n  • ODZNACZONE (Kerberos only — bezpieczniejsze/domyślne): delegacja do SQL działa wyłącznie, gdy użytkownik zalogował się do SharePoint przez Kerberos.`n  • ZAZNACZONE (Protocol Transition / S4U2Self): pozwala przekazać tożsamość użytkownika do SQL także po logowaniu NTLM / Claims / FBA (wymagane np. przy Claims-to-Windows Token Service — C2WTS)." `
            "Protocol Transition (S4U2Self — AD flag TrustedToAuthForDelegation / 'Use any authentication protocol').`nAvailable only when Constrained Delegation is checked on $apAcc and $svAcc.`n`nDifference:`n  • UNCHECKED (Kerberos only — recommended/safer): delegation to SQL works only when the user authenticated to SharePoint via Kerberos.`n  • CHECKED (Protocol Transition / S4U2Self): allows delegating user identity to SQL even after NTLM / Claims / FBA sign-in (e.g. Claims-to-Windows Token Service — C2WTS).")

        $tipSkipDup = Format-SPF2013ToolTipText -Text (& $Loc `
            "Domyślnie po zakończeniu skrypt uruchamia 'setspn.exe -X', aby sprawdzić, czy w całej domenie nie ma zduplikowanych SPN (duplikat całkowicie blokuje uwierzytelnianie Kerberos).`nZaznacz tylko, jeśli świadomie chcesz pominąć ten audyt (np. w bardzo dużej domenie)." `
            "By default, the script runs 'setspn.exe -X' at the end to verify 0 duplicate SPN groups across the domain (duplicate SPNs break Kerberos completely).`nCheck only if you intentionally want to skip this domain-wide audit.")

        $tipSecSql  = Format-SPF2013ToolTipText -Text $tipSecSql
        $tipSqlHost = Format-SPF2013ToolTipText -Text $tipSqlHost
        $tipSqlPort = Format-SPF2013ToolTipText -Text $tipSqlPort
        $tipSqlInst = Format-SPF2013ToolTipText -Text $tipSqlInst

        $toolTip.SetToolTip($chkSecSql,     $tipSecSql)
        $toolTip.SetToolTip($lblSqlHost,    $tipSqlHost)
        $toolTip.SetToolTip($txtSqlHost,    $tipSqlHost)
        $toolTip.SetToolTip($lblSqlPort,    $tipSqlPort)
        $toolTip.SetToolTip($txtSqlPort,    $tipSqlPort)
        $toolTip.SetToolTip($lblSqlInst,    $tipSqlInst)
        $toolTip.SetToolTip($txtSqlInst,    $tipSqlInst)
        $toolTip.SetToolTip($chkGmsa,       $tipGmsa)
        $toolTip.SetToolTip($lblSqlEng,     $tipSqlEng)
        $toolTip.SetToolTip($txtSqlEng,     $tipSqlEng)
        $toolTip.SetToolTip($lblSqlAgt,     $tipSqlAgt)
        $toolTip.SetToolTip($txtSqlAgt,     $tipSqlAgt)
        $toolTip.SetToolTip($lblSqlPwd1,    $tipSqlPwd)
        $toolTip.SetToolTip($txtSqlPwd1,    $tipSqlPwd)
        $toolTip.SetToolTip($lblSqlPwd2,    $tipSqlPwd)
        $toolTip.SetToolTip($txtSqlPwd2,    $tipSqlPwd)
        $toolTip.SetToolTip($chkShowSqlPwd, $tipSqlPwd)
        $toolTip.SetToolTip($btnGenSqlPwd,  $tipSqlPwd)
        $toolTip.SetToolTip($chkDeleg,      $tipDeleg)
        $toolTip.SetToolTip($chkProto,      $tipProto)
        $tipCreateKds = Format-SPF2013ToolTipText -Text (& $Loc `
            "Tworzy natychmiastowo aktywny klucz główny KDS w Active Directory (Add-KdsRootKey -EffectiveTime (Get-Date).AddHours(-10)) oraz uruchamia usługę KdsSvc — wymagane do zakładania i używania bezhasłowych kont gMSA (np. dla SQL Server).`n• Tryb 3 (Farma 1-serwerowa / lokalny DC): domyślnie ZAZNACZONE.`n• Tryb 1 (Pełna farma / domena firmowa z wieloma DC): domyślnie ODZNACZONE (w domenie produkcyjnej klucz KDS zazwyczaj już istnieje lub tworzy go Enterprise Admin z 10-godzinnym czasem replikacji).`n• Operacja jest bezpieczna: jeśli aktywny klucz KDS już istnieje, zostanie pominięta." `
            "Creates an immediately-effective KDS Root Key in Active Directory (Add-KdsRootKey -EffectiveTime (Get-Date).AddHours(-10)) and starts KdsSvc — required to create and use passwordless gMSA accounts (e.g. for SQL Server).`n• Mode 3 (Single-Server Farm / local lab DC): CHECKED by default.`n• Mode 1 (Complete Farm / multi-DC corporate forest): UNCHECKED by default (production forests usually already have a KDS key or create it via Enterprise Admin with standard 10-hour replication delay).`n• Idempotent: safely skipped if an active KDS Root Key already exists.")
        $toolTip.SetToolTip($chkSkipDup,    $tipSkipDup)
        $toolTip.SetToolTip($chkCreateKds,  $tipCreateKds)
        $tipSpnDel = Format-SPF2013ToolTipText -Text (& $Loc `
            "Deleguje wskazanej grupie AD (np. sp-admins lub SPF_Administrators) uprawnienie zapisu wyłącznie atrybutu servicePrincipalName (RPWP;servicePrincipalName przez dsacls), dzięki czemu administratorzy SharePoint mogą sami dopisywać SPN dla nowych witryn HNSC (setspn -S HTTP/...) bez uprawnień Domain Admin.`n• Jeśli grupa nie istnieje, zostanie utworzona jako Global Security Group w SharePoint OU z dodaniem konta instalacyjnego.`n• Zakres 'Tylko konto puli (AppPool)': najbezpieczniejsze — wyłącznie obiekt konta puli (This object only).`n• Zakres 'Całe OU SharePoint': dziedziczenie na Descendant User objects (/I:S ...;user) — obejmuje też przyszłe konta pul w tym OU." `
            "Delegates Write servicePrincipalName (RPWP;servicePrincipalName via dsacls) to the specified AD Security Group (e.g. sp-admins or SPF_Administrators) so SharePoint Admins can register HNSC SPNs (setspn -S HTTP/...) themselves without Domain Admin rights.`n• If the group does not exist yet, it is created as a Global Security Group in the SharePoint OU with the setup account added as member.`n• Scope 'AppPool account only': least-privilege — applies strictly to the single AppPool user object (This object only).`n• Scope 'All User accounts in SharePoint OU': inherited on Descendant User objects (/I:S ...;user) — automatically covers future pool accounts in this OU.")
        $toolTip.SetToolTip($chkDelegateSpn, $tipSpnDel)
        $toolTip.SetToolTip($lblSpnDelGrp,   $tipSpnDel)
        $toolTip.SetToolTip($txtSpnDelGrp,   $tipSpnDel)
        $toolTip.SetToolTip($lblSpnDelScope, $tipSpnDel)
        $toolTip.SetToolTip($cmbSpnDelScope, $tipSpnDel)

        $script:SqlDisabledTipMap = @{
            $txtSqlHost    = $tipSqlHost
            $txtSqlPort    = $tipSqlPort
            $txtSqlInst    = $tipSqlInst
            $chkGmsa       = $tipGmsa
            $txtSqlEng     = $tipSqlEng
            $txtSqlAgt     = $tipSqlAgt
            $txtSqlPwd1    = $tipSqlPwd
            $txtSqlPwd2    = $tipSqlPwd
            $chkShowSqlPwd = $tipSqlPwd
            $btnGenSqlPwd  = $tipSqlPwd
            $chkDeleg      = $tipDeleg
            $chkProto      = $tipProto
        }
    }

    $SyncSectionStates = {
        $onOus   = [bool]$chkSecOus.Checked
        $onAccts = [bool]$chkSecAccts.Checked
        $onHttp  = [bool]$chkSecHttpSpns.Checked
        $onSql   = [bool]$chkSecSql.Checked
        $onDel   = [bool]$chkDelegateSpn.Checked
        $domOk   = (-not $script:KerberosGuiBusy) -and [bool]$script:KerberosGuiEnv.PartOfDomain

        # Group 1: SharePoint OU still editable as target path when creating accounts or delegating SPN; SQL OU enabled only when Group 4 is on
        $txtSpOu.Enabled       = ($onOus -or $onAccts -or $onDel)
        $btnPickSpOu.Enabled   = $domOk -and ($onOus -or $onAccts -or $onDel)
        $txtSqlOu.Enabled      = $onSql
        $btnPickSqlOu.Enabled  = $domOk -and $onSql
        $txtPrefix.Enabled     = ($onAccts -or $onHttp -or $onDel)
        $btnApplyPrefix.Enabled = ($onAccts -or $onHttp -or $onDel)
        $lblOuHint.Text = if ($onOus) {
            & $Loc "Brakujące kontenery OU zostaną utworzone automatycznie (z ochroną przed usunięciem)." "Missing OUs are created automatically (ProtectedFromAccidentalDeletion=True)."
        } else {
            & $Loc "Pominięto tworzenie OU (odznaczono) — istniejąca ścieżka OU zostanie użyta jako docelowa." "OU creation skipped (unchecked) — existing OU path will be used as target."
        }

        # Group 2: Keep AppPool editable when Group 3 (HTTP SPNs) or Group 5 (SPN Delegation) is checked, and Services when SQL Delegation is checked
        $txtAccInstall.Enabled  = ($onAccts -or $onDel)
        $txtAccFarm.Enabled     = $onAccts
        $txtAccAppPool.Enabled  = ($onAccts -or $onHttp -or $onDel -or ($onSql -and $chkDeleg.Checked))
        $txtAccServices.Enabled = ($onAccts -or ($onSql -and $chkDeleg.Checked))
        $txtAccSearch.Enabled   = $onAccts
        $txtAccCrawl.Enabled    = $onAccts
        $txtPwd1.Enabled        = $onAccts
        $txtPwd2.Enabled        = $onAccts
        $chkShowPwd.Enabled     = $onAccts
        $btnGenPwd.Enabled      = $onAccts
        $chkResetPwd.Enabled    = $onAccts

        # Group 3: WFE, HNSC / Host Headers, Search
        $txtWfe.Enabled  = $onHttp
        $txtAddH.Enabled = $onHttp
        $txtSrch.Enabled = $onHttp

        # Group 4: SQL Server, gMSA, SQL Password (non-gMSA only) & Delegation
        $onSqlStdPwd = $onSql -and (-not [bool]$chkGmsa.Checked)
        $txtSqlHost.Enabled    = $onSql
        $txtSqlPort.Enabled    = $onSql
        $txtSqlInst.Enabled    = $onSql
        $chkGmsa.Enabled       = $onSql
        $txtSqlEng.Enabled     = $onSql
        $txtSqlAgt.Enabled     = $onSql
        $txtSqlPwd1.Enabled    = $onSqlStdPwd
        $txtSqlPwd2.Enabled    = $onSqlStdPwd
        $chkShowSqlPwd.Enabled = $onSqlStdPwd
        $btnGenSqlPwd.Enabled  = $onSqlStdPwd
        $chkDeleg.Enabled      = $onSql
        $chkProto.Enabled      = $onSql -and [bool]$chkDeleg.Checked

        # Group 5: SPN Write Delegation
        $txtSpnDelGrp.Enabled   = $onDel
        $cmbSpnDelScope.Enabled = $onDel

        $sqlEngDisp = if (-not [string]::IsNullOrWhiteSpace($txtSqlEng.Text)) { $txtSqlEng.Text.Trim().TrimEnd('$') } else { "sql_engine" }
        $lblSqlHint.Text = if (-not $onSql) {
            & $Loc "Odznacz sekcję 4, jeśli konto SQL i jego MSSQLSvc SPN są już skonfigurowane." "Uncheck section 4 if SQL account and its MSSQLSvc SPNs are already configured."
        } elseif ($chkGmsa.Checked) {
            & $Loc "gMSA = bez hasła. Po utworzeniu uruchom NA SERWERZE SQL (NIE na SharePoint!): Install-ADServiceAccount -Identity $sqlEngDisp" "gMSA = passwordless. Afterward run ON SQL SERVER (NOT on SharePoint!): Install-ADServiceAccount -Identity $sqlEngDisp"
        } else {
            & $Loc "Zwykłe konto domenowe SQL (wymaga hasła powyżej; brak gMSA). Na serwerze SQL ustaw je w SQL Server Configuration Manager." "Standard SQL domain account (requires password above; non-gMSA). Configure it in SQL Server Configuration Manager on SQL host."
        }
    }

    $SetBusy = {
        param([bool]$Busy)
        $script:KerberosGuiBusy = $Busy
        $btnWhatIf.Enabled = (-not $Busy) -and $script:KerberosGuiEnv.PartOfDomain
        $btnApply.Enabled  = (-not $Busy) -and $script:KerberosGuiEnv.PartOfDomain
        $btnScanAudit.Enabled = (-not $Busy) -and $script:KerberosGuiEnv.PartOfDomain
        $btnLang.Enabled = (-not $Busy)
        & $SyncSectionStates
        $form.Cursor = if ($Busy) { [System.Windows.Forms.Cursors]::WaitCursor } else { [System.Windows.Forms.Cursors]::Default }
    }

    $ApplyLang = {
        $e = $script:KerberosGuiEnv
        $form.Text = & $Loc "SharePoint Foundation 2013 — Kreator Active Directory i Kerberos (DC)" "SharePoint Foundation 2013 — Active Directory & Kerberos Provisioning (DC)"
        $lblTitle.Text = & $Loc "SharePoint Foundation 2013 — Przygotowanie Active Directory i Kerberos" "SharePoint Foundation 2013 — Active Directory & Kerberos Setup"
        $btnLang.Text = if ($script:KerberosGuiIsPl) { "Język: PL ▾" } else { "Lang: EN ▾" }

        if ($e.PartOfDomain) {
            $roleTxt = if ($e.IsDc) { "DC" } else { (& $Loc "Host domenowy" "Domain Member") }
            $engTxt  = if ($e.UseAdModule) { "RSAT ActiveDirectory" } else { "ADSI LDAP" }
            $kdsTxt  = if ($e.KdsActive) { "KDS: OK" } elseif ($e.KdsChecked) { (& $Loc "KDS: brak" "KDS: missing") } else { "KDS: n/a" }
            $admTxt  = if ($e.IsAdmin) { "Admin: OK" } else { (& $Loc "Admin: BRAK" "Admin: NO") }
            $lblEnvBar.ForeColor = [System.Drawing.Color]::FromArgb(186, 230, 253)
            $lblEnvBar.Text = (& $Loc "Domena (FQDN): $($e.DomainDns)  |  NetBIOS: $($e.DomainNetBios)  |  Rola: $roleTxt  |  Silnik: $engTxt  |  $kdsTxt  |  $admTxt" "Domain (FQDN): $($e.DomainDns)  |  NetBIOS: $($e.DomainNetBios)  |  Role: $roleTxt  |  Engine: $engTxt  |  $kdsTxt  |  $admTxt")
        } else {
            $lblEnvBar.ForeColor = [System.Drawing.Color]::FromArgb(252, 165, 165)
            $lblEnvBar.Text = & $Loc "UWAGA: Komputer nie należy do domeny AD! Uruchom ten plik na Kontrolerze Domeny (Windows Server 2016+)." "WARNING: Computer is not joined to an AD domain! Run this file on a Domain Controller (Windows Server 2016+)."
        }

        $tabCfg.Text   = & $Loc "1. Konfiguracja AD, konta i SPN" "1. AD Accounts, OUs & SPNs"
        $tabLog.Text   = & $Loc "2. Wykonanie, Log i CLI" "2. Execution Log & CLI"
        $tabAudit.Text = & $Loc "3. Audyt AD i SPN (podgląd)" "3. AD & SPN Audit (Read-Only)"

        $chkSecOus.Text      = & $Loc "1. Kontenery OU (Active Directory) i prefiks kont" "1. Organizational Units (AD) & Account Prefix"
        $lblSpOu.Text        = & $Loc "SharePoint OU:" "SharePoint OU:"
        $lblSqlOu.Text       = & $Loc "SQL Server OU:" "SQL Server OU:"
        $btnPickSpOu.Text    = & $Loc "Wybierz OU..." "Browse OU..."
        $btnPickSqlOu.Text   = & $Loc "Wybierz OU..." "Browse OU..."
        $lblPrefix.Text      = & $Loc "Prefiks kont:" "Account Prefix:"
        $btnApplyPrefix.Text = & $Loc "Zastosuj prefiks" "Apply Prefix"

        $chkSecAccts.Text    = & $Loc "2. Konta usługowe SharePoint (6 kont, AES128/256) i hasło" "2. SharePoint Service Accounts (6 accounts, AES128/256) & Password"
        $lblAccInstall.Text  = & $Loc "Setup / Install (SQL Kerberos/NTLM):" "Setup / Install (SQL Kerberos/NTLM):"
        $lblAccFarm.Text     = & $Loc "Farm / CA :8080 (NTLM, bez HTTP SPN):" "Farm / CA :8080 (NTLM, no HTTP SPN):"
        $lblAccAppPool.Text  = & $Loc "Web AppPool (Kerberos HTTP SPN):" "Web AppPool (Kerberos HTTP SPN):"
        $lblAccServices.Text = & $Loc "Service Apps (Kerberos, bez HTTP SPN):" "Service Apps (Kerberos, no HTTP SPN):"
        $lblAccSearch.Text   = & $Loc "Search (OSearch15, Kerberos, bez SPN):" "Search (OSearch15, Kerberos, no SPN):"
        $lblAccCrawl.Text    = & $Loc "Crawler (NTLM/Kerberos, NoDeleg):" "Crawler (NTLM/Kerberos, NoDeleg):"
        $lblPwd1.Text        = & $Loc "Hasło nowych kont:" "New Account Password:"
        $lblPwd2.Text        = & $Loc "Potwierdź hasło:" "Confirm Password:"
        $chkShowPwd.Text     = & $Loc "Pokaż" "Show"
        $btnGenPwd.Text      = & $Loc "Generuj hasło" "Generate Pwd"
        $chkResetPwd.Text    = & $Loc "Resetuj hasła już istniejących kont" "Reset passwords on existing accounts"
        $lblPwdHint.Text     = & $Loc "Jeśli konta już istnieją i dodajesz tylko nowe SPN (np. HNSC), hasło może pozostać puste." "If accounts already exist and you are only adding SPNs (e.g. HNSC), password can stay blank."

        $chkSecHttpSpns.Text = & $Loc "3. Serwery WFE, dodatkowe nazwy HTTP (HNSC / Host Headers) i Search" "3. WFE Servers, Additional HTTP Hosts (HNSC / Host Headers) & Search"
        $lblWfe.Text         = & $Loc "Serwery WFE (np. SP13-WFE01):" "WFE Servers (e.g. SP13-WFE01):"
        $lblAddH.Text        = & $Loc "Dodatkowe hosty HTTP (HNSC):" "Additional HTTP Hosts (HNSC):"
        $lblSrch.Text        = & $Loc "Serwery Search (opcjonalnie):" "Search Servers (optional):"

        $chkSecSql.Text      = & $Loc "4. SQL Server, gMSA (MSSQLSvc SPN) i Delegacja Kerberos (opcjonalnie)" "4. SQL Server, gMSA (MSSQLSvc SPN) & Kerberos Delegation (Optional)"
        $lblSqlHost.Text     = & $Loc "Host SQL Server:" "SQL Server Host:"
        $lblSqlPort.Text     = & $Loc "Port TCP:" "TCP Port:"
        $lblSqlInst.Text     = & $Loc "Instancja (puste=dom.):" "Instance (blank=def.):"
        $chkGmsa.Text        = & $Loc "Użyj konta gMSA dla SQL (-UseSqlGmsa)" "Use SQL gMSA account (-UseSqlGmsa)"
        $lblSqlEng.Text      = & $Loc "Konto SQL Engine:" "SQL Engine Acct:"
        $lblSqlAgt.Text      = & $Loc "Konto SQL Agent:" "SQL Agent Acct:"
        $lblSqlPwd1.Text     = & $Loc "Hasło konta SQL:" "SQL Account Pwd:"
        $lblSqlPwd2.Text     = & $Loc "Potwierdź hasło:" "Confirm Password:"
        $chkShowSqlPwd.Text  = & $Loc "Pokaż" "Show"
        $btnGenSqlPwd.Text   = & $Loc "Generuj hasło" "Generate Pwd"
        $chkDeleg.Text       = & $Loc "Constrained Delegation (AppPool/Services -> SQL SPN)" "Constrained Delegation (AppPool/Services -> SQL SPN)"
        $chkProto.Text       = & $Loc "Protocol Transition (S4U2Self)" "Protocol Transition (S4U2Self)"
        $chkSkipDup.Text     = & $Loc "Pomiń globalny test duplikatów SPN (setspn -X)" "Skip global duplicate SPN check (setspn -X)"
        $chkCreateKds.Text   = & $Loc "Utwórz klucz KDS Root Key (dla kont gMSA — Add-KdsRootKey)" "Create KDS Root Key (for gMSA accounts — Add-KdsRootKey)"

        $chkDelegateSpn.Text = & $Loc "5. Delegacja zapisu SPN (dsacls RPWP;servicePrincipalName) dla grupy adminów SharePoint (opcjonalnie)" "5. SPN Write Delegation (dsacls RPWP;servicePrincipalName) for SharePoint Admins AD Group (Optional)"
        $lblSpnDelGrp.Text   = & $Loc "Grupa AD (Security):" "AD Security Group:"
        $lblSpnDelScope.Text = & $Loc "Zakres:" "Scope:"
        $curScopeIdx = if ($cmbSpnDelScope.SelectedIndex -ge 0) { $cmbSpnDelScope.SelectedIndex } else { 0 }
        $cmbSpnDelScope.Items.Clear()
        $null = $cmbSpnDelScope.Items.Add((& $Loc "Tylko konto puli (AppPool — najbezpieczniejsze, This object only)" "AppPool account only (least privilege, This object only)"))
        $null = $cmbSpnDelScope.Items.Add((& $Loc "Wszystkie konta użytkowników w SharePoint OU (Descendant User objects)" "All User accounts in SharePoint OU (Descendant User objects)"))
        $cmbSpnDelScope.SelectedIndex = $curScopeIdx

        $btnShowManualCmds.Text = & $Loc "Pokaż polecenia (Konta + SPN)" "Show Commands (Accounts + SPN)"
        $btnCopyLog.Text        = & $Loc "Kopiuj do schowka" "Copy to Clipboard"
        $btnSaveLog.Text        = & $Loc "Zapisz (.ps1 / .txt)..." "Save (.ps1 / .txt)..."
        $btnClearLog.Text       = & $Loc "Wyczyść" "Clear"
        $lblCliHdr.Text         = & $Loc "Odpowiadające polecenie uruchomienia tego skryptu CLI (bez hasła):" "Equivalent CLI invocation of this script (password omitted):"
        $btnCopyCli.Text        = & $Loc "Kopiuj CLI" "Copy CLI"

        $btnScanAudit.Text   = & $Loc "Skanuj stan w AD i SPN teraz" "Scan AD & SPN State Now"
        $lvAudit.Columns[0].Text = & $Loc "Kategoria" "Category"
        $lvAudit.Columns[1].Text = & $Loc "Obiekt / SPN" "Object / SPN"
        $lvAudit.Columns[2].Text = & $Loc "Stan" "State"
        $lvAudit.Columns[3].Text = & $Loc "Szczegóły (AES / Właściciel / DN)" "Details (AES / Owner / DN)"

        $btnWhatIf.Text      = & $Loc "Symulacja (-WhatIf)" "Simulate (-WhatIf)"
        $btnApply.Text       = & $Loc "Wykonaj w AD" "Execute in AD"
        $btnClose.Text       = & $Loc "Zamknij" "Close"
        if ([string]::IsNullOrWhiteSpace($lblFooterStatus.Text) -or $script:FooterStatusIsDefault) {
            $script:FooterStatusIsDefault = $true
            $lblFooterStatus.Text = & $Loc "Gotowy. Zalecane: najpierw 'Symulacja (-WhatIf)' lub zakładka '3. Audyt AD'." "Ready. Tip: run 'Simulate (-WhatIf)' or '3. AD & SPN Audit' first."
        }

        $tipInstall  = & $Loc "Konto instalacyjne (Setup / PSConfig) — wymaga ról dbcreator + securityadmin na SQL Server. Łączy się z SQL przez Kerberos/NTLM; nie otrzymuje HTTP SPN." "Setup / PSConfig account — requires dbcreator + securityadmin on SQL Server. Uses Windows Integrated Auth (Kerberos/NTLM); no HTTP SPN."
        $tipFarm     = & $Loc "Konto farmy (Timer Service / Central Administration :8080) — celowo BEZ HTTP SPN, aby Centralna Administracja na porcie 8080 pozostała stabilnie na NTLM." "Farm / Timer / Central Admin (:8080) account — intentionally NO HTTP SPN so Central Administration stays reliably on NTLM."
        $tipAppPool  = & $Loc "Konto puli aplikacji Web Applications (port 80/443, HNSC) — używa Kerberos; otrzymuje wszystkie SPN HTTP/<short> oraz HTTP/<fqdn>." "Web Application Pool account (port 80/443, HNSC) — uses Kerberos; owns all HTTP/<short> and HTTP/<fqdn> SPNs."
        $tipServices = & $Loc "Konto puli aplikacji usługowych (Service Applications) — używa Kerberos (AES128/256) do SQL; nie otrzymuje HTTP SPN (opcjonalnie Constrained Delegation)." "Service Applications Pool account — uses Kerberos (AES128/256) to SQL; no HTTP SPN (optional Constrained Delegation)."
        $tipSearch   = & $Loc "Konto usługi wyszukiwania (OSearch15 / SPSearchHostController) — używa Kerberos (AES128/256) do SQL/WCF; nie otrzymuje HTTP SPN." "Search service account (OSearch15 / SPSearchHostController) — uses Kerberos (AES128/256) to SQL/WCF; no HTTP SPN."
        $tipCrawl    = & $Loc "Konto indeksujące zawartość (Default Content Access — Full Read) — używa NTLM lub Kerberos z flagą AccountNotDelegated=True; bez HTTP SPN." "Default Content Access (Crawler — Full Read) account — uses NTLM or Kerberos with AccountNotDelegated=True; no HTTP SPN."
        foreach ($pair in @(
            @($lblAccInstall, $txtAccInstall, (Format-SPF2013ToolTipText -Text $tipInstall)),
            @($lblAccFarm, $txtAccFarm, (Format-SPF2013ToolTipText -Text $tipFarm)),
            @($lblAccAppPool, $txtAccAppPool, (Format-SPF2013ToolTipText -Text $tipAppPool)),
            @($lblAccServices, $txtAccServices, (Format-SPF2013ToolTipText -Text $tipServices)),
            @($lblAccSearch, $txtAccSearch, (Format-SPF2013ToolTipText -Text $tipSearch)),
            @($lblAccCrawl, $txtAccCrawl, (Format-SPF2013ToolTipText -Text $tipCrawl))
        )) {
            $toolTip.SetToolTip($pair[0], $pair[2])
            $toolTip.SetToolTip($pair[1], $pair[2])
        }
        $toolTip.SetToolTip($btnShowManualCmds, (Format-SPF2013ToolTipText -Text (& $Loc "Generuje gotowe, ręczne polecenia PowerShell (dla zaznaczonych grup 1-4: OU, New-ADUser, Set-ADUser AES, setspn -S jeden pod drugim) bez znaczników czasu — gotowe do skopiowania i wklejenia w PowerShell na DC." "Generates clean manual PowerShell commands (for checked groups 1-4: OUs, New-ADUser, Set-ADUser AES, setspn -S one per line) with no timestamps — ready to copy and paste into PowerShell on a DC.")))
        $toolTip.SetToolTip($btnWhatIf, (Format-SPF2013ToolTipText -Text (& $Loc "Bezpieczny przebieg testowy — sprawdza AD i konflikty SPN bez zapisywania jakichkolwiek zmian." "Safe dry-run — inspects AD and checks SPN conflicts without modifying anything.")))
        $toolTip.SetToolTip($btnApply, (Format-SPF2013ToolTipText -Text (& $Loc "Tworzy brakujące OU, konta usługowe, ustawia AES128/256, rejestruje SPN i sprawdza duplikaty (setspn -X)." "Creates missing OUs, service accounts, enforces AES128/256, registers SPNs, and runs setspn -X.")))
        & $RefreshHostTooltips
        & $SyncSectionStates
        & $RefreshCliPreview
    }

    # --- WIRE EVENTS ---
    $btnLang.add_Click({
        if ($script:KerberosGuiBusy) { return }
        $script:KerberosGuiIsPl = (-not $script:KerberosGuiIsPl)
        & $ApplyLang
        if ($script:KerberosGuiShowingManualScript) { & $ShowManualCommandsUi }
    })

    $btnApplyPrefix.add_Click({
        $np = $txtPrefix.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($np)) { return }
        $txtAccInstall.Text  = "${np}installer"
        $txtAccFarm.Text     = "${np}farm"
        $txtAccAppPool.Text  = "${np}apppool"
        $txtAccServices.Text = "${np}services"
        $txtAccSearch.Text   = "${np}search"
        $txtAccCrawl.Text    = "${np}crawl"
        if ([string]::IsNullOrWhiteSpace($txtSpnDelGrp.Text) -or $txtSpnDelGrp.Text.Trim() -ieq "$($script:KerberosGuiLastPrefix)admins") {
            $txtSpnDelGrp.Text = "${np}admins"
        }
        $script:KerberosGuiLastPrefix = $np
        & $RefreshCliPreview
    })

    $btnPickSpOu.add_Click({
        $picked = Show-SPF2013KerberosAdOuPicker -Owner $form -DomainDn $script:KerberosGuiEnv.DomainDn -UseAdModule ([bool]$script:KerberosGuiEnv.UseAdModule) -CurrentOu $txtSpOu.Text.Trim() -IsPl $script:KerberosGuiIsPl
        if (-not [string]::IsNullOrWhiteSpace($picked)) { $txtSpOu.Text = $picked; & $RefreshCliPreview }
    })

    $btnPickSqlOu.add_Click({
        $picked = Show-SPF2013KerberosAdOuPicker -Owner $form -DomainDn $script:KerberosGuiEnv.DomainDn -UseAdModule ([bool]$script:KerberosGuiEnv.UseAdModule) -CurrentOu $txtSqlOu.Text.Trim() -IsPl $script:KerberosGuiIsPl
        if (-not [string]::IsNullOrWhiteSpace($picked)) { $txtSqlOu.Text = $picked; & $RefreshCliPreview }
    })

    foreach ($secCb in @($chkSecOus, $chkSecAccts, $chkSecHttpSpns, $chkSecSql, $chkDelegateSpn)) {
        $secCb.add_CheckedChanged({
            & $SyncSectionStates
            & $RefreshCliPreview
        })
    }

    $script:SqlDisabledTipMap = @{}
    $script:LastDisabledTipCtrl = $null
    $grpSql.add_MouseMove({
        param($srcObj, $eArgs)
        $child = $grpSql.GetChildAtPoint($eArgs.Location)
        if ($null -ne $child -and (-not $child.Enabled) -and $script:SqlDisabledTipMap.ContainsKey($child)) {
            if ($script:LastDisabledTipCtrl -ne $child) {
                $script:LastDisabledTipCtrl = $child
                $toolTip.Show([string]$script:SqlDisabledTipMap[$child], $grpSql, ($eArgs.X + 14), ($eArgs.Y + 18), 20000)
            }
        } else {
            if ($null -ne $script:LastDisabledTipCtrl) {
                $script:LastDisabledTipCtrl = $null
                $toolTip.Hide($grpSql)
            }
        }
    })
    $grpSql.add_MouseLeave({
        if ($null -ne $script:LastDisabledTipCtrl) {
            $script:LastDisabledTipCtrl = $null
            $toolTip.Hide($grpSql)
        }
    })

    $chkGmsa.add_CheckedChanged({
        if ($chkGmsa.Checked -and [string]::IsNullOrWhiteSpace($txtSqlEng.Text)) {
            $txtSqlEng.Text = "sql_engine"
        }
        & $SyncSectionStates
        & $RefreshHostTooltips
        & $RefreshCliPreview
    })

    $chkDeleg.add_CheckedChanged({
        if (-not $chkDeleg.Checked) { $chkProto.Checked = $false }
        & $SyncSectionStates
        & $RefreshCliPreview
    })

    foreach ($tbWatch in @($txtSpOu, $txtSqlOu, $txtPrefix, $txtAccInstall, $txtAccFarm, $txtAccAppPool, $txtAccServices, $txtAccSearch, $txtAccCrawl, $txtWfe, $txtAddH, $txtSrch, $txtSqlHost, $txtSqlPort, $txtSqlInst, $txtSqlEng, $txtSqlAgt, $txtSpnDelGrp)) {
        $tbWatch.add_TextChanged({ & $RefreshCliPreview })
    }
    $cmbSpnDelScope.add_SelectedIndexChanged({ & $RefreshCliPreview })
    foreach ($tbTipAcc in @($txtAccAppPool, $txtAccFarm, $txtAccServices, $txtAccSearch, $txtAccCrawl, $txtWfe, $txtAddH, $txtSqlHost, $txtSqlEng)) {
        $tbTipAcc.add_TextChanged({ & $RefreshHostTooltips })
    }
    $txtSqlEng.add_TextChanged({ & $SyncSectionStates })
    foreach ($cbWatch in @($chkProto, $chkResetPwd, $chkSkipDup, $chkCreateKds)) {
        $cbWatch.add_CheckedChanged({ & $RefreshCliPreview })
    }

    $ShowManualCommandsUi = {
        $specMan = & $GetSpecFromUi $false
        $scriptTxt = Build-SPF2013KerberosAdManualScript -Spec $specMan -EnvInfo $script:KerberosGuiEnv -IsPl $script:KerberosGuiIsPl
        $script:KerberosGuiShowingManualScript = $true
        $rtbLog.Clear()
        foreach ($ln in ($scriptTxt -split "`r?`n")) {
            $clr = if ($ln -match '^\s*#') {
                [System.Drawing.Color]::FromArgb(134, 239, 172)
            } elseif ($ln -match '^\s*setspn\.exe\b') {
                [System.Drawing.Color]::FromArgb(253, 224, 71)
            } elseif ($ln -match '^\s*(New-AD|Set-AD|Add-Kds|Import-Module|\$pwd\s*=|\$sqlPwd\s*=)') {
                [System.Drawing.Color]::FromArgb(125, 211, 252)
            } else {
                [System.Drawing.Color]::FromArgb(226, 232, 240)
            }
            $rtbLog.SelectionStart = $rtbLog.TextLength
            $rtbLog.SelectionLength = 0
            $rtbLog.SelectionColor = $clr
            $rtbLog.AppendText("$ln`r`n")
        }
        $rtbLog.SelectionStart = 0
        $rtbLog.ScrollToCaret()
        $script:FooterStatusIsDefault = $false
        $lblFooterStatus.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
        $lblFooterStatus.Text = & $Loc "Wygenerowano ręczne polecenia PowerShell (Konta + SPN). Kliknij 'Kopiuj do schowka', aby wkleić w PowerShell." "Generated manual PowerShell commands (Accounts + SPN). Click 'Copy to Clipboard' to paste into PowerShell."
    }
    $btnShowManualCmds.add_Click($ShowManualCommandsUi)

    $btnCopyLog.add_Click({
        if (-not [string]::IsNullOrEmpty($rtbLog.Text)) {
            try {
                [System.Windows.Forms.Clipboard]::SetText($rtbLog.Text)
                $script:FooterStatusIsDefault = $false
                $lblFooterStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                $lblFooterStatus.Text = if ($script:KerberosGuiShowingManualScript) {
                    & $Loc "Skopiowano ręczne polecenia PowerShell (Konta + SPN) do schowka." "Copied manual PowerShell commands (Accounts + SPN) to clipboard."
                } else {
                    & $Loc "Skopiowano log do schowka." "Copied log to clipboard."
                }
            } catch {}
        }
    })
    $btnClearLog.add_Click({ $script:KerberosGuiShowingManualScript = $false; $rtbLog.Clear() })
    $btnSaveLog.add_Click({
        $sfd = New-Object System.Windows.Forms.SaveFileDialog
        if ($script:KerberosGuiShowingManualScript) {
            $sfd.Filter = "PowerShell Script (*.ps1)|*.ps1|Text File (*.txt)|*.txt|All files (*.*)|*.*"
            $sfd.FileName = "SPF2013-AD-ManualCommands-$(Get-Date -Format 'yyyyMMdd-HHmmss').ps1"
        } else {
            $sfd.Filter = "Text Log (*.txt)|*.txt|PowerShell Script (*.ps1)|*.ps1|All files (*.*)|*.*"
            $sfd.FileName = "SPF2013-KerberosAD-$(Get-Date -Format 'yyyyMMdd-HHmmss').txt"
        }
        if ($sfd.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
            [System.IO.File]::WriteAllText($sfd.FileName, $rtbLog.Text, (New-Object System.Text.UTF8Encoding($true)))
            $script:FooterStatusIsDefault = $false
            $lblFooterStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
            $lblFooterStatus.Text = (& $Loc "Zapisano plik: $($sfd.FileName)" "Saved file: $($sfd.FileName)")
        }
        $sfd.Dispose()
    })
    $btnCopyCli.add_Click({
        & $RefreshCliPreview
        if (-not [string]::IsNullOrEmpty($txtCliPreview.Text)) {
            try {
                [System.Windows.Forms.Clipboard]::SetText($txtCliPreview.Text)
                $script:FooterStatusIsDefault = $false
                $lblFooterStatus.Text = & $Loc "Skopiowano polecenie CLI do schowka." "CLI command copied to clipboard."
            } catch {}
        }
    })

    $RunAuditUi = {
        if ($script:KerberosGuiBusy) { return }
        & $SetBusy $true
        try {
            $lvAudit.Items.Clear()
            $lblAuditSummary.ForeColor = [System.Drawing.Color]::FromArgb(3, 105, 161)
            $lblAuditSummary.Text = & $Loc "Skanowanie Active Directory i SPN..." "Scanning Active Directory & SPNs..."
            [System.Windows.Forms.Application]::DoEvents()

            $specAud = & $GetSpecFromUi $false
            $rows = @(Get-SPF2013KerberosAdAudit -Spec $specAud -EnvInfo $script:KerberosGuiEnv)
            $cntOk = 0; $cntCreate = 0; $cntWarn = 0; $cntErr = 0
            $lvAudit.BeginUpdate()
            foreach ($r in $rows) {
                $li = New-Object System.Windows.Forms.ListViewItem([string]$r.Category)
                $null = $li.SubItems.Add([string]$r.Target)
                $null = $li.SubItems.Add([string]$r.State)
                $null = $li.SubItems.Add([string]$r.Details)
                switch ($r.State) {
                    "OK"     { $cntOk++;     $li.BackColor = [System.Drawing.Color]::FromArgb(240, 253, 244); $li.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52) }
                    "CREATE" { $cntCreate++; $li.BackColor = [System.Drawing.Color]::FromArgb(239, 246, 255); $li.ForeColor = [System.Drawing.Color]::FromArgb(30, 64, 175) }
                    "WARN"   { $cntWarn++;   $li.BackColor = [System.Drawing.Color]::FromArgb(255, 251, 235); $li.ForeColor = [System.Drawing.Color]::FromArgb(180, 83, 9) }
                    "ERR"    { $cntErr++;    $li.BackColor = [System.Drawing.Color]::FromArgb(254, 242, 242); $li.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28) }
                }
                $null = $lvAudit.Items.Add($li)
            }
            $lvAudit.EndUpdate()
            $lblAuditSummary.ForeColor = if ($cntErr -gt 0) { [System.Drawing.Color]::FromArgb(185, 28, 28) } elseif ($cntWarn -gt 0) { [System.Drawing.Color]::FromArgb(180, 83, 9) } else { [System.Drawing.Color]::FromArgb(22, 101, 52) }
            $lblAuditSummary.Text = (& $Loc "Wynik skanu: OK=$cntOk | Do utworzenia=$cntCreate | Ostrzeżenia=$cntWarn | Konflikty/Błędy=$cntErr" "Scan summary: OK=$cntOk | To create=$cntCreate | Warnings=$cntWarn | Conflicts/Errors=$cntErr")
        } catch {
            $lblAuditSummary.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            $lblAuditSummary.Text = "ERR: $($_.Exception.Message)"
        } finally {
            & $SetBusy $false
        }
    }
    $btnScanAudit.add_Click($RunAuditUi)

    $RunProvisionUi = {
        param([bool]$SimMode)
        if ($script:KerberosGuiBusy) { return }
        $spec = & $GetSpecFromUi $SimMode

        if (-not $spec.IncludeOus -and -not $spec.IncludeAccounts -and -not $spec.IncludeHttpSpns -and -not $spec.IncludeSql -and -not $spec.CreateKdsRootKey -and -not $spec.DelegateSpnToGroup) {
            [System.Windows.Forms.MessageBox]::Show(
                $form,
                (& $Loc "Zaznacz co najmniej jedną grupę (1–5) lub opcję utworzenia klucza KDS." "Select at least one group (1–5) or the KDS Root Key option."),
                (& $Loc "Brak wybranych grup" "No Groups Selected"),
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            return
        }
        if ($spec.IncludeHttpSpns -and @($spec.WfeHostNames).Count -eq 0 -and @($spec.AdditionalWebHosts).Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show(
                $form,
                (& $Loc "Sekcja 3 (HTTP SPN) jest zaznaczona — podaj co najmniej jeden serwer WFE lub dodatkowy host HTTP (np. SP13-WFE lub biuro.pgg.pl), albo odznacz sekcję 3." "Section 3 (HTTP SPNs) is checked — specify at least one WFE server or additional HTTP host (e.g. SP13-WFE or biuro.pgg.pl), or uncheck section 3."),
                (& $Loc "Brak nazwy hosta" "Missing Hostname"),
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            return
        }
        if ($spec.IncludeSql -and $spec.UseSqlGmsa -and [string]::IsNullOrWhiteSpace($spec.SqlServerHost)) {
            [System.Windows.Forms.MessageBox]::Show(
                $form,
                (& $Loc "Opcja SQL gMSA wymaga podania nazwy hosta SQL Server (aby ograniczyć odczyt hasła gMSA wyłącznie do tego serwera)." "SQL gMSA requires specifying the SQL Server hostname (to scope password retrieval strictly to that host)."),
                "SQL gMSA",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            ) | Out-Null
            return
        }

        $secPwd = $null
        if ($spec.IncludeAccounts -and (-not [string]::IsNullOrEmpty($txtPwd1.Text) -or -not [string]::IsNullOrEmpty($txtPwd2.Text))) {
            if ($txtPwd1.Text -cne $txtPwd2.Text) {
                [System.Windows.Forms.MessageBox]::Show(
                    $form,
                    (& $Loc "Wpisane hasła kont SharePoint (Grupa 2) nie są identyczne." "The SharePoint account passwords (Group 2) do not match."),
                    (& $Loc "Błąd hasła" "Password Mismatch"),
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Warning
                ) | Out-Null
                return
            }
            $secPwd = ConvertTo-SecureString -String $txtPwd1.Text -AsPlainText -Force
        }

        $secSqlPwd = $null
        if ($spec.IncludeSql -and (-not $spec.UseSqlGmsa) -and (-not [string]::IsNullOrEmpty($txtSqlPwd1.Text) -or -not [string]::IsNullOrEmpty($txtSqlPwd2.Text))) {
            if ($txtSqlPwd1.Text -cne $txtSqlPwd2.Text) {
                [System.Windows.Forms.MessageBox]::Show(
                    $form,
                    (& $Loc "Wpisane hasła konta SQL Server (Grupa 4) nie są identyczne." "The SQL Server account passwords (Group 4) do not match."),
                    (& $Loc "Błąd hasła SQL" "SQL Password Mismatch"),
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Warning
                ) | Out-Null
                return
            }
            $secSqlPwd = ConvertTo-SecureString -String $txtSqlPwd1.Text -AsPlainText -Force
        }

        if (-not $SimMode) {
            $selGroups = @()
            if ($spec.IncludeOus)      { $selGroups += (& $Loc "1. OU" "1. OUs") }
            if ($spec.IncludeAccounts) { $selGroups += (& $Loc "2. Konta SP" "2. SP Accounts") }
            if ($spec.IncludeHttpSpns) { $selGroups += (& $Loc "3. HTTP SPN" "3. HTTP SPNs") }
            if ($spec.IncludeSql)         { $selGroups += (& $Loc "4. SQL/gMSA" "4. SQL/gMSA") }
            if ($spec.DelegateSpnToGroup) { $selGroups += (& $Loc "5. Delegacja SPN ($($spec.SpnDelegateGroup) / $($spec.SpnDelegateScope))" "5. SPN Delegation ($($spec.SpnDelegateGroup) / $($spec.SpnDelegateScope))") }
            if ($spec.CreateKdsRootKey)   { $selGroups += "KDS Root Key" }
            $grpStr = $selGroups -join ", "
            $hostsStr = if ($spec.IncludeHttpSpns) { ((@($spec.WfeHostNames) + @($spec.AdditionalWebHosts)) -join ', ') } else { (& $Loc "(pominięto)" "(skipped)") }
            $sqlStr   = if ($spec.IncludeSql) { $(if ($spec.UseSqlGmsa) { "gMSA ($($spec.SqlServerHost))" } else { "$($spec.SqlEngineAccount) ($($spec.SqlServerHost))" }) } else { (& $Loc "(pominięto)" "(skipped)") }
            $confirmMsg = & $Loc `
                "Czy na pewno chcesz wykonać konfigurację w Active Directory?`n`n• Domena: $($script:KerberosGuiEnv.DomainDns)`n• Wybrane grupy: $grpStr`n• SharePoint OU: $($spec.SharePointOu)`n• AppPool SPN konto: $($spec.AppPoolAccount)`n• Hosty WFE/HTTP: $hostsStr`n• SQL / gMSA: $sqlStr`n`nOperacja jest idempotentna (istniejące konta i SPN nie są usuwane)." `
                "Are you sure you want to apply changes in Active Directory?`n`n• Domain: $($script:KerberosGuiEnv.DomainDns)`n• Selected groups: $grpStr`n• SharePoint OU: $($spec.SharePointOu)`n• AppPool SPN account: $($spec.AppPoolAccount)`n• WFE/HTTP hosts: $hostsStr`n• SQL / gMSA: $sqlStr`n`nOperation is idempotent (existing accounts and SPNs are preserved)."
            if ([System.Windows.Forms.MessageBox]::Show($form, $confirmMsg, (& $Loc "Potwierdzenie zmian w AD" "Confirm AD Changes"), [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question, [System.Windows.Forms.MessageBoxDefaultButton]::Button2) -ne [System.Windows.Forms.DialogResult]::Yes) {
                return
            }
        }

        $tabs.SelectedTab = $tabLog
        $script:KerberosGuiShowingManualScript = $false
        $rtbLog.Clear()
        & $RefreshCliPreview
        & $SetBusy $true
        $pbMain.Value = 0
        try {
            $progCb = {
                param([int]$Pct, [string]$Txt)
                $pbMain.Value = [Math]::Max(0, [Math]::Min(100, $Pct))
                $lblFooterStatus.Text = $Txt
                [System.Windows.Forms.Application]::DoEvents()
            }
            $script:FooterStatusIsDefault = $false
            $res = Invoke-SPF2013KerberosAdProvisioning `
                -Spec $spec `
                -AccountPassword $secPwd `
                -SqlAccountPassword $secSqlPwd `
                -SimulateOnly $SimMode `
                -AllowConsolePasswordPrompt $false `
                -OnLog $AppendLog `
                -OnProgress $progCb

            if ($res.Success) {
                if (-not $SimMode) {
                    $script:KerberosGuiEnv = Get-SPF2013KerberosAdEnvironment
                    & $ApplyLang
                }
                $lblFooterStatus.ForeColor = [System.Drawing.Color]::FromArgb(22, 101, 52)
                $lblFooterStatus.Text = if ($SimMode) {
                    & $Loc "[OK] Symulacja zakończona — 0 konfliktów SPN. Możesz kliknąć 'Wykonaj w AD'." "[OK] Dry-run completed — 0 SPN conflicts. Safe to click 'Execute in AD'."
                } else {
                    & $Loc "[OK] Konfiguracja AD zakończona pomyślnie (0 konfliktów SPN)." "[OK] Active Directory provisioning completed successfully (0 SPN conflicts)."
                }
            } else {
                $lblFooterStatus.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
                $lblFooterStatus.Text = "[ERR] $($res.Summary)"
            }
        } catch {
            & $AppendLog "EXCEPTION: $($_.Exception.Message)" "ERR"
            $lblFooterStatus.ForeColor = [System.Drawing.Color]::FromArgb(185, 28, 28)
            $lblFooterStatus.Text = "[ERR] $($_.Exception.Message)"
        } finally {
            & $SetBusy $false
        }
    }

    $LayoutResponsiveContainers = {
        $availCfgW = [Math]::Max(860, $tabCfg.ClientSize.Width - 26)
        foreach ($gBox in @($grpOu, $grpAccts, $grpHosts, $grpSql, $grpSpnDel)) {
            $gBox.Width = $availCfgW
        }
        $cmbSpnDelScope.Width = [Math]::Max(260, $grpSpnDel.ClientSize.Width - 450)
        $btnPickSpOu.Left  = $grpOu.ClientSize.Width - 124
        $btnPickSqlOu.Left = $grpOu.ClientSize.Width - 124
        $txtSpOu.Width     = [Math]::Max(200, $btnPickSpOu.Left - 170)
        $txtSqlOu.Width    = [Math]::Max(200, $btnPickSqlOu.Left - 170)
        $lblOuHint.Width   = [Math]::Max(200, $grpOu.ClientSize.Width - 450)
        $lblPwdHint.Width  = [Math]::Max(200, $grpAccts.ClientSize.Width - 454)
        $txtWfe.Width      = [Math]::Max(240, $grpHosts.ClientSize.Width - 250)
        $txtAddH.Width     = [Math]::Max(240, $grpHosts.ClientSize.Width - 250)
        $txtSrch.Width     = [Math]::Max(240, $grpHosts.ClientSize.Width - 250)
        $lblHostHint.Width = [Math]::Max(240, $grpHosts.ClientSize.Width - 28)
        $lblSqlHint.Width  = [Math]::Max(240, $grpSql.ClientSize.Width - 30)

        if ($pnlCliBar.ClientSize.Width -gt 200) {
            $btnCopyCli.Left     = $pnlCliBar.ClientSize.Width - 146
            $txtCliPreview.Width = [Math]::Max(200, $btnCopyCli.Left - 20)
        }
        if ($pnlAuditTop.ClientSize.Width -gt 260) {
            $lblAuditSummary.Width = [Math]::Max(200, $pnlAuditTop.ClientSize.Width - 244)
        }
        if ($pnlFooter.ClientSize.Width -gt 520) {
            $lblFooterStatus.Width = [Math]::Max(220, $btnWhatIf.Left - 24)
        }
    }
    $tabCfg.add_Resize($LayoutResponsiveContainers)
    $pnlCliBar.add_Resize($LayoutResponsiveContainers)
    $pnlAuditTop.add_Resize($LayoutResponsiveContainers)
    $pnlFooter.add_Resize($LayoutResponsiveContainers)
    $form.add_Shown($LayoutResponsiveContainers)

    $btnWhatIf.add_Click({ & $RunProvisionUi $true })
    $btnApply.add_Click({ & $RunProvisionUi $false })

    $script:FooterStatusIsDefault = $true
    & $ApplyLang
    & $SetBusy $false
    & $LayoutResponsiveContainers
    if ($null -ne $OwnerForm) {
        $null = $form.ShowDialog($OwnerForm)
    } else {
        $null = $form.ShowDialog()
    }
    $finalSpecOut = $null
    if ($ReturnSpec) {
        try { $finalSpecOut = & $GetSpecFromUi $false } catch { $finalSpecOut = $null }
    }
    $form.Dispose()
    if ($ReturnSpec) { return $finalSpecOut }
    } finally {
        Set-StrictMode -Version Latest
    }
}

# ---------------------------------------------------------------------------
# Entry point: Auto-GUI on interactive DC (no -WfeHostNames) or -Gui; CLI otherwise
# ---------------------------------------------------------------------------
$hasExplicitSqlArgs = (-not [string]::IsNullOrWhiteSpace($SqlServerHost)) -or [bool]$UseSqlGmsa -or (-not [string]::IsNullOrWhiteSpace($SqlEngineAccount)) -or (-not [string]::IsNullOrWhiteSpace($SqlAgentAccount))
$initialSpec = @{
    IncludeOus                     = (-not [bool]$SkipOuCreation)
    IncludeAccounts                = (-not [bool]$SkipAccountCreation)
    IncludeHttpSpns                = (-not [bool]$SkipHttpSpns)
    IncludeSql                     = ((-not [bool]$SkipSqlProvisioning) -and $hasExplicitSqlArgs)
    SharePointOu                   = $SharePointOu
    SqlOu                          = $SqlOu
    AccountPrefix                  = $AccountPrefix
    InstallAccount                 = $InstallAccount
    FarmAccount                    = $FarmAccount
    AppPoolAccount                 = $AppPoolAccount
    ServicesAccount                = $ServicesAccount
    SearchAccount                  = $SearchAccount
    CrawlAccount                   = $CrawlAccount
    WfeHostNames                   = @(Split-SPF2013HostList -RawItems @($WfeHostNames))
    AdditionalWebHosts             = @(Split-SPF2013HostList -RawItems @($AdditionalWebHosts))
    SearchHostNames                = @(Split-SPF2013HostList -RawItems @($SearchHostNames))
    SqlServerHost                  = $SqlServerHost
    SqlPort                        = $SqlPort
    SqlInstanceName                = $SqlInstanceName
    UseSqlGmsa                     = [bool]$UseSqlGmsa
    SqlEngineAccount               = $SqlEngineAccount
    SqlAgentAccount                = $SqlAgentAccount
    ConfigureConstrainedDelegation = [bool]$ConfigureConstrainedDelegation
    UseProtocolTransition          = [bool]$UseProtocolTransition
    ResetExistingPasswords         = [bool]$ResetExistingPasswords
    SkipSpnDuplicateCheck          = [bool]$SkipSpnDuplicateCheck
    CreateKdsRootKey               = [bool]$CreateKdsRootKey
    DelegateSpnToGroup             = ([bool]$DelegateSpnToGroup -or (-not [string]::IsNullOrWhiteSpace($SpnDelegateGroup)))
    SpnDelegateGroup               = $SpnDelegateGroup
    SpnDelegateScope               = $SpnDelegateScope
}

if ($MyInvocation.InvocationName -ne '.') {
    $shouldLaunchGui = $Gui -or ((-not $NoGui) -and (@($initialSpec.WfeHostNames).Count -eq 0) -and (@($initialSpec.AdditionalWebHosts).Count -eq 0) -and (-not $hasExplicitSqlArgs) -and [Environment]::UserInteractive)
    if ($shouldLaunchGui) {
        if (([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne [System.Threading.ApartmentState]::STA) -and (-not [string]::IsNullOrWhiteSpace($PSCommandPath)) -and (Test-Path -LiteralPath $PSCommandPath)) {
            $quotedSelf = '"' + ($PSCommandPath -replace '"', '\"') + '"'
            $reArgs = @("-NoProfile", "-ExecutionPolicy", "Bypass", "-STA", "-File", $quotedSelf, "-Gui", "-Lang", $Lang)
            $psExe = Join-Path $PSHOME "powershell.exe"
            if (-not (Test-Path -LiteralPath $psExe)) { $psExe = "powershell.exe" }
            Start-Process -FilePath $psExe -ArgumentList $reArgs
            exit 0
        }
        $guiOutSpec = Show-SPF2013KerberosAdGui -InitialSpec $initialSpec -InitialPassword $Password -InitialSqlPassword $SqlPassword -InitialLang $Lang -OwnerForm $OwnerForm -ReturnSpec:$ReturnSpec
        if ($ReturnSpec) { return $guiOutSpec }
        exit 0
    }

    if ($initialSpec.IncludeHttpSpns -and (@($initialSpec.WfeHostNames).Count -eq 0) -and (@($initialSpec.AdditionalWebHosts).Count -eq 0)) {
        Write-StepLog "Parameter -WfeHostNames (or -AdditionalWebHosts) is required in CLI / -NoGui mode (unless -SkipHttpSpns is specified)." "ERR"
        exit 1
    }

    $cliResult = Invoke-SPF2013KerberosAdProvisioning `
        -Spec $initialSpec `
        -AccountPassword $Password `
        -SqlAccountPassword $SqlPassword `
        -SimulateOnly ([bool]$WhatIfPreference) `
        -AllowConsolePasswordPrompt $true

    if (-not $cliResult.Success) {
        exit 1
    }
    exit 0
}
