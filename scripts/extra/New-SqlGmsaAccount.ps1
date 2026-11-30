<#
.SYNOPSIS
    Creates and configures Active Directory Group Managed Service Accounts (gMSA) for SQL Server: sql-engine and sql-agent.

.DESCRIPTION
    Creates two dedicated Group Managed Service Accounts (gMSA) in Active Directory:
      1. sql-engine - for the SQL Server Database Engine service (MSSQLSERVER / MSSQL$<Instance>)
      2. sql-agent  - for the SQL Server Agent service (SQLSERVERAGENT / SQLAgent$<Instance>)

    Configures PrincipalsAllowedToRetrieveManagedPassword for specified SQL Server hosts,
    enables AES128/AES256 Kerberos encryption, optionally registers MSSQLSvc SPNs, and
    optionally installs and tests the gMSA accounts on the local host.

.PARAMETER EngineAccount
    Name of the gMSA account for the SQL Database Engine. Default: "sql-engine".

.PARAMETER AgentAccount
    Name of the gMSA account for the SQL Server Agent. Default: "sql-agent".

.PARAMETER ComputerNames
    Array of SQL Server computer names authorized to retrieve the gMSA password. Default: current computer.

.PARAMETER SqlInstance
    SQL Server instance name (e.g., "SHAREPOINT", or empty for the default instance).

.PARAMETER SqlPort
    TCP port for the SQL Server instance (used when registering SPNs). Default: 1433.

.PARAMETER RegisterSpn
    Registers Kerberos Service Principal Names (MSSQLSvc SPNs) on the sql-engine gMSA account.

.PARAMETER InstallLocally
    Runs Install-ADServiceAccount and Test-ADServiceAccount on the local server.

.PARAMETER Language
    Optional UI/console language code or alias (e.g., "en", "pl", "de-DE").

.EXAMPLE
    .\scripts\extra\New-SqlGmsaAccount.ps1

.EXAMPLE
    .\scripts\extra\New-SqlGmsaAccount.ps1 -ComputerNames "SQL01", "SQL02" -RegisterSpn -SqlPort 1433

.NOTES
    File Name: New-SqlGmsaAccount.ps1
    Requires:  PowerShell 5.1+, ActiveDirectory module, Domain Admin privileges
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string]$EngineAccount = "sql-engine",
    [string]$AgentAccount = "sql-agent",
    [string[]]$ComputerNames = @($env:COMPUTERNAME),
    [string]$SqlInstance = "",
    [int]$SqlPort = 1433,
    [switch]$RegisterSpn,
    [switch]$InstallLocally,
    [Alias("Lang", "UiLanguage")]
    [string]$Language = ""
)

$extraDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }
$scriptsDir = Split-Path -Parent $extraDir
$projectRoot = Split-Path -Parent $scriptsDir
$coreMod = Join-Path $scriptsDir "modules\SPInstaller.Core.ps1"
if (Test-Path -LiteralPath $coreMod) {
    . $coreMod
    $null = Initialize-SPLocalization -Language $Language -ProjectRoot $projectRoot
}

$isAdmin = if (Get-Command Test-SPIsAdministrator -ErrorAction SilentlyContinue) { Test-SPIsAdministrator } else {
    ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}
if (-not $isAdmin) {
    Write-Warning "Administrator privileges with Active Directory account management rights required."
}

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host " CREATING gMSA MANAGED SERVICE ACCOUNTS FOR SQL SERVER" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

# Validate gMSA names (strip optional trailing '$' and enforce 15-character AD sAMAccountName limit)
$EngineAccount = $EngineAccount.Trim().TrimEnd('$')
$AgentAccount  = $AgentAccount.Trim().TrimEnd('$')
foreach ($acctCheck in @($EngineAccount, $AgentAccount)) {
    if ([string]::IsNullOrWhiteSpace($acctCheck) -or $acctCheck.Length -gt 15 -or $acctCheck -notmatch '^[A-Za-z0-9._-]+$') {
        Write-Host "[ERROR] Invalid gMSA account name '$acctCheck' (must be 1-15 ASCII characters without trailing '$')." -ForegroundColor Red
        exit 1
    }
}

# 2. Verify Active Directory domain membership
$compSystem = try {
    if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) { Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop }
    else { Get-WmiObject -Class Win32_ComputerSystem -ErrorAction Stop }
} catch { $null }

if ($null -eq $compSystem -or -not $compSystem.PartOfDomain) {
    Write-Host "`n[ERROR] This server is not joined to an Active Directory domain!" -ForegroundColor Red
    Write-Host "gMSA managed service accounts can only be created in an Active Directory domain." -ForegroundColor Yellow
    exit 1
}

$domainDns = $compSystem.Domain
Write-Host "`n[INFO] AD Domain: $domainDns" -ForegroundColor Cyan

# 3. Verify ActiveDirectory module
if (-not (Get-Module -Name "ActiveDirectory" -ListAvailable -ErrorAction SilentlyContinue)) {
    Write-Host "[INFO] Installing RSAT-AD-PowerShell tools..." -ForegroundColor Yellow
    try {
        if (Get-Command Install-WindowsFeature -ErrorAction SilentlyContinue) {
            Install-WindowsFeature -Name RSAT-AD-PowerShell -IncludeAllSubFeature -ErrorAction Stop | Out-Null
        }
    } catch {
        Write-Host "[ERROR] Failed to install ActiveDirectory module: $($_.Exception.Message)" -ForegroundColor Red
        exit 1
    }
}
try {
    Import-Module -Name "ActiveDirectory" -ErrorAction Stop
} catch {
    Write-Host "[ERROR] ActiveDirectory module could not be loaded: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

# 4. Check KDS Root Key (Kds module may only be present on Domain Controllers; on member servers proceed with warning)
Write-Host "`n[1/5] Verifying KDS Root Key presence in the domain..." -ForegroundColor Cyan
if (Get-Command Get-KdsRootKey -ErrorAction SilentlyContinue) {
    $kdsKeys = try { @(Get-KdsRootKey -ErrorAction SilentlyContinue) } catch { @() }
    if ($kdsKeys.Count -eq 0) {
        Write-Host "[WARNING] No KDS Root Key found in domain $domainDns!" -ForegroundColor Yellow
        Write-Host "Active Directory requires a KDS Root Key before creating gMSA accounts." -ForegroundColor Yellow
        $kdsScript = Join-Path $extraDir "Initialize-KdsRootKey.ps1"
        if (Test-Path -LiteralPath $kdsScript) {
            if ($PSCmdlet.ShouldProcess("Active Directory ($domainDns)", "Initialize KDS Root Key")) {
                Write-Host "Launching automatic KDS Root Key initialization..." -ForegroundColor Cyan
                & $kdsScript -Language $Language
                $kdsKeys = try { @(Get-KdsRootKey -ErrorAction SilentlyContinue) } catch { @() }
                if ($kdsKeys.Count -eq 0) {
                    Write-Host "[ERROR] KDS Root Key is still missing after initialization attempt. Aborting gMSA creation." -ForegroundColor Red
                    exit 1
                }
            }
        } else {
            Write-Host "Run first: Add-KdsRootKey -EffectiveTime ((Get-Date).AddHours(-10))" -ForegroundColor Red
            exit 1
        }
    } else {
        Write-Host "[OK] KDS Root Key is present in the domain (Key count: $($kdsKeys.Count))." -ForegroundColor Green
    }
} else {
    Write-Host "[INFO] Get-KdsRootKey cmdlet is not installed on this member server; assuming KDS Root Key is configured on the Domain Controller." -ForegroundColor Yellow
}

# 5. Retrieve computer objects authorized to retrieve gMSA passwords
Write-Host "`n[2/5] Verifying servers authorized for gMSA passwords..." -ForegroundColor Cyan
$authorizedComputers = @()
foreach ($cName in $ComputerNames) {
    $cleanCName = ($cName -split '\.')[0]
    try {
        $adComp = Get-ADComputer -Identity $cleanCName -ErrorAction Stop
        $authorizedComputers += $adComp
        Write-Host "  -> Server: $($adComp.Name) (DNS: $($adComp.DNSHostName))" -ForegroundColor Green
    } catch {
        Write-Host "  [WARNING] Computer '$cleanCName' not found in Active Directory: $($_.Exception.Message)" -ForegroundColor Yellow
    }
}

if ($authorizedComputers.Count -eq 0) {
    Write-Host "[ERROR] No valid computer accounts found to assign gMSA permissions." -ForegroundColor Red
    exit 1
}

# 6. Create or update gMSA accounts: sql-engine and sql-agent
$accountsToCreate = @(
    @{ Name = $EngineAccount; Desc = "gMSA managed service account for SQL Server Database Engine" },
    @{ Name = $AgentAccount;  Desc = "gMSA managed service account for SQL Server Agent" }
)

Write-Host "`n[3/5] Creating gMSA managed service accounts in Active Directory..." -ForegroundColor Cyan
$errorCount = 0

foreach ($acc in $accountsToCreate) {
    $accName = $acc.Name
    $accDesc = $acc.Desc
    $adSvcAcc = try { Get-ADServiceAccount -Identity $accName -Properties PrincipalsAllowedToRetrieveManagedPassword -ErrorAction SilentlyContinue } catch { $null }

    if ($null -eq $adSvcAcc) {
        Write-Host "  -> Creating gMSA account: $accName..." -ForegroundColor Cyan
        if ($PSCmdlet.ShouldProcess("AD Account: $accName", "Create gMSA")) {
            try {
                New-ADServiceAccount -Name $accName `
                    -Description $accDesc `
                    -DNSHostName "$accName.$domainDns" `
                    -PrincipalsAllowedToRetrieveManagedPassword $authorizedComputers `
                    -KerberosEncryptionType AES128,AES256 `
                    -Enabled $true `
                    -ErrorAction Stop

                Write-Host "     [OK] gMSA account '$accName' created successfully." -ForegroundColor Green
            } catch {
                $errorCount++
                Write-Host "     [ERROR] Failed to create account '$accName': $($_.Exception.Message)" -ForegroundColor Red
            }
        }
    } else {
        Write-Host "  -> gMSA account '$accName' already exists in the domain. Merging authorized server principals..." -ForegroundColor Yellow
        if ($PSCmdlet.ShouldProcess("AD Account: $accName", "Merge authorized server principals")) {
            try {
                # Merge existing principals with requested computers so previously authorized SQL hosts are preserved
                $mergedPrincipals = New-Object 'System.Collections.Generic.List[object]'
                $seenDNs = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
                foreach ($existingDn in @($adSvcAcc.PrincipalsAllowedToRetrieveManagedPassword)) {
                    $dnStr = [string]$existingDn
                    if (-not [string]::IsNullOrWhiteSpace($dnStr) -and $seenDNs.Add($dnStr)) {
                        $mergedPrincipals.Add($dnStr)
                    }
                }
                foreach ($compObj in $authorizedComputers) {
                    $dnStr = [string]$compObj.DistinguishedName
                    if (-not [string]::IsNullOrWhiteSpace($dnStr) -and $seenDNs.Add($dnStr)) {
                        $mergedPrincipals.Add($compObj)
                    }
                }
                Set-ADServiceAccount -Identity $accName `
                    -PrincipalsAllowedToRetrieveManagedPassword @($mergedPrincipals.ToArray()) `
                    -ErrorAction Stop
                Write-Host "     [OK] Permissions for account '$accName' updated (total authorized principals: $($mergedPrincipals.Count))." -ForegroundColor Green
            } catch {
                $errorCount++
                Write-Host "     [ERROR] Error updating account '$accName': $($_.Exception.Message)" -ForegroundColor Red
            }
        }
    }
}

# 7. Optional registration of Kerberos Service Principal Names (SPN) on sql-engine account
if ($RegisterSpn) {
    Write-Host "`n[4/5] Registering SPNs (Kerberos) for account '$EngineAccount'..." -ForegroundColor Cyan
    $spnList = @()
    foreach ($comp in $authorizedComputers) {
        $fqdn = $comp.DNSHostName
        $netbios = $comp.Name

        $spnList += "MSSQLSvc/${fqdn}:${SqlPort}"
        $spnList += "MSSQLSvc/${netbios}:${SqlPort}"
        if (-not [string]::IsNullOrWhiteSpace($SqlInstance)) {
            $spnList += "MSSQLSvc/${fqdn}:${SqlInstance}"
            $spnList += "MSSQLSvc/${netbios}:${SqlInstance}"
        }
    }

    try {
        $existingSpn = @((Get-ADServiceAccount -Identity $EngineAccount -Properties ServicePrincipalNames -ErrorAction Stop).ServicePrincipalNames | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ })
        $toAdd = @($spnList | Where-Object { $existingSpn -notcontains $_ } | Select-Object -Unique)
        if ($toAdd.Count -gt 0) {
            if ($PSCmdlet.ShouldProcess("AD Account: $EngineAccount", "Add ServicePrincipalNames ($($toAdd -join ', '))")) {
                Set-ADServiceAccount -Identity $EngineAccount -ServicePrincipalNames @{ Add = [string[]]$toAdd } -ErrorAction Stop
                Write-Host "  -> [OK] Registered SPNs:" -ForegroundColor Green
                foreach ($s in $toAdd) { Write-Host "     * $s" -ForegroundColor Green }
            }
        } else {
            Write-Host "  -> [OK] Required SPNs are already registered on account '$EngineAccount'." -ForegroundColor Green
        }
    } catch {
        $errorCount++
        Write-Host "  [ERROR] SPN registration error: $($_.Exception.Message)" -ForegroundColor Red
    }
} else {
    Write-Host "`n[4/5] SPN registration skipped (use -RegisterSpn to register Kerberos SPNs)." -ForegroundColor DarkGray
}

# 8. Local installation and verification (Install-ADServiceAccount / Test-ADServiceAccount)
if ($InstallLocally) {
    Write-Host "`n[5/5] Installing and testing gMSA accounts locally on current server ($env:COMPUTERNAME)..." -ForegroundColor Cyan
    $localClean = ($env:COMPUTERNAME -split '\.')[0].ToUpper()
    $isLocalAuthorized = $null -ne ($authorizedComputers | Where-Object { ($_.Name).ToUpper() -eq $localClean })

    if ($isLocalAuthorized) {
        foreach ($acc in $accountsToCreate) {
            $accName = $acc.Name
            if ($PSCmdlet.ShouldProcess("Local Host ($env:COMPUTERNAME)", "Install gMSA '$accName'")) {
                try {
                    Install-ADServiceAccount -Identity $accName -ErrorAction Stop
                    $testResult = Test-ADServiceAccount -Identity $accName -ErrorAction SilentlyContinue
                    if ($testResult) {
                        Write-Host "  -> [OK] Account '$accName': Installed and tested successfully (Status: READY)." -ForegroundColor Green
                    } else {
                        Write-Host "  -> [WARNING] Account '$accName': Installed, but Test-ADServiceAccount returned False." -ForegroundColor Yellow
                        Write-Host "     (A server reboot or Kerberos ticket refresh via klist purge may be required)." -ForegroundColor Gray
                    }
                } catch {
                    $errorCount++
                    Write-Host "  -> [ERROR] Local installation error for account '$accName': $($_.Exception.Message)" -ForegroundColor Red
                }
            }
        }
    } else {
        Write-Host "  -> Current server ($env:COMPUTERNAME) is not in ComputerNames list. Skipping local installation." -ForegroundColor DarkGray
    }
}

# 9. Summary and usage instructions
$domainNetbios = try {
    $adDom = Get-ADDomain -ErrorAction SilentlyContinue
    if ($adDom -and -not [string]::IsNullOrWhiteSpace($adDom.NetBIOSName)) {
        [string]$adDom.NetBIOSName.ToUpper()
    } else {
        ($domainDns -split '\.')[0].ToUpper()
    }
} catch {
    ($domainDns -split '\.')[0].ToUpper()
}

Write-Host "`n==========================================================" -ForegroundColor Green
Write-Host " SQL SERVER gMSA ACCOUNTS SUMMARY" -ForegroundColor Green
Write-Host "==========================================================" -ForegroundColor Green
Write-Host "  SQL Database Engine Account: $domainNetbios\$EngineAccount`$" -ForegroundColor Cyan
Write-Host "  SQL Server Agent Account:    $domainNetbios\$AgentAccount`$" -ForegroundColor Cyan
Write-Host "  Authorized Servers:          $($ComputerNames -join ', ')" -ForegroundColor Gray
Write-Host "`nHOW TO USE gMSA ACCOUNTS IN SQL SERVER:" -ForegroundColor Yellow
Write-Host "  1. Open SQL Server Configuration Manager on the database server." -ForegroundColor Gray
Write-Host "  2. Right-click 'SQL Server (MSSQLSERVER / SHAREPOINT)' -> Properties." -ForegroundColor Gray
Write-Host "  3. On the 'Log On' tab, select 'This account' and enter: $domainNetbios\$EngineAccount`$" -ForegroundColor Gray
Write-Host "  4. LEAVE THE PASSWORD FIELD BLANK (Active Directory manages the password automatically) and click OK." -ForegroundColor Yellow
Write-Host "  5. Repeat the steps above for 'SQL Server Agent' using account: $domainNetbios\$AgentAccount`$" -ForegroundColor Gray
Write-Host "==========================================================" -ForegroundColor Green
if ($errorCount -gt 0) {
    Write-Host "[ERROR] Completed with $errorCount error(s)." -ForegroundColor Red
    exit 1
}
exit 0
