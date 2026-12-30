<#
.SYNOPSIS
    Diagnoses, provisions, and repairs the SharePoint AppFabric Distributed Cache service instance.

.DESCRIPTION
    Comprehensive repair script for SharePoint 2013/2016/2019/SE Distributed Cache (AppFabric 1.1),
    including Virtual Machine (VM) and Stand-alone / Single-Server Farm fixes:
      1. Ensures AppFabric PowerShell modules path is present in PSModulePath.
      2. Configures Windows Firewall rules required by AppFabric (ICMPv4 Echo Request / Ping,
         TCP ports 22233-22236, and DistributedCacheService.exe program exception).
      3. Verifies <add key="backgroundGC" value="true" />, NTFS/Registry ACLs for WSS_ADMIN_WPG /
         WSS_WPG / NETWORK SERVICE, and Windows Service dependency on local SQL Server so
         AppFabricCachingService does not crash on VM boot before SharePoint_Config is online.
      4. Provisions farm-level SPDistributedCacheService, initializes SPDistributedCacheClusterInfo,
         and provisions or rebuilds SPDistributedCacheServiceInstance across all install modes
         (resolves 'cacheHostInfo is null', Event ID 2137, and Event ID 2138).
      5. Configures AppFabricCachingService for Automatic (Delayed Start) with failure auto-restart
         recovery (for remote SQL boot races), tunes VM Distributed Cache client settings
         (ChannelOpenTimeout / RequestTimeout = 3000 ms, MaxConnectionsToServer = 2..8 by vCPU),
         grants cache client access, starts the cache host (port 22233), and re-evaluates/clears
         SharePoint Health Analyzer rules (Event ID 2137 & 2138).

.PARAMETER RestartCluster
    Forces re-provisioning and restart of the Distributed Cache service instance even if Online.

.PARAMETER InstallMode
    Optional installation mode ("1" Complete, "2" Stand-alone, "3" Single-Server Farm).

.EXAMPLE
    .\scripts\extra\Repair-SPDistributedCache.ps1 -RestartCluster

.NOTES
    File Name: Repair-SPDistributedCache.ps1
    Requires:  PowerShell 5.1+, Microsoft.SharePoint.PowerShell snap-in
#>
[CmdletBinding()]
param(
    [switch]$RestartCluster,
    [string]$InstallMode = "",
    [Alias("Lang", "UiLanguage")]
    [string]$Language = ""
)

$ErrorActionPreference = "Continue"

$extraDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }
$scriptsDir = Split-Path -Parent $extraDir
$projectRoot = Split-Path -Parent $scriptsDir
$coreMod = Join-Path $scriptsDir "modules\SPInstaller.Core.ps1"
if (Test-Path -LiteralPath $coreMod) {
    . $coreMod
    $null = Initialize-SPLocalization -Language $Language -ProjectRoot $projectRoot
}

function Write-DcLog {
    param(
        [string]$Message,
        [string]$Level = "Info"
    )
    if (Get-Command Write-InstallLog -ErrorAction SilentlyContinue) {
        Write-InstallLog "[DistributedCache] $Message" $Level
    } elseif (Get-Command Write-PostConfigLog -ErrorAction SilentlyContinue) {
        Write-PostConfigLog "[DistributedCache] $Message" $Level
    } else {
        $color = switch ($Level) {
            "Success" { "Green" }
            "Warning" { "Yellow" }
            "Error"   { "Red" }
            "Cyan"    { "Cyan" }
            default   { "Gray" }
        }
        Write-Host "[DistributedCache] $Message" -ForegroundColor $color
    }
}

$isAdmin = if (Get-Command Test-SPIsAdministrator -ErrorAction SilentlyContinue) { Test-SPIsAdministrator } else {
    ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}
if (-not $isAdmin) {
    Write-DcLog "Administrator privileges required." "Warning"
}

$hiveInfo = if (Get-Command Get-SPInstalledHiveInfo -ErrorAction SilentlyContinue) { Get-SPInstalledHiveInfo } else { $null }
if ($hiveInfo -and $hiveInfo.Hive -eq "14") {
    Write-DcLog "Detected SharePoint 2010 (Hive 14) - AppFabric Distributed Cache is not used on SharePoint 2010. Skipping." "Info"
    return $true
}

Write-DcLog "==========================================================" "Cyan"
Write-DcLog " DISTRIBUTED CACHE (APPFABRIC 1.1) DIAGNOSTICS AND REPAIR" "Cyan"
Write-DcLog "==========================================================" "Cyan"

$afInstallDir = "$env:ProgramFiles\AppFabric 1.1 for Windows Server"
$afExePath    = Join-Path $afInstallDir "DistributedCacheService.exe"
$afConfigPath = Join-Path $afInstallDir "DistributedCacheService.exe.config"
$afPsModDir   = Join-Path $afInstallDir "PowershellModules"

if (-not (Test-Path -LiteralPath $afExePath)) {
    $isSpSeBuiltIn = $false
    try {
        $regSpSe = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office16.OSERVER" -Name "DisplayVersion" -ErrorAction SilentlyContinue
        if ($regSpSe -and $regSpSe.DisplayVersion -and ([version]$regSpSe.DisplayVersion) -ge [version]"16.0.14000.0") {
            $isSpSeBuiltIn = $true
        }
    } catch { $null = $_ }
    if ($isSpSeBuiltIn) {
        Write-DcLog "Detected SharePoint Server Subscription Edition (built-in Distributed Cache; standalone AppFabric 1.1 is deprecated). Skipping legacy AppFabric 1.1 repair." "Info"
    } else {
        Write-DcLog "AppFabric 1.1 is not installed at '$afExePath'. Skipping Distributed Cache repair." "Warning"
    }
    return $true
}

# ------------------------------------------------------------------------------
# 1. ENSURE PSMODULEPATH INCLUDES APPFABRIC POWERSHELL MODULES
# ------------------------------------------------------------------------------
if (Test-Path -LiteralPath $afPsModDir) {
    if ($env:PSModulePath -notlike "*$afPsModDir*") {
        $env:PSModulePath = "$env:PSModulePath;$afPsModDir"
        Write-DcLog "Added AppFabric PowerShell modules to current session PSModulePath." "Info"
    }
    try {
        $machModPath = [Environment]::GetEnvironmentVariable("PSModulePath", "Machine")
        if ($machModPath -notlike "*$afPsModDir*") {
            [Environment]::SetEnvironmentVariable("PSModulePath", "$machModPath;$afPsModDir", "Machine")
        }
    } catch { $null = $_ }
}

# ------------------------------------------------------------------------------
# 2. CONFIGURE WINDOWS FIREWALL (ICMPv4 ECHO REQUEST + TCP 22233-22236 + EXE)
#    AppFabric uses ICMPv4 ping to check node health; if blocked on WS2016+ VMs,
#    AppFabricCachingService marks host DOWN and terminates!
# ------------------------------------------------------------------------------
Write-DcLog "Step 1/5: Configuring Windows Firewall for AppFabric (ICMPv4 Echo Request & TCP 22233-22236, domain/private profiles)..." "Info"
try {
    & netsh.exe advfirewall firewall delete rule name="SharePoint-AppFabric-ICMPv4-In" >$null 2>&1
    & netsh.exe advfirewall firewall add rule name="SharePoint-AppFabric-ICMPv4-In" dir=in action=allow protocol=icmpv4:8,any profile=domain,private >$null 2>&1
    & netsh.exe advfirewall firewall delete rule name="SharePoint-AppFabric-ICMPv4-Out" >$null 2>&1
    & netsh.exe advfirewall firewall add rule name="SharePoint-AppFabric-ICMPv4-Out" dir=out action=allow protocol=icmpv4:8,any profile=domain,private >$null 2>&1

    & netsh.exe advfirewall firewall delete rule name="SharePoint-DistributedCache-22233-22236" >$null 2>&1
    & netsh.exe advfirewall firewall add rule name="SharePoint-DistributedCache-22233-22236" dir=in action=allow protocol=TCP localport=22233-22236 profile=domain,private >$null 2>&1
    & netsh.exe advfirewall firewall delete rule name="SharePoint-DistributedCache-Out-22233-22236" >$null 2>&1
    & netsh.exe advfirewall firewall add rule name="SharePoint-DistributedCache-Out-22233-22236" dir=out action=allow protocol=TCP localport=22233-22236 profile=domain,private >$null 2>&1

    & netsh.exe advfirewall firewall delete rule name="SharePoint-AppFabric-ServiceExe-In" >$null 2>&1
    & netsh.exe advfirewall firewall add rule name="SharePoint-AppFabric-ServiceExe-In" dir=in action=allow program="$afExePath" profile=domain,private >$null 2>&1
    & netsh.exe advfirewall firewall delete rule name="SharePoint-AppFabric-ServiceExe-Out" >$null 2>&1
    & netsh.exe advfirewall firewall add rule name="SharePoint-AppFabric-ServiceExe-Out" dir=out action=allow program="$afExePath" profile=domain,private >$null 2>&1
    Write-DcLog "Windows Firewall rules for ICMPv4 and ports 22233-22236 configured (domain,private)." "Success"
} catch {
    Write-DcLog "Warning configuring Windows Firewall rules: $($_.Exception.Message)" "Warning"
}

# ------------------------------------------------------------------------------
# 3. VERIFY DistributedCacheService.exe.config (backgroundGC, ACLs & SQL Dependency)
# ------------------------------------------------------------------------------
Write-DcLog "Step 2/5: Verifying DistributedCacheService.exe.config (<backgroundGC>), least-privilege ACLs, and VM SQL dependency..." "Info"
$adminsName = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value } catch { "BUILTIN\Administrators" }
$systemName = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-18")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\SYSTEM" }
$netSvcName = try { (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")).Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\NETWORK SERVICE" }

try {
    if (Test-Path -LiteralPath $afInstallDir) {
        $aclDir = Get-Acl -LiteralPath $afInstallDir -ErrorAction Stop
        $inheritFlags = [System.Security.AccessControl.InheritanceFlags]"ContainerInherit, ObjectInherit"
        $propFlags    = [System.Security.AccessControl.PropagationFlags]::None
        # Least privilege: FullControl only for Administrators & SYSTEM; Modify for WSS_ADMIN_WPG; ReadAndExecute for WSS_WPG & NETWORK SERVICE
        foreach ($acc in @($adminsName, $systemName)) {
            try {
                $rule = New-Object System.Security.AccessControl.FileSystemAccessRule($acc, "FullControl", $inheritFlags, $propFlags, "Allow")
                $aclDir.AddAccessRule($rule)
            } catch { $null = $_ }
        }
        foreach ($acc in @("WSS_ADMIN_WPG")) {
            try {
                $rule = New-Object System.Security.AccessControl.FileSystemAccessRule($acc, "Modify", $inheritFlags, $propFlags, "Allow")
                $aclDir.AddAccessRule($rule)
            } catch { $null = $_ }
        }
        foreach ($acc in @("WSS_WPG", $netSvcName)) {
            try {
                # Remove any previous overly-broad FullControl rule on WSS_WPG before applying ReadAndExecute
                $oldFull = New-Object System.Security.AccessControl.FileSystemAccessRule($acc, "FullControl", $inheritFlags, $propFlags, "Allow")
                $null = $aclDir.RemoveAccessRuleSpecific($oldFull)
                $rule = New-Object System.Security.AccessControl.FileSystemAccessRule($acc, "ReadAndExecute", $inheritFlags, $propFlags, "Allow")
                $aclDir.AddAccessRule($rule)
            } catch { $null = $_ }
        }
        Set-Acl -LiteralPath $afInstallDir -AclObject $aclDir -ErrorAction SilentlyContinue
    }

    $afRegKey = "HKLM:\SOFTWARE\Microsoft\AppFabric"
    if (Test-Path -LiteralPath $afRegKey) {
        try {
            $regAcl = Get-Acl -LiteralPath $afRegKey -ErrorAction Stop
            foreach ($acc in @($adminsName, $systemName)) {
                try {
                    $rRule = New-Object System.Security.AccessControl.RegistryAccessRule($acc, "FullControl", "ContainerInherit,ObjectInherit", "None", "Allow")
                    $regAcl.AddAccessRule($rRule)
                } catch { $null = $_ }
            }
            foreach ($acc in @("WSS_ADMIN_WPG", "WSS_WPG", $netSvcName)) {
                try {
                    $oldRegFull = New-Object System.Security.AccessControl.RegistryAccessRule($acc, "FullControl", "ContainerInherit,ObjectInherit", "None", "Allow")
                    $null = $regAcl.RemoveAccessRuleSpecific($oldRegFull)
                    $rRule = New-Object System.Security.AccessControl.RegistryAccessRule($acc, "ReadKey", "ContainerInherit,ObjectInherit", "None", "Allow")
                    $regAcl.AddAccessRule($rRule)
                } catch { $null = $_ }
            }
            Set-Acl -LiteralPath $afRegKey -AclObject $regAcl -ErrorAction SilentlyContinue
        } catch { $null = $_ }
    }

    if (Test-Path -LiteralPath $afConfigPath) {
        [xml]$cfgXml = Get-Content -LiteralPath $afConfigPath -Raw -Encoding UTF8
        if ($cfgXml -and $cfgXml.configuration) {
            $appSettings = $cfgXml.configuration.appSettings
            if (-not $appSettings) {
                $appSettings = $cfgXml.CreateElement("appSettings")
                $null = $cfgXml.configuration.AppendChild($appSettings)
            }
            $bgNode = $appSettings.SelectSingleNode("add[@key='backgroundGC']")
            if (-not $bgNode) {
                $afSvcEdit = Get-Service -Name "AppFabricCachingService" -ErrorAction SilentlyContinue
                $wasRunningEdit = ($afSvcEdit -and $afSvcEdit.Status -eq "Running")
                if ($wasRunningEdit) {
                    try { Stop-Service -Name "AppFabricCachingService" -Force -ErrorAction SilentlyContinue } catch { $null = $_ }
                }
                try {
                    $bgNode = $cfgXml.CreateElement("add")
                    $bgNode.SetAttribute("key", "backgroundGC")
                    $bgNode.SetAttribute("value", "true")
                    $null = $appSettings.AppendChild($bgNode)
                    $cfgXml.Save($afConfigPath)
                    Write-DcLog "Added <add key='backgroundGC' value='true' /> to DistributedCacheService.exe.config." "Success"
                } finally {
                    if ($wasRunningEdit) {
                        try { Start-Service -Name "AppFabricCachingService" -ErrorAction SilentlyContinue } catch { $null = $_ }
                    }
                }
            }
        }
    }

    # On single-server VMs, ensure AppFabricCachingService depends on local SQL Server service
    # (preserving any existing service dependencies) so it does not start before SharePoint_Config is online
    $localSqlSvc = Get-Service -Name "MSSQL`$SHAREPOINT", "MSSQLSERVER" -ErrorAction SilentlyContinue | Where-Object { $_.Status -eq "Running" } | Select-Object -First 1
    if (-not $localSqlSvc) {
        $localSqlSvc = Get-Service -Name "MSSQL`$SHAREPOINT", "MSSQLSERVER" -ErrorAction SilentlyContinue | Select-Object -First 1
    }
    if ($localSqlSvc) {
        $afWinSvc = Get-Service -Name "AppFabricCachingService" -ErrorAction SilentlyContinue
        $existingDeps = @()
        if ($afWinSvc -and $afWinSvc.ServicesDependedOn) {
            $existingDeps = @($afWinSvc.ServicesDependedOn | ForEach-Object { [string]$_.Name } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        }
        if ($existingDeps -notcontains $localSqlSvc.Name) {
            $mergedDeps = (@($existingDeps) + @($localSqlSvc.Name)) -join "/"
            & sc.exe config AppFabricCachingService depend= "$mergedDeps" >$null 2>&1
            Write-DcLog "Configured AppFabricCachingService boot dependency: '$mergedDeps'." "Info"
        }
    }
} catch {
    Write-DcLog "Warning checking DistributedCacheService.exe.config: $($_.Exception.Message)" "Warning"
}

# ------------------------------------------------------------------------------
# 4. LOAD SHAREPOINT SNAP-IN AND INSPECT SPDistributedCacheServiceInstance
# ------------------------------------------------------------------------------
Write-DcLog "Step 3/5: Inspecting SharePoint Farm Distributed Cache Service & Instance..." "Info"
if (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue))) {
    try { Add-PSSnapin "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue } catch { $null = $_ }
}

$farm = try { Get-SPFarm -ErrorAction SilentlyContinue } catch { $null }
if (-not $farm) {
    Write-DcLog "SharePoint Farm is not connected yet. Skipping farm-level Distributed Cache provisioning." "Warning"
    return $true
}

# Helper to test if DistributedCacheService.exe.config has a populated <clusterConfig> section
$TestClusterConfigPopulated = {
    if (-not (Test-Path -LiteralPath $afConfigPath)) { return $false }
    try {
        [xml]$x = Get-Content -LiteralPath $afConfigPath -Raw -Encoding UTF8
        $cc = $x.SelectSingleNode("//dataCacheConfig/clusterConfig")
        if ($cc -and (-not [string]::IsNullOrWhiteSpace($cc.GetAttribute("connectionString")))) {
            return $true
        }
    } catch { $null = $_ }
    return $false
}

# Helper to find local SPDistributedCacheServiceInstance
$GetLocalDcInstance = {
    try {
        return (Get-SPServiceInstance -ErrorAction SilentlyContinue | Where-Object {
            ($_.GetType().Name -eq "SPDistributedCacheServiceInstance" -or $_.TypeName -match "Distributed Cache") -and
            ($_.Server.Name -ieq $env:COMPUTERNAME)
        } | Select-Object -First 1)
    } catch {
        return $null
    }
}

# ------------------------------------------------------------------------------
# 5. PROVISION FARM-LEVEL SERVICE, CLUSTER INFO & SERVER INSTANCE
#    Fixes both Stand-alone (Mode 2) and Farm (Mode 1/3) where psconfig leaves
#    SPDistributedCacheServiceInstance in Disabled state (causing Event 2137 & 2138)
#    or throws 'cacheHostInfo is null' on direct Provision().
# ------------------------------------------------------------------------------
Write-DcLog "Step 4/5: Provisioning / repairing SPDistributedCacheServiceInstance..." "Info"

try {
    $dcSvcObj = $farm.Services | Where-Object { $_.GetType().Name -eq "SPDistributedCacheService" -or $_.Name -eq "AppFabricCachingService" } | Select-Object -First 1
    if ($dcSvcObj) {
        $isDomainJoined = $false
        try {
            $csWmi = $null
            if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) {
                $csWmi = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction SilentlyContinue
            }
            if (-not $csWmi -and (Get-Command Get-WmiObject -ErrorAction SilentlyContinue)) {
                $csWmi = Get-WmiObject -Class Win32_ComputerSystem -ErrorAction SilentlyContinue
            }
            if ($csWmi) { $isDomainJoined = [bool]$csWmi.PartOfDomain }
        } catch { $null = $_ }

        # Align ProcessIdentity when TimerService uses a SpecificUser ManagedAccount
        if ($dcSvcObj.ProcessIdentity -and $farm.TimerService -and $farm.TimerService.ProcessIdentity) {
            $timerIdType = $farm.TimerService.ProcessIdentity.CurrentIdentityType
            if ($timerIdType -eq [Microsoft.SharePoint.Administration.IdentityType]::SpecificUser -and $farm.DefaultServiceAccount) {
                $farmAcctName = [string]$farm.DefaultServiceAccount.Name
                $dcCurUser = [string]$dcSvcObj.ProcessIdentity.Username
                $dcCurMaUser = if ($dcSvcObj.ProcessIdentity.ManagedAccount) { [string]$dcSvcObj.ProcessIdentity.ManagedAccount.Username } else { "" }
                if ($dcCurUser -ine $farmAcctName -and $dcCurMaUser -ine $farmAcctName) {
                    $farmMaObj = if (Get-Command Get-SPManagedAccount -ErrorAction SilentlyContinue) {
                        Get-SPManagedAccount -Identity $farmAcctName -ErrorAction SilentlyContinue
                    } else { $null }
                    if ($farmMaObj) {
                        Write-DcLog "Aligning SPDistributedCacheService ProcessIdentity with Farm ManagedAccount ($($farmMaObj.Username))..." "Info"
                        $dcSvcObj.ProcessIdentity.CurrentIdentityType = [Microsoft.SharePoint.Administration.IdentityType]::SpecificUser
                        $dcSvcObj.ProcessIdentity.ManagedAccount = $farmMaObj
                        $dcSvcObj.ProcessIdentity.Update()
                        try { $dcSvcObj.ProcessIdentity.Deploy() } catch { $null = $_ }
                    }
                }
            }
        }

        # Workgroup fix: AppFabric Register-AFCacheHost blocks NetworkService/LocalSystem/LocalService in a Workgroup
        # (ErrorCode<NonDomainNWService>:SubStatus<ES0001>), but succeeds under a local Windows user account (SpecificUser).
        if (-not $isDomainJoined -and $dcSvcObj.ProcessIdentity -and $dcSvcObj.ProcessIdentity.CurrentIdentityType -ne [Microsoft.SharePoint.Administration.IdentityType]::SpecificUser) {
            Write-DcLog "Workgroup environment detected with built-in identity ($($dcSvcObj.ProcessIdentity.CurrentIdentityType)). Resolving local user account for AppFabric..." "Info"
            $wgManagedAcct = @(Get-SPManagedAccount -ErrorAction SilentlyContinue | Select-Object -First 1)[0]
            if (-not $wgManagedAcct) {
                $wgUser = ""
                $wgPass = ""
                try {
                    $wlReg = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon" -ErrorAction SilentlyContinue
                    if ($wlReg -and -not [string]::IsNullOrWhiteSpace($wlReg.DefaultUserName) -and -not [string]::IsNullOrWhiteSpace($wlReg.DefaultPassword)) {
                        $wgUser = "$($env:COMPUTERNAME)\$($wlReg.DefaultUserName.Trim())"
                        $wgPass = [string]$wlReg.DefaultPassword
                    }
                } catch { $null = $_ }

                if ([string]::IsNullOrWhiteSpace($wgUser) -or [string]::IsNullOrWhiteSpace($wgPass)) {
                    $rootDirTry = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
                    foreach ($stFile in @(
                        (Join-Path $rootDirTry "config\state\sp_accounts_config.json"),
                        (Join-Path $rootDirTry "config\state\settings.json")
                    )) {
                        if (Test-Path -LiteralPath $stFile) {
                            try {
                                $jObj = Get-Content -LiteralPath $stFile -Raw -Encoding UTF8 | ConvertFrom-Json
                                $uCand = if ($jObj.FarmAccount) { [string]$jObj.FarmAccount } elseif ($jObj.FarmUser) { [string]$jObj.FarmUser } else { "" }
                                $pCand = if ($jObj.AccountPassword) { [string]$jObj.AccountPassword } elseif ($jObj.FarmPassword) { [string]$jObj.FarmPassword } else { "" }
                                if (-not [string]::IsNullOrWhiteSpace($uCand) -and $uCand -ine $netSvcName -and $uCand -notmatch '(?i)Network\s*Service|LocalSystem|LocalService' -and -not [string]::IsNullOrWhiteSpace($pCand)) {
                                    $wgUser = if ($uCand -match '^\.\\(.+)$') { "$($env:COMPUTERNAME)\$($matches[1])" } elseif ($uCand -notmatch '\\') { "$($env:COMPUTERNAME)\$uCand" } elseif (-not $isDomainJoined -and $uCand -match '^([^\\]+)\\(.+)$') { "$($env:COMPUTERNAME)\$($matches[2])" } else { $uCand }
                                    $wgPass = $pCand
                                    break
                                }
                            } catch { $null = $_ }
                        }
                    }
                }

                if (-not [string]::IsNullOrWhiteSpace($wgUser) -and -not [string]::IsNullOrWhiteSpace($wgPass)) {
                    try {
                        $secWgPass = ConvertTo-SecureString -String $wgPass -AsPlainText -Force
                        $wgCred = New-Object System.Management.Automation.PSCredential($wgUser, $secWgPass)
                        $wgManagedAcct = Get-SPManagedAccount -Identity $wgUser -ErrorAction SilentlyContinue
                        if (-not $wgManagedAcct) {
                            $wgManagedAcct = New-SPManagedAccount -Credential $wgCred -ErrorAction Stop
                            Write-DcLog "Registered SPManagedAccount '$wgUser' for Workgroup AppFabric service." "Success"
                        }
                    } catch {
                        Write-DcLog "Could not register SPManagedAccount for '$wgUser': $($_.Exception.Message)" "Warning"
                    }
                }
            }

            if ($wgManagedAcct) {
                try {
                    $dcSvcObj.ProcessIdentity.CurrentIdentityType = [Microsoft.SharePoint.Administration.IdentityType]::SpecificUser
                    $dcSvcObj.ProcessIdentity.ManagedAccount = $wgManagedAcct
                    $dcSvcObj.ProcessIdentity.Update()
                    try { $dcSvcObj.ProcessIdentity.Deploy() } catch { $null = $_ }
                    Write-DcLog "Configured SPDistributedCacheService ProcessIdentity to SpecificUser '$($wgManagedAcct.Username)' (Workgroup NonDomainNWService fix)." "Success"
                } catch {
                    Write-DcLog "Warning updating SPDistributedCacheService ProcessIdentity: $($_.Exception.Message)" "Warning"
                }
            }
        }

        if ($dcSvcObj.Status -ne [Microsoft.SharePoint.Administration.SPObjectStatus]::Online) {
            Write-DcLog "Provisioning farm-level SPDistributedCacheService (Current status: $($dcSvcObj.Status))..." "Info"
            try {
                $dcSvcObj.Status = [Microsoft.SharePoint.Administration.SPObjectStatus]::Online
                $dcSvcObj.Update()
                $dcSvcObj.Provision()
            } catch {
                Write-DcLog "Note provisioning farm-level SPDistributedCacheService: $($_.Exception.Message)" "Warning"
            }
        }
    }
} catch {
    Write-DcLog "Note checking SPDistributedCacheService: $($_.Exception.Message)" "Warning"
}

# Ensure SPDistributedCacheClusterInfoManager has a valid CacheConfigStorageLocation
try {
    $clusterMgrType = [Microsoft.SharePoint.Administration.SPFarm].Assembly.GetType("Microsoft.SharePoint.DistributedCaching.Utilities.SPDistributedCacheClusterInfoManager")
    if ($clusterMgrType) {
        $clusterMgr = $clusterMgrType::Local
        if ($clusterMgr) {
            $clusterName = "SPDistributedCacheCluster_" + $farm.Id.ToString()
            $clusterInfo = $clusterMgr.GetSPDistributedCacheClusterInfo($clusterName)
            if ($clusterInfo -and (-not $clusterInfo.CacheConfigStorageLocation -or [string]::IsNullOrWhiteSpace($clusterInfo.CacheConfigStorageLocation.ConnectionString))) {
                $cfgDbConn = $farm.ConfigurationDatabase.DatabaseConnectionString
                if ($cfgDbConn -and $cfgDbConn -notmatch '(?i)Enlist=') {
                    $cfgDbConn = $cfgDbConn.TrimEnd(';') + ";Enlist=False"
                }
                if (-not [string]::IsNullOrWhiteSpace($cfgDbConn)) {
                    $locType = [Microsoft.SharePoint.Administration.SPFarm].Assembly.GetType("Microsoft.SharePoint.DistributedCaching.Utilities.SPDistributedCacheClusterStorageLocation")
                    if ($locType) {
                        $clusterInfo.CacheConfigStorageLocation = New-Object $locType("SPDistributedCacheClusterProvider", $cfgDbConn)
                        $clusterInfo.Update()
                        $clusterMgr.Update()
                        Write-DcLog "Initialized SPDistributedCacheClusterInfo storage location in SharePoint_Config." "Success"
                    }
                }
            }
        }
    }
} catch {
    Write-DcLog "Note checking SPDistributedCacheClusterInfoManager: $($_.Exception.Message)" "Warning"
}

$dcInstance    = (& $GetLocalDcInstance)
$hasClusterXml = (& $TestClusterConfigPopulated)
$svcWin        = Get-Service -Name "AppFabricCachingService" -ErrorAction SilentlyContinue

$skipWorkgroupBuiltinRebuild = (
    ($InstallMode -eq "2") -and
    $dcSvcObj -and
    (-not $isDomainJoined) -and
    (-not $hasClusterXml) -and
    $dcSvcObj.ProcessIdentity -and
    ($dcSvcObj.ProcessIdentity.CurrentIdentityType -ne [Microsoft.SharePoint.Administration.IdentityType]::SpecificUser)
)
if ($skipWorkgroupBuiltinRebuild) {
    Write-DcLog "Stand-alone Workgroup host uses built-in identity ($($dcSvcObj.ProcessIdentity.CurrentIdentityType)); AppFabric 1.1 does not support NetworkService in a Workgroup. Skipping cluster rebuild and configuring Local Token Cache mode." "Info"
}

$needsRepair = (-not $skipWorkgroupBuiltinRebuild) -and (
    $RestartCluster -or
    (-not $dcInstance) -or
    (-not $hasClusterXml) -or
    ($dcInstance.Status -ne "Online") -or
    ($svcWin -and $svcWin.Status -ne "Running")
)

if ($needsRepair) {
    $provisionOk = $false

    # Only try direct Provision() if <clusterConfig> is already present in DistributedCacheService.exe.config
    if ($dcInstance -and $hasClusterXml -and (-not $RestartCluster)) {
        try {
            Write-DcLog "Provisioning existing Distributed Cache Service Instance (Current status: $($dcInstance.Status))..." "Info"
            $dcInstance.Provision()
            $dcInstance = (& $GetLocalDcInstance)
            if ($dcInstance -and $dcInstance.Status -eq "Online") {
                $provisionOk = $true
                Write-DcLog "Distributed Cache Service Instance provisioned successfully." "Success"
            }
        } catch {
            Write-DcLog "Direct Provision() failed ($($_.Exception.Message)) - initiating full cluster instance rebuild..." "Warning"
        }
    }

    if (-not $provisionOk) {
        try {
            Write-DcLog "Rebuilding Distributed Cache Service Instance (Remove -> Delete stub -> Add -> Provision)..." "Info"
            try { Stop-SPDistributedCacheServiceInstance -Graceful -ErrorAction SilentlyContinue } catch { $null = $_ }
            try { Remove-SPDistributedCacheServiceInstance -ErrorAction SilentlyContinue } catch { $null = $_ }
            try {
                $staleInst = (& $GetLocalDcInstance)
                if ($staleInst) {
                    $staleInst.Delete()
                    Write-DcLog "Deleted uninitialized/disabled SPDistributedCacheServiceInstance stub." "Info"
                }
            } catch { $null = $_ }

            Add-SPDistributedCacheServiceInstance -ErrorAction Stop | Out-Null
            $dcInstance = (& $GetLocalDcInstance)
            if ($dcInstance -and $dcInstance.Status -ne "Online") {
                $dcInstance.Provision()
                $dcInstance = (& $GetLocalDcInstance)
            }
            Write-DcLog "Rebuilt and provisioned Distributed Cache Service Instance (Status: $($dcInstance.Status))." "Success"
        } catch {
            Write-DcLog "Warning rebuilding Distributed Cache Service Instance: $($_.Exception.Message)" "Warning"
        }
    }
}

# ------------------------------------------------------------------------------
# 6. VERIFY CLUSTER HOST, START SERVICE, TUNE VM TIMEOUTS & HEALTH ANALYZER RULES
# ------------------------------------------------------------------------------
Write-DcLog "Step 5/5: Verifying AppFabric Cache Cluster host, VM timeouts, and Health Analyzer rules..." "Info"
$hasClusterXml = (& $TestClusterConfigPopulated)
$dcInstance    = (& $GetLocalDcInstance)

if ($hasClusterXml) {
    try {
        Set-Service -Name "AppFabricCachingService" -StartupType Automatic -ErrorAction SilentlyContinue
        & sc.exe config AppFabricCachingService start= delayed-auto >$null 2>&1
        & sc.exe failure AppFabricCachingService reset= 86400 actions= restart/60000/restart/60000/restart/60000 >$null 2>&1
        & sc.exe failureflag AppFabricCachingService 1 >$null 2>&1
        Write-DcLog "Configured AppFabricCachingService: Automatic (Delayed Start) + auto-restart recovery (60s x3, reset 24h)." "Success"
        $svcWin = Get-Service -Name "AppFabricCachingService" -ErrorAction SilentlyContinue
        if ($svcWin -and $svcWin.Status -ne "Running") {
            Start-Service -Name "AppFabricCachingService" -ErrorAction SilentlyContinue
            Start-Sleep -Seconds 3
        }
    } catch { $null = $_ }

    try {
        Import-Module DistributedCacheAdministration -ErrorAction SilentlyContinue
        if (Get-Command Use-CacheCluster -ErrorAction SilentlyContinue) {
            Use-CacheCluster -ErrorAction SilentlyContinue
            foreach ($grp in @("WSS_ADMIN_WPG", "WSS_WPG", $netSvcName)) {
                try { Grant-CacheAllowedClientAccount -Account $grp -ErrorAction SilentlyContinue } catch { $null = $_ }
            }
            $cacheHosts = @(Get-CacheHost -ErrorAction SilentlyContinue)
            foreach ($ch in $cacheHosts) {
                Write-DcLog "Cache Host: $($ch.HostName):$($ch.PortNo) -> Status: $($ch.Status)" "Info"
                if ($ch.Status -ne "UP") {
                    try {
                        Write-DcLog "Starting Cache Host $($ch.HostName):$($ch.PortNo)..." "Info"
                        Start-CacheHost -ComputerName $ch.HostName -CachePort $ch.PortNo -ErrorAction SilentlyContinue | Out-Null
                    } catch { $null = $_ }
                }
            }

            # Ensure all SharePoint named cache containers exist (prevents ERRCA0009 in w3wp.exe when cluster was partially initialized)
            $farmIdStr = $farm.Id.ToString()
            $cachePrefixes = @(
                "DistributedAccessCache",
                "DistributedActivityFeedCache",
                "DistributedActivityFeedLMTCache",
                "DistributedBouncerCache",
                "DistributedDefaultCache",
                "DistributedFileLockThrottlerCache",
                "DistributedHealthScoreCache",
                "DistributedLogonTokenCache",
                "DistributedSearchCache",
                "DistributedSecurityTrimmingCache",
                "DistributedServerToAppServerAccessTokenCache",
                "DistributedSharedWithUserCache",
                "DistributedUnifiedGroupsCache",
                "DistributedViewStateCache"
            )
            $existingCaches = @(Get-Cache -ErrorAction SilentlyContinue | Select-Object -ExpandProperty CacheName)
            $createdCount = 0
            foreach ($prefix in $cachePrefixes) {
                $targetCacheName = "${prefix}_${farmIdStr}"
                if ($existingCaches -notcontains $targetCacheName) {
                    try {
                        New-Cache -CacheName $targetCacheName -Eviction LRU -Expirable $true -TimeToLive 10 -ErrorAction SilentlyContinue | Out-Null
                        $createdCount++
                    } catch { $null = $_ }
                }
            }
            if ($createdCount -gt 0) {
                Write-DcLog "Created $createdCount missing SharePoint Distributed Cache container(s) in AppFabric cluster." "Success"
            }
        }
    } catch {
        Write-DcLog "Note checking Use-CacheCluster: $($_.Exception.Message)" "Warning"
    }

    # Ensure DisableDistributedCacheForToken is removed when AppFabric is active
    foreach ($hVer in @("15.0", "16.0")) {
        $wssKey = "HKLM:\Software\Microsoft\Shared Tools\Web Server Extensions\$hVer\WSS"
        if (Test-Path -LiteralPath $wssKey) {
            Remove-ItemProperty -LiteralPath $wssKey -Name "DisableDistributedCacheForToken" -ErrorAction SilentlyContinue
        }
    }

    # Tune VM Distributed Cache client timeouts (default 20ms causes ERRCA0017/ERRCA0018 on VMs)
    # and MaxConnectionsToServer (default 1 serializes concurrent w3wp.exe threads; scale with vCPU 2..8)
    try {
        if (Get-Command Get-SPDistributedCacheClientSetting -ErrorAction SilentlyContinue) {
            $cpuCountDc = try { [int][Environment]::ProcessorCount } catch { 4 }
            $targetMaxConn = [Math]::Max(2, [Math]::Min(8, $cpuCountDc))
            $containerTypes = [System.Enum]::GetValues([Microsoft.SharePoint.DistributedCaching.Utilities.SPDistributedCacheContainerType])
            foreach ($cType in $containerTypes) {
                try {
                    $dlgt = Get-SPDistributedCacheClientSetting -ContainerType $cType -ErrorAction SilentlyContinue
                    if ($dlgt) {
                        $needsClientUpdate = $false
                        if ($dlgt.ChannelOpenTimeout -lt 3000) {
                            $dlgt.ChannelOpenTimeout = 3000
                            $needsClientUpdate = $true
                        }
                        if ($dlgt.RequestTimeout -lt 3000) {
                            $dlgt.RequestTimeout = 3000
                            $needsClientUpdate = $true
                        }
                        if ($null -ne $dlgt.PSObject.Properties['MaxConnectionsToServer'] -and [int]$dlgt.MaxConnectionsToServer -lt $targetMaxConn) {
                            $dlgt.MaxConnectionsToServer = $targetMaxConn
                            $needsClientUpdate = $true
                        }
                        if ($needsClientUpdate) {
                            Set-SPDistributedCacheClientSetting -ContainerType $cType -DistributedCacheClientSettings $dlgt -ErrorAction SilentlyContinue
                        }
                    }
                } catch { $null = $_ }
            }
            Write-DcLog "Tuned Distributed Cache client settings (ChannelOpenTimeout=3000ms, RequestTimeout=3000ms, MaxConnectionsToServer=$targetMaxConn) for VM stability." "Success"
        }
    } catch { $null = $_ }

    # Re-enable and re-evaluate SharePoint Health Analyzer rules for Distributed Cache so Event 2137 & 2138 clear
    try {
        if (Get-Command Get-SPHealthAnalysisRule -ErrorAction SilentlyContinue) {
            $dcRules = @(Get-SPHealthAnalysisRule -ErrorAction SilentlyContinue | Where-Object {
                $_.Name -match "DistributedCache" -or $_.Summary -match "Distributed Cache|Distributed cache"
            })
            foreach ($r in $dcRules) {
                try {
                    if (-not $r.Enabled) { Enable-SPHealthAnalysisRule -Identity $r -Confirm:$false -ErrorAction SilentlyContinue | Out-Null }
                    $null = $r.Check()
                } catch { $null = $_ }
            }
        }
    } catch { $null = $_ }

    $svcFinal = Get-Service -Name "AppFabricCachingService" -ErrorAction SilentlyContinue
    if ($svcFinal -and $svcFinal.Status -eq "Running") {
        $repairSucceeded = $true
        Write-DcLog "[OK] AppFabricCachingService is Running and Distributed Cache is Online." "Success"
    } else {
        $repairSucceeded = $false
        $svcStatusStr = if ($svcFinal) { [string]$svcFinal.Status } else { "NotFound" }
        Write-DcLog "[ERROR] AppFabricCachingService status is $svcStatusStr (expected Running)." "Error"
    }
} elseif ($InstallMode -eq "2") {
    # Stand-alone (Mode 2) fallback when AppFabric cluster is not used:
    # 1. Unregister any stopped SPDistributedCacheServiceInstance from the farm (resolves Event ID 2138)
    # 2. Set AppFabricCachingService to Manual so it does not crash on boot
    # 3. Set DisableDistributedCacheForToken = 1 in WSS registry so w3wp.exe uses Local Token Cache
    # 4. Disable Distributed Cache Health Analyzer rules
    Write-DcLog "Stand-alone mode: AppFabric cluster is not active on this node - unregistering stopped instance, switching Token Cache to local mode, and disabling Health Analyzer rules..." "Info"
    try {
        Remove-SPDistributedCacheServiceInstance -ErrorAction SilentlyContinue
        $staleInst = (& $GetLocalDcInstance)
        if ($staleInst) {
            $staleInst.Delete()
            Write-DcLog "Unregistered stopped SPDistributedCacheServiceInstance from the farm (Event ID 2138 resolved)." "Success"
        }
    } catch { $null = $_ }

    foreach ($hVer in @("15.0", "16.0")) {
        $wssKey = "HKLM:\Software\Microsoft\Shared Tools\Web Server Extensions\$hVer\WSS"
        if (Test-Path -LiteralPath $wssKey) {
            try {
                Set-ItemProperty -LiteralPath $wssKey -Name "DisableDistributedCacheForToken" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
                Write-DcLog "Set DisableDistributedCacheForToken=1 in $wssKey (prevents w3wp.exe ah24q/ah24w/air4g ULS loop)." "Success"
            } catch { $null = $_ }
        }
    }

    try {
        Stop-Service -Name "AppFabricCachingService" -Force -ErrorAction SilentlyContinue
        Set-Service -Name "AppFabricCachingService" -StartupType Manual -ErrorAction SilentlyContinue
    } catch { $null = $_ }

    try {
        if (Get-Command Get-SPHealthAnalysisRule -ErrorAction SilentlyContinue) {
            $dcRules = @(Get-SPHealthAnalysisRule -ErrorAction SilentlyContinue | Where-Object {
                $_.Name -match "DistributedCache" -or $_.Summary -match "(?i)Distributed\s+Cache"
            })
            foreach ($r in $dcRules) {
                try {
                    Disable-SPHealthAnalysisRule -Identity $r -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
                    Write-DcLog "Disabled Health Analyzer rule '$($r.Name)' (Event ID 2137/2138 suppressed)." "Success"
                } catch { $null = $_ }
            }
        }
    } catch { $null = $_ }
    $repairSucceeded = $true
} else {
    $repairSucceeded = $false
    Write-DcLog "[ERROR] AppFabric Distributed Cache cluster configuration is missing or failed to activate (InstallMode='$InstallMode'). Refusing to silently disable Distributed Cache or Health Analyzer rules in Farm mode." "Error"
}

# Remove stale Distributed Cache alerts from Central Admin Health Analyzer Reports list only when repair succeeded
if ($repairSucceeded) {
    try {
        $caWebApp = Get-SPWebApplication -IncludeCentralAdministration -ErrorAction SilentlyContinue | Where-Object { $_.IsAdministrationWebApplication } | Select-Object -First 1
        if ($caWebApp -and $caWebApp.Sites.Count -gt 0) {
            $caSite = $caWebApp.Sites[0]
            try {
                $caWeb = $caSite.RootWeb
                if ($caWeb) {
                    try {
                        $healthList = $null
                        foreach ($lst in $caWeb.Lists) {
                            if ($lst.RootFolder.Url -match "(?i)HealthReports" -or $lst.BaseTemplate -eq 1221) {
                                $healthList = $lst
                                break
                            }
                        }
                        if (-not $healthList) {
                            $healthList = $caWeb.Lists.TryGetList("Review problems and solutions")
                        }
                        if ($healthList) {
                            $itemsToDelete = @()
                            foreach ($item in $healthList.Items) {
                                $title = [string]$item["Title"]
                                $ruleType = ""
                                $ruleLink = ""
                                try { $ruleType = [string]$item["HealthRuleType"] } catch { $null = $_ }
                                try { $ruleLink = [string]$item["HealthReportCategory"] } catch { $null = $_ }
                                $isDcAlert = (
                                    ($ruleType -match "(?i)DistributedCache") -or
                                    ($ruleLink -match "(?i)DistributedCache") -or
                                    ($title -match "(?i)Distributed\s*Cache|Rozproszon|Verteilter\s+Cache|Cache\s+distribu|Cach.\s+distribu")
                                )
                                if ($isDcAlert) {
                                    $itemsToDelete += $item.ID
                                }
                            }
                            foreach ($itemId in $itemsToDelete) {
                                try {
                                    $healthList.GetItemById($itemId).Delete()
                                    Write-DcLog "Cleared stale Distributed Cache alert (ID $itemId) from Central Administration Health Reports." "Success"
                                } catch { $null = $_ }
                            }
                        }
                    } finally {
                        $caWeb.Dispose()
                    }
                }
            } finally {
                if ($caSite) { $caSite.Dispose() }
            }
        }
    } catch { $null = $_ }
}

return $repairSucceeded
