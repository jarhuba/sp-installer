# SharePoint 2013 Stand-alone (Mode 2): Windows Server 2016–2025 vs Windows Server 2012 R2

*Language: **English** | [Polski](STANDALONE-WS2016-VS-WS2012R2.pl.md) | [Compatibility Matrix](UNSUPPORTED-SHAREPOINT-EDITIONS.en.md) | [Back to README](README.md)*

This document provides a detailed breakdown of the architectural differences and a complete step-by-step manual runbook to **manually reproduce** the entire **SharePoint 2013 (Foundation / Server) Stand-alone (Mode 2)** installation and configuration process on **Windows Server 2016** (and newer: **2019 / 2022 / 2025**) compared to **Windows Server 2012 R2**.

---

## 1. Summary of Changes: Windows Server 2016 vs Windows Server 2012 R2

| Area / Stage | Windows Server 2012 R2 (Build 9600) | Windows Server 2016 (Build 14393) | Why is this change required on WS2016? |
| :--- | :--- | :--- | :--- |
| **1. `Application-Server` OS Role** | Requires the `Application-Server` role and subfeatures (`AS-NET-Framework`, `AS-WAS-Support`, `AS-TCP-Port-Sharing`, `AS-Web-Support`, `AS-Named-Pipes`, `AS-HTTP-Activation`, `AS-TCP-Activation`). | **The `Application-Server` role was completely removed from Windows Server.** Only `WAS`, `Web-Server` (IIS), `NET-WCF-*`, `Windows-Identity-Foundation`, and `Server-Media-Foundation` are installed. | Running `Install-WindowsFeature Application-Server` or running the legacy `PrerequisiteInstaller.exe` fails immediately because the `Application-Server` feature no longer exists in WS2016+. |
| **2. OS Updates & .NET Framework** | Requires WMF 5.1 (`KB3191564`), `.NET 4.8` (`KB4486105`), and 11 OS/Rollup updates (including `KB2999226` UCRT, `KB3172614`, `KB5031419`, and `KB3126434` for Sync Framework). | Ships with built-in PowerShell 5.1 and `.NET 4.6.2`. Only SSU (`KB5005698` / `KB5029368`), `.NET 4.8` (`NDP48-x86-x64-AllOS-ENU.exe` / `KB4486129`), and CU (`KB5066796`) are applied. `KB3126434` is skipped. | Windows Server 2016 natively includes UCRT and WMF 5.1, and `Windows8.1-KB*` packages (such as `KB3126434`) are not applicable to the `NT 10.0` kernel. |
| **3. SharePoint 2013 Setup vs `.NET 4.6+` (KB3087184: `wsssetup.dll` vs `svrsetup.dll`)** | Ships with `.NET 4.5.1`, so original SP2013 SP1 media passes the .NET version check and registers assemblies in the GAC. | Ships with `.NET 4.6.2+` (upgraded to `.NET 4.8`). Requires slipstreaming **SP1 Mark 2 (`KB2880551` / `KB2880552`)** and injecting the updated setup engine DLL (**KB3087184**, build `15.0.4709.1000`): **`wsssetup.dll`** (for **SharePoint Foundation 2013**, from `wsssetup_15-0-4709-1000_x64.zip`) or **`svrsetup.dll`** (for **SharePoint Server 2013**, from `svrsetup_15-0-4709-1000_x64.zip`) into the `\updates` folder and media root. | Original `wsssetup.dll` (Foundation) and `svrsetup.dll` (Server) fail when `.NET 4.6+` is installed with *"This product requires Microsoft .Net Framework 4.5"* (KB3087184) or roll back during GAC 4.0 assembly registration. Injecting build `15.0.4709.1000` resolves this. |
| **4. SQL Engine in Stand-alone Mode (`dbwrap.exe` vs SQL 2016–2025 Express)** | Legacy `setup.exe` launches `dbwrap.exe` to install embedded SQL Server 2008 R2 SP1 Express (or our pipeline pre-installs SQL 2017 Express with registry version spoofing). | Pre-installs modern SQL Express (`MSSQL$SHAREPOINT` — SQL 2016/2022 Express on WS2016, SQL 2025 Express on WS2019–WS2025), and temporarily spoofs registry `CurrentVersion = 10.50.6000.34` before running SharePoint `setup.exe`. | Embedded SQL 2008 R2 SP1 Express is unsupported on WS2016+ and lacks TLS 1.2 support. Spoofing `CurrentVersion` to `10.50.6000.34` satisfies `dbwrap.exe` (`StartsWith("10")`) so it skips installing SQL 2008 R2 over the modern SQL instance. |
| **5. WORKGROUP Search Analytics UNC Share SDDL Bug (`sddlForm` / `G:DU`)** | The SDDL parser on Windows Server 2012 R2 is lenient when `CreateAnalyticsUNCShare` passes `G:DU` (*Domain Users*) on a workgroup machine. | On Windows Server 2016+ (`NT 10.0`), `CommonSecurityDescriptor(..., sddlForm)` throws `ArgumentException: sddlForm` on a `WORKGROUP` machine because the `G:DU` (*Domain Users*) SID cannot be resolved without AD. | Before/during `psconfig.exe`, the SMB share **`\\<COMPUTERNAME>\Analytics_<GUID>`** (with `EventStore` and `AE` subfolders) must be pre-created. When the share already exists, `psconfig` bypasses the broken `G:DU` SDDL code path. |
| **6. Distributed Cache (AppFabric 1.1) on WS2016 / VMs** | Firewall rules are less restrictive locally, though `standaloneconfig` still leaves a `Disabled` stub `SPDistributedCacheServiceInstance`. | WS2016 blocks inbound **ICMPv4 Echo Request (Ping)** by default, causing AppFabric health checks to fail. In Stand-alone mode, the unconfigured `Disabled` instance triggers **Event ID 2137** and **2138**. | Requires allowing ICMPv4 Echo Request (Ping) and TCP `22233-22236`, setting `AppFabricCachingService` dependency on `MSSQL$SHAREPOINT`, and either rebuilding (`Remove` -> `Delete` -> `Add-SPDistributedCacheServiceInstance`) or unregistering the stopped stub instance. |
| **7. `SPKernel32.ReOpenFile` (`SECURITY_SQOS_PRESENT`) Bug on Windows Server 2019–2025 (`Build >= 17763`)** | Windows Server 2012 R2 (`Build 9600`) and Windows Server 2016 (`Build 14393`) kernels ignore the invalid `SECURITY_SQOS_PRESENT` (`0x00100000`) flag passed in `dwFlagsAndAttributes` to Win32 `ReOpenFile`. | On **Windows Server 2019 / 2022 / 2025 (`Build >= 17763`)**, the kernel rejects `SPKernel32.ReOpenFile` with `dwFlagsAndAttributes = 0x00100000` (`ERROR_INVALID_PARAMETER = 87` -> `0x80004005`). During `psconfig.exe` while parsing `seattle.master` (after crossing the 5 MB RAM buffer limit in `SPCoordinatedStreamBufferFactory`), this causes a fatal `0x80020009` / `onetutil.dll` `0xC0000005` crash. | Before running `psconfig.exe` on Windows Server 2019+, install the zero-DLL-modification **`SP2013.ReOpenFileShim` (`v1.0.1.0`)** via [`Install-SP2013ReOpenFileShim.ps1`](../scripts/extra/Install-SP2013ReOpenFileShim.ps1) (see Step 7b). `Microsoft.SharePoint.dll` remains **100% unmodified** with valid Microsoft Authenticode & Strong Name signatures. |

---

## 2. Step-by-Step Manual Reproduction on Windows Server 2016 (Stand-alone Mode)

Run all commands below in an **elevated PowerShell console (Run as Administrator)**.

### Step 1: Enable .NET Framework 3.5 (`NetFx3`) from Local SxS Media
On Windows Server 2016, `.NET 3.5` payload binaries are not cached in WinSxS by default. Mount the Windows Server 2016 ISO (e.g., drive `D:`) or point to `sources\sxs`:

```powershell
dism.exe /Online /Enable-Feature /FeatureName:NetFx3 /All /LimitAccess /Source:"D:\sources\sxs" /NoRestart
```

---

### Step 2: Install Required OS Roles & Features (Excluding the Removed `Application-Server` Role)
Unlike Windows Server 2012 R2, do **not** include `Application-Server` or `AS-*` subfeatures:

```powershell
Install-WindowsFeature -Name @(
    # 1. WAS (Windows Process Activation Service)
    'WAS', 'WAS-Process-Model', 'WAS-NET-Environment', 'WAS-Config-APIs',

    # 2. IIS Core & Performance
    'Web-Server', 'Web-WebServer', 'Web-Common-Http', 'Web-Static-Content',
    'Web-Default-Doc', 'Web-Dir-Browsing', 'Web-Http-Errors', 'Web-Http-Redirect',
    'Web-Performance', 'Web-Stat-Compression', 'Web-Dyn-Compression',

    # 3. IIS Application Development (.NET 3.5 & .NET 4.5+)
    'Web-App-Dev', 'Web-Net-Ext', 'Web-Net-Ext45',
    'Web-Asp-Net', 'Web-Asp-Net45', 'Web-ISAPI-Ext', 'Web-ISAPI-Filter',

    # 4. IIS Health, Diagnostics & Security
    'Web-Health', 'Web-Http-Logging', 'Web-Log-Libraries', 'Web-Request-Monitor', 'Web-Http-Tracing',
    'Web-Security', 'Web-Basic-Auth', 'Web-Windows-Auth', 'Web-Filtering',
    'Web-Digest-Auth', 'Web-Client-Auth', 'Web-Cert-Auth', 'Web-Url-Auth', 'Web-IP-Security',

    # 5. IIS Management Tools & IIS 6 Compatibility (Metabase / WMI - required by SP2013 setup!)
    'Web-Mgmt-Tools', 'Web-Mgmt-Console', 'Web-Scripting-Tools',
    'Web-Mgmt-Compat', 'Web-Metabase', 'Web-WMI', 'Web-Lgcy-Scripting', 'Web-Lgcy-Mgmt-Console',

    # 6. WCF Activation (.NET 3.5 and .NET 4.5+)
    'NET-HTTP-Activation', 'NET-Non-HTTP-Activ',
    'NET-WCF-HTTP-Activation45', 'NET-WCF-TCP-Activation45', 'NET-WCF-Pipe-Activation45',

    # 7. Windows Identity Foundation 3.5 & Server Media Foundation
    'Windows-Identity-Foundation',
    'Server-Media-Foundation'
) -IncludeManagementTools
```
*After installing the roles (and optionally installing `.NET Framework 4.8` — `NDP48-x86-x64-AllOS-ENU.exe /q /norestart` and WS2016 SSU/CU updates), **restart the server**.*

---

### Step 3: Manually Install SharePoint Prerequisites (Bypassing `PrerequisiteInstaller.exe`)
Because `PrerequisiteInstaller.exe` fails on Windows Server 2016 when trying to enable `Application-Server`, install each prerequisite directly (skipping `KB3126434`, which is only for WS2012R2):

```powershell
# 1. SQL Server 2012 Native Client (with TLS 1.2 support - v11.4.7507.2)
msiexec.exe /i "sqlncli.msi" IACCEPTSQLNCLILICENSETERMS=YES ADDLOCAL=SQL_SNAC_CORE,SQL_SNAC_SDK /passive /norestart

# 2. Microsoft Sync Framework Runtime v1.0 SP1 (x64)
msiexec.exe /i "Synchronization.msi" /passive /norestart

# 3. Microsoft Identity Extensions (x64)
msiexec.exe /i "MicrosoftIdentityExtensions-64.msi" /passive /norestart

# 4. Microsoft Information Protection and Control (MSIPC) Client 2.1
msiexec.exe /i "setup_msipc.msi" /passive /norestart

# 5. WCF Data Services 5.0 and 5.6
Start-Process -FilePath "WcfDataServices.exe" -ArgumentList "/passive /norestart" -Wait
Start-Process -FilePath "WcfDataServices56.exe" -ArgumentList "/passive /norestart" -Wait

# 6. Windows Server AppFabric 1.1 RTM (IMPORTANT: must be installed with /gac switch!)
Start-Process -FilePath "WindowsServerAppFabricSetup_x64.exe" -ArgumentList "/i CacheClient,CachingService,CacheAdmin /gac" -Wait

# 7. AppFabric 1.1 Updates: CU1 (KB2671763), CU7 (KB3092423), and Hotfix (KB3199763)
Start-Process -FilePath "AppFabric1.1-RTM-KB2671763-x64-ENU.exe" -ArgumentList "/passive /norestart" -Wait
Start-Process -FilePath "AppFabric-KB3092423-x64-ENU.exe" -ArgumentList "/passive /norestart" -Wait
Start-Process -FilePath "AppFabric-KB3199763-x64-ENU.exe" -ArgumentList "/passive /norestart" -Wait

# 8. Ensure AppFabric PowerShell modules are in Machine & Process PSModulePath
$afMod = "C:\Program Files\AppFabric 1.1 for Windows Server\PowershellModules"
$machMod = [Environment]::GetEnvironmentVariable("PSModulePath", "Machine")
if ($machMod -notlike "*$afMod*") {
    [Environment]::SetEnvironmentVariable("PSModulePath", "$machMod;$afMod", "Machine")
    $env:PSModulePath = "$env:PSModulePath;$afMod"
}
```
*After installing AppFabric, **restart the server**.*

---

### Step 4: Install & Optimize SQL Server 2016 SP3 Express (`SHAREPOINT` Instance)
In Stand-alone mode, SharePoint expects a local named instance **`SHAREPOINT`** running under `NT AUTHORITY\NETWORK SERVICE` (resolved by SID `S-1-5-20` so it works on any OS language) with collation **`Latin1_General_CI_AS_KS_WS`**:

```powershell
# 1. Resolve localized account names for NETWORK SERVICE and Administrators via SID
$netSvcAcc = (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")).Translate([System.Security.Principal.NTAccount]).Value
$adminsAcc = (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value

# 2. Install SQL Server 2016 SP3 Express with Tools as the SHAREPOINT instance
.\SQLEXPR_2016_x64_ENU\SETUP.EXE /QS /ACTION=Install /FEATURES=SQL,Tools `
    /INSTANCENAME=SHAREPOINT `
    /SQLSVCACCOUNT="$netSvcAcc" `
    /SQLSYSADMINACCOUNTS="$adminsAcc" "$netSvcAcc" `
    /SQLCOLLATION="Latin1_General_CI_AS_KS_WS" `
    /IACCEPTSQLSERVERLICENSETERMS /TCPENABLED=1 /NPENABLED=1 `
    /BROWSERSVCSTARTUPTYPE=Automatic /SQLTEMPDBFILECOUNT=2 `
    /SkipRules=RebootRequiredCheck

# 3. Apply SQL Server 2016 SP3 GDR Security Update (KB5102340 -> 13.0.6500.1)
.\SQLServer2016-KB5102340-x64.exe /qs /IAcceptSQLServerLicenseTerms /Action=Patch /AllInstances /SkipRules=RebootRequiredCheck

# 4. Optimize SQL (MAXDOP = 1, Max Memory = 4192 MB) and grant msdb Agent job rights (replicates dbwrap.exe)
$sqlQueries = @"
EXEC sp_configure 'show advanced options', 1; RECONFIGURE WITH OVERRIDE;
EXEC sp_configure 'max server memory (MB)', 4192; RECONFIGURE WITH OVERRIDE;
EXEC sp_configure 'max degree of parallelism', 1; RECONFIGURE WITH OVERRIDE;
ALTER DATABASE model SET COMPATIBILITY_LEVEL = 120;
GO
USE [msdb];
GRANT EXEC ON dbo.sp_add_job TO [public];
GRANT EXEC ON dbo.sp_add_jobstep TO [public];
GRANT EXEC ON dbo.sp_update_job TO [public];
GRANT EXEC ON dbo.sp_add_jobschedule TO [public];
GRANT EXEC ON dbo.sp_add_jobserver TO [public];
GO
"@
$sqlQueries | & "C:\Program Files\Microsoft SQL Server\Client SDK\ODBC\130\Tools\Binn\sqlcmd.exe" -S "localhost\SHAREPOINT" -E
```

---

### Step 5: Spoof SQL Server Registry Version for `dbwrap.exe` (`Spoof2008R2`)
In Stand-alone mode (`SERVERROLE=SINGLESERVER`), SharePoint 2013 `setup.exe` and Language Pack `setup.exe` execute `dbwrap.exe`, which checks:
`HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\SHAREPOINT\MSSQLServer\CurrentVersion -> CurrentVersion`
using `CurrentVersion.StartsWith("10")` and `Version >= 10.50.2500.0`. If `CurrentVersion` starts with `13.` (SQL 2016), `dbwrap.exe` attempts to overwrite the instance with embedded SQL 2008 R2 SP1 Express!

Before running SharePoint Core and Language Pack `setup.exe`, run:

```powershell
$regPath = "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\SHAREPOINT\MSSQLServer\CurrentVersion"
$curVer  = (Get-ItemProperty -LiteralPath $regPath).CurrentVersion
if ($curVer -notlike "10.*") {
    Set-ItemProperty -LiteralPath $regPath -Name "OriginalCurrentVersion" -Value $curVer -Force
}
Set-ItemProperty -LiteralPath $regPath -Name "CurrentVersion" -Value "10.50.6000.34" -Force
Set-ItemProperty -LiteralPath $regPath -Name "CSDVersion" -Value "10.50.6000.0" -Force
Set-ItemProperty -LiteralPath $regPath -Name "CSDVersionNumber" -Value 768 -Type DWord -Force
```
*(In this repository, this is automated by [`.\scripts\Set-SPSqlStandaloneRegistry.ps1`](../scripts/Set-SPSqlStandaloneRegistry.ps1) `-Action Spoof2008R2`).*

---

### Step 6: Prepare SharePoint 2013 Media (SP1 Mark 2 + Inject `wsssetup.dll` / `svrsetup.dll` 15.0.4709.1000 per KB3087184) & Install Binaries
To allow SharePoint 2013 `setup.exe` (**Foundation**, **Server**, and **Language Packs**) to work with `.NET Framework 4.6.2 / 4.8` on Windows Server 2016 without failing with *"This product requires Microsoft .Net Framework 4.5"*:

> **Important — KB3087184 (`wsssetup.dll` for Foundation vs `svrsetup.dll` for Server)**:
> In **Microsoft KB3087184**, Microsoft officially released **two separate ZIP packages** containing the updated `Server Setup Engine` DLL (version **`15.0.4709.1000`**):
> - **`wsssetup_15-0-4709-1000_x64.zip`** (contains **`wsssetup.dll`**) — for **SharePoint Foundation 2013 with SP1** (where `sharepoint.exe` loads `wsssetup.dll`).
> - **`svrsetup_15-0-4709-1000_x64.zip`** (contains **`svrsetup.dll`**) — for **SharePoint Server 2013 with SP1** and Project Server 2013 (where `officeserver.img` loads `svrsetup.dll`).
>
> *(Technical note: both `wsssetup.dll` and `svrsetup.dll` in build `15.0.4709.1000` are compiled from the same `Server Setup Engine` codebase — if you only have `wsssetup.dll` `15.0.4709.1000`, copying it into `\updates` and the media root under both names `wsssetup.dll` and `svrsetup.dll` satisfies both editions).*

1. **Extract the base SharePoint 2013 with SP1 installer media**:
   - **Foundation 2013**: `sharepoint.exe /extract:"C:\SP2013" /quiet` (or `sharepoint_sp1_<lang>.exe`)
   - **Server 2013**: extract `officeserver.img` / `officeserver_<lang>.img` via `7z.exe x ... -o"C:\SP2013"`
2. **Extract the SP1 Mark 2 update package into `C:\SP2013\updates`**:
   - **Foundation 2013 (`KB2880551`)**:
     ```powershell
     7z.exe x "sharepointsp2013-kb2880551-fullfile-x64-pl-pl.exe" -o"C:\SP2013\updates" -aoa
     ```
   - **Server 2013 (`KB2880552`)**:
     ```powershell
     7z.exe x "officeserversp2013-kb2880552-fullfile-x64-pl-pl.exe" -o"C:\SP2013\updates" -aoa
     ```
3. **Inject `wsssetup.dll` (Foundation) and/or `svrsetup.dll` (Server) version `15.0.4709.1000` (KB3087184) into both `\updates` and the media root folder**:
   - **For SharePoint Foundation 2013 (`wsssetup.dll`)**:
     ```powershell
     Expand-Archive -Path "wsssetup_15-0-4709-1000_x64.zip" -DestinationPath "C:\SP2013\updates" -Force
     Copy-Item -Path "C:\SP2013\updates\wsssetup.dll" -Destination "C:\SP2013\wsssetup.dll" -Force
     ```
   - **For SharePoint Server 2013 (`svrsetup.dll` and `wsssetup.dll`)**:
     ```powershell
     # If you have svrsetup_15-0-4709-1000_x64.zip:
     Expand-Archive -Path "svrsetup_15-0-4709-1000_x64.zip" -DestinationPath "C:\SP2013\updates" -Force
     Copy-Item -Path "C:\SP2013\updates\svrsetup.dll" -Destination "C:\SP2013\svrsetup.dll" -Force

     # (Alternatively, if you only have wsssetup_15-0-4709-1000_x64.zip - copy it under both names):
     Expand-Archive -Path "wsssetup_15-0-4709-1000_x64.zip" -DestinationPath "C:\SP2013\updates" -Force
     Copy-Item -Path "C:\SP2013\updates\wsssetup.dll" -Destination "C:\SP2013\wsssetup.dll" -Force
     Copy-Item -Path "C:\SP2013\updates\wsssetup.dll" -Destination "C:\SP2013\updates\svrsetup.dll" -Force
     Copy-Item -Path "C:\SP2013\updates\wsssetup.dll" -Destination "C:\SP2013\svrsetup.dll" -Force
     ```
   *(Similarly, for each unpacked Language Pack, extract `KB2880555` [Foundation LP] or `KB2880554` [Server LP] into `<LPFolder>\updates` and copy `wsssetup.dll` / `svrsetup.dll` `15.0.4709.1000` into `<LPFolder>\updates\` and `<LPFolder>\`. On Windows Server 2025 / Build `26100+`, note that `Web-Lgcy-Mgmt-Console` is omitted in Step 2 and the `Perflib` `OSRVmanifest.man` provider is reset around `coreservermuisp-*.msp`/`wssmui` patching.)*
4. **Create the `standalone.xml` configuration file**:
   - For **SharePoint Server 2013** ([`config/sps-2013/sps-2013-standalone-enterprise.xml`](../config/sps-2013/sps-2013-standalone-enterprise.xml)):
     ```xml
     <Configuration>
         <Package Id="sts">
             <Setting Id="LAUNCHEDBYSETUPEXE" Value="YES" />
         </Package>
         <Package Id="sserver">
             <Setting Id="LAUNCHEDBYSETUPEXE" Value="YES" />
         </Package>
         <PIDKEY Value="NQTMW-K63MQ-39G6H-B2CH9-FRDWJ" />
         <Setting Id="SERVERROLE" Value="SINGLESERVER" />
         <Setting Id="USINGUIINSTALLMODE" Value="1" />
         <Setting Id="SETUPTYPE" Value="CLEAN_INSTALL" />
         <Display Level="basic" CompletionNotice="no" AcceptEula="yes" />
         <Setting Id="INSTALLLOCATION" Value="C:\Program Files\Microsoft Office Servers" />
         <Setting Id="SETUPCALLED" Value="1" />
     </Configuration>
     ```
   - For **SharePoint Foundation 2013** ([`config/spf-2013/spf-2013-standalone.xml`](../config/spf-2013/spf-2013-standalone.xml)) — only `<Package Id="sts">`, without `sserver` or `PIDKEY`:
     ```xml
     <Configuration>
         <Package Id="sts">
             <Setting Id="LAUNCHEDBYSETUPEXE" Value="YES" />
         </Package>
         <Setting Id="SERVERROLE" Value="SINGLESERVER" />
         <Setting Id="USINGUIINSTALLMODE" Value="1" />
         <Setting Id="SETUPTYPE" Value="CLEAN_INSTALL" />
         <Display Level="basic" CompletionNotice="no" AcceptEula="yes" />
         <Setting Id="INSTALLLOCATION" Value="C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\15" />
         <Setting Id="SETUPCALLED" Value="1" />
     </Configuration>
     ```
5. **Run SharePoint Core setup, Language Packs, Proofing Tools (`KB2920730`), and the April 2023 Cumulative Update** (`KB5002381` for Server or `KB5002379` for Foundation -> `15.0.5545.1000`):
   ```powershell
   Start-Process -FilePath "C:\SP2013\setup.exe" -ArgumentList '/config "C:\SP2013\standalone.xml"' -Wait
   Stop-Process -Name "psconfigui", "PSConfig" -Force -ErrorAction SilentlyContinue
   ```

---

### Step 7: Restore True SQL Server 2016 Version in Registry (`RestoreTrueVersion`)
Once SharePoint Core and Language Pack binaries are installed (and **before** running `psconfig.exe`!), restore the genuine SQL Server 2016 version (`13.0.6500.1`):

```powershell
$regPath = "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\SHAREPOINT\MSSQLServer\CurrentVersion"
$origVer = (Get-ItemProperty -LiteralPath $regPath -ErrorAction SilentlyContinue).OriginalCurrentVersion
if (-not $origVer -or $origVer -like "10.*") { $origVer = "13.0.6500.1" }
Set-ItemProperty -LiteralPath $regPath -Name "CurrentVersion" -Value $origVer -Force
Set-ItemProperty -LiteralPath $regPath -Name "CSDVersion" -Value "13.0.6300.2" -Force
Remove-ItemProperty -LiteralPath $regPath -Name "OriginalCurrentVersion" -ErrorAction SilentlyContinue
Remove-ItemProperty -LiteralPath $regPath -Name "OriginalCSDVersion" -ErrorAction SilentlyContinue
```
*(In this repository, this is automated by [`.\scripts\Set-SPSqlStandaloneRegistry.ps1`](../scripts/Set-SPSqlStandaloneRegistry.ps1) `-Action RestoreTrueVersion`).*

---

### Step 7b (Windows Server 2019+ / Build >= 17763 Only): Install the Zero-DLL-Modification `SP2013.ReOpenFileShim`
On **Windows Server 2019 / 2022 / 2025 (`Build >= 17763`)**, `psconfig.exe` crashes during Task 2 of 10 (`Creating the configuration database...`) while provisioning the Central Administration site collection and parsing `seattle.master` (`Exception from HRESULT: 0x80020009 (DISP_E_EXCEPTION)` / `Access Violation 0xC0000005` in `onetutil.dll`).

The root cause is `Microsoft.SharePoint.Win32.SPKernel32.ReOpenFile` in `Microsoft.SharePoint.dll` passing the invalid `SECURITY_SQOS_PRESENT` (`0x00100000`) flag to Win32 `ReOpenFile` when `SPCoordinatedStreamBufferFactory` crosses the 5 MB RAM buffering threshold and switches to a temporary file (`SPCoordinatedStreamBufferOnFile`). The Windows Build `17763+` kernel rejects that flag with `ERROR_INVALID_PARAMETER (87)`.

Instead of binary-patching `Microsoft.SharePoint.dll` or disabling Strong Name verification, `sp-installer` automatically installs the open-source, zero-DLL-modification `.NET 4.x` `AppDomainManager` shim (`SP2013.ReOpenFileShim`) via [`Repair-SP2013WindowsServer2019ReOpenFileBug`](../scripts/steps/Steps.SharePoint.ps1#L3516), which delegates to [`scripts/extra/Install-SP2013ReOpenFileShim.ps1`](../scripts/extra/Install-SP2013ReOpenFileShim.ps1):

```powershell
# Compiles SP2013.ReOpenFileShim.dll locally from scripts/extra/sp2013-reopenfile-shim/SP2013ReOpenFileShim.cs,
# installs it in the .NET 4.x GAC, and configures <appDomainManagerAssembly> in:
#   - 15\BIN\psconfig.exe.config, psconfigui.exe.config, OWSTIMER.EXE.config, STSADM.EXE.config
#   - Framework64\v4.0.30319\aspnet.config (for IIS w3wp.exe)
# Microsoft.SharePoint.dll remains 100% untouched (original Microsoft Authenticode & Strong Name signatures intact).
.\scripts\extra\Install-SP2013ReOpenFileShim.ps1 -Action Install

# Verify status or uninstall cleanly at any time:
.\scripts\extra\Install-SP2013ReOpenFileShim.ps1 -Action Status
.\scripts\extra\Install-SP2013ReOpenFileShim.ps1 -Action Uninstall
```

---

### Step 8: Bypass the Windows Server 2016 WORKGROUP SDDL Bug (`sddlForm` / `G:DU`) & Run `psconfig.exe`
This is the most critical runtime difference during `psconfig.exe -cmd standaloneconfig` on Windows Server 2016+:
- During task 8 (`services` / `evalprovision`), SharePoint Search creates a `SearchServiceApplication` (with a generated `<GUID>`) and calls `CreateAnalyticsUNCShare`.
- `CreateAnalyticsUNCShare` attempts to create the SMB share `\\<COMPUTERNAME>\Analytics_<GUID>` using a hardcoded SDDL string containing **`G:DU`** (*Group: Domain Users*).
- On a **WORKGROUP** server running **Windows Server 2016+**, `CommonSecurityDescriptor(..., sddlForm)` rejects `G:DU` and throws:
  `System.ArgumentException: Value does not fall within the expected range (Parameter name: sddlForm)`.
- **Solution**: If the SMB share `\\<COMPUTERNAME>\Analytics_<GUID>` (pointing to `C:\Program Files\Windows SharePoint Services\15.0\Data\Analytics_<GUID>` with `EventStore` and `AE` subfolders) **already exists before `CreateAnalyticsUNCShare` runs**, SharePoint detects the existing share and skips the broken SDDL creation code path!

To run `psconfig.exe -cmd standaloneconfig` manually on a Windows Server 2016 workgroup machine, start a background job that watches `SharePoint_Config*` for the newly created `SearchServiceApplication` GUID and immediately creates the `Analytics_<GUID>` SMB share, then run `psconfig.exe`:

```powershell
# 1. Ensure the Server (LanmanServer) service is running
Set-Service -Name "LanmanServer" -StartupType Automatic
Start-Service -Name "LanmanServer"

# 2. Start a background watcher job that pre-creates the Analytics_<GUID> SMB share
$sddlJob = Start-Job -ScriptBlock {
    $everyone = (New-Object System.Security.Principal.SecurityIdentifier("S-1-1-0")).Translate([System.Security.Principal.NTAccount]).Value
    $dataRoot = "C:\Program Files\Windows SharePoint Services\15.0\Data"
    if (-not (Test-Path $dataRoot)) { New-Item -ItemType Directory -Path $dataRoot -Force | Out-Null }

    while ($true) {
        try {
            $conn = New-Object System.Data.SqlClient.SqlConnection("Server=localhost\SHAREPOINT;Database=master;Integrated Security=True")
            $conn.Open()
            $cmdDb = $conn.CreateCommand()
            $cmdDb.CommandText = "SELECT name FROM sys.databases WHERE state_desc='ONLINE' AND name LIKE 'SharePoint_Config%'"
            $rDb = $cmdDb.ExecuteReader()
            $dbs = @()
            while ($rDb.Read()) { $dbs += $rDb.GetString(0) }
            $rDb.Close()

            foreach ($db in $dbs) {
                $cmd = $conn.CreateCommand()
                $cmd.CommandText = "SELECT Id, CAST(Properties AS nvarchar(max)) AS Props FROM [$db].[dbo].[Objects] WITH (NOLOCK) WHERE Properties LIKE '%SearchServiceApplication%'"
                $r = $cmd.ExecuteReader()
                while ($r.Read()) {
                    $xml = [string]$r["Props"]
                    $guid = if ($xml -match 'name="m_ApplicationName"[^>]*>([^<]+)<') { $matches[1].Trim() } else { $r["Id"].ToString() }
                    if ($guid) {
                        $shareName = "Analytics_$guid"
                        $dirPath   = Join-Path $dataRoot $shareName
                        foreach ($sub in @("", "EventStore", "AE")) {
                            $p = if ($sub) { Join-Path $dirPath $sub } else { $dirPath }
                            if (-not (Test-Path $p)) { New-Item -ItemType Directory -Path $p -Force | Out-Null }
                        }
                        if (-not (Get-SmbShare -Name $shareName -ErrorAction SilentlyContinue)) {
                            New-SmbShare -Name $shareName -Path $dirPath -FullAccess $everyone -ErrorAction SilentlyContinue | Out-Null
                        }
                    }
                }
                $r.Close()
            }
            $conn.Close()
        } catch {}
        Start-Sleep -Milliseconds 400
    }
}

# 3. Execute Stand-alone configuration (PSConfig)
$psconfig = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\15\BIN\psconfig.exe"
& $psconfig -cmd standaloneconfig

# 4. Stop the background watcher job after PSConfig completes
Stop-Job -Job $sddlJob -ErrorAction SilentlyContinue
Remove-Job -Job $sddlJob -Force -ErrorAction SilentlyContinue
```

---

### Step 9: Post-Configuration Verification & Fixes (Services, Event Viewer, Distributed Cache on VM, Sample Site)
After `psconfig.exe -cmd standaloneconfig` finishes on Windows Server 2016, complete these five post-configuration steps (automated by [`Invoke-SPPostConfigVerifyAndSite.ps1`](../scripts/Invoke-SPPostConfigVerifyAndSite.ps1) and [`Repair-SPDistributedCache.ps1`](../scripts/extra/Repair-SPDistributedCache.ps1)):

```powershell
Add-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue

# 1. Enable and start SharePoint Administration (SPAdminV4), which standaloneconfig leaves Manual/Stopped
Set-Service -Name "SPAdminV4" -StartupType Automatic
Start-Service -Name "SPAdminV4"

# 2. Allow ICMPv4 Echo Request (Ping) and TCP ports 22233-22236 in Windows Firewall for Distributed Cache
netsh advfirewall firewall add rule name="SharePoint-AppFabric-ICMPv4-In" dir=in action=allow protocol=icmpv4:8,any profile=any
netsh advfirewall firewall add rule name="SharePoint-DistributedCache-22233-22236" dir=in action=allow protocol=TCP localport=22233-22236 profile=any

# 3. Configure AppFabricCachingService boot dependency on MSSQL$SHAREPOINT (prevents crash on VM reboot)
sc.exe config AppFabricCachingService depend= "MSSQL`$SHAREPOINT"

# 4. Repair Distributed Cache (resolves Event ID 2137 & 2138 in Event Viewer)
& ".\scripts\extra\Repair-SPDistributedCache.ps1" -InstallMode 2

# 5. Repair Search Host Controller permissions (Event ID 2548), Usage log directory ACLs (Event ID 8313),
#    and verify/provision & launch Central Administration and the default Sample Site (Port 80)
& ".\scripts\Invoke-SPPostConfigVerifyAndSite.ps1" -InstallMode 2
```
