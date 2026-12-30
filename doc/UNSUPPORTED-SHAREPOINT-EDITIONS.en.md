# Compatibility Matrix, `sp-installer` Shims & Technical Root-Cause Analysis (SharePoint 2010 – Subscription Edition)

*Language: **English** | [Polski](UNSUPPORTED-SHAREPOINT-EDITIONS.pl.md) | [Retired Media & Features](RETIRED-SHAREPOINT-FEATURES-AND-MEDIA.en.md) | [Kerberos GUI Guide](KERBEROS-SPF2013-SEARCH-GUI.en.md) | [Back to README](README.md)*

This document describes the complete **`sp-installer`** compatibility matrix for **Microsoft SharePoint** editions (`SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`, `SPS2016`, `SPS2019`, `SPSSE`) across **Windows Server** (`2012 R2`, `2016`, `2019`, `2022`, `2025`) and **Consumer Windows** (`Windows 7 SP1`, `Windows 8.1`, `Windows 10`, `Windows 11`) operating systems, explaining:
1. which combinations are **technically blocked (`❌`)** and why they cannot be installed without breaking digitally signed setup binaries, and
2. which **automated compatibility shims (`✅*`)** `sp-installer` applies for lab/evaluation deployments on OS releases newer than Microsoft's official support matrix (verified end-to-end across base, `UPDATED`, and `ESU` virtual machines).

> [!CAUTION]
> **Legal & Licensing Disclaimer (Default Lock on `✅*` Variants in `sp-installer`):**
> - **Out of the box, `sp-installer` strictly blocks all starred (`✅*`) deployment variants** — including all consumer/client Windows releases (`Windows 7 SP1`, `8.1`, `10`, `11`), Windows Server releases newer than Microsoft's official support matrix for the selected SharePoint edition, and `Mode 2` (*Stand-alone*) `dbwrap.exe` SQL version bridging.
> - **SharePoint Foundation (`SPF2010` / `SPF2013`) is NOT standalone freeware** — Microsoft licenses it solely as *Supplemental Software* requiring a valid **Windows Server** license (plus CALs) or an **MSDN / Visual Studio Subscription**. Furthermore, the Windows Client EULA prohibits multi-user/commercial server hosting, and bypassing `setup.exe` client checks (such as direct MSI/MSP Language Pack deployment in SharePoint 2013) falls under the MSLT prohibition against *working around technical limitations in the software*.
> - In its unmodified configuration, `sp-installer` permits immediate deployment **only on officially supported Microsoft `Windows Server` combinations (`✅`)**. Unlocking any `✅*` variant requires manually modifying [`config/license-override.ini`](../config/license-override.ini) (uncommenting the responsibility directive) — transferring full and sole legal/licensing responsibility to the operator who modified the configuration; once unlocked, the choice is remembered in installer settings across reboots and updates.

---

## 1. Compatibility Matrix (`sp-installer`: SharePoint vs Windows)

| Windows Operating System | OS Code | NT Build | `SPF2010` | `SPS2010` | `SPF2013` | `SPS2013` | `SPS2016` | `SPS2019` | `SPSSE` | Local SQL Server Engine (`Mode 2 / 3`) |
| :--- | :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :--- |
| **Windows 7 SP1 x64** | `WIN7SP1` | `6.1.7601` | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ❌ | ❌ | ❌ | **SQL Server 2014 SP3** (`12.0` + CU4 GDR) |
| **Windows 8.1 x64** | `WIN81` | `6.3.9600` | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ❌ | ❌ | ❌ | **SQL Server 2017** (`14.0` + CU31 GDR) |
| **Windows 10 x64** (`22H2`) | `WIN10` | `10.0.19045` | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ❌ | ❌ | ❌ | **SQL Server 2022** (`16.0` + CU28 GDR) |
| **Windows 11 x64** (`21H2–26H2`) | `WIN11` | `10.0.22000–26300` | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ❌ | ❌ | ❌ | **SQL Server 2025** (`17.0` + CU11 GDR) |
| **Windows Server 2012 R2** | `WS2012R2` | `6.3.9600` | ✅ *(SP2)* | ✅* *(SP2)* | ✅ *(SP1)* | ✅ *(SP1)* | ✅ | ❌ | ❌ | **SQL Server 2017** (`14.0` + CU31 GDR) |
| **Windows Server 2016** | `WS2016` | `10.0.14393` | ✅* *(Lab)* | ✅* *(Lab)* | ✅* *(SP1+)* | ✅* *(SP1+)* | ✅ | ✅ | ❌ | **SQL Server 2022** (`16.0` + CU28 GDR) |
| **Windows Server 2019** | `WS2019` | `10.0.17763` | ✅* *(Lab)* | ✅* *(Lab)* | ✅* *(ReOpenFile)* | ✅* *(ReOpenFile)* | ✅ | ✅ | ✅ | **SQL Server 2025** (`17.0` + CU11 GDR) |
| **Windows Server 2022** | `WS2022` | `10.0.20348` | ✅* *(Lab)* | ✅* *(Lab)* | ✅* *(ReOpenFile)* | ✅* *(ReOpenFile)* | ✅* *(Lab)* | ✅ | ✅ | **SQL Server 2025** (`17.0` + CU11 GDR) |
| **Windows Server 2025** | `WS2025` | `10.0.26100` | ✅* *(Lab)* | ✅* *(Lab)* | ✅* *(ReOpenFile)* | ✅* *(ReOpenFile)* | ✅* *(Lab)* | ✅* *(Lab)* | ✅ | **SQL Server 2025** (`17.0` + CU11 GDR) |

*\*Legend: `✅` — officially supported combination; `✅*` — supported in `sp-installer` via automated compatibility shims (Sections 2 & 3); `❌` — technically blocked / unsupported.*

---

## 2. Breakdown by Windows Operating System

### 2.1. Windows Server 2012 R2 (`WS2012R2`, NT 6.3, Build 9600)
- **Supported editions**: `SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`, `SPS2016`
- **Unsupported editions**: `SPS2019`, `SPSSE`

#### Why `SPS2019` does not work on Windows Server 2012 R2:
1. **Hard OS kernel check (`NT 10.0`, `Build >= 14393`)**: Both `prerequisiteinstaller.exe` and `svrsetup.dll` (`16.0.10337.12109`) in SharePoint Server 2019 enforce a minimum OS version of Windows Server 2016 and immediately abort on NT 6.3 (`Build 9600`).
2. **IIS 10.0 and HTTP/2 dependency**: SharePoint Server 2019 requires IIS 10.0 features and native OS APIs introduced in Windows Server 2016, which are absent in IIS 8.5 on Windows Server 2012 R2.

#### Why `SPSSE` (Subscription Edition) does not work on Windows Server 2012 R2:
1. **Minimum OS requirement is Windows Server 2019 (`Build >= 17763`)**: SharePoint Server Subscription Edition (`16.0.14326.20450`) enforces `BuildNumber >= 17763` in both setup and prerequisite installers.
2. **Modern cryptography stack (TLS 1.3 / Schannel / CNG) and IIS 10**: OpenID Connect (OIDC), modern Search, and MinRole components in `SPSSE` rely on OS APIs absent in NT 6.3.

> **Technical note (`SPS2010`, `.NET 3.5`, and `KB4294429` gMSA on `WS2012R2`)**:
> - Base `SharePointServer.exe` (`SPS2010`) ships with RTM `svrsetup.dll` (`14.0.4755.1000`), which invokes `ServerManagerCmd.exe` (removed in WS2012+). `Repair-SPS2010CoreSetupFiles` automatically updates `updates\svrsetup.dll` and `svrsetup.dll` to the official Microsoft-signed SP2 controller **`14.0.7011.1000`** (extracted from the SP2 Language Pack), which uses `Add-WindowsFeature`.
> - On patched `WS2012R2` (`UPDATED` / `ESU`) hosts where `.NET 3.5` updates (e.g., `KB5029915`) are staged in `Resolved` state, `sp-installer` automatically supplies local SxS and `.msu`/`.cab` sources to `dism.exe` to prevent `0x800f081f` (`CBS_E_SOURCE_MISSING`).
> - In `Mode 3` (`Single-Server Farm` with AD DS DC + SQL Server 2017 gMSA on `WS2012R2`), `sp-installer` resolves the **Microsoft KB4294429** SCM/LSASS deadlock by setting `KdsSvc` to `Automatic` (with `RpcSs/NTDS/Netlogon/DNS/Kdc` dependencies and auto-restart) and wiring `NTDS/Netlogon/KdsSvc` dependencies with `DelayedAutostart = 0` on SQL services.

---

### 2.2. Windows Server 2016 (`WS2016`, NT 10.0, Build 14393)
- **Supported editions in `sp-installer`**: `SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`, `SPS2016`, `SPS2019`
- **Unsupported editions**: `SPSSE`

#### Why `SPSSE` (Subscription Edition) does not work on Windows Server 2016:
1. **OS Build block (`Build 14393 < 17763`)**: `setup.exe` (`svrsetup.dll` `16.0.14326+`) and `prerequisiteinstaller.exe` require at least Windows Server 2019 (`Build >= 17763`) and block installation on Windows Server 2016.

> **Automated `sp-installer` shims on Windows Server 2016 (`SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`)**:
> - **Removed `Application-Server` role**: Instead of the deprecated `Application-Server` umbrella role, `sp-installer` enables the granular IIS, WAS, `.NET 3.5/4.x`, WCF Activation, and built-in `Windows-Identity-Foundation` features directly.
> - **SharePoint 2013 with `.NET Framework 4.6+ / 4.8`**: Injects updated `wsssetup.dll` / `svrsetup.dll` **`15.0.4709.1000`** (`KB3087184`) and applies the WORKGROUP `Analytics_*` UNC share SDDL fix.
> - **SharePoint 2010 on NT 10.0 (`PplWfe.MSI` & `oserver.MSI`)**: On NT 10.0, `CreateServiceW` rejects an empty `StartName = "\\"` with `1057` (`ERROR_INVALID_SERVICE_ACCOUNT`, MSI error `1923` on `FIMSynchronizationService`). `sp-installer` configures `NT AUTHORITY\System` for `PplWfe` in the setup XML, guards `oserver.MSI` against the `GetTickCount()` `ArpWrite` primary-key race on fast CPUs (`Protect-SPOserverMsiArpTick`), and bridges SQL Server instance version checks (`10.50.6000.34`) for `dbwrap.exe` in Stand-alone mode.

---

### 2.3. Windows Server 2019 (`WS2019`, NT 10.0, Build 17763)
- **Supported editions in `sp-installer`**: **All 7 editions** (`SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`, `SPS2016`, `SPS2019`, `SPSSE`)
- **Unsupported editions**: *None*

> **Technical Notice for `SPF2013` and `SPS2013` on Windows Server 2019+ (`Build >= 17763`)**:
> - Unpatched SharePoint 2013 passes the invalid `SECURITY_SQOS_PRESENT` (`0x00100000`) flag in `Microsoft.SharePoint.Win32.SPKernel32.ReOpenFile` to Win32 `ReOpenFile`. Kernels with `Build >= 17763` reject this call with `ERROR_INVALID_PARAMETER` (`87`), causing `0x80020009` / `0xC0000005` in `onetutil.dll` during `PSConfig` when `seattle.master` exceeds the 5 MB RAM buffer threshold (`LargestMemoryBufferedFile`) and failing > 5 MB file uploads in IIS `w3wp.exe`.
> - `Repair-SP2013WindowsServer2019ReOpenFileBug` resolves this **without modifying any Microsoft binary or disabling Strong Name verification**: it invokes [`scripts/extra/Install-SP2013ReOpenFileShim.ps1`](../scripts/extra/Install-SP2013ReOpenFileShim.ps1), which compiles [`SP2013ReOpenFileShim.cs`](../scripts/extra/sp2013-reopenfile-shim/SP2013ReOpenFileShim.cs) (`v1.0.1.0`, checking the true OS build via `ntdll.dll!RtlGetVersion` so unmanifested SP2013 binaries do not see emulated `6.2.9200`) locally into the `.NET 4.x` GAC and registers a standard `<appDomainManagerAssembly>` in `psconfig.exe.config`, `psconfigui.exe.config`, `OWSTIMER.EXE.config` (delegating `HostSecurityManager` to `Microsoft.SharePoint.SPAppDomainManager`), `STSADM.EXE.config`, and `aspnet.config` (for IIS `w3wp.exe`), while Stage-2, PostConfig, and SharePoint PowerShell `$PROFILE` activate the GAC shim automatically. Inside each process's Default AppDomain, the shim updates a single 8-byte `kernel32.dll!ReOpenFile` IAT pointer slot via standard CLR `Marshal.GetFunctionPointerForDelegate` to strip `0x00100000` before forwarding to `kernelbase.dll!ReOpenFile`. `Microsoft.SharePoint.dll` keeps its 100% authentic Microsoft Authenticode & Strong Name signatures, survives SharePoint Cumulative Updates, triggers zero Windows Defender alerts, and uninstalls cleanly via `-Action Uninstall`. Running SharePoint 2013 on `Build >= 17763` remains outside Microsoft's official support matrix (recommended for testing/lab use).
> - For `SPS2013` with the April 2023 CU (`KB5002381`, `CVE-2022-41064`), `Ensure-SP2013DocumentConversionsAppServerAck` sets `AcknowledgedRunningOnAppServer = 1` so `DCLauncher15` does not hit a 180-second service start timeout during `PSConfig`.

---

### 2.4. Windows Server 2022 (`WS2022`, NT 10.0, Build 20348)
- **Supported editions in `sp-installer`**: **All 7 editions** (`SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`, `SPS2016`, `SPS2019`, `SPSSE`)
- **Unsupported editions**: *None*

> **Automated `sp-installer` provisions for `SPS2016` / `SPS2019` / `SPSSE` (`Hive 16`) on Windows Server 2022 and 2025 (`Mode 1 / Mode 3`)**:
> 1. **CLR v4 GAC registration for WCF Data Services 5.6.0 (`Ensure-SPWcfDataServices56GacRegistered`)**: On `SPS2016` / `SPS2019`, Microsoft's `WcfDataServices56.exe` (`5.6.0.61587`) tools installer extracts `Microsoft.Data.{Edm,OData,Services,Services.Client}.dll` and `System.Spatial.dll` into `Program Files (x86)\Microsoft WCF Data Services\5.6\bin\.NETFramework` without registering them in the `.NET 4.0` GAC (`C:\Windows\Microsoft.NET\assembly\GAC_MSIL`), causing `SPSiteWssSequence` in `psconfig.exe -cmd configdb` to fail with `SPUpgradeException: One or more types failed to load` (`Microsoft.Data.Edm, Version=5.6.0.0`). `sp-installer` automatically registers all 5 assemblies in the CLR v4 GAC.
> 2. **MinRole (`SingleServerFarm`, `Custom` + `Search`) & service registration (`-cmd services -install`)**: In Hive `16`, Project Server is integrated directly into SharePoint Server (`ProjectCalcServiceInstance`), and running `-cmd services -provision` outside standalone mode throws `NullReferenceException` when no Project Server Service Application is provisioned yet. `sp-installer` passes `-localserverrole SingleServerFarm` in `Mode 3`, supports **MinRole `Custom`** (WFE/App/Enterprise services) paired with **MinRole `Search`** (dedicated 6/6 Active Search server via `-cmd configdb -connect`) in `Mode 1`, and invokes `-cmd services -install`.
> 3. **SharePoint Server Subscription Edition (`SPSSE`) specifics**: Passes the mandatory `/IAcceptTheLicenseTerms` switch to `setup.exe /config` (preventing Catalyst exit code `30203`), supplies `-dbencryption Optional` on `psconfig.exe -cmd configdb -create` / `-connect` (required in `KB5002953` `16.0.20326.20440`), double-guards `Add-PSSnapin Microsoft.SharePoint.PowerShell` via `Get-Command Get-SPFarm`, and recognizes `SPSSE`'s built-in Distributed Cache (no separate AppFabric 1.1 prerequisite).
> 4. **Hive `16` Language Packs & Cumulative Updates**: Setup XMLs use `<Package Id="spswfe">` for Core and `<Setting Id="OSERVERLPK" Value="1"/>` for Server Language Packs (`serverlanguagepack2016_*.exe`, `serverlanguagepack2019_*.exe`, `serverlanguagepackSE_*.iso`), while `sp-cu-update` applies both core (`sts*`) and language-dependent (`wssloc*`) updates sequentially (August 2026 CU: `KB5002905` + `KB5002906` for `SPS2016` -> `16.0.5565.1001` and `KB5002894` + `KB5002896` for `SPS2019` -> `16.0.10417.20198`; for `SPSSE`, the Unified CU `KB5002953` -> `16.0.20326.20440`).

---

### 2.5. Windows Server 2025 (`WS2025`, NT 10.0, Build 26100)
- **Supported editions in `sp-installer`**: **All 7 editions** (`SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`, `SPS2016`, `SPS2019`, `SPSSE`)
- **Unsupported editions**: *None*

> **Technical notes for Multi-Server Farms, `SPS2016`/`SPS2019`/`SPSSE`, and `KB5070568` on Windows Server 2025 (`Build 26100`)**:
> - Unmodified, Microsoft-signed `svrsetup.dll` binaries in `SPS2016` (`16.0.4351.1000`) and `SPS2019` (`16.0.10337.12109`) evaluate minimum OS version via `VER_GREATER_EQUAL` (`>= 6.3` for `SPS2016`, `>= 10.0.14393` for `SPS2019`) and enforce only a server SKU (`VER_NT_SERVER` / `VER_NT_DOMAIN_CONTROLLER`), installing natively on Windows Server 2025 without modifying signed binaries. All 6 multi-server topologies (`SPF2010`, `SPF2013`, `SPS2013`, `SPS2016`, `SPS2019`, `SPSSE`) have been verified end-to-end on WS2025 (WFE + Dedicated Search with Kerberos & SQL Server 2025 gMSA).
> - **Windows Server 2025 `KB5070568` Machine SID enforcement (`LsaSrv` Event ID `6167`)**: Cloned WS2025 VMs sharing an identical local Machine SID fail inter-server Kerberos/NTLM authentication (breaking multi-server Search WCF & Distributed Cache). Run `sysprep /generalize` on cloned servers before domain/farm join; `Invoke-SPPostConfigVerifyAndSite.ps1` proactively inspects the System event log for `LsaSrv 6167`.
> - **Enterprise Search `DefaultApplicationsPath` & `TempPath` ACLs**: For all SharePoint Server editions (`SPS2013`–`SPSSE`), `Show-SPConfigWizard.ps1` and `SPInstaller.ConfigWizard.ps1` synchronize `Search\Global\Gathering Manager\DefaultApplicationsPath`, create a writable `SearchTemp` directory (`WSS_WPG` + Search service account ACL), and set `TempPath` before starting Search services — preventing `Event ID 1313` (`0x80070660`) and `mssdmn.exe` (`0x80070057`) crawl failures.
> - In `Mode 3` (`Single-Server Farm`), automated Active Directory Domain Controller promotion (`Install-ADDSForest`) on `WS2025` includes LAN NetBIOS domain collision detection, SMB source host pinning in `drivers\etc\hosts` prior to switching DNS to `127.0.0.1`, a `BUILTIN\Administrators` (`S-1-5-32-544`) scheduled resume task fallback, and post-`Install-ADDSForest` `Winlogon` `AutoAdminLogon` re-synchronization.

> **Additional automated `sp-installer` shims for `SPF2010` / `SPS2010` on `Build >= 26100` (`WS2025` and `WIN11` 24H2–26H2)**:
> 1. **CLR 4.0 WIF assembly placed in CLR 2.0 GAC (`BadImageFormatException`)**: On `Build >= 26100`, the OS `Windows-Identity-Foundation` feature installs a CLR 4.0 (`v4.0.30319`) `Microsoft.IdentityModel.dll` into the CLR 2.0 GAC (`C:\Windows\assembly\GAC_MSIL`), breaking CLR 2.0 (`v2.0.50727`) `psconfig.exe` in SharePoint 2010. `Ensure-SP2010Clr2GacCompatibility` preserves the CLR 4.0 copy in `Microsoft.NET\assembly` and restores genuine CLR 2.0 assemblies from Microsoft's `Windows6.1-KB974405-x64.msu`.
> 2. **Removal of the `MicrosoftWindowsPowerShellV2` optional feature (`Build >= 26100` / `26200`)**: Windows Server 2025 and Windows 11 25H2/26H2 omit `HKLM:\SOFTWARE\Microsoft\PowerShell\1\PowerShellEngine` and omit `System.Management.Automation 1.0.0.0` from `GAC_MSIL` (while keeping `DCS\x01` LZMS-compressed payloads in `C:\Windows\WinSxS\msil_*_1.0.0.0_*`). `sp-installer` decompresses those payloads via `cabinet.dll` (`SPWinSxSDcsExpander`) into `GAC_MSIL` and registers `PowerShellVersion = "2.0"` compatibility keys.
> 3. **Removed `IIS-LegacySnapIn` and `stsadm.exe` CLR 2.0 shutdown guard**: On `WS2025` and `WIN11`, `sp-installer` omits the removed MMC snap-in (`hasIisLegacyMgmtConsole = false`, keeping `IIS-Metabase` / `IIS-IIS6ManagementCompatibility`) and guards against a single-thread `CorExitProcess` hang in `stsadm.exe` during SP2010 Language Pack MSP installation.

---

### 2.6. Consumer Windows: Windows 7 SP1, Windows 8.1, Windows 10, and Windows 11 x64 (`WIN7SP1`, `WIN81`, `WIN10`, `WIN11`)
- **Supported editions**:
  - **`SPF2010` and `SPS2010`** — across all four client OSes (`Windows 7 SP1`, `Windows 8.1`, `Windows 10`, and `Windows 11 x64`, in `Standalone` and `Complete` modes, using `<Setting Id="AllowWindowsClientInstall" Value="True"/>`)
  - **`SPF2013` and `SPS2013` (SharePoint Foundation / Server 2013 with SP1)** — across all four client OSes (`Windows 7 SP1`, `Windows 8.1`, `Windows 10`, and `Windows 11 x64`, in `Standalone` and `Complete` modes, using `<Setting Id="ALLOWINSTALLONWINDOWSCLIENT" Value="True"/>` and direct signed `.msi` + `.msp` Language Pack installation)
- **Unsupported editions**: `SPS2016`, `SPS2019`, `SPSSE` across all consumer OSes (as well as `Mode 3: Single-Server Farm`, which requires the Windows Server `AD DS` domain controller role)

#### Why `SPF2010` and `SPS2010` DO work on Windows 7 SP1, 8.1, 10, and **Windows 11 x64 (`21H2–26H2`, `Build 22000–26300`)**:
1. **`VER_GREATER_EQUAL` check in `AllowWindowsClientInstall` (`14.0` branch)**: Unmodified, Microsoft-signed `wsssetup.dll` and `svrsetup.dll` (`14.0.7011.1000` SP2) evaluate `<Setting Id="AllowWindowsClientInstall" Value="True"/>` using a `>= 6.1 SP1` (`VER_GREATER_EQUAL`) version check, natively accepting Windows 7 SP1, Windows 8.1, Windows 10, and Windows 11 for both Core and Language Packs (`Display Level="basic"` + `SETUPCALLED="1"`).
2. **Automated client OS provisions in `sp-installer`**:
   - **Windows 7 SP1 (`WIN7SP1`)**: Bootstraps `.NET 4.8` + `WMF 5.1` (`KB3191566`) with PowerShell 2.0 `network_source.json` persistence and selects **SQL Server 2014 SP3** (`12.0` + `KB5029185`), since SQL Server 2017+ does not support `NT 6.1`.
   - **All client OSes (`WIN7SP1`–`WIN11`)**: Verifies the full DISM feature set (`IIS-Metabase`, `IIS-WindowsAuthentication`, `WCF-*`, `Windows-Identity-Foundation`) and seeds `<DATADIR>\Config` (`...\14.0\Data\Config` / `...\15.0\Data\Config`), which MSI skips under client mode.
   - **Windows 11 (`WIN11`, including 24H2/25H2/26H2 `Build 26100–26300`)**: Applies the `.NET 3.5` OnDemand CAB build equivalence group (`[26100, 26200, 26300]`), CLR 2.0 WIF (`KB974405`) restoration in `GAC_MSIL`, and `WinSxS` PowerShell 2.0 projection — paired with local **SQL Server 2025**.

#### Why `SPF2013` and `SPS2013` DO work on **Windows 7 SP1 (`WIN7SP1`)**, **Windows 8.1 (`WIN81`)**, **Windows 10 (`WIN10`)**, and **Windows 11 (`WIN11`)** without modifying signed binaries:
1. **Native `6.1 SP1` acceptance and `6.2` version-lie emulation in `PreCheckOs` (`VerifyVersionInfoW`) and `PreCheckServerPrereqs`**:
   - In both `SPF2013` (`sharepoint.exe`) and `SPS2013` (`officeserver.img`), `setup.exe`'s `<compatibility>` manifest declares only the Windows 7 `<supportedOS>` GUID (`{35138b9a-5d96-4fbd-8e2d-a2440225f93a}`) and omits the Windows 8.1 and Windows 10/11 GUIDs.
   - Unmodified, Microsoft-signed `wsssetup.dll` and `svrsetup.dll` (`15.0.4709.1000`) evaluate two `KERNEL32!VerifyVersionInfoW` checks inside `PreCheckOs` when `<Setting Id="ALLOWINSTALLONWINDOWSCLIENT" Value="True"/>` is set:
     - **`6.1` with `SPMajor = 1` (`VER_EQUAL`)** — passes natively on **Windows 7 SP1 (`6.1.7601`)**,
     - **`6.2` with `SPMajor = 0` (`VER_EQUAL`)** — passes natively on **Windows 8.1 (`6.3.9600`)**, **Windows 10 (`10.0.19045`)**, and **Windows 11 (`10.0.22000–26300`)**, because Windows returns **`6.2.9200`** to processes lacking Win8.1/Win10 manifest GUIDs.
   - Meanwhile, `PreCheckServerPrereqs` preserves the client flag for both **`SKU 0x1110` (`SPF2013`)** and **`SKU 0x110D` (`SPS2013`)**, skipping Windows Server role checks, and none of the 39 `.msi` packages inside `officeserver.img` enforce `ServerNT` / `ProductType != 1`.
2. **Direct signed MSI + MSP Language Pack installation (`Install-SP2013ClientLanguagePack`)**:
   - Because `PreCheckServerPrereqs` clears the client flag only for Language Pack SKUs (`SKU 0x1119` `WSSLPK` and `SKU 0x1112` `OSMui`), `sp-installer` on Windows Client installs the genuine Microsoft-signed `.msi` packages (`wsslpk.msi` + 3 MUIs + `svrproof.*` for `SPF2013`; `osmui.msi` -> `Office15.OSMui.<culture>` + 19 MUIs + `svrproof.*` for `SPS2013`) with `LAUNCHEDBYSETUPEXE=1`, applies matching SP1 Mark 2 `.msp` patches (`KB2880555` / `KB2880554`), and runs `stsadm.exe -o mergejsstrings` + `stsadm.exe updateproductinfo`, after which the April 2023 CUs (`KB5002379` / `KB5002381`, `15.0.5545.1000`) and `PSConfig` run natively.
3. **Automated OS provisions on `WIN7SP1`, `WIN10`, and `WIN11` for SharePoint 2013**:
   - **Windows 7 SP1 (`WIN7SP1`)**: Uses NT 6.1 DISM feature names (`IIS-ASPNET`, `WCF-HTTP-Activation`), registers `.NET 4.0` handlers in IIS 7.5 (`ServiceModelReg.exe -ia` + `aspnet_regiis.exe -iru` per `KB2015129` to enforce `runtimeVersionv2.0` preconditions), installs `Windows6.1-KB974405-x64.msu` (`WIF`) before `MicrosoftIdentityExtensions-64.msi`, and provisions `Analytics_*` UNC shares via `Win32_Share` / `net.exe share` (since Windows 7 lacks the `SmbShare` PowerShell module).
   - **Windows 10 (`WIN10`)**, **Windows 11 (`WIN11`, `Build 22000–26300`)**, and **Windows Server 2025 (`WS2025`, `Build 26100`)**: Automatically applies `Repair-SP2013WindowsServer2019ReOpenFileBug` (`SP2013.ReOpenFileShim v1.0.1.0`, `Build >= 17763`), the WORKGROUP `Analytics_*` UNC share SDDL fix, `AcknowledgedRunningOnAppServer = 1` for `SPS2013` `KB5002381`, full Catalyst ARP / *Manage Patch Status* (`_admin/PatchStatus.aspx`) registration for client-installed LPs, `MSIFASTINSTALL=7` + idle `msiserver` resets (`3.2×` faster multi-LP install on Build `26100+`), and — on `Build >= 26100` (`WS2025` and `WIN11` 24H2–26H2) — temporarily resets the `Perflib` `_V2Providers\{23de4b5f-b724-4b36-9843-7d237f851a5f}` entry (`unlodctr.exe /m:OSRVmanifest.man`, restored in `finally`) across both `coreservermuisp-*.msp` and `wssmui` (`{90150000-1015-...}`) so `RegisterPerfmonManifest` avoids `0x8007000d` (`ERROR_INVALID_DATA` / MSI `1603`). All **342 / 342** official Microsoft Language Packs across all 7 editions (including Bosnian Latin `bs-Latn-BA` LCID `5146` and all 6 SP2013 LIPs) are verified end-to-end.

#### Why the `16.0` branch (`SPS2016`, `SPS2019`, `SPSSE`) does not work on Consumer Windows:
1. **Unconditional `wProductType == VER_NT_WORKSTATION` block in SharePoint 2016 / 2019 / Subscription Edition (`16.0`)**:
   - In the `16.0` branch, client flags do not exist at all; both `prerequisiteinstaller.exe` and `svrsetup.dll` unconditionally require a Windows Server SKU (`VER_NT_SERVER` or `VER_NT_DOMAIN_CONTROLLER`).

---

## 3. Summary by SharePoint Edition

| Edition Code | Full Edition Name | Supported Windows OS in `sp-installer` | Unsupported Windows OS | Local SQL Server (`Standalone` / `Single-Server Farm`) |
| :--- | :--- | :--- | :--- | :--- |
| **`SPF2010`** | SharePoint Foundation 2010 with SP2 | `WS2012R2`, `WS2016`, `WS2019`, `WS2022`, `WS2025`, `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | *None (Mode 3 unavailable on consumer OSes)* | **SQL Express Adv**: `2014 SP3` (`WIN7SP1`), `2017` (`WS2012R2`/`WIN81`), `2022` (`WS2016`/`WIN10`), `2025` (`WS2019`–`WS2025`/`WIN11`) |
| **`SPS2010`** | SharePoint Server 2010 with SP2 | `WS2012R2`, `WS2016`, `WS2019`, `WS2022`, `WS2025`, `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | *None (Mode 3 unavailable on consumer OSes)* | **SQL Full (Dev/Eval)**: `2014 SP3` (`WIN7SP1`), `2017` (`WS2012R2`/`WIN81`), `2022` (`WS2016`/`WIN10`), `2025` (`WS2019`–`WS2025`/`WIN11`) |
| **`SPF2013`** | SharePoint Foundation 2013 with SP1 | `WS2012R2`, `WS2016`, `WS2019`, `WS2022`, `WS2025`, `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | *None (Mode 3 unavailable on consumer OSes)* | **SQL Express Adv**: `2014 SP3` (`WIN7SP1`), `2017` (`WS2012R2`/`WIN81`), `2022` (`WS2016`/`WIN10`), `2025` (`WS2019`–`WS2025`/`WIN11`) |
| **`SPS2013`** | SharePoint Server 2013 with SP1 | `WS2012R2`, `WS2016`, `WS2019`, `WS2022`, `WS2025`, `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | *None (Mode 3 unavailable on consumer OSes)* | **SQL Express Adv** (`WS*` `Standalone`) / **SQL Full** (`WIN*` and `Single-Server Farm`): `2014 SP3` (`WIN7SP1`), `2017` (`WS2012R2`/`WIN81`), `2022` (`WS2016`/`WIN10`), `2025` (`WS2019`–`WS2025`/`WIN11`) |
| **`SPS2016`** | SharePoint Server 2016 | `WS2012R2`, `WS2016`, `WS2019`, `WS2022`, `WS2025` | `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | **SQL Full**: `2017` (`WS2012R2`), `2022` (`WS2016`), `2025` (`WS2019`–`WS2025`) |
| **`SPS2019`** | SharePoint Server 2019 | `WS2016`, `WS2019`, `WS2022`, `WS2025` | `WS2012R2`, `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | **SQL Full**: `2022` (`WS2016`), `2025` (`WS2019`–`WS2025`) |
| **`SPSSE`** | SharePoint Server Subscription Edition | `WS2019`, `WS2022`, `WS2025` | `WS2012R2`, `WS2016`, `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | **SQL Full**: `2025` (`WS2019`/`WS2022`/`WS2025`) |
