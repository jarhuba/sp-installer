# SharePoint Unified Automated Installer

[![Support on buycoffee.to](https://img.shields.io/badge/Support%20on-buycoffee.to-FFDD00?style=flat-square&logo=buymeacoffee&logoColor=1F2937)](https://buycoffee.to/jaroslaw-huba)

End-to-end, multi-edition automated deployment suite for **Microsoft SharePoint (`2010` – `Subscription Edition`)** across **Windows Server `2012 R2` through Windows Server `2025`** as well as **Windows `7 SP1` through Windows `11 x64`** (client lab/dev deployments for `SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`), featuring a modern WinForms GUI, unattended multi-reboot orchestration, multi-server farm join & dedicated Search provisioning, SQL Server `2008 R2`–`2025` diagnostics & optimization, Active Directory / Kerberos / gMSA integration (with native ADSI fallback), optional **SSMS 20.2.1 / 18.12.1** & **ULS Viewer** deployment, and zero-overhead **50-language** localization in both GUI and CLI modes.

---

## Supported Platforms & Editions

| SharePoint Edition | Code | Hive | Supported SQL Tier | Official LPs | Target Windows Releases |
|---|---|---|---|---:|---|
| SharePoint Foundation 2010 with SP2 | `SPF2010` | `14` | Express / Full | `48` | Windows Server 2012 R2 – 2025\*, Windows 7 SP1 – 11 x64\* |
| SharePoint Server 2010 with SP2 | `SPS2010` | `14` | Express / Full | `45` | Windows Server 2012 R2 – 2025\*, Windows 7 SP1 – 11 x64\* |
| SharePoint Foundation 2013 with SP1 | `SPF2013` | `15` | Express / Full | `50` | Windows Server 2012 R2 – 2025\*, Windows 7 SP1 – 11 x64\* |
| SharePoint Server 2013 with SP1 | `SPS2013` | `15` | Full (Express in WS Standalone) | `50` | Windows Server 2012 R2 – 2025\*, Windows 7 SP1 – 11 x64\* |
| SharePoint Server 2016 | `SPS2016` | `16` | Full | `50` | Windows Server 2012 R2 – 2025\* |
| SharePoint Server 2019 | `SPS2019` | `16` | Full | `50` | Windows Server 2016 – 2025\* |
| SharePoint Server Subscription Edition | `SPSSE` | `16` | Full | `49` | Windows Server 2019 / 2022 / 2025 |

*\*For full OS/edition compatibility details, Windows Client (`WIN7SP1`–`WIN11`) lab provisions, and automated compatibility shims applied on OS releases newer than Microsoft's official matrix (`Application-Server` removal workarounds, `wsssetup.dll` / `svrsetup.dll` injection, zero-DLL-modification `SP2013.ReOpenFileShim v1.0.1.0`, `dbwrap.exe` SQL version bridge, CLR 2.0 WIF / PowerShell 2.0 restoration on Build 26100+, Perflib V2 reset on Build 26100+, and workgroup `Analytics_*` SDDL fixes), see [UNSUPPORTED-SHAREPOINT-EDITIONS.en.md](../doc/UNSUPPORTED-SHAREPOINT-EDITIONS.en.md) ([Polish](../doc/UNSUPPORTED-SHAREPOINT-EDITIONS.pl.md)) and [STANDALONE-WS2016-VS-WS2012R2.en.md](../doc/STANDALONE-WS2016-VS-WS2012R2.en.md) ([Polish](../doc/STANDALONE-WS2016-VS-WS2012R2.pl.md)).*

> **Zero-DLL-Modification Compatibility Shim (`SharePoint 2013` on Windows `Build >= 17763` — WS 2019 / 2022 / 2025, Win 10 / 11):**
> Installing `SPF2013` or `SPS2013` on Windows Build `17763+` encounters a kernel behavior change where Win32 `ReOpenFile` rejects SharePoint 2013's `SECURITY_SQOS_PRESENT` (`0x00100000`) flag with `ERROR_INVALID_PARAMETER (87)`.
> - **No Microsoft binaries modified:** `Repair-SP2013WindowsServer2019ReOpenFileBug` deploys the open-source [`SP2013.ReOpenFileShim` (`v1.0.1.0`)](../scripts/extra/Install-SP2013ReOpenFileShim.ps1) (compiled locally from [`SP2013ReOpenFileShim.cs`](../scripts/extra/sp2013-reopenfile-shim/SP2013ReOpenFileShim.cs) into the `.NET 4.x` GAC, detecting the true OS build via `ntdll.dll!RtlGetVersion`, wired via standard `.config` `<appDomainManagerAssembly>` entries for `psconfig`, `psconfigui`, `OWSTIMER`, `STSADM`, and IIS `aspnet.config`, and loaded automatically in Stage-2, PostConfig, and SharePoint PowerShell `$PROFILE`).
> - **100% authentic signatures preserved:** `Microsoft.SharePoint.dll` (and all other Microsoft-signed binaries/scripts) remain **100% untouched** on disk and in memory, Strong Name verification (`HKLM:\SOFTWARE\Microsoft\StrongName\Verification`) is **never disabled**, Cumulative Updates do not break the shim, and it can be removed cleanly at any time via `-Action Uninstall`.
> - **Support & licensing guard (`config/license-override.ini`):** Out of the box, `sp-installer` **blocks** deployments outside Microsoft's official support/licensing matrix (all consumer Windows `7`–`11` OSes, newer Windows Server OSes requiring shims, and `Mode 2` `dbwrap.exe` registry bridging). Note that **SharePoint Foundation (`SPF2010` / `SPF2013`) is not freeware** — it legally requires a valid **Windows Server** license (or MSDN / Visual Studio Subscription). Unlocking restricted lab variants requires the operator to manually edit [`config/license-override.ini`](../config/license-override.ini) (uncommenting the responsibility directive), assuming full sole legal responsibility; once unlocked, the choice is remembered in installer settings across reboots and updates.

---

## Key Capabilities

1. **Verified Binary Acquisition (`100%` Language Pack Coverage)**:
   - Downloads prerequisites, Cumulative Updates, **25 localized SharePoint base installers** per edition, **342 / 342 official Microsoft Language Packs** (including Bosnian Latin `bs-Latn-BA`, LCID `5146`, and SP2013 LIPs / Proofing Tools), SQL Server `2014`–`2025`, **SSMS `20.2.1` / `18.12.1`**, and **ULS Viewer** directly from official Microsoft endpoints with **SHA-256** verification (and enforces pre-unpack / pre-execution **SHA-256 + offline-tolerant Microsoft Authenticode** verification on manually supplied SQL media, SQL CUs, SSMS, and Windows `.msu` packages).
   - Automatically stages network-share (SMB/NAS) `.exe` installers locally into `%TEMP%\sp-installer-stage` to avoid `Access Denied` on shares lacking execute bits.
2. **Multi-Reboot State Machine**:
   - Persists step-by-step progress in `config/state/progress.json` and settings in `config/state/settings.json`, automatically resuming across reboots (`.NET Framework 4.8`, `WMF 5.1`, Windows Roles/Features, AppFabric, SharePoint Core, Language Packs, Cumulative Updates, `PSConfig`, SSMS, and ULS Viewer) via Scheduled Tasks and `RunOnce`.
   - Protects long multi-language pipelines against premature AutoLogon password expiration and drains CBS/FOD servicing on WS2022/WS2025 before rebooting.
3. **Three Deployment Topologies & Dedicated Search Support**:
   - **Mode 1 (`complete`)**: Multi-server Production Farm with `-cmd configdb -create` and `-cmd configdb -connect`, external SQL Server, dedicated Search server (`SPSearch4` for `SPF2010`; 6/6 Active Search topology for `SPF2013`/`SPS2013`/`SPS2016`/`SPS2019`/`SPSSE`), MinRole (`Custom` + `Search` on Hive 16), Enterprise Service Applications (`State`, `Usage`, `Managed Metadata`, `Secure Store`, `BDC`, `User Profile`, `App Management`, `Subscription Settings`, `Search`), and automatic `DefaultApplicationsPath`/`SearchTemp` ACL provisioning.
   - **Mode 2 (`standalone`)**: Evaluation / Stand-alone deployment (`2010` / `2013`) with automated local SQL Server Express / Developer provisioning.
   - **Mode 3 (`singleserverfarm`)**: Single-Server Farm (`MinRole SingleServerFarm` on `2016+` or full farm on one Windows Server host), including optional automated AD DS Domain Controller promotion, KDS Root Key & `KdsSvc` hardening (`KB4294429`), and SQL gMSA accounts.
4. **Active Directory, Kerberos & Network Hardening**:
   - Provisions nested OUs, 6 isolated SharePoint service accounts, AES128/AES256 encryption, SQL gMSA accounts, and Kerberos SPNs — using either the RSAT `ActiveDirectory` module or a built-in **native ADSI LDAP engine** (works without RSAT).
   - Eliminates `HTTP/<host>` SPN collisions automatically (`setspn -X == 0`): user-facing `SharePoint - 80` runs **Claims Kerberos (`Negotiate`)** with IIS `useAppPoolCredentials = true` and `Default -Internal` FQDN AAM, while Central Administration (`:8080`) remains on NTLM.
   - Configures Windows Firewall rules for SQL (`1433`), SharePoint WCF/STS (`32843–32845`), **Search NodeRunner (`16500–16519`)**, Distributed Cache (`22233–22236` + ICMPv4), and Net.Tcp (`808`), and proactively warns about Windows Server 2025 `KB5070568` duplicate Machine SIDs (`LsaSrv` Event ID `6167`).
5. **SQL Server `2008 R2` – `2025` Diagnostics & Tuning**:
   - Validates TCP/Named Pipes reachability, live SQL Kerberos auth (`sys.dm_exec_connections`), collation (`Latin1_General_CI_AS_KS_WS`), server roles (`dbcreator`, `securityadmin`), `MAXDOP = 1`, memory caps, `model` database compatibility level (`100` / `120` / `130` / `150`), Legacy Cardinality Estimation, and SQL 2022/2025 `PARAMETER_SENSITIVE_PLAN_OPTIMIZATION = OFF` via `config/sql/opt-sharepoint-template.sql` (leaving `msdb` at native SQL compatibility).
6. **Complete 50-Language Localization (GUI, Tooltips, Wizards & Console)**:
   - Static metadata for all 50 Microsoft SharePoint cultures (with crisp `120×80` GDI+ vector flags) loads in `< 2 ms` on startup; only the active dictionary is cached in the `AppDomain` (`< 0.5 ms` switching).
   - Every locale dictionary (`config/languages/<culture>.json`) covers `804` UI/console keys, `33` categories, `151` step titles/phases, `121` hover tooltips (`Tooltips`), and `101` installation step descriptions (`StepDescriptions`), and `Show-SPConfigWizard.ps1` exposes all 50 Site Collection LCIDs dynamically.

---

## Verified End-to-End Test Matrix

All major scenarios have been verified end-to-end on clean virtual machines with zero installer `[Error]` log entries:

| Test Suite | Scope | Result |
|---|---|---|
| **Server Regression Matrix** | `WS2012R2`, `WS2016`, `WS2019`, `WS2022`, `WS2025` × `SPF2010` / `SPF2013` × Mode 2 & Mode 3 (AD DC + gMSA + Kerberos + 20 LPs) | **20 / 20 PASS** |
| **Windows Client Matrix** | `Windows 7 SP1`, `8.1`, `10`, `11 26H2` × `SPF2010` / `SPF2013` (Mode 2, SQL 2014–2025, 16 LPs + 4× Polish base All-50 LP runs) | **12 / 12 PASS** |
| **100% Language Pack Coverage** | All 7 editions (`SPF2010` 48, `SPS2010` 45, `SPF2013` 50, `SPS2013` 50, `SPS2016` 50, `SPS2019` 50, `SPSSE` 49 — **342 / 342 official LPs**) with live `New-SPWeb` HTTP 200 | **13 / 13 PASS** |
| **Mode 1 Domain Matrix (5 OS)** | `WS2012R2`–`WS2025` × `SPF2013` (`pl-PL` + all 49 LPs across 5 hosts, existing AD/SQL 2025 gMSA, Kerberos, Search, Windows 11 client) | **5 / 5 PASS** |
| **6× 2-Server WS2025 Farms (WFE + Dedicated Search)** | Side-by-side coexistence on shared AD + SQL Server 2025 gMSA: `SPF2010`, `SPF2013`, `SPS2013`, `SPS2016`, `SPS2019`, `SPSSE` (parallel install, ordered config, Kerberos, SSMS 20.2.1 + ULS Viewer, Win11 SSO + cross-server Full Crawl & Search) | **6 / 6 PASS** |
| **Automated CI (`validate_catalogs.py` + `SPInstaller.Tests.ps1`)** | 65 JSONs, 1 006 catalog IDs, 50 locales, 43 `.ps1` AST/BOM/LF/PS 2.0/call-site audits & unit tests | **PASS (`34 / 34`)** |

---

## Project Architecture

```text
sp-installer/
├── install-sp.cmd                        # One-click Windows batch launcher (elevation + CLI arg forwarding)
├── install-sp.ps1                        # Primary bootstrapper (.NET 4.8 check, share trust, elevation, GUI handoff)
├── clean-local.ps1                       # Cleans local unpacked binaries and runtime state while preserving DL/
├── lab / lab.local.example.json          # Optional Linux/KVM/Proxmox lab helper wrapper & sample config template
├── requirements-lab.txt                  # Python dependencies for optional lab automation scripts (lab-bridge/lab-watch)
│
├── doc/                                  # Complete project & SharePoint technical documentation
│   ├── README.md                         # Project overview, supported matrix, quick start & CLI/GUI guide (this file)
│   ├── CHANGELOG.md                      # Full Polish release history (Google Gemini Web -> Antigravity IDE -> Antigravity)
│   ├── CU-CHANGELOG-*.md                 # 7 per-edition SharePoint SP / Feature Pack / CU changelogs (SPF2010 .. SPSSE)
│   ├── KERBEROS-SPF2013-SEARCH-GUI.*.md  # Step-by-step Windows Server GUI guide for Kerberos & network on SPF2013 + Search (EN / PL)
│   ├── SETUP-ACCOUNT-VS-NAMED-ADMIN.*.md # Why SharePoint requires a dedicated setup account (sp-install) over named admin accounts (EN / PL)
│   ├── RETIRED-SHAREPOINT-FEATURES-AND-MEDIA.*.md # Reference of pulled Microsoft installers/CUs & retired SharePoint technologies (EN / PL)
│   ├── UNSUPPORTED-SHAREPOINT-EDITIONS.*.md  # Full 7-edition x 9-OS compatibility matrix & technical shim analysis (EN / PL)
│   └── STANDALONE-WS2016-VS-WS2012R2.*.md    # Step-by-step Stand-alone WS2016–2025 vs WS2012R2 manual runbook (EN / PL)
│
├── .github/
│   ├── FUNDING.yml                       # GitHub Sponsor button configuration (buycoffee.to/jaroslaw-huba)
│   ├── README.md                         # GitHub repository homepage README (mirrors doc/README.md)
│   └── workflows/ci.yml                  # GitHub Actions CI: Python catalog/i18n validator + PowerShell AST & unit tests
├── tests/
│   ├── validate_catalogs.py              # Validates JSON catalogs, SHA-256, 50-locale parity/LCIDs, encoding & version/CHANGELOG sync
│   └── SPInstaller.Tests.ps1             # PowerShell AST parse, PS 2.0 compatibility, duplicate-function, call-site & unit test suite
│
├── config/
│   ├── version.json                      # Release version & self-update manifest (single source of truth)
│   ├── windows-systems.json              # OS & SharePoint edition compatibility matrix and SQL profiles
│   ├── installation-steps.json           # Declarative step dependency graph and restart rules
│   ├── links-*.json                      # Verified modular Microsoft download catalogs with SHA-256 hashes
│   ├── languages/                        # 50 fully translated UI, tooltip, step-description & console dictionaries (ar-SA .. zh-TW)
│   ├── tooltips.json                     # Bilingual (PL / EN) fallback catalog for contextual tooltips (primary translations in languages/*.json)
│   ├── licenses/                         # Embedded license texts (Microsoft MSLT & 7-Zip GNU LGPL)
│   ├── spf-2010/ spf-2013/ sps-*/        # Unattended SharePoint setup.exe & Language Pack XML templates
│   ├── sql/                              # Unattended SQL Server .ini configs and unified opt-sharepoint-template.sql
│   └── state/                            # Runtime state (settings.json, progress.json, accounts_kerberos.json)
│
├── scripts/
│   ├── modules/
│   │   ├── SPInstaller.Core.ps1          # Core engine: i18n, wide console UI, elevation, RunOnce, Hive 14/15/16 discovery
│   │   ├── SPInstaller.Catalog.ps1       # Edition, OS, and 50-language catalog metadata, edition-aware LCIDs & lazy loader
│   │   ├── SPInstaller.State.ps1         # Unified settings, accounts config, progress state, and atomic persistence
│   │   ├── SPInstaller.Shell.ps1         # Elevated Edge CA shortcuts, SP-HTTPS-Redirect IIS site, icons, SQL aliases & Win32 LogonUser
│   │   ├── SPInstaller.Drawing.ps1       # GDI+ vector pictograms, pill badges, and edition logo bitmaps
│   │   ├── SPInstaller.Download.ps1      # Verified HTTPS streaming downloader, SHA-256 checks, and 7-Zip bootstrap
│   │   ├── SPInstaller.SqlDiagnostics.ps1# Safe SQL connection builder, pre-flight checks, DB inventory & privilege helpers
│   │   ├── SPInstaller.Accounts.ps1      # Active Directory (RSAT + ADSI) verification & least-privilege account helpers
│   │   ├── SPInstaller.ConfigWizard.ps1  # Stage-2 farm script builder (Services, Search, ULS/DC/Apps/SMTP/WSP) & B2B helpers
│   │   └── SPInstaller.Tooltips.ps1      # 50-language lazy WinForms tooltip engine with disabled-control hover support
│   │
│   ├── Bootstrap-NetFramework48.ps1      # Pre-GUI .NET Framework 4.8 & WMF 5.1 installer (PowerShell 2.0/4.0 compatible)
│   ├── Start-SPInstallerGUI.ps1          # STA host launcher and thin step orchestrator for the WinForms installer
│   ├── Show-SPInstallerGUI.ps1           # Unified 4-tab WinForms GUI shell (Mode, SxS, Download, Install/Logs)
│   ├── steps/                            # Modular deployment step handlers (Steps.OS, Steps.AD, Steps.SQL, Steps.SharePoint)
│   ├── ui/                               # Modular WinForms UI tabs, 50 GDI+ vector flags, GDI disposer, and Runspace worker
│   ├── Show-SPConfigWizard.ps1           # 3-tab Farm Configuration Wizard (PSConfig create/connect, Stage-2 Extra Opts, CU Repair)
│   ├── Test-SPDatabaseConnection.ps1     # Interactive WPF SQL Server readiness, DB inventory, Kerberos & privilege diagnostics
│   ├── Set-SPSqlStandaloneRegistry.ps1   # Safe dbwrap.exe SQL registry bridge with deterministic restore
│   ├── Invoke-SPPostConfigVerifyAndSite.ps1 # Post-PSConfig verification, IIS Kerberos/AAM, elevated Edge launch & Site checks
│   ├── lab-bridge.py / lab-watch.py      # Optional KVM/QGA/Proxmox/WinRM test-lab runner and live log watcher
│   ├── sql/                              # Reusable sqlcmd scripts (check_permissions, grant_permissions, configure_tempdb)
│   ├── solutions/                        # Self-compiling SharePoint Farm Solutions (.wsp) built via built-in csc.exe/makecab.exe
│   │   └── SPAdminExtensions/            # 50-language Central Admin extensions: HNSC/Path Site + DB wizard, Rename Site/DB, Kerberos/SPN diagnostics & Foundation Services Ribbon
│   └── extra/                            # Post-installation maintenance, single-file AD/Kerberos GUI+CLI, ReOpenFileShim & tools
│       ├── sp2013-reopenfile-shim/       # C# source for zero-DLL-modification SP2013.ReOpenFileShim (v1.0.1.0)
│       └── spf2013-ca-gui/               # Foundation Services Hub extension for SPF2013 Central Administration
│
├── logs/                                 # Centralized installation transcripts and MSI/EXE logs
└── DL/                                   # Downloaded installers, updates, Language Packs, and SxS cab sources
```

---

## Quick Start

### 1. Interactive GUI Deployment (Recommended)

Double-click **`install-sp.cmd`** or run from PowerShell:

```powershell
.\install-sp.ps1
```

- Automatically requests Administrator elevation (UAC) if needed.
- Trusts UNC network share paths in Local Intranet Zone when launched from a shared folder and stages `.exe` installers locally.
- Checks/installs `.NET Framework 4.8` (and `WMF 5.1` on Windows 7 SP1 / WS2012R2) before opening the graphical installer.

### 2. Multi-Server Farm Deployment (WFE + Dedicated Search)

1. On **Windows Server 2025+**, ensure cloned VMs have run `sysprep /generalize` before joining the domain so every server has a unique Machine SID (prevents `KB5070568` `LsaSrv` Event ID `6167`).
2. Launch `install-sp.ps1` on both servers in **parallel**, select the same edition, base language, Language Packs, **Mode 1 (`Complete Farm`)**, SQL Server, and Kerberos accounts (or run [`scripts/extra/Initialize-SPF2013KerberosAD.ps1`](../scripts/extra/Initialize-SPF2013KerberosAD.ps1) on AD beforehand).
3. Pause on the **PSConfig Configuration Wizard** on the Search server while the WFE creates the farm (`-create`, MinRole `Custom` on `2016+`, WebApp + non-Search services).
4. Once WFE finishes, run PSConfig on the Search server with **Connect to an existing server farm (`-connect`)**, MinRole `Search` (on `2016+`), and **only Search Service Application** enabled on Tab 3.

### 3. Selecting & Switching Languages in Console and GUI

Every console and GUI entrypoint supports instant language selection without impacting startup speed:

1. **Command-line parameter** (`-Language` or alias `-Lang`; accepts full culture codes like `pl-PL`, `en-US`, `de-DE`, `bs-Latn-BA` or short ISO prefixes like `pl`, `en`, `de`, `fr`, `es`, `ja`):
   ```powershell
   .\install-sp.ps1 -Lang pl
   .\install-sp.cmd -Lang en-US
   .\clean-local.ps1 -Lang de
   .\scripts\extra\Get-SPDatabaseStatus.ps1 -Lang pl-PL
   ```
2. **Environment variable** (applies to all scripts in the session):
   ```powershell
   $env:SP_INSTALL_LANG = "en-US"
   ```
3. **Interactive `[L]` toggle in console prompts & countdowns**:
   - Whenever a console script displays a confirmation prompt (`[Y/N/L]`) or reboot countdown, press **`L`** (or type `lang pl` / `lang en`) to switch the console language live and re-render the prompt immediately.
4. **Runtime switching in an interactive PowerShell session**:
   ```powershell
   . .\scripts\modules\SPInstaller.Core.ps1
   Set-SPConsoleLanguage pl      # Switch active session to Polish (< 0.5 ms when cached)
   Set-SPConsoleLanguage en-US   # Switch active session to English
   ```
5. **Automatic Persistence**: Changing the language in either GUI or CLI persists `UiLanguage` in `config/state/settings.json` (with an `install_language.txt` compatibility mirror) and forwards `-Language` across UAC elevation and `RunOnce` / Scheduled Task reboots.

---

## Post-Installation, AD & Compatibility Tools (`scripts/extra/`)

All SharePoint maintenance scripts in `scripts/extra/` dynamically detect the installed SharePoint Hive (`14`, `15`, or `16`) and support `-Language` / `-Lang`:

| Script | Category | Purpose |
|---|---|---|
| `Initialize-SPF2013KerberosAD.ps1` | Active Directory / Kerberos | Standalone single-file GUI + CLI AD provisioning tool (RSAT + ADSI fallback, `-WhatIf`, CLI preview copy, KDS Root Key option, HNSC host parsing, password generator & live AD/SPN audit): creates nested OUs, 6 SharePoint accounts (`AES128/256`), `HTTP` SPNs on `sp-apppool`, optional SQL gMSA + `MSSQLSvc` SPNs, and `setspn -X` duplicate check. |
| `solutions/SPAdminExtensions/Deploy-SPAdminExtensionsWsp.ps1` | Central Admin (`.wsp`) | Compiles (`csc.exe` + `makecab.exe`) and deploys 50-language `SPAdminExtensions.wsp` to Central Administration (SP2013+) and enables CA MUI: adds GUI forms for HNSC/Path Site + Content DB creation (`CreateSiteWithDb.aspx`), HNSC URL/Title/SQL Content DB rename (`RenameSiteAndDb.aspx`), Kerberos/SPN/DNS diagnostics & delegated SPN editor (`KerberosDiagnostics.aspx`), and a `New (Foundation)` Ribbon menu (`CreateFoundationServiceApp.aspx`). |
| `Initialize-KdsRootKey.ps1` | Active Directory | Creates and verifies the AD KDS Root Key required for Group Managed Service Accounts (gMSA). |
| `New-SqlGmsaAccount.ps1` | Active Directory / SQL | Creates AD gMSA accounts for SQL Server Engine and Agent and registers Kerberos `MSSQLSvc` SPNs. |
| `Install-SP2013ReOpenFileShim.ps1` | Compatibility (`SP2013`) | Compiles and installs/removes the zero-DLL-modification `SP2013.ReOpenFileShim v1.0.1.0` (`AppDomainManager` + `RtlGetVersion`) for SharePoint 2013 on Windows Build `>= 17763` (`WS2019`–`WS2025`, `Win10`/`11`). |
| `Install-SPF2013CentralAdminGui.ps1` | Central Admin (`SPF2013`) | Installs or removes the Foundation Services Hub extension page in SharePoint Foundation 2013 Central Administration. |
| `Get-SPDatabaseStatus.ps1` | Diagnostics | Lists all SharePoint databases, schema versions, and `NeedsUpgrade` status. |
| `Upgrade-SPDatabases.ps1` | Maintenance | Detects databases requiring schema updates (`NeedsUpgrade` / `IsBackwardsCompatible=False`) and runs `Upgrade-SPContentDatabase` + `psconfig.exe -cmd upgrade -inplace b2b` safely after confirmation. |
| `Initialize-SPStateService.ps1` | Services | Provisions or repairs the **State Service** application, database, and proxy (*SharePoint Server editions & SPF2013*). |
| `Repair-SPServices.ps1` | Services | Validates backwards compatibility and upgrades service application proxies across the farm. |
| `Repair-SPDistributedCache.ps1` | Services | Repairs, re-provisions, and hardens AppFabric Distributed Cache (`backgroundGC`, firewall ICMP/22233–22236, `Delayed Start` + `sc.exe failure` recovery, `3000 ms` timeouts & `MaxConnectionsToServer` vCPU scaling). |
| `Clear-SPConfigCache.ps1` | Maintenance | Stops `SPTimerV4`, clears cached XML configuration files for the active Farm GUID, resets `cache.ini`, and restarts Timer/IIS. |
| `Run-PSConfigUpgrade.ps1` | Maintenance | Runs `PSConfig.exe` in-place `b2b` upgrade with feature, help, and application resource registration. |

---

## Automated Verification & CI

The repository includes an automated validation suite (also executed on every push and pull request by [`.github/workflows/ci.yml`](../.github/workflows/ci.yml)):

```bash
# 1. Validate JSON catalogs, SHA-256 hashes, 50-locale key/LCID/placeholder parity, UTF-8/BOM encoding, doc links & CHANGELOG/version sync
python3 -B tests/validate_catalogs.py

# 2. Validate PowerShell AST across all 43 .ps1 files, PS 2.0 compatibility, duplicate functions, call sites & 34 unit/regression tests
pwsh -NoProfile -NonInteractive -File tests/SPInstaller.Tests.ps1
```

---

## Documentation & Changelog

All documentation resides in the [`doc/`](../doc/) directory:

- **[CHANGELOG.md](../doc/CHANGELOG.md)** — Full release history in Polish (covering all three development stages from `2026-06-10` through `v3.1.0` / `2026-12-30`).
- **[KERBEROS-SPF2013-SEARCH-GUI.en.md](../doc/KERBEROS-SPF2013-SEARCH-GUI.en.md)** / **[PL](../doc/KERBEROS-SPF2013-SEARCH-GUI.pl.md)** — Complete Windows Server GUI guide for network, DNS, Firewall, AD, SQL, IIS (`useAppPoolCredentials`), Central Admin, and Windows Client Kerberos SSO for SharePoint Foundation 2013 + Dedicated Search.
- **[SETUP-ACCOUNT-VS-NAMED-ADMIN.en.md](../doc/SETUP-ACCOUNT-VS-NAMED-ADMIN.en.md)** / **[PL](../doc/SETUP-ACCOUNT-VS-NAMED-ADMIN.pl.md)** — Why SharePoint (`2010`–`SPSSE`) requires a dedicated setup account (`sp-install`) instead of a named admin account in `SP-Admins` (SQL ownership, `Add-SPShellAdmin` group limitation, offboarding, PAM audit model, permission matrix, and migration steps).
- **[RETIRED-SHAREPOINT-FEATURES-AND-MEDIA.en.md](../doc/RETIRED-SHAREPOINT-FEATURES-AND-MEDIA.en.md)** / **[PL](../doc/RETIRED-SHAREPOINT-FEATURES-AND-MEDIA.pl.md)** — Comprehensive catalog of pulled Microsoft Download Center media/CUs (e.g., 15 localized `SPS2013` base images including `pl-PL`, SHA-1 purge, `WebPI`) and retired SharePoint technologies (*SkyDrive Pro / `groove.exe`*, *SharePoint Store / Add-ins*, *Access Services*, *InfoPath*, *Silverlight BI*, *FIM*, etc.).
- **[UNSUPPORTED-SHAREPOINT-EDITIONS.en.md](../doc/UNSUPPORTED-SHAREPOINT-EDITIONS.en.md)** / **[PL](../doc/UNSUPPORTED-SHAREPOINT-EDITIONS.pl.md)** — Full 7-edition × 9-OS compatibility matrix, client OS provisions, Hive 16 / WS2025 notes, and technical root-cause analyses.
- **[STANDALONE-WS2016-VS-WS2012R2.en.md](../doc/STANDALONE-WS2016-VS-WS2012R2.en.md)** / **[PL](../doc/STANDALONE-WS2016-VS-WS2012R2.pl.md)** — Step-by-step manual runbook for SharePoint 2013 Stand-alone on Windows Server 2016–2025 vs Windows Server 2012 R2.

### SharePoint Cumulative Update (CU) Changelogs (Polish)

Dedicated per-edition historical changelogs reconstructing Service Packs, Feature Packs, Feature Updates, security advisories (CVEs), and integrated `sp-installer` CU baselines:

| Edition | CU Changelog | Integrated `sp-installer` Baseline | Lifecycle Status |
|---|---|---|---|
| SharePoint Foundation 2010 | **[CU-CHANGELOG-SPF2010.md](../doc/CU-CHANGELOG-SPF2010.md)** | `14.0.7268.5000` (`KB4504709`, Apr 2021) | EOL `2021-04-13` |
| SharePoint Server 2010 | **[CU-CHANGELOG-SPS2010.md](../doc/CU-CHANGELOG-SPS2010.md)** | `14.0.7268.5000` (`KB4504709` + `KB4504701`, Apr 2021) | EOL `2021-04-13` |
| SharePoint Foundation 2013 | **[CU-CHANGELOG-SPF2013.md](../doc/CU-CHANGELOG-SPF2013.md)** | `15.0.5545.1000` (`KB5002379`, Apr 2023) | EOL `2023-04-11` |
| SharePoint Server 2013 | **[CU-CHANGELOG-SPS2013.md](../doc/CU-CHANGELOG-SPS2013.md)** | `15.0.5545.1000` (`KB5002381`, Apr 2023) | EOL `2023-04-11` |
| SharePoint Server 2016 | **[CU-CHANGELOG-SPS2016.md](../doc/CU-CHANGELOG-SPS2016.md)** | `16.0.5565.1001` (`KB5002905` + `KB5002906`, Aug 2026) | EOL `2026-07-14` |
| SharePoint Server 2019 | **[CU-CHANGELOG-SPS2019.md](../doc/CU-CHANGELOG-SPS2019.md)** | `16.0.10417.20198` (`KB5002894` + `KB5002896`, Aug 2026) | EOL `2026-07-14` |
| SharePoint Server Subscription Edition | **[CU-CHANGELOG-SPSSE.md](../doc/CU-CHANGELOG-SPSSE.md)** | `16.0.20326.20440` (`KB5002953`, Dec 2026 / `26H2`) | Active (*Modern Lifecycle*) |

---

## Support the Project

`sp-installer` is free, open-source software maintained independently and verified across 7 SharePoint editions and 9 Windows releases. If this tool saved you hours of SharePoint deployment, patching, or Kerberos troubleshooting, you can support its ongoing development by buying me a coffee:

[![Buy me a coffee on buycoffee.to](https://img.shields.io/badge/Buy%20me%20a%20coffee-buycoffee.to%2Fjaroslaw--huba-FFDD00?style=for-the-badge&logo=buymeacoffee&logoColor=1F2937)](https://buycoffee.to/jaroslaw-huba)

Direct link: [https://buycoffee.to/jaroslaw-huba](https://buycoffee.to/jaroslaw-huba)

---

## License

Released under the [MIT License](../LICENSE).
