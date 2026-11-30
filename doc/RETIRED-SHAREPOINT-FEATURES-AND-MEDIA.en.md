# Retired Installers, Updates & Technologies in the Microsoft SharePoint Ecosystem (`2010` – `Subscription Edition`)

*Language: **English** | [Polski](RETIRED-SHAREPOINT-FEATURES-AND-MEDIA.pl.md) | [Compatibility Matrix](UNSUPPORTED-SHAREPOINT-EDITIONS.en.md) | [Back to README](README.md)*

This reference summarizes two categories of retirements across the on-premises and hybrid **Microsoft SharePoint** ecosystem:
1. **Installer media, Cumulative Updates, prerequisites, and tools removed by Microsoft from public distribution** (along with how [`sp-installer`](README.md) handles them), and
2. **Technologies, service applications, and features disabled or removed** across SharePoint generations (`2010` → `2013` → `2016` → `2019` → `Subscription Edition`).

---

## 1. Retired & Pulled Distribution Media and Download Channels

### 1.1. Base Installers & Language Packs Pulled from Microsoft Download Center

| Product / Package | What Was Pulled from Distribution | Microsoft CDN Status & `sp-installer` Handling |
|---|---|---|
| **`SharePoint Server 2013` — 15 of 25 localized base images (`id=16631`, `officeserver_<lang>.img`)** | Download Center page `id=16631` was taken down and base `.img` installers for **15 languages** were deleted from Microsoft's CDN: **`pl-PL` (Polish)**, `cs-CZ`, `da-DK`, `el-GR`, `fi-FI`, `hu-HU`, `ko-KR`, `nb-NO`, `nl-NL`, `pt-BR`, `pt-PT`, `sv-SE`, `th-TH`, `tr-TR`, and `zh-TW`. | Only **10 RTM (`15.0.4420.1017`) base images** survive on `download.microsoft.com`: `en-US`, `ar-SA`, `de-DE`, `es-ES`, `fr-FR`, `he-IL`, `it-IT`, `ja-JP`, `ru-RU`, `zh-CN` ([`config/links-sp-server-2013.json`](../config/links-sp-server-2013.json)). Paradoxically, all **25** localized SP1 Mark 2 updates (`KB2880552`) remain online, but without legacy VLSC/MSDN media (such as `officeserver_pl-pl.img`), localized farms for those 15 cultures are deployed using `en-US` base media + the surviving Language Pack (`svr_lpk_sp1_x64_<lang>.img` + `KB2880554`). |
| **Integrated `SharePoint Server 2013 with SP1` ISO** | Never published on (or removed from) the public Download Center — restricted to VLSC / MSDN subscribers. | `sp-installer` automatically slipstreams **SP1 Mark 2 (`KB2880552`)** and updated `svrsetup.dll` (`KB3087184`) into `<Core>\updates` before launching `setup.exe`. |
| **Withdrawn *Service Pack 1 Mark 1* for SharePoint 2013 (`2014-02`, `15.0.4569.1506`)** | **`KB2817439`** (`SPF2013`) and **`KB2817429`** (`SPS2013`) were pulled in April 2014 because an MSI registration defect prevented installing subsequent CUs. | Replaced in `sp-installer` catalogs by mandatory **SP1 Mark 2 (`15.0.4571.1502`)**: `KB2880551`/`KB2880555` (`SPF2013`) and `KB2880552`/`KB2880554` (`SPS2013`). |
| **Bosnian (`bs-Latn-BA`, LCID `5146`) Download Center selector & missing LP / Proofing packages** | Download Center language dropdowns pointed to `/bs-ba/` (`404 Not Found`); Microsoft also never shipped 5 LPs in `SPS2010` (`45/50`), 1 LP in `SPSSE` (`49/50`), separate SP1 Mark 2 updates for the 6 SP2013 LIPs (`az`, `bs`, `cy`, `ga`, `mk`, `prs`), or `KB2920730` Proofing Tools for Dari (`prs-AF`). | `sp-installer` points directly to SHA-256-verified `/bs-latn-ba/` CDN URLs, covering **342 / 342** official Language Packs ever released by Microsoft. |

---

### 1.2. The August 2020 *SHA-1 Deprecation Purge* & *Hotfix Request Service* Shutdown

In August 2020, Microsoft purged legacy SHA-1-signed binaries from the Download Center and retired its e-mail Hotfix Request Service:

1. **All full `.exe` *Full Server / Uber CU* packages for `SharePoint 2010`** — including the final April 2021 Full CU (`KB4504742`) and all historical 2010–2020 Full CUs (see [CU-CHANGELOG-SPS2010.md](CU-CHANGELOG-SPS2010.md)). Only granular security `.cab` updates (`KB4504709` WSS + 48× `wssmui-*`, `KB4504701` Word Automation, `KB4486736` Excel Services) survive on the *Microsoft Update Catalog* and are integrated in [`config/links-sp-server-2010.json`](../config/links-sp-server-2010.json).
2. **Pre-2018 Cumulative Updates for `SharePoint 2013`** — purged from the Download Center and superseded by the final April 2023 CUs (`KB5002379` for `SPF2013` and `KB5002381` for `SPS2013`, build `15.0.5545.1000`).
3. **Dead URLs hardcoded inside native `prerequisiteinstaller.exe` (`2010` & `2013`)** — legacy `go.microsoft.com` links for several prerequisites (such as `Windows6.1-KB976462-v2-x64.msu`, older *SQL 2008 R2 Native Client*, *ADOMD.NET*, *Chart Controls*, *Filter Pack 2.0*, and *AppFabric 1.1* links) now return `404`, causing online runs of `prerequisiteinstaller.exe` to fail without offline media (`sp-installer` fetches SHA-2-signed replacements from verified URLs in `config/links-prerequisites.json`).

---

### 1.3. Discontinued Product Editions & Companion Tools

- ***SharePoint Foundation* product line (formerly *Windows SharePoint Services 2.0 / 3.0*)** — permanently discontinued after **2013**; starting with *SharePoint Server 2016*, no Windows Server-licensed Foundation edition exists.
- **Search Server 2008 / 2010 Express** & standalone **FAST Search Server 2010 for SharePoint** — discontinued (FAST was merged into `OSearch15` in SharePoint 2013; free Search Server Express was retired).
- **Microsoft Web Platform Installer (`WebPI`) feeds (shut down `December 31, 2022`)** — retiring WebPI XML feeds broke standard **Workflow Manager 1.0** installations for SharePoint 2013 workflows (requiring migration to *SharePoint Workflow Manager*).
- **Public downloads for *Office Web Apps 2010 / 2013* & *Office Online Server (`OOS`)*** — restricted to VLSC / Visual Studio Subscriptions; furthermore, on-premises **Office Online Server reaches end of support on December 31, 2026** without an on-premises successor.
- **Windows Server AppFabric 1.1** — retired in 2017 and completely removed from **SharePoint Server Subscription Edition** in favor of an integrated Distributed Cache service.
- **SharePoint Designer 2010 / 2013** & **InfoPath 2010 / 2013** — no new versions after 2013; end of support on **July 14, 2026**.
- **Forefront Protection 2010 for SharePoint** — retired antivirus add-on (superseded in `SPS2019` `KB5002358` and `SPSSE` by native **Windows AMSI** integration with Microsoft Defender).
- **Direct public links for SQL Server 2014 SP3 Full ISO & selected GDR updates** (`KB5029185`) — removed from public Download Center endpoints (`downloadUrl: null` in [`config/links-sql.json`](../config/links-sql.json)).

---

## 2. Disabled & Removed SharePoint Technologies and Features

| Area / Technology | Retirement / Removal Milestone | Details & Modern Replacement |
|---|---|---|
| **SkyDrive Pro & `groove.exe` sync client** *(legacy SharePoint Workspace)* | Rebranded `2014`; deprecated in `SPS2019`; blocked in M365 `2021`; removed in `SPSSE` | Rebranded to *OneDrive for Business* after the BSkyB trademark ruling; the legacy `groove.exe` sync engine was replaced by the Next Generation Sync Client **`onedrive.exe`**. |
| **“Open with Explorer” (WebDAV mapped drives from browser)** | `2022` – `2023` *(IE11 retirement)* | Relied on Internet Explorer 11, ActiveX (`Stssync` / `OWSSUPP.DLL`), and `WebClient`; retired in modern Edge/Chrome in favor of `onedrive.exe` sync. |
| **Public *SharePoint Store* + *SharePoint Add-ins (`Apps`)* + *Azure ACS*** | Phased out `2023–2025`; **fully retired April 2, 2026** | Acquiring apps from the public *SharePoint Store* ended (including for on-premises SharePoint Server!), *Azure Access Control Service (ACS)* was shut down, and `.app` Add-ins stopped working in SharePoint Online. On-premises farms only support manually uploaded *App Catalog* packages; replaced by **SharePoint Framework (`SPFx`)**. |
| **Code-based *Sandboxed Solutions* (`.wsp` with managed `.NET` code)** | Deprecated `2014`; blocked in SPO `2016`; removed in `SPS2019` & `SPSSE` | Managed code execution in `SPUCWorkerProcess.exe` was eliminated after repeated RCE vulnerabilities. |
| **Access Services (`2010` & `2013`)** *(browser-hosted Access web apps)* | Retired in SPO `2018`; **removed in `SPS2019` & `SPSSE`** | Dropped completely from SharePoint Server; replaced by *Power Apps*, *Dataverse*, and modern *SharePoint Lists*. |
| **InfoPath Forms Services** | End of support **July 14, 2026** *(including `SPSSE`)* | No security updates or support after July 14, 2026; replaced by *Power Apps* and *SPFx* custom forms. |
| **SharePoint 2010 & 2013 Workflow engines** | SPO retired `11.2020` (`2010`) & `04.2026` (`2013`); SPD 2013 EOL `07.2026` | Replaced in M365 by *Power Automate*; on-premises requires *SharePoint Workflow Manager* or third-party workflow engines. |
| **Work Management Service** *(task aggregation across Exchange/Project/SP)* | **Removed in `SPS2016`** | Shipped only in SharePoint Server 2013; replaced by *Microsoft Planner / To Do*. |
| **Machine Translation Service** *(automated Word/XLIFF document translation)* | **Removed in `SPS2019` & `SPSSE`** | Ceased functioning after Microsoft retired the legacy *Bing Translator v2* cloud backend. |
| **Built-in *Excel Services*, *PerformancePoint*, *PowerPivot Silverlight* & *Silverlight Web Part*** | Built-in Excel: `SPS2016`; Silverlight EOL: `10.2021`; PerformancePoint EOL: `2026` | *Excel Services* moved out of SharePoint into external **Office Online Server**; Silverlight-based galleries stopped working in modern browsers; replaced by *Power BI Report Server*. |
| **Document Conversions Services (`DCLoadBalancer` / `DCLauncher`)** | Deprecated in `SPS2019`; gated since `11.2022` (`KB5002302`) | Hardened due to RCE vulnerabilities; requires explicit `AcknowledgedRunningOnAppServer = 1` registry opt-in since Nov 2022. |
| **Public Websites (SPO), *Tags & Notes*, and *Aggregated Newsfeed*** | Public Websites: `2015–2018`; Tags & Notes: `SPS2016/2019`; Newsfeed: read-only in `SPS2019`, removed in `SPSSE` | Legacy social microblogging and public hosting retired in favor of *Yammer / Viva Engage*. |
| **Stand-alone install mode (embedded SQL Express) & FIM *User Profile Sync* (`miiserver.exe`)** | **Removed in `SPS2016`** | Stand-alone replaced by **MinRole (`SingleServerFarm`)** on full SQL Server; FIM sync replaced by lightweight **Active Directory Import (*AD Import*)** or external *MIM*. |
| **Classic Mode Auth, *Digest Auth*, *NTLMv1*, and *TLS 1.0 / 1.1*** | `SPS2019` – `SPSSE` | Replaced by *Claims-based Auth* (Kerberos, SAML, **OIDC 1.0** with encrypted JWE tokens in `SPSSE` `26H1`) and **TLS 1.2 / TLS 1.3** (including SQL **TDS 8.0** in `SPSSE` `25H1`). |
