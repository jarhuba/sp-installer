# Configuring Network & Kerberos in Windows Server GUI for SharePoint Foundation 2013 + Dedicated Search Server

*Language: **English** | [Polski](KERBEROS-SPF2013-SEARCH-GUI.pl.md) | [Back to README](README.md)*

> [!IMPORTANT]
> This guide provides a complete, production-ready walkthrough for configuring networking, Active Directory, Windows Defender Firewall, SQL Server, IIS, and SharePoint Central Administration **exclusively through Windows Server GUI tools** for a 2-server **SharePoint Foundation 2013 (WFE + Dedicated Search)** farm running **Claims Kerberos (Negotiate)**.
>
> Every step has been validated end-to-end in an Active Directory domain across Windows Server 2012 R2 – Windows Server 2025. To automate OU creation, service accounts, AES128/256 encryption, SPNs, SQL gMSA, and optional Constrained Delegation in AD, use the bundled script [Initialize-SPF2013KerberosAD.ps1](../scripts/extra/Initialize-SPF2013KerberosAD.ps1).

---

## 1. Network Architecture & Kerberos Ticket Flow

A 2-server SharePoint Foundation 2013 farm with a dedicated Search server spans four network roles:

```mermaid
flowchart LR
    CLIENT["Windows Client (Edge / Chrome)\nLocal Intranet Zone + Kerberos SSO"]
    WFE["WFE Server (SPF2013)\nSP13-WFE.contoso.local\nWeb :80 (Claims Kerberos)\nCA :8080 (NTLM — zero SPN collision!)"]
    SRCH["Dedicated Search Server\nSP13-SRCH.contoso.local\nOSearch15 + 6/6 Search Active\nSPWebServiceInstance = Disabled"]
    DC["AD Domain Controller / KDC / DNS\nDC01.contoso.local\nOU=SP2013, AES128/256, SPNs"]
    SQL["SQL Server (2012–2025)\nSQL01.contoso.local:1433\ngMSA sql_engine$ (MSSQLSvc SPN)"]

    CLIENT -->|"1. TGS Ticket: HTTP/sp13-wfe.contoso.local\nTCP 88 (KDC)"| DC
    CLIENT -->|"2. HTTP :80 / HTTPS :443\nNegotiate (Kerberos) -> sp-apppool"| WFE
    WFE -->|"3. Search WCF Queries\nTCP 32843-32845, 16500-16519, 808"| SRCH
    SRCH -->|"4. Full Crawl\nHTTP :80 as sp-crawl (Full Read)"| WFE
    WFE -->|"5. SQL KERBEROS / TCP 1433\nSPN: MSSQLSvc/sql01.contoso.local:1433"| SQL
    SRCH -->|"6. SQL KERBEROS / TCP 1433\nSearch Databases"| SQL
```

### Core Design Rule (Zero SPN Collisions)
- User-facing content Web Applications (`SharePoint - 80`, optionally `:443`) run under **`CONTOSO\sp-apppool`** with **Claims Kerberos (`Negotiate`)** and own `HTTP/SP13-WFE` and `HTTP/sp13-wfe.contoso.local`.
- **Central Administration (`:8080`)** runs under **`CONTOSO\sp-farm`** and **intentionally remains on NTLM**. Because browsers omit the port number when requesting `HTTP/<host>` tickets by default, registering `HTTP/SP13-WFE` on both `sp-apppool` and `sp-farm` creates a **duplicate SPN**, breaking Kerberos across the farm (`KDC` rejects duplicate SPNs and forces NTLM fallback).

---

## 2. Network, DNS, Time Sync & Unique Machine SID (Windows Server GUI)

### 2.1. Network Adapters & DNS on WFE, Search, and SQL Servers
On each server, open **Server Manager → Local Server → Ethernet** (or `Win + R` → `ncpa.cpl`):
1. Right-click the network adapter → **Properties**.
2. Select **Internet Protocol Version 4 (TCP/IPv4)** → **Properties**.
3. Assign a **static IP address**, subnet mask, and default gateway.
4. Set **Preferred DNS server** **exclusively to the Active Directory Domain Controller IP** (e.g., `192.168.10.10`), and **Alternate DNS server** only to a secondary AD DC.
   - **Never add public DNS resolvers (`8.8.8.8`, `1.1.1.1`)** to domain server NICs — this causes intermittent KDC/SPN resolution failures and NTLM fallback.
5. Click **Advanced... → DNS tab**:
   - Check **Append primary and connection specific DNS suffixes** and **Register this connection's addresses in DNS**.
6. If IPv6 is unused in your environment, ensure no stale/mismatched `AAAA` DNS records exist (A/AAAA mismatches break Kerberos/WCF negotiation).

### 2.2. DNS Records on the Domain Controller (`dnsmgmt.msc`)
On the Domain Controller, open **Server Manager → Tools → DNS** (`dnsmgmt.msc`):
1. Expand **Forward Lookup Zones → `contoso.local`**.
2. Verify **Host (`A`)** records for all farm servers:
   - `SP13-WFE` → WFE IP
   - `SP13-SRCH` → Dedicated Search IP
   - `SQL01` → SQL Server IP
3. For friendly SharePoint host headers (e.g., `intranet.contoso.local`), right-click `contoso.local` → **New Host (`A` or `AAAA`)** — **always create an `A` record, NOT a `CNAME`**!
   - *Why:* Browsers and Kerberos clients frequently canonicalize `CNAME` aliases to the target `A` hostname, causing the requested `HTTP/...` ticket to mismatch the registered SPN. An `A` record paired with `HTTP/intranet` and `HTTP/intranet.contoso.local` on `sp-apppool` guarantees deterministic Kerberos.
4. Recommended: verify matching **PTR** records under **Reverse Lookup Zones**.

### 2.3. Time Synchronization (Kerberos Skew Tolerance ≤ 5 Minutes)
Kerberos rejects tickets (`KRB_AP_ERR_SKEW`) if clock skew exceeds **5 minutes**:
- Verify via **Control Panel → Date and Time** that all servers share the correct time and that hypervisor host-time sync (Hyper-V/KVM/VMware) does not fight Active Directory domain time hierarchy (`NT5DS`).

### 2.4. Cloned VMs on Windows Server 2025 (`KB5070568` — Unique Machine SID)
> [!WARNING]
> Starting with **Windows Server 2025 KB5070568**, Windows blocks Kerberos/NTLM authentication between domain-joined machines that share an identical local **Machine SID** (logged as **System → `LsaSrv` Event ID `6167`**), breaking inter-server Search and Distributed Cache communication.
>
> Before joining a cloned Search server VM to the domain, run the Sysprep GUI (`C:\Windows\System32\Sysprep\sysprep.exe`) → **Enter System Out-of-Box Experience (OOBE)** → check **Generalize** → Shutdown Options: **Reboot** → **OK**.

---

## 3. Windows Defender Firewall with Advanced Security (`wf.msc` — GUI)

Open **Server Manager → Tools → Windows Defender Firewall with Advanced Security** (`wf.msc`) on each server.

### 3.1. Required Ports for SPF2013 + Dedicated Search

| Target Server (Inbound Rule) | Protocol & Ports | Purpose | Recommended Source Scope |
|---|---|---|---|
| **DC (`DC01`)** | TCP/UDP `88`, `53`, `389`, `464`, TCP `636`, `3268`, `135`, `49152–65535`, UDP `123` | Kerberos KDC, DNS, LDAP/GC, RPC, NTP | Server & client subnets |
| **SQL (`SQL01`)** | **TCP `1433`** (+ optional UDP `1434` for named instances) | SQL Server Database Engine (Kerberos/TCP) | `SP13-WFE`, `SP13-SRCH` |
| **WFE (`SP13-WFE`)** | **TCP `80`, `443`** | SharePoint Web Applications (Users + Crawl from SRCH) | Clients + `SP13-SRCH` |
| **WFE (`SP13-WFE`)** | **TCP `8080`** | Central Administration (NTLM) | Admin workstations only |
| **WFE + Search (`SP13-WFE`, `SP13-SRCH`)** | **TCP `32843`, `32844`, `32845`** | SharePoint Web Services / STS / WCF (cross-server Search queries!) | Mutually `SP13-WFE` ↔ `SP13-SRCH` |
| **Search (`SP13-SRCH`)** *(and WFE)* | **TCP `16500–16519`** | **Search NodeRunner** (6 Search topology components) | Mutually `SP13-WFE` ↔ `SP13-SRCH` |
| **WFE + Search** | **TCP `22233–22236`** + **ICMPv4 Echo Request** | AppFabric Distributed Cache (cluster & Ping health checks) | Mutually `SP13-WFE` ↔ `SP13-SRCH` |
| **WFE + Search** | **TCP `808`** | Net.Tcp Port Sharing (Search WCF endpoints) | Mutually `SP13-WFE` ↔ `SP13-SRCH` |

### 3.2. Creating Inbound Rules in `wf.msc` (Step by Step)
1. Select **Inbound Rules** in the left pane → click **New Rule...** in the right **Actions** pane.
2. **Rule Type**: select **Port** → **Next**.
3. **Protocol and Ports**: select **TCP**, select **Specific local ports**, and enter the port list/range (e.g., `16500-16519` for Search NodeRunner or `32843, 32844, 32845` for WCF) → **Next**.
4. **Action**: select **Allow the connection** → **Next**.
5. **Profile**: keep only **Domain** checked → **Next**.
6. **Name**: give a clear name (e.g., `SharePoint-Search-NodeRunner-16500-16519`) → **Finish**.
7. *(Optional hardening)* Double-click the new rule → **Scope** tab → **Remote IP address** → restrict to farm server IPs.
8. For **ICMPv4 (Distributed Cache)**: under **Inbound Rules**, locate **File and Printer Sharing (Echo Request - ICMPv4-In)** for the *Domain* profile → right-click → **Enable Rule**. Also add an Inbound & Outbound **Program** rule allowing `%ProgramFiles%\AppFabric 1.1 for Windows Server\DistributedCacheService.exe`.

---

## 4. Active Directory Configuration in GUI (`dsa.msc`)

On the Domain Controller (or RSAT admin host), open **Server Manager → Tools → Active Directory Users and Computers** (`dsa.msc`).

### 4.1. Enable Attribute Editor & Create OUs
1. In the top menu, enable **View → Advanced Features** (required to expose the **Attribute Editor** tab!).
2. Right-click the domain root (`contoso.local`) → **New → Organizational Unit** → `ServiceAccounts`.
3. Under `ServiceAccounts`, create `SharePoint` → `SP2013` (and optionally `SQL` for SQL Server accounts).

### 4.2. Required Service Accounts for SPF2013 + Dedicated Search

| Account (`sAMAccountName`) | Role in SPF2013 Farm | SPNs | Delegation / Notes |
|---|---|---|---|
| `sp-install` | Setup & `PSConfig` account | none | Local `Administrators` on WFE & SRCH; `dbcreator` + `securityadmin` on SQL |
| `sp-farm` | Farm (`OWSTIMER`) & Central Admin (`:8080`) pool | **none** *(CA = NTLM!)* | Managed Account in SharePoint; AES128/256 |
| `sp-apppool` | Web Application Pool (`SharePoint - 80`) | **`HTTP/SP13-WFE`**, **`HTTP/sp13-wfe.contoso.local`** (+ host headers) | **Primary IIS Kerberos account**; AES128/256; optional Constrained Delegation |
| `sp-services` | Service Applications Pool (BDC, App Mgmt, Subscription Settings) | none *(unless custom WCF host)* | AES128/256; optional Constrained Delegation for external SQL/BDC |
| `sp-search` | Dedicated Search Service (`OSearch15` & `SPSearchHostController`) | none | AES128/256; local write ACL on index & `SearchTemp` directories |
| `sp-crawl` | Default Content Access Account (Crawler) | none | `AccountNotDelegated = True`; **Full Read** on Web App (NEVER Farm Admin!) |
| `sql_engine$` *(or `sql-engine`)* | SQL Server Database Engine (`MSSQLSERVER`) on `SQL01` | **`MSSQLSvc/SQL01:1433`**, **`MSSQLSvc/sql01.contoso.local:1433`** | **gMSA** recommended (or standard domain user with AES128/256) |

### 4.3. Creating Accounts & Enabling AES128/AES256 Encryption in GUI
For each of the 6 SharePoint accounts inside `OU=SP2013,OU=SharePoint,OU=ServiceAccounts`:
1. Right-click `SP2013` → **New → User**.
2. Enter the account name (e.g., `sp-apppool`) and logon name (`sp-apppool@contoso.local`) → **Next**.
3. Set a strong password, **uncheck** *User must change password at next logon*, and **check**:
   - **User cannot change password**
   - **Password never expires**
4. Open the created account's **Properties → Account tab** → scroll **Account options** and check:
   - **This account supports Kerberos AES 128 bit encryption**
   - **This account supports Kerberos AES 256 bit encryption**
   - *(For `sp-crawl`, also check: **Account is sensitive and cannot be delegated**).*

### 4.4. Registering SPNs in GUI (*Attribute Editor*)
1. Open **Properties** of **`sp-apppool` → Attribute Editor tab**.
2. Locate **`servicePrincipalName`** → click **Edit**.
3. Add each entry via **Add**:
   - `HTTP/SP13-WFE`
   - `HTTP/sp13-wfe.contoso.local`
   - *(Optional host headers)* `HTTP/intranet` and `HTTP/intranet.contoso.local`
4. Click **OK → Apply**.
5. Repeat on the SQL Server Engine account (`sql-engine` or gMSA `sql_engine$` under `Managed Service Accounts` / `OU=SQL`) → **Attribute Editor → `servicePrincipalName`**:
   - `MSSQLSvc/SQL01:1433`
   - `MSSQLSvc/sql01.contoso.local:1433`
   - *(For the default instance, also without port)* `MSSQLSvc/SQL01` and `MSSQLSvc/sql01.contoso.local`
6. Click **OK → Apply**.

> [!TIP]
> Group Managed Service Accounts (`sql_engine$`) cannot be created via `dsa.msc` — create them cleanly with [Initialize-SPF2013KerberosAD.ps1](../scripts/extra/Initialize-SPF2013KerberosAD.ps1) `-UseSqlGmsa` (or [New-SqlGmsaAccount.ps1](../scripts/extra/New-SqlGmsaAccount.ps1)).

### 4.5. Kerberos Constrained Delegation in GUI (*Delegation* Tab) — When Needed
- **Standard SPF2013 + Search + SQL**: once SPNs exist on `sp-apppool` and the SQL account, **Kerberos works without delegation** (clients authenticate via Kerberos to `sp-apppool`; SharePoint authenticates to SQL as `sp-apppool`/`sp-farm`/`sp-search` via Kerberos).
- **Multi-hop (*double-hop*) scenarios (e.g., BDC querying external SQL as the end user)**:
  1. After saving SPNs in Step 4.4, the **Delegation** tab appears in **`sp-apppool`** (or **`sp-services`**) Properties.
  2. Select **Trust this user for delegation to specified services only** — **never enable Unconstrained Delegation (*any service*) in production!**
  3. Select **Use Kerberos only** (or *Use any authentication protocol* if Protocol Transition / S4U2Self is required).
  4. Click **Add... → Users or Computers...** → select the SQL service account (`sql_engine$` / `sql-engine`) → select only **`MSSQLSvc`** → **OK → Apply**.

---

## 5. SQL Server Configuration (GUI: Configuration Manager + SSMS)

### 5.1. SQL Server Configuration Manager (`SQLServerManager*.msc`)
1. Expand **SQL Server Network Configuration → Protocols for `MSSQLSERVER`**.
2. Confirm **TCP/IP** is **Enabled**.
3. Double-click **TCP/IP → IP Addresses tab** → scroll to **IPAll**:
   - **TCP Dynamic Ports**: clear (leave blank!).
   - **TCP Port**: set to **`1433`**.
4. Under **SQL Server Services**, verify **SQL Server (`MSSQLSERVER`)** runs under the SPN-bearing account (`CONTOSO\sql_engine$` or `CONTOSO\sql-engine`), then right-click → **Restart**.

### 5.2. SQL Server Management Studio (SSMS)
1. Connect to `SQL01.contoso.local`.
2. **Security → Logins** → right-click → **New Login**:
   - Add `CONTOSO\sp-install` (Windows Authentication) → **Server Roles** → check **`dbcreator`** and **`securityadmin`**.
3. Right-click the root SQL Server instance → **Properties → Advanced**:
   - Set **Max Degree of Parallelism (`MAXDOP`)** = **`1`** (Microsoft requirement for SharePoint).
4. *(SQL Server 2016–2025 with SPF2013)* **Databases → System Databases → `model` → Properties → Options → Compatibility level** = **`SQL Server 2014 (120)`**.
5. Open **New Query** from a remote host (e.g., WFE connected to `SQL01.contoso.local`) and verify live SQL Kerberos:
   ```sql
   SELECT auth_scheme, net_transport, client_net_address
   FROM sys.dm_exec_connections
   WHERE session_id = @@SPID;
   ```
   Expected result: **`auth_scheme = KERBEROS`**, **`net_transport = TCP`**.

---

## 6. IIS Manager & Loopback Configuration on WFE (GUI)

### 6.1. IIS Manager (`inetmgr`) — `Negotiate` & `useAppPoolCredentials`
On the **WFE server (`SP13-WFE`)**, open **Server Manager → Tools → Internet Information Services (IIS) Manager** (`inetmgr`):

1. Expand the server node → **Sites → `SharePoint - 80`** *(do NOT modify Central Administration :8080!)*.
2. Double-click **Authentication** in the IIS section:
   - **Anonymous Authentication** → *Disabled*
   - **ASP.NET Impersonation** → *Enabled*
   - **Windows Authentication** → *Enabled*
3. Select **Windows Authentication** → in the right **Actions** pane:
   - Click **Providers...**: verify **`Negotiate`** is **at the top of the list** (above `NTLM`) → **OK**.
   - Click **Advanced Settings...**: set **Extended Protection** = **`Off`** and keep **Enable Kernel-mode authentication** checked (`True`) → **OK**.
4. **CRITICAL STEP — `useAppPoolCredentials = True`** *(without this, Kernel-mode tries to decrypt the Kerberos ticket using the machine account instead of `sp-apppool`, causing a 401 prompt loop!)*:
   - Re-select the **`SharePoint - 80`** site node.
   - Under **Management**, double-click **Configuration Editor**.
   - In **Section**, select: `system.webServer/security/authentication/windowsAuthentication`
   - Change **`useAppPoolCredentials`** from `False` to **`True`**.
   - Click **Apply** in the right **Actions** pane.
5. Recycle the `SharePoint - 80` application pool (**Application Pools → `SharePoint - 80` → Recycle...**).

### 6.2. Loopback Check Configuration (Local Crawling & Server-Side Access)
Open **Registry Editor** (`Win + R` → `regedit`):
1. Navigate to `HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Lsa\MSV1_0`.
2. *(Recommended for production)* Create a **Multi-String Value (`REG_MULTI_SZ`)** named **`BackConnectionHostNames`** with one hostname per line:
   ```text
   sp13-wfe
   sp13-wfe.contoso.local
   intranet.contoso.local
   ```
   *(In isolated labs, `DWORD` `DisableLoopbackCheck = 1` under `...\Control\Lsa` is an alternative, though `BackConnectionHostNames` is preferred in production).*
3. Restart IIS or reboot the WFE server.

---

## 7. SharePoint Foundation 2013 Central Administration & Dedicated Search (GUI)

Open **SharePoint Central Administration** (`http://sp13-wfe:8080/`) as the setup/farm administrator.

### 7.1. Enable Claims Kerberos on `SharePoint - 80`
1. Go to **Application Management → Manage web applications**.
2. Select **`SharePoint - 80`** (leave Central Administration untouched!).
3. Click **Authentication Providers** on the ribbon → click **Default**.
4. Under **Claims Authentication Types**:
   - Check **Enable Windows Authentication** and **Integrated Windows authentication**.
   - Select **`Negotiate (Kerberos)`** from the dropdown.
5. Click **Save**.
6. Verify **Central Administration** remains set to **`NTLM`**.

### 7.2. Alternate Access Mappings (AAM) for FQDN
1. Go to **System Settings → Configure alternate access mappings**.
2. Select **Alternate Access Mapping Collection → `SharePoint - 80`**.
3. Click **Add Internal URLs**:
   - **URL protocol, host and port**: `http://sp13-wfe.contoso.local` *(or `https://...` with TLS)*
   - **Zone**: **`Default`** *(important: do NOT put the FQDN in an unextended Intranet zone — in Claims Kerberos that maps to a null IIS zone and returns 401!)*
4. Click **Save**.

### 7.3. Dedicated Search Server (`SP13-SRCH`) — Role Isolation, User Policy & Crawl
1. **Isolate the Search server from WFE traffic**:
   - Go to **System Settings → Manage services on server** → switch Server to **`SP13-SRCH`**.
   - Click **Stop** next to **Microsoft SharePoint Foundation Web Application**.
   - Verify these services are **Started** on **`SP13-SRCH`**:
     - **SharePoint Server Search** (`OSearch15`)
     - **Search Host Controller Service** (`SPSearchHostController`)
     - **Search Query and Site Settings Service**
2. **Grant `Full Read` to the Crawl Account (`CONTOSO\sp-crawl`)**:
   - **Application Management → Manage web applications** → select **`SharePoint - 80`** → click **User Policy** → **Add Users** → **(All zones)** → **Next**.
   - Enter **`CONTOSO\sp-crawl`**, check **Full Read** → **Finish → OK**.
3. **Verify Search Service Application & Run Full Crawl**:
   - **Application Management → Manage service applications → Search Service Application**:
     - Confirm all **6 Search topology components** show green **Active** exclusively on **`SP13-SRCH`**.
     - Under **Search Administration**, verify **Default content access account** = `CONTOSO\sp-crawl`.
     - Under **Content Sources → Local SharePoint sites**, confirm **Start Addresses** contains `http://sp13-wfe/` (or `http://sp13-wfe.contoso.local/`), trigger **Start Full Crawl**, and verify **Idle** with **0 errors** in **Crawl Log**.

---

## 8. Windows Client Configuration (Edge / Chrome / GPO — GUI)

### 8.1. Local Intranet Zone (`inetcpl.cpl`)
1. Open **Internet Options** (`Win + R` → `inetcpl.cpl`) → **Security tab → Local intranet → Sites → Advanced**.
2. Add `http://*.contoso.local` (or `https://*.contoso.local`) and `http://sp13-wfe` → **Close → OK**.
3. Click **Custom level...** → scroll to **User Authentication → Logon** → select **Automatic logon only in Intranet zone** → **OK**.

### 8.2. Group Policy for Microsoft Edge / Google Chrome (`gpmc.msc` / `gpedit.msc`)
Under `Computer Configuration → Policies → Administrative Templates → Microsoft Edge → HTTP authentication`:
- **Authentication server allowlist (`AuthServerAllowlist`)**: `*.contoso.local,sp13-wfe`
- **Negotiate authentication delegate allowlist (`AuthNegotiateDelegateAllowlist`)**: `*.contoso.local,sp13-wfe`

---

## 9. Verification & Troubleshooting

### 9.1. Quick Verification Checklist
1. **Zero duplicate SPNs** (on DC or WFE):
   ```cmd
   setspn -X
   ```
   Expected: `found 0 group of duplicate SPNs`.
2. **Client Kerberos ticket** (on Windows client after opening `http://sp13-wfe.contoso.local/` in Edge):
   ```cmd
   klist
   ```
   Confirm `Server: HTTP/sp13-wfe.contoso.local @ CONTOSO.LOCAL` with `AES-256-CTS-HMAC-SHA1-96`.
3. **Event Viewer (`eventvwr.msc`) on WFE**:
   - **Windows Logs → Security**: Event ID **`4624`** (Logon Type `3`, Authentication Package: **`Kerberos`**).
   - **Windows Logs → System**: **`0`** occurrences of **`LsaSrv` Event ID `6167`**.
4. **End-to-End Cross-Server Search**:
   - Upload a test document as a standard Edit user, run Full Crawl on `SP13-SRCH`, and query `/_layouts/15/osssearchresults.aspx?k=...` from the Windows client over Kerberos SSO.

### 9.2. Common Kerberos Issues

| Symptom | Most Likely Cause | GUI Fix |
|---|---|---|
| 3× password prompt → **HTTP 401** | `useAppPoolCredentials = False` in IIS or duplicate SPN | IIS `inetmgr` → *Configuration Editor* → `windowsAuthentication/useAppPoolCredentials = True`; remove duplicate SPN (`setspn -X`) |
| Site opens, but `klist` shows no `HTTP/...` ticket (NTLM fallback) | `CNAME` instead of `A` DNS record, missing FQDN SPN, or host outside Intranet zone | Switch `CNAME` → `A`, add `HTTP/<fqdn>` to `sp-apppool`, add `*.domain` to Intranet / `AuthServerAllowlist` |
| Works on `http://sp13-wfe`, returns **401** on FQDN | Missing AAM FQDN entry in **Default** zone (or placed in unextended Intranet zone) | Central Admin → AAM → *Add Internal URL* in **Default** zone |
| Central Admin `:8080` breaks after enabling Kerberos | `HTTP/<WFE>` added to `sp-farm` or CA switched to Kerberos | Remove SPN from `sp-farm`, keep CA on **NTLM**, keep `HTTP/<WFE>` exclusively on `sp-apppool` |
| Search Crawl fails with 401 / access denied | Missing `Full Read` for `sp-crawl`, Loopback Check, or blocked `16500-16519` / `32843` | Add `sp-crawl` (`Full Read`) in *User Policy*, set `BackConnectionHostNames`, open ports in `wf.msc` |
| `LsaSrv` Event ID `6167` on Windows Server 2025 | Cloned Search VM skipped `sysprep /generalize` (duplicate Machine SID) | Run `sysprep /generalize` before joining the domain and farm |
