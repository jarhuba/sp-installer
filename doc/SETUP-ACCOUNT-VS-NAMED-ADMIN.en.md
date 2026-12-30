# Why SharePoint Requires a Dedicated Setup Account (`sp-install`) Instead of a Named Admin Account

*Language: **English** | [Polski](SETUP-ACCOUNT-VS-NAMED-ADMIN.pl.md) | [Kerberos GUI Guide](KERBEROS-SPF2013-SEARCH-GUI.en.md) | [Back to README](README.md)*

> [!IMPORTANT]
> This guide explains why, across all on-premises **Microsoft SharePoint (`2010` – `Subscription Edition`, including Foundation `2010`/`2013`)** releases, installation, farm configuration (`PSConfig`), Cumulative Updates (CUs), and joining additional servers should be performed using **a single dedicated technical account (`sp-install`, the *Setup User Account*)** rather than a personal named administrator account (such as `a-john.smith@contoso.local`) belonging to a domain group like `SP-Admins`.
>
> Named admin accounts remain the right tool for **day-to-day administration** in Central Administration and PowerShell, preserving clear individual accountability in audit logs.

---

## 1. Quick Answer: The Typical Scenario and Trap

Assume the following Active Directory layout:
- a domain security group **`CONTOSO\SP-Admins`** containing two named privileged accounts: **`a-john.smith`** and **`a-jane.doe`**,
- `CONTOSO\SP-Admins` is a member of the local **`Administrators`** group on the SharePoint server (and has even been granted the **`dbcreator`** and **`securityadmin`** server roles in SQL Server).

| Operation | Account Used | Works via `SP-Admins` Alone? | Explanation |
|---|---|---|---|
| Installing prerequisites and binaries (`setup.exe`) | `a-john.smith` | **Yes** | Membership in local `Administrators` (with UAC elevation) is sufficient. |
| Initial farm configuration (`PSConfig` / `New-SPConfigurationDatabase`) | `a-john.smith` | **Yes** *(with SQL roles)* | Also requires `dbcreator` + `securityadmin` on SQL Server; **however, it stamps `a-john.smith` as the owner of the databases and setup permissions**. |
| Later farm reconfiguration or CU upgrade (`PSConfig`) | `a-jane.doe` | **Not automatically** | Missing `db_owner` on existing SharePoint databases, as well as `SharePoint_Shell_Access` and `WSS_ADMIN_WPG`. |
| Day-to-day Central Administration work | `a-jane.doe` | **Yes** | `CONTOSO\SP-Admins` can be added directly to `Farm Administrators`. |
| SharePoint Management Shell (PowerShell) | `a-jane.doe` | **Not automatically** | `Add-SPShellAdmin` **does not support AD security groups** — each user must be added individually. |

---

## 2. Five Reasons Not to Install SharePoint with a Named Account

### 2.1. SQL Server Database Ownership (`dbcreator` ≠ `db_owner` on Someone Else's Databases)
The **`dbcreator`** server role allows creating new databases, but SQL Server assigns ownership (`owner` / `dbo`) of each newly created database to the **specific user who created it** (`CONTOSO\a-john.smith`) — **not** to the `CONTOSO\SP-Admins` group through which the role was inherited.

When `a-jane.doe` later runs `PSConfig` (for example after installing a CU or reconfiguring the farm), the wizard must modify schemas and records inside `SharePoint_Config`, `SharePoint_AdminContent_*`, service databases, and content databases. Without explicit **`db_owner`** membership on those databases, the operation fails with access-denied errors.

### 2.2. `Add-SPShellAdmin` Does Not Support Active Directory Groups
Running SharePoint PowerShell administrative cmdlets (and several `PSConfig`/upgrade operations) requires:
- the **`SharePoint_Shell_Access`** database role on `SharePoint_Config` (and target content databases),
- membership in the local **`WSS_ADMIN_WPG`** group on farm servers.

The built-in `Add-SPShellAdmin` cmdlet **rejects Active Directory security groups** — passing `CONTOSO\SP-Admins` raises an error. Access must be granted **individually to each administrator** (and repeated for newly created content databases).

### 2.3. Permissions Assigned to the Specific Account That Runs `PSConfig`
During farm creation, SharePoint automatically grants required system permissions, `WSS_ADMIN_WPG` membership, and `SharePoint_Shell_Access` to the exact account running the wizard (and to the farm account `sp-farm`). Other members of `CONTOSO\SP-Admins` do **not** inherit those assignments automatically.

*(In Central Administration, a freshly created farm initially includes the local `BUILTIN\Administrators` group inside `Farm Administrators`, which provides indirect access to local admins; however, standard hardening removes `BUILTIN\Administrators` in favor of explicitly adding `CONTOSO\SP-Admins`.)*

### 2.4. Staff Turnover (Offboarding) and Orphaned SIDs
If `a-john.smith` changes roles or leaves the organization and security disables or deletes the account in AD:
- the login/SID remains recorded as the owner (`sys.databases.owner_sid`) of core SharePoint databases in SQL Server,
- the account may still appear as the initial *Site Collection Administrator*, in `SPShellAdmin` assignments, in local ACLs, and in installer history,
- during urgent security patching, reconfiguration, or adding a new server, the team must first manually reconstruct the full permission set on another account and reassign database ownership.

### 2.5. Least Privilege and Farm Isolation
Combining SQL Server's `securityadmin` + `dbcreator` server roles with `db_owner` across all farm databases is a very high level of privilege (`securityadmin` is sensitive from a SQL privilege-escalation perspective).
- Keeping these privileges on **one tightly controlled `sp-install` account** shrinks the attack surface compared to granting them to every named admin account on the team.
- In environments with multiple independent farms (e.g., **PROD** vs **TEST**, or **SP 2013** vs **SP 2019**), each separate farm should have its **own** setup account (such as `sp-prod-install` and `sp-test-install`) so privileges and database ownership never cross environment boundaries.

---

## 3. Audit & Accountability: Reconciling `sp-install` with No-Shared-Accounts Policies

Security teams often object: *"Our policy forbids shared accounts — logs must show who made every change."* The fix is **not** installing SharePoint with a personal account, but **separating duties** across three layers:

```mermaid
flowchart LR
    ADMIN["Named Admin Accounts\na-john.smith, a-jane.doe\n(SP-Admins group)"]
    PAM["Password Vault / PAM\n(maintenance window, Change Request)"]
    INSTALL["Setup User Account\nsp-install\n1 per independent farm"]
    FARM["Farm Account\nsp-farm\n(SPTimerV4 / OWSTIMER + CA)"]
    SP["SharePoint Farm\nsetup.exe / LP / CU / PSConfig"]
    CA["Central Administration\n& PowerShell (daily work)"]

    ADMIN -->|"Check-out / JIT access"| PAM
    PAM -->|"Sign in during changes"| INSTALL
    INSTALL -->|"Install, CU, PSConfig,\njoin servers"| SP
    ADMIN -->|"Farm Administrators +\nAdd-SPShellAdmin per user"| CA
    FARM -->|"Background services & CA pool\n(no interactive sign-in)"| SP
```

To keep `sp-install` compliant with audit frameworks (such as ISO 27001, NIS2, or SOC 2):
1. **Store the password in a PAM system** (or audited password vault) with logged check-out, Change Request linkage, and password rotation after the maintenance window ends.
2. **Use `sp-install` strictly during deployment and maintenance** — outside maintenance windows, you can also disable the account or temporarily revoke its SQL `dbcreator` and `securityadmin` roles.
3. **Restrict sign-in scope** (AD *Log On To* attribute or GPO) strictly to SharePoint servers belonging to that farm — block sign-ins on workstations and domain controllers.
4. **Never use `sp-install` for day-to-day administration** — perform routine Central Administration and PowerShell tasks with named accounts (`a-john.smith`, `a-jane.doe`) so logs identify the exact person.
5. **Do not confuse `sp-install` with `sp-farm`, and do not register it as a SharePoint *Managed Account*** — no background service runs under `sp-install` (it also needs no Kerberos SPN).

> [!NOTE]
> **Why can't `sp-install` be a gMSA account?**
> *Group Managed Service Accounts* (gMSA) are ideal for the SQL Server Database Engine (SQL Server 2014+), but they **do not support interactive logon**, which is required to run SharePoint setup, `PSConfig`, and session-based configuration. In addition, SharePoint `2010`–`2013` does not support gMSA for its own service accounts at all. Therefore, `sp-install` must be a standard AD user account.

---

## 4. Permission Matrix and Recommended Setup

| Attribute / Permission | `sp-install` *(Setup)* | `sp-farm` *(Farm)* | `SP-Admins` *(AD Group)* | `a-john.smith` *(Named)* |
|---|---|---|---|---|
| **Primary Purpose** | `setup.exe`, LPs, CUs, `PSConfig`, joining servers | `SPTimerV4` (`OWSTIMER`) + Central Admin app pool | Managing admin group membership | Daily work in CA and PowerShell |
| **Interactive Logon (RDP)** | Maintenance windows only | **No** | Indirect (via member accounts) | Yes |
| **Local `Administrators` (SP)** | **Yes** | **No** *(except brief legacy UPS setups)* | Yes *(for admin convenience)* | Via `SP-Admins` |
| **Local `WSS_ADMIN_WPG`** | Yes *(managed by SP)* | Yes *(managed by SP)* | No | Added via `Add-SPShellAdmin` |
| **`Farm Administrators` (CA)** | Yes | Yes | **Yes** *(add manually in CA)* | Via `SP-Admins` |
| **`SharePoint_Shell_Access`** | Yes | Yes | **Not supported** | **Yes — per user** |
| **SQL Server Roles** | `dbcreator` + `securityadmin` (+ `db_owner` on created DBs) | `db_owner` on farm DBs *(managed by SP; not `sysadmin`)* | Not required for daily work | Not required for daily work |
| **Kerberos SPN** | None | None *(CA stays on NTLM)* | None | None |
| **Password Managed By** | Team / PAM *(never expires, user cannot change)* | SharePoint *Managed Account* | N/A *(group)* | Standard AD password policy |

### 4.1. Granting Day-to-Day Access to Named Administrators
1. **Central Administration:** go to *Security → Manage the farm administrators group → New* and add **`CONTOSO\SP-Admins`**. *(After verifying access, remove `BUILTIN\Administrators` if required by your hardening policy.)*
2. **SharePoint Management Shell (PowerShell):** open the shell as `CONTOSO\sp-install` and add each administrator **individually**:
   ```powershell
   Add-SPShellAdmin -UserName "CONTOSO\a-john.smith"

   # Also grant access to existing content databases:
   Get-SPContentDatabase | ForEach-Object {
       Add-SPShellAdmin -UserName "CONTOSO\a-john.smith" -Database $_
   }
   ```

### 4.2. What Would Be Needed to Run `PSConfig` Under a Second Named Account (Not Recommended)
If an emergency requires running `PSConfig` or a CU under a different named account than the one that built the farm, that account must have **all** of the following simultaneously:
1. Membership in the local `Administrators` group on the SharePoint server.
2. Membership in the local `WSS_ADMIN_WPG` group on the SharePoint server.
3. Membership in `Farm Administrators` in Central Administration.
4. Individual `Add-SPShellAdmin` assignment (on the configuration database and target content databases).
5. On SQL Server: the **`dbcreator`** and **`securityadmin`** server roles plus **`db_owner`** on `SharePoint_Config`, `SharePoint_AdminContent_*`, and **every** service and content database being upgraded.

### 4.3. If a Farm Was Already Installed with a Named Account
Check the current owners of SharePoint databases in SQL Server Management Studio (SSMS):

```sql
SELECT d.name AS DatabaseName, SUSER_SNAME(d.owner_sid) AS OwnerLogin
FROM sys.databases AS d
WHERE d.name LIKE 'SharePoint%' OR d.name LIKE 'WSS_%'
ORDER BY d.name;
```

To transition safely to a dedicated `CONTOSO\sp-install` account (before disabling or deleting the old named account), during a maintenance window **after taking a full database backup**:
1. Create `CONTOSO\sp-install` and add it to local `Administrators` on all farm servers.
2. Using the existing setup account, run `Add-SPShellAdmin -UserName "CONTOSO\sp-install"` (for `SharePoint_Config` and content databases).
3. On SQL Server, create the `CONTOSO\sp-install` login and grant it `dbcreator`, `securityadmin`, and `db_owner` on all SharePoint databases.
4. Transfer ownership of databases owned by the departing named account to `CONTOSO\sp-install` (example for the configuration database):
   ```sql
   ALTER AUTHORIZATION ON DATABASE::[SharePoint_Config] TO [CONTOSO\sp-install];
   ```
5. Confirm the old account is not the sole *Site Collection Administrator* on any site collection before disabling or removing it.

---

## 5. Related Documentation and Tools in `sp-installer`

- [KERBEROS-SPF2013-SEARCH-GUI.en.md](KERBEROS-SPF2013-SEARCH-GUI.en.md) — full GUI guide for configuring the 6 service accounts (`sp-install`, `sp-farm`, `sp-apppool`, `sp-services`, `sp-search`, `sp-crawl`), SQL gMSA, DNS, Windows Firewall, and Kerberos.
- [Initialize-SPF2013KerberosAD.ps1](../scripts/extra/Initialize-SPF2013KerberosAD.ps1) — script that automatically provisions OUs and dedicated SharePoint service accounts in Active Directory (including `sp-install`).
- [Show-SPConfigWizard.ps1](../scripts/Show-SPConfigWizard.ps1) & [SPInstaller.Accounts.ps1](../scripts/modules/SPInstaller.Accounts.ps1) — integrated SharePoint Configuration Wizard and Active Directory account, SQL gMSA, and SPN provisioning engine bundled with `sp-installer`.
