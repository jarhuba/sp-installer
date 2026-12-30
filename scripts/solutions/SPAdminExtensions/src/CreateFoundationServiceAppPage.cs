using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Web.UI.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace SPAdminExtensions
{
    public class CreateFoundationServiceAppPage : LayoutsPageBase
    {
        protected Literal litPageTitle;
        protected Literal litPageHeading;
        protected Literal litPageDesc;
        protected Panel pnlMessage;
        protected Literal litMessage;
        protected Literal litStatusTable;

        protected RadioButtonList rblServiceType;
        protected TextBox txtServiceName;
        protected TextBox txtSqlServer;
        protected TextBox txtDbName;

        protected Panel pnlAppPool;
        protected DropDownList ddlAppPool;
        protected Panel pnlNewPool;
        protected TextBox txtNewPoolName;
        protected DropDownList ddlManagedAccount;

        protected Panel pnlSearchOpts;
        protected System.Web.UI.HtmlControls.HtmlGenericControl divSearchWarn;
        protected CheckBox chkSearchInitTopology;
        protected CheckBox chkSearchSchedule;
        protected Literal litSearchWarning;

        protected Panel pnlSubscriptionOpts;
        protected CheckBox chkConfigAppDomain;
        protected TextBox txtAppDomain;
        protected TextBox txtAppPrefix;

        protected Button btnCreateService;
        protected Button btnBack;

        protected override bool RequireSiteAdministrator { get { return false; } }

        protected string R(string key) { return SPAdminExtensionsHelper.Res(key); }

        protected override void OnInit(EventArgs e)
        {
            base.OnInit(e);
            SPAdminExtensionsHelper.EnsureFarmAdministrator();
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            SPAdminExtensionsHelper.EnsureFarmAdministrator();

            ApplyLocalizedControls();
            RenderExistingServicesTable();

            if (!IsPostBack)
            {
                txtSqlServer.Text = SPAdminExtensionsHelper.DetectDefaultSqlServer();
                txtAppDomain.Text = SPAdminExtensionsHelper.DetectDefaultAppDomain();
                txtAppPrefix.Text = "app";

                PopulateAppPoolsAndManagedAccounts();

                string qsSvc = (Request.QueryString["svc"] ?? "").Trim().ToLowerInvariant();
                if (qsSvc == "state" || qsSvc == "usage" || qsSvc == "subscription" || qsSvc == "search")
                {
                    ListItem found = rblServiceType.Items.FindByValue(qsSvc);
                    if (found != null) rblServiceType.SelectedValue = qsSvc;
                }

                ApplyServiceTypeDefaults();
                ShowQueryBannerIfPresent();
            }
        }

        private void ApplyLocalizedControls()
        {
            if (litPageTitle != null) litPageTitle.Text = R("SvcPageTitle");
            if (litPageHeading != null) litPageHeading.Text = R("SvcPageTitle");
            if (litPageDesc != null) litPageDesc.Text = R("SvcPageDesc");
            if (btnCreateService != null) btnCreateService.Text = SPAdminExtensionsHelper.ResRaw("SvcBtnCreate");
            if (btnBack != null) btnBack.Text = SPAdminExtensionsHelper.ResRaw("SvcBtnBack");

            if (rblServiceType != null && rblServiceType.Items.Count >= 4)
            {
                rblServiceType.Items[0].Text = SPAdminExtensionsHelper.ResRaw("SvcOptSearch");
                rblServiceType.Items[1].Text = SPAdminExtensionsHelper.ResRaw("SvcOptState");
                rblServiceType.Items[2].Text = SPAdminExtensionsHelper.ResRaw("SvcOptUsage");
                rblServiceType.Items[3].Text = SPAdminExtensionsHelper.ResRaw("SvcOptSubscription");
            }
            if (chkSearchInitTopology != null) chkSearchInitTopology.Text = " " + SPAdminExtensionsHelper.ResRaw("SvcChkInitTopology");
            if (chkSearchSchedule != null) chkSearchSchedule.Text = " " + SPAdminExtensionsHelper.ResRaw("SvcChkCrawlSchedule");
            if (chkConfigAppDomain != null) chkConfigAppDomain.Text = " " + SPAdminExtensionsHelper.ResRaw("SvcChkAppDomain");
        }

        private void ShowQueryBannerIfPresent()
        {
            if (string.Equals(Request.QueryString["ok"], "1", StringComparison.OrdinalIgnoreCase))
            {
                string msg = Request.QueryString["msg"] ?? SPAdminExtensionsHelper.ResRaw("SvcCreatedDefault");
                ShowBanner("<strong>" + R("LblSuccessPrefix") + "</strong>" +
                    SPAdminExtensionsHelper.HtmlEncode(msg), true);
            }
            else if (!string.IsNullOrEmpty(Request.QueryString["err"]))
            {
                ShowBanner("<strong>" + R("LblErrorPrefix") + "</strong>" +
                    SPAdminExtensionsHelper.HtmlEncode(Request.QueryString["err"]), false);
            }
        }

        private void ShowBanner(string htmlMsg, bool isOk)
        {
            pnlMessage.Visible = true;
            pnlMessage.CssClass = isOk ? "spext-banner spext-ok" : "spext-banner spext-err";
            litMessage.Text = htmlMsg;
        }

        private void RenderExistingServicesTable()
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("<table class='spext-tbl'><thead><tr>");
            sb.Append("<th>").Append(R("SvcColService")).Append("</th>");
            sb.Append("<th>").Append(R("SvcColInstance")).Append("</th>");
            sb.Append("<th>").Append(R("SvcColAppStatus")).Append("</th>");
            sb.Append("<th>").Append(R("SvcColProxyStatus")).Append("</th>");
            sb.Append("</tr></thead><tbody>");

            var defs = new[]
            {
                new { Key = "search",       Label = SPAdminExtensionsHelper.ResRaw("SvcSearchLabel"),       AppMatch = "SearchServiceApplication",            PrxMatch = "SearchServiceApplicationProxy" },
                new { Key = "state",        Label = SPAdminExtensionsHelper.ResRaw("SvcStateLabel"),        AppMatch = "StateServiceApplication",             PrxMatch = "StateServiceApplicationProxy" },
                new { Key = "usage",        Label = SPAdminExtensionsHelper.ResRaw("SvcUsageLabel"),        AppMatch = "SPUsageApplication",                  PrxMatch = "SPUsageApplicationProxy" },
                new { Key = "subscription", Label = SPAdminExtensionsHelper.ResRaw("SvcSubscriptionLabel"), AppMatch = "SPSubscriptionSettingsServiceApplication", PrxMatch = "SPSubscriptionSettingsServiceApplicationProxy" }
            };

            List<SPServiceApplication> allApps = new List<SPServiceApplication>();
            List<SPServiceApplicationProxy> allProxies = new List<SPServiceApplicationProxy>();

            try
            {
                SPFarm farm = SPFarm.Local;
                if (farm != null)
                {
                    foreach (SPService svc in farm.Services)
                    {
                        foreach (SPServiceApplication app in svc.Applications)
                        {
                            allApps.Add(app);
                        }
                    }
                    foreach (SPServiceProxy sp in farm.ServiceProxies)
                    {
                        foreach (SPServiceApplicationProxy prx in sp.ApplicationProxies)
                        {
                            allProxies.Add(prx);
                        }
                    }
                }
            }
            catch { }

            string notProv = SPAdminExtensionsHelper.ResRaw("SvcNotProvisioned");
            bool searchExists = false;
            foreach (var d in defs)
            {
                SPServiceApplication matchedApp = null;
                foreach (SPServiceApplication a in allApps)
                {
                    if (a.GetType().Name.Equals(d.AppMatch, StringComparison.OrdinalIgnoreCase))
                    {
                        matchedApp = a;
                        break;
                    }
                }
                SPServiceApplicationProxy matchedPrx = null;
                foreach (SPServiceApplicationProxy p in allProxies)
                {
                    if (p.GetType().Name.Equals(d.PrxMatch, StringComparison.OrdinalIgnoreCase))
                    {
                        matchedPrx = p;
                        break;
                    }
                }
                if (d.Key == "search" && matchedApp != null) searchExists = true;

                string appName = matchedApp != null ? matchedApp.DisplayName : notProv;
                string appStatus = matchedApp != null ? matchedApp.Status.ToString() : "-";
                string prxStatus = matchedPrx != null ? matchedPrx.Status.ToString() : "-";
                string appCss = (matchedApp != null && matchedApp.Status == SPObjectStatus.Online) ? "spext-badge-ok" : "spext-badge-muted";
                string prxCss = (matchedPrx != null && matchedPrx.Status == SPObjectStatus.Online) ? "spext-badge-ok" :
                                (matchedPrx != null ? "spext-badge-warn" : "spext-badge-muted");

                sb.Append("<tr>");
                sb.Append("<td><strong>").Append(SPAdminExtensionsHelper.HtmlEncode(d.Label)).Append("</strong></td>");
                sb.Append("<td>").Append(SPAdminExtensionsHelper.HtmlEncode(appName)).Append("</td>");
                sb.Append("<td><span class='").Append(appCss).Append("'>").Append(SPAdminExtensionsHelper.HtmlEncode(appStatus)).Append("</span></td>");
                sb.Append("<td><span class='").Append(prxCss).Append("'>").Append(SPAdminExtensionsHelper.HtmlEncode(prxStatus)).Append("</span></td>");
                sb.Append("</tr>");
            }
            sb.Append("</tbody></table>");
            litStatusTable.Text = sb.ToString();

            if (divSearchWarn != null)
            {
                divSearchWarn.Visible = searchExists;
            }
            if (litSearchWarning != null)
            {
                litSearchWarning.Visible = searchExists;
                litSearchWarning.Text = R("SvcSearchExistsWarn");
            }
        }

        private void PopulateAppPoolsAndManagedAccounts()
        {
            ddlAppPool.Items.Clear();
            ddlManagedAccount.Items.Clear();

            try
            {
                HashSet<string> seenPools = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                SPFarm farm = SPFarm.Local;
                if (farm != null)
                {
                    PowerShellExecResult poolRes = SPAdminExtensionsHelper.RunSharePointPowerShell(
                        "Get-SPServiceApplicationPool -ErrorAction SilentlyContinue | ForEach-Object { $_.Name + '|' + $_.ProcessAccountName }",
                        null);
                    if (poolRes != null && poolRes.Success && !string.IsNullOrEmpty(poolRes.Output))
                    {
                        foreach (string line in poolRes.Output.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
                        {
                            string[] parts = line.Split('|');
                            string pName = (parts.Length > 0 ? parts[0] : "").Trim();
                            string pAcct = (parts.Length > 1 ? parts[1] : "").Trim();
                            if (!string.IsNullOrEmpty(pName) && seenPools.Add(pName))
                            {
                                string label = string.IsNullOrEmpty(pAcct) ? pName : (pName + " (" + pAcct + ")");
                                ddlAppPool.Items.Add(new ListItem(label, pName));
                            }
                        }
                    }
                    if (seenPools.Count == 0)
                    {
                        foreach (SPService svc in farm.Services)
                        {
                            foreach (SPServiceApplication app in svc.Applications)
                            {
                                SPIisWebServiceApplication iisApp = app as SPIisWebServiceApplication;
                                if (iisApp != null && iisApp.ApplicationPool != null && !string.IsNullOrEmpty(iisApp.ApplicationPool.Name))
                                {
                                    string pName = iisApp.ApplicationPool.Name;
                                    if (seenPools.Add(pName))
                                    {
                                        string acct = "";
                                        try { if (iisApp.ApplicationPool.ProcessAccount != null) acct = iisApp.ApplicationPool.ProcessAccount.LookupName(); } catch { }
                                        string label = string.IsNullOrEmpty(acct) ? pName : (pName + " (" + acct + ")");
                                        ddlAppPool.Items.Add(new ListItem(label, pName));
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch { }

            ddlAppPool.Items.Add(new ListItem(SPAdminExtensionsHelper.ResRaw("SvcOptNewPool"), "__NEW__"));

            try
            {
                SPFarmManagedAccountCollection maCol = new SPFarmManagedAccountCollection(SPFarm.Local);
                foreach (SPManagedAccount ma in maCol)
                {
                    if (ma != null && !string.IsNullOrEmpty(ma.Username))
                    {
                        ddlManagedAccount.Items.Add(new ListItem(ma.Username, ma.Username));
                    }
                }
            }
            catch { }

            if (ddlAppPool.Items.Count > 0) ddlAppPool.SelectedIndex = 0;
            pnlNewPool.Visible = string.Equals(ddlAppPool.SelectedValue, "__NEW__", StringComparison.OrdinalIgnoreCase);
        }

        private void ApplyServiceTypeDefaults()
        {
            string svc = rblServiceType.SelectedValue;
            string prefix = SPAdminExtensionsHelper.DetectFarmDbPrefix();
            string pfx = string.IsNullOrEmpty(prefix) ? "" : prefix;

            pnlAppPool.Visible = (svc == "search" || svc == "subscription");
            pnlSearchOpts.Visible = (svc == "search");
            pnlSubscriptionOpts.Visible = (svc == "subscription");

            switch (svc)
            {
                case "search":
                    txtServiceName.Text = "Search Service Application";
                    txtDbName.Text = pfx + "Search";
                    txtNewPoolName.Text = (string.IsNullOrEmpty(pfx) ? "" : pfx.TrimEnd('_') + "-") + "Search Service App Pool";
                    break;
                case "state":
                    txtServiceName.Text = "State Service";
                    txtDbName.Text = pfx + "StateService";
                    break;
                case "usage":
                    txtServiceName.Text = "Usage and Health Data Collection";
                    txtDbName.Text = pfx + "UsageAndHealth";
                    break;
                case "subscription":
                    txtServiceName.Text = "Subscription Settings Service";
                    txtDbName.Text = pfx + "SubscriptionSettings";
                    txtNewPoolName.Text = (string.IsNullOrEmpty(pfx) ? "" : pfx.TrimEnd('_') + "-") + "SharePoint Web Services Default";
                    break;
            }
            pnlNewPool.Visible = pnlAppPool.Visible && string.Equals(ddlAppPool.SelectedValue, "__NEW__", StringComparison.OrdinalIgnoreCase);
        }

        protected void rblServiceType_SelectedIndexChanged(object sender, EventArgs e)
        {
            ApplyServiceTypeDefaults();
        }

        protected void ddlAppPool_SelectedIndexChanged(object sender, EventArgs e)
        {
            pnlNewPool.Visible = string.Equals(ddlAppPool.SelectedValue, "__NEW__", StringComparison.OrdinalIgnoreCase);
        }

        protected void btnBack_Click(object sender, EventArgs e)
        {
            SPUtility.Redirect("/_admin/ServiceApplications.aspx", SPRedirectFlags.Default, Context);
        }

        protected void btnCreateService_Click(object sender, EventArgs e)
        {
            SPAdminExtensionsHelper.EnsureFarmAdministrator();
            if (!SPUtility.ValidateFormDigest())
            {
                ShowBanner(R("ErrFormDigest"), false);
                return;
            }

            string svcType = rblServiceType.SelectedValue;
            string svcName = (txtServiceName.Text ?? "").Trim();
            string sqlServer = (txtSqlServer.Text ?? "").Trim();
            string dbName = (txtDbName.Text ?? "").Trim();

            if (string.IsNullOrEmpty(svcName))
            {
                ShowBanner(R("SvcErrNameRequired"), false);
                return;
            }
            if (!SPAdminExtensionsHelper.IsValidSqlDbName(dbName))
            {
                ShowBanner(R("SiteErrInvalidDbName"), false);
                return;
            }

            string poolName = ddlAppPool.SelectedValue;
            bool createNewPool = string.Equals(poolName, "__NEW__", StringComparison.OrdinalIgnoreCase);
            string newPoolName = (txtNewPoolName.Text ?? "").Trim();
            string managedAccount = ddlManagedAccount.SelectedValue ?? "";

            if ((svcType == "search" || svcType == "subscription") && createNewPool)
            {
                if (string.IsNullOrEmpty(newPoolName) || string.IsNullOrEmpty(managedAccount))
                {
                    ShowBanner(R("SvcErrNewPoolRequired"), false);
                    return;
                }
                poolName = newPoolName;
            }

            bool initSearchTopology = chkSearchInitTopology != null && chkSearchInitTopology.Checked;
            bool setSearchSchedule = chkSearchSchedule != null && chkSearchSchedule.Checked;
            bool cfgAppDomain = chkConfigAppDomain != null && chkConfigAppDomain.Checked;
            string appDomain = (txtAppDomain.Text ?? "").Trim();
            string appPrefix = (txtAppPrefix.Text ?? "").Trim();

            Dictionary<string, object> psVars = new Dictionary<string, object>
            {
                { "SvcName", svcName },
                { "SqlServer", sqlServer },
                { "DbName", dbName },
                { "PoolName", poolName },
                { "CreateNewPool", createNewPool },
                { "ManagedAccount", managedAccount },
                { "InitTopology", initSearchTopology },
                { "SetCrawlSchedule", setSearchSchedule },
                { "CfgAppDomain", cfgAppDomain },
                { "AppDomain", appDomain },
                { "AppPrefix", string.IsNullOrEmpty(appPrefix) ? "app" : appPrefix }
            };

            string script = BuildProvisioningScript(svcType);

            using (SPLongOperation longOp = new SPLongOperation(this))
            {
                longOp.LeadingHTML = SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("SvcLongOpTitle", svcName));
                longOp.TrailingHTML = R(svcType == "search" ? "SvcLongOpSearchSub" : "SvcLongOpDefaultSub");
                longOp.Begin();

                PowerShellExecResult res = SPAdminExtensionsHelper.RunSharePointPowerShell(script, psVars);
                if (res.Success)
                {
                    string okMsg = string.IsNullOrEmpty(res.Output) ? (svcName + " (" + dbName + ")") : res.Output.Split('\n')[res.Output.Split('\n').Length - 1].Trim();
                    string redir = string.Format(
                        CultureInfo.InvariantCulture,
                        "/_admin/SPAdminExtensions/CreateFoundationServiceApp.aspx?svc={0}&ok=1&msg={1}",
                        SPHttpUtility.UrlKeyValueEncode(svcType),
                        SPHttpUtility.UrlKeyValueEncode(okMsg));
                    longOp.End(redir);
                }
                else
                {
                    string errRedir = string.Format(
                        CultureInfo.InvariantCulture,
                        "/_admin/SPAdminExtensions/CreateFoundationServiceApp.aspx?svc={0}&err={1}",
                        SPHttpUtility.UrlKeyValueEncode(svcType),
                        SPHttpUtility.UrlKeyValueEncode(string.IsNullOrEmpty(res.ErrorText) ? "Unknown error" : res.ErrorText));
                    longOp.End(errRedir);
                }
            }
        }

        private static string BuildProvisioningScript(string svcType)
        {
            switch (svcType)
            {
                case "state":
                    return @"
$ErrorActionPreference = 'Stop'
$stApp = New-SPStateServiceApplication -Name $SvcName
$dbParams = @{ Name = $DbName; ServiceApplication = $stApp }
if (-not [string]::IsNullOrWhiteSpace($SqlServer)) { $dbParams['DatabaseServer'] = $SqlServer }
$stDb = New-SPStateServiceDatabase @dbParams
$null = New-SPStateServiceApplicationProxy -Name ($SvcName + ' Proxy') -ServiceApplication $stApp -DefaultProxyGroup
$farmAcct = (Get-SPFarm).DefaultServiceAccount
if ($farmAcct -and (-not [string]::IsNullOrEmpty([string]$farmAcct.Name)) -and $stDb.PSObject.Methods['GrantAccessToProcessIdentity']) {
    $stDb.GrantAccessToProcessIdentity([string]$farmAcct.Name)
}
if ((Get-Command Initialize-SPStateServiceDatabase -ErrorAction SilentlyContinue) -and ($stDb.NeedsUpgrade -or ([string]$stDb.IsBackwardsCompatible -eq 'False'))) {
    $null = Initialize-SPStateServiceDatabase -Identity $stDb -ErrorAction SilentlyContinue
}
Write-Output ($SvcName + ' (' + $DbName + ')')
";
                case "usage":
                    return @"
$ErrorActionPreference = 'Stop'
$uApp = Get-SPUsageApplication -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $uApp) {
    $uParams = @{ Name = $SvcName; DatabaseName = $DbName }
    if (-not [string]::IsNullOrWhiteSpace($SqlServer)) { $uParams['DatabaseServer'] = $SqlServer }
    $null = New-SPUsageApplication @uParams
}
$uProxies = @(Get-SPServiceApplicationProxy -ErrorAction SilentlyContinue | Where-Object { $_.GetType().Name -eq 'SPUsageApplicationProxy' -or $_.TypeName -like '*Usage and Health*' })
$defPg = Get-SPServiceApplicationProxyGroup -Default -ErrorAction SilentlyContinue
foreach ($up in $uProxies) {
    if ([string]$up.Status -ne 'Online') { $up.Provision() }
    if ($defPg -and (-not ($defPg.Proxies | Where-Object { $_.Id -eq $up.Id }))) {
        $null = Add-SPServiceApplicationProxyGroupMember -Identity $defPg -Member $up -ErrorAction SilentlyContinue
    }
}
Write-Output ($SvcName + ' (' + $DbName + ')')
";
                case "subscription":
                    return @"
$ErrorActionPreference = 'Stop'
$pool = Get-SPServiceApplicationPool -Identity $PoolName -ErrorAction SilentlyContinue
if (-not $pool -and $CreateNewPool) {
    $ma = Get-SPManagedAccount -Identity $ManagedAccount -ErrorAction Stop
    $pool = New-SPServiceApplicationPool -Name $PoolName -Account $ma
}
if (-not $pool) { throw ('Application Pool not found: ' + $PoolName) }
$subInst = Get-SPServiceInstance -Server $env:COMPUTERNAME | Where-Object { $_.TypeName -like '*Subscription Settings*' -or $_.GetType().Name -like '*SubscriptionSettings*' } | Select-Object -First 1
if ($subInst -and [string]$subInst.Status -ne 'Online') {
    Start-SPServiceInstance -Identity $subInst | Out-Null
    for ($i = 0; $i -lt 30; $i++) {
        Start-Sleep -Seconds 2
        $cur = Get-SPServiceInstance -Identity $subInst.Id
        if ([string]$cur.Status -eq 'Online') { break }
    }
}
$sParams = @{ Name = $SvcName; ApplicationPool = $pool; DatabaseName = $DbName }
if (-not [string]::IsNullOrWhiteSpace($SqlServer)) { $sParams['DatabaseServer'] = $SqlServer }
$subApp = New-SPSubscriptionSettingsServiceApplication @sParams
$subPrx = New-SPSubscriptionSettingsServiceApplicationProxy -ServiceApplication $subApp
$defPg = Get-SPServiceApplicationProxyGroup -Default -ErrorAction SilentlyContinue
if ($defPg -and $subPrx) { $null = Add-SPServiceApplicationProxyGroupMember -Identity $defPg -Member $subPrx -ErrorAction SilentlyContinue }
if ($CfgAppDomain -and (-not [string]::IsNullOrWhiteSpace($AppDomain))) {
    $null = Set-SPAppDomain -AppDomain $AppDomain -ErrorAction SilentlyContinue
    $null = Set-SPAppSiteSubscriptionName -Name $AppPrefix -Confirm:$false -ErrorAction SilentlyContinue
}
Write-Output ($SvcName + ' (' + $DbName + ')')
";
                case "search":
                default:
                    return @"
$ErrorActionPreference = 'Stop'
$pool = Get-SPServiceApplicationPool -Identity $PoolName -ErrorAction SilentlyContinue
if (-not $pool -and $CreateNewPool) {
    $ma = Get-SPManagedAccount -Identity $ManagedAccount -ErrorAction Stop
    $pool = New-SPServiceApplicationPool -Name $PoolName -Account $ma
}
if (-not $pool) { throw ('Application Pool not found: ' + $PoolName) }

$shc = Get-SPServiceInstance -Server $env:COMPUTERNAME | Where-Object { $_.GetType().Name -eq 'SearchRuntimeServiceInstance' -or $_.TypeName -like '*Search Host Controller*' } | Select-Object -First 1
if ($shc -and [string]$shc.Status -ne 'Online') {
    $shc.Provision()
}
$sq = Get-SPEnterpriseSearchQueryAndSiteSettingsServiceInstance -Local -ErrorAction SilentlyContinue
if ($sq -and [string]$sq.Status -ne 'Online') {
    Start-SPEnterpriseSearchQueryAndSiteSettingsServiceInstance -Identity $sq | Out-Null
    for ($i = 0; $i -lt 30; $i++) {
        Start-Sleep -Seconds 2
        if ([string](Get-SPServiceInstance -Identity $sq.Id).Status -eq 'Online') { break }
    }
}
$si = Get-SPEnterpriseSearchServiceInstance -Local -ErrorAction SilentlyContinue
if ($si -and [string]$si.Status -ne 'Online') {
    Start-SPEnterpriseSearchServiceInstance -Identity $si | Out-Null
    for ($i = 0; $i -lt 45; $i++) {
        Start-Sleep -Seconds 2
        if ([string](Get-SPServiceInstance -Identity $si.Id).Status -eq 'Online') { break }
    }
}

$sqlSrv = if (-not [string]::IsNullOrWhiteSpace($SqlServer)) { $SqlServer } else { (Get-SPDatabase | Select-Object -First 1).Server.Name }
$ssObj = Get-SPEnterpriseSearchService -ErrorAction Stop
$dbOpt = [Microsoft.SharePoint.Administration.SPDatabaseParameterOptions]::None
$admDbP   = [Microsoft.SharePoint.Administration.SPDatabaseParameters]::CreateParameters($DbName, $sqlSrv, $null, $null, $null, $dbOpt)
$propDbP  = [Microsoft.SharePoint.Administration.SPDatabaseParameters]::CreateParameters(($DbName + '_PropertyStore'), $sqlSrv, $null, $null, $null, $dbOpt)
$crawlDbP = [Microsoft.SharePoint.Administration.SPDatabaseParameters]::CreateParameters(($DbName + '_CrawlStore'), $sqlSrv, $null, $null, $null, $dbOpt)
$anaDbP   = [Microsoft.SharePoint.Administration.SPDatabaseParameters]::CreateParameters(($DbName + '_AnalyticsReportingStore'), $sqlSrv, $null, $null, $null, $dbOpt)
$lnkDbP   = [Microsoft.SharePoint.Administration.SPDatabaseParameters]::CreateParameters(($DbName + '_LinksStore'), $sqlSrv, $null, $null, $null, $dbOpt)

$sApp = $ssObj.CreateApplication($SvcName, $admDbP, $propDbP, $crawlDbP, $anaDbP, $lnkDbP, $pool, $pool)
$sApp.Provision()
$sPrx = $ssObj.CreateProxy(($SvcName + ' Proxy'), $sApp)
$sPrx.Provision()
$defPg = Get-SPServiceApplicationProxyGroup -Default -ErrorAction SilentlyContinue
if ($defPg -and $sPrx) { $null = Add-SPServiceApplicationProxyGroupMember -Identity $defPg -Member $sPrx -ErrorAction SilentlyContinue }

if ($InitTopology) {
    $bf = [System.Reflection.BindingFlags]::Instance -bor [System.Reflection.BindingFlags]::NonPublic -bor [System.Reflection.BindingFlags]::Public
    $srchInst = Get-SPEnterpriseSearchServiceInstance -Local -ErrorAction SilentlyContinue
    $mInit = $sApp.GetType().GetMethod('InitDefaultTopology', $bf)
    if ($mInit -and $srchInst) {
        $null = $mInit.Invoke($sApp, @($srchInst.PSObject.BaseObject))
    }
}

if ($SetCrawlSchedule -and (Get-Command Set-SPEnterpriseSearchCrawlContentSource -ErrorAction SilentlyContinue)) {
    $cs = Get-SPEnterpriseSearchCrawlContentSource -SearchApplication $sApp -ErrorAction SilentlyContinue | Where-Object { $_.Type -eq 'SharePoint' } | Select-Object -First 1
    if ($cs) {
        $incStart = (Get-Date).Date
        $fullStart = (Get-Date).Date.AddHours(2)
        $null = Set-SPEnterpriseSearchCrawlContentSource -Identity $cs -ScheduleType Incremental -DailyCrawlSchedule -CrawlScheduleRunEveryInterval 1 -CrawlScheduleStartDateTime $incStart -CrawlScheduleRepeatInterval 30 -CrawlScheduleRepeatDuration 1440 -Confirm:$false -ErrorAction SilentlyContinue
        $null = Set-SPEnterpriseSearchCrawlContentSource -Identity $cs -ScheduleType Full -WeeklyCrawlSchedule -CrawlScheduleRunEveryInterval 1 -CrawlScheduleDaysOfWeek 'Sunday' -CrawlScheduleStartDateTime $fullStart -Confirm:$false -ErrorAction SilentlyContinue
    }
}
Write-Output ($SvcName + ' (' + $DbName + ')')
";
            }
        }
    }
}
