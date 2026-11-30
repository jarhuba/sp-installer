using System;
using System.Collections.Generic;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace SPF2013.CentralAdminGui
{
    public class FoundationServicesHubPage : FoundationCaBasePage
    {
        protected Label LblFarmInfo;
        protected Label LblStatusOk;
        protected Label LblStatusError;
        protected Literal LitServicesTable;
        protected Literal LitTopologySection;
        protected Repeater RptServiceInstances;
        protected Literal LitPoolsAndAccounts;

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);

            if (!IsPostBack)
            {
                string ok = Request.QueryString["ok"];
                string err = Request.QueryString["err"];
                if (!string.IsNullOrEmpty(ok) && LblStatusOk != null)
                {
                    LblStatusOk.Text = HttpUtility.HtmlEncode(ok);
                    LblStatusOk.Visible = true;
                }
                if (!string.IsNullOrEmpty(err) && LblStatusError != null)
                {
                    LblStatusError.Text = HttpUtility.HtmlEncode(err);
                    LblStatusError.Visible = true;
                }
                BindDashboard();
            }
        }

        protected void RptServiceInstances_ItemCommand(object source, RepeaterCommandEventArgs e)
        {
            if (e.CommandName == "StartInstance")
            {
                ValidatePostSecurity();
                Guid instId = new Guid(Convert.ToString(e.CommandArgument));
                string okMsg = null;
                string errMsg = null;

                using (SPLongOperation longOp = new SPLongOperation(this))
                {
                    longOp.LeadingHTML = "Starting SharePoint service instance on local server...";
                    longOp.TrailingHTML = "Please wait while the service instance starts and reports Online status.";
                    longOp.Begin();

                    try
                    {
                        SPSecurity.RunWithElevatedPrivileges(delegate
                        {
                            FoundationProvisioner.StartServiceInstanceById(instId, 120);
                        });
                        okMsg = "Service instance started successfully.";
                    }
                    catch (Exception ex)
                    {
                        errMsg = "Failed to start service instance: " + ex.Message;
                    }

                    longOp.End(BuildStatusQueryUrl("/_admin/SPF2013CA/FoundationServicesHub.aspx", okMsg, errMsg));
                }
            }
        }

        private void BindDashboard()
        {
            SPFarm farm = SPFarm.Local;
            string edition = FoundationProvisioner.GetEditionLabel();
            string sqlSrv = FoundationProvisioner.GetDefaultSqlServer();
            if (LblFarmInfo != null)
            {
                LblFarmInfo.Text = HttpUtility.HtmlEncode(string.Format(
                    "Farm: {0} | Build: {1} | Edition: {2} | Default SQL Server: {3}",
                    farm != null ? farm.Name : "N/A",
                    farm != null ? farm.BuildVersion.ToString() : "N/A",
                    edition,
                    sqlSrv));
            }

            SearchServiceApplication ssa = FoundationProvisioner.GetExistingSearchApplication();
            SPUsageApplication usageApp = SPUsageApplication.DefaultApplication;
            SPServiceApplication subApp = FoundationProvisioner.GetExistingSubscriptionSettingsApplication();
            SPServiceApplicationProxy subProxy = FoundationProvisioner.GetExistingSubscriptionSettingsProxy();
            bool monAppsEnabled = FoundationProvisioner.IsMonitoredAppsEnabled(this.Site, this.Web);

            StringBuilder sb = new StringBuilder();
            sb.Append("<table class=\"ms-listviewtable\" cellspacing=\"0\" cellpadding=\"6\" border=\"0\" style=\"width:100%; border-collapse:collapse;\">");
            sb.Append("<tr class=\"ms-viewheadertr\" style=\"border-bottom:1px solid #d4d4d4; text-align:left;\">");
            sb.Append("<th class=\"ms-vh2\">Service / Capability</th>");
            sb.Append("<th class=\"ms-vh2\">Status</th>");
            sb.Append("<th class=\"ms-vh2\">Details</th>");
            sb.Append("<th class=\"ms-vh2\">Actions</th>");
            sb.Append("</tr>");

            // 1. Search Service Application
            List<SearchComponentSummary> comps = FoundationProvisioner.GetActiveSearchComponents(ssa);
            sb.Append("<tr style=\"border-bottom:1px solid #eeeeee;\">");
            sb.Append("<td><b>Search Service Application</b></td>");
            if (ssa != null)
            {
                sb.AppendFormat("<td><span style=\"color:#107c10;font-weight:bold;\">{0}</span></td>", HttpUtility.HtmlEncode(ssa.Status.ToString()));
                sb.AppendFormat("<td>{0} &mdash; Active topology components: <b>{1}</b></td>", HttpUtility.HtmlEncode(ssa.DisplayName), comps.Count);
                sb.AppendFormat(
                    "<td><a href=\"/searchadministration.aspx?appid={0}\">Search Administration</a> | " +
                    "<a href=\"/_admin/search/listcontentsources.aspx?appid={0}\">Content Sources</a> | " +
                    "<a href=\"/_admin/search/crawllogcontentsources.aspx?appid={0}\">Crawl Log</a> | " +
                    "<a href=\"/_admin/search/listmanagedproperties.aspx?appid={0}\">Search Schema</a> | " +
                    "<a href=\"/_admin/search/TopologyAppSettings.aspx?appid={0}\">Edit Properties</a></td>",
                    HttpUtility.UrlEncode(ssa.Id.ToString("D")));
            }
            else
            {
                sb.Append("<td><span style=\"color:#a4262c;font-weight:bold;\">Not Provisioned</span></td>");
                sb.Append("<td>Hidden from the native SPF 2013 Ribbon 'New' menu, but fully supported via single-server 6-component topology.</td>");
                sb.Append("<td><a href=\"/_admin/SPF2013CA/NewSearchServiceApp.aspx\"><b>Create Search Service Application</b></a></td>");
            }
            sb.Append("</tr>");

            // 2. Usage and Health Data Collection
            sb.Append("<tr style=\"border-bottom:1px solid #eeeeee;\">");
            sb.Append("<td><b>Usage and Health Data Collection</b></td>");
            if (usageApp != null)
            {
                string dbInfo = usageApp.UsageDatabase != null ? usageApp.UsageDatabase.Name : "N/A";
                bool loggingOn = SPUsageManager.Local != null && SPUsageManager.Local.LoggingEnabled;
                sb.AppendFormat("<td><span style=\"color:#107c10;font-weight:bold;\">{0}</span></td>", HttpUtility.HtmlEncode(usageApp.Status.ToString()));
                sb.AppendFormat("<td>{0} (DB: {1}, Logging: {2})</td>",
                    HttpUtility.HtmlEncode(usageApp.DisplayName),
                    HttpUtility.HtmlEncode(dbInfo),
                    loggingOn ? "Enabled" : "Disabled");
                sb.Append("<td><a href=\"/_admin/LogUsage.aspx\">Configure Usage and Health</a></td>");
            }
            else
            {
                sb.Append("<td><span style=\"color:#a4262c;font-weight:bold;\">Not Provisioned</span></td>");
                sb.Append("<td>Has no native GUI 'New' menu entry in SharePoint 2013.</td>");
                sb.Append("<td><a href=\"/_admin/SPF2013CA/NewUsageServiceApp.aspx\"><b>Create Usage Service Application</b></a></td>");
            }
            sb.Append("</tr>");

            // 3. Subscription Settings Service
            sb.Append("<tr style=\"border-bottom:1px solid #eeeeee;\">");
            sb.Append("<td><b>Subscription Settings Service</b></td>");
            if (subApp != null)
            {
                sb.AppendFormat("<td><span style=\"color:#107c10;font-weight:bold;\">{0}</span></td>", HttpUtility.HtmlEncode(subApp.Status.ToString()));
                sb.AppendFormat("<td>{0} (Proxy: {1})</td>",
                    HttpUtility.HtmlEncode(subApp.DisplayName),
                    subProxy != null ? HttpUtility.HtmlEncode(subProxy.Status.ToString()) : "Missing");
                sb.Append("<td><a href=\"/_admin/ServiceApplications.aspx\">Manage Service Applications</a> | <a href=\"/_admin/ConfigureAppSettings.aspx\">Configure App URLs</a></td>");
            }
            else
            {
                sb.Append("<td><span style=\"color:#a4262c;font-weight:bold;\">Not Provisioned</span></td>");
                sb.Append("<td>Required for SharePoint Apps (App URLs). Has no native GUI 'New' menu entry.</td>");
                sb.Append("<td><a href=\"/_admin/SPF2013CA/NewSubscriptionSettingsApp.aspx\"><b>Create Subscription Settings Service</b></a></td>");
            }
            sb.Append("</tr>");

            // 4. App Monitor (MonitoredApps.aspx)
            SPServiceApplication appMgmtApp = FoundationProvisioner.GetExistingAppManagementApplication();
            sb.Append("<tr style=\"border-bottom:1px solid #eeeeee;\">");
            sb.Append("<td><b>Monitor Apps (App Monitoring UI)</b></td>");
            if (monAppsEnabled)
            {
                if (appMgmtApp != null)
                {
                    sb.Append("<td><span style=\"color:#107c10;font-weight:bold;\">Enabled</span></td>");
                    sb.Append("<td>Built-in MonitoredApps list + Ribbon.MonApps UI tab active; App Management Service is Online.</td>");
                    sb.Append("<td><a href=\"/_layouts/15/MonitoredApps.aspx\">Open Monitor Apps</a></td>");
                }
                else
                {
                    sb.Append("<td><span style=\"color:#d29200;font-weight:bold;\">UI Ready (Needs App Mgmt)</span></td>");
                    sb.Append("<td>Ribbon.MonApps UI is active. Provision App Management Service to query monitored app telemetry.</td>");
                    sb.Append("<td><a href=\"/_admin/NewAppMngServiceApp.aspx\">Create App Management Service</a> | <a href=\"/_layouts/15/MonitoredApps.aspx\">Open Monitor Apps</a></td>");
                }
            }
            else
            {
                sb.Append("<td><span style=\"color:#797775;font-weight:bold;\">Inactive</span></td>");
                sb.Append("<td>Activate features MonitoredApps (Site) and SPF2013CAMonitoredAppsUI (Web) on Central Administration.</td>");
                sb.Append("<td><a href=\"/_layouts/15/ManageFeatures.aspx\">Manage Site Features</a></td>");
            }
            sb.Append("</tr>");

            sb.Append("</table>");
            if (LitServicesTable != null)
            {
                LitServicesTable.Text = sb.ToString();
            }

            // Search Topology component details
            if (LitTopologySection != null)
            {
                if (ssa != null && comps.Count > 0)
                {
                    StringBuilder tsb = new StringBuilder();
                    tsb.Append("<h3 class=\"ms-standardheader\" style=\"margin-top:16px;\">Active Search Topology Components (" + comps.Count + ")</h3>");
                    tsb.Append("<table class=\"ms-listviewtable\" cellspacing=\"0\" cellpadding=\"5\" border=\"0\" style=\"width:100%; border-collapse:collapse;\">");
                    tsb.Append("<tr class=\"ms-viewheadertr\" style=\"border-bottom:1px solid #d4d4d4; text-align:left;\">");
                    tsb.Append("<th class=\"ms-vh2\">Component Name</th><th class=\"ms-vh2\">Role Type</th><th class=\"ms-vh2\">Server</th></tr>");
                    foreach (SearchComponentSummary c in comps)
                    {
                        tsb.AppendFormat(
                            "<tr style=\"border-bottom:1px solid #eeeeee;\"><td>{0}</td><td>{1}</td><td>{2}</td></tr>",
                            HttpUtility.HtmlEncode(c.Name),
                            HttpUtility.HtmlEncode(c.ComponentType),
                            HttpUtility.HtmlEncode(c.ServerName));
                    }
                    tsb.Append("</table>");
                    LitTopologySection.Text = tsb.ToString();
                }
                else
                {
                    LitTopologySection.Text = string.Empty;
                }
            }

            if (RptServiceInstances != null)
            {
                RptServiceInstances.DataSource = FoundationProvisioner.GetRelevantServiceInstances();
                RptServiceInstances.DataBind();
            }

            if (LitPoolsAndAccounts != null)
            {
                List<SPIisWebServiceApplicationPool> pools = FoundationProvisioner.GetServiceApplicationPools();
                List<string> accts = FoundationProvisioner.GetManagedAccountNames();
                StringBuilder psb = new StringBuilder();
                psb.Append("<p class=\"ms-descriptiontext\"><b>Service Application Pools (" + pools.Count + "):</b> ");
                for (int i = 0; i < pools.Count; i++)
                {
                    if (i > 0) psb.Append(", ");
                    psb.Append(HttpUtility.HtmlEncode(pools[i].Name));
                }
                psb.Append("<br/><b>Registered Managed Accounts (" + accts.Count + "):</b> ");
                for (int i = 0; i < accts.Count; i++)
                {
                    if (i > 0) psb.Append(", ");
                    psb.Append(HttpUtility.HtmlEncode(accts[i]));
                }
                psb.Append("</p>");
                LitPoolsAndAccounts.Text = psb.ToString();
            }
        }
    }
}
