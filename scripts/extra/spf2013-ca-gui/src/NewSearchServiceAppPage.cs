using System;
using System.Collections.Generic;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace SPF2013.CentralAdminGui
{
    public class NewSearchServiceAppPage : FoundationCaBasePage
    {
        protected Label LblStatusOk;
        protected Label LblStatusError;
        protected Panel PnlExistingWarning;
        protected Literal LitExistingInfo;
        protected TextBox TxtServiceAppName;
        protected TextBox TxtDatabaseServer;
        protected TextBox TxtDatabasePrefix;
        protected RadioButton RadUseExistingPool;
        protected RadioButton RadCreateNewPool;
        protected DropDownList DdlExistingPool;
        protected TextBox TxtNewPoolName;
        protected DropDownList DdlManagedAccount;
        protected CheckBox ChkAddToDefaultProxyGroup;
        protected CheckBox ChkAddWebAppStartAddresses;
        protected Button BtnCreate;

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

                TxtServiceAppName.Text = "Search Service Application";
                TxtDatabaseServer.Text = FoundationProvisioner.GetDefaultSqlServer();
                TxtDatabasePrefix.Text = "SP_Search";
                TxtNewPoolName.Text = "SharePoint Search Service Pool";

                List<SPIisWebServiceApplicationPool> pools = FoundationProvisioner.GetServiceApplicationPools();
                DdlExistingPool.Items.Clear();
                foreach (SPIisWebServiceApplicationPool p in pools)
                {
                    DdlExistingPool.Items.Add(new ListItem(p.Name, p.Name));
                }

                List<string> accts = FoundationProvisioner.GetManagedAccountNames();
                DdlManagedAccount.Items.Clear();
                foreach (string acct in accts)
                {
                    DdlManagedAccount.Items.Add(new ListItem(acct, acct));
                }
                // Pre-select a dedicated search account if registered
                for (int i = 0; i < DdlManagedAccount.Items.Count; i++)
                {
                    if (DdlManagedAccount.Items[i].Value.IndexOf("search", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        DdlManagedAccount.SelectedIndex = i;
                        break;
                    }
                }

                // Prefer dedicated Search pool by default if managed accounts exist
                if (DdlManagedAccount.Items.Count > 0)
                {
                    RadCreateNewPool.Checked = true;
                    RadUseExistingPool.Checked = false;
                }
                else
                {
                    RadUseExistingPool.Checked = true;
                    RadCreateNewPool.Checked = false;
                }

                SearchServiceApplication existing = FoundationProvisioner.GetExistingSearchApplication();
                if (existing != null && PnlExistingWarning != null && LitExistingInfo != null)
                {
                    PnlExistingWarning.Visible = true;
                    LitExistingInfo.Text = string.Format(
                        "An active Search Service Application already exists: <b>{0}</b> (Status: {1}). " +
                        "<a href=\"/searchadministration.aspx?appid={2}\">Open Search Administration</a> | " +
                        "<a href=\"/_admin/search/TopologyAppSettings.aspx?appid={2}\">Edit SSA Properties</a>",
                        HttpUtility.HtmlEncode(existing.DisplayName),
                        HttpUtility.HtmlEncode(existing.Status.ToString()),
                        HttpUtility.UrlEncode(existing.Id.ToString("D")));
                }
            }
        }

        protected void BtnCreate_Click(object sender, EventArgs e)
        {
            ValidatePostSecurity();

            string appName = (TxtServiceAppName.Text ?? string.Empty).Trim();
            string dbServer = (TxtDatabaseServer.Text ?? string.Empty).Trim();
            string dbPrefix = (TxtDatabasePrefix.Text ?? string.Empty).Trim();
            bool createNewPool = RadCreateNewPool.Checked;
            string existingPoolName = DdlExistingPool.SelectedValue;
            string newPoolName = (TxtNewPoolName.Text ?? string.Empty).Trim();
            string managedAccount = DdlManagedAccount.SelectedValue;
            bool addToDefaultGroup = ChkAddToDefaultProxyGroup.Checked;
            bool addStartAddresses = ChkAddWebAppStartAddresses.Checked;

            if (string.IsNullOrEmpty(appName) || string.IsNullOrEmpty(dbServer) || string.IsNullOrEmpty(dbPrefix))
            {
                LblStatusError.Text = "Application Name, Database Server, and Database Prefix are required.";
                LblStatusError.Visible = true;
                return;
            }

            string targetUrl = null;
            using (SPLongOperation longOp = new SPLongOperation(this))
            {
                longOp.LeadingHTML = "Provisioning Search Service Application for SharePoint Foundation 2013...";
                longOp.TrailingHTML = "Starting local Search service instances, creating the 5 Search databases, provisioning the Service Application and Proxy, and activating the single-server 6-component default topology. This may take 1 to 3 minutes.";
                longOp.Begin();

                try
                {
                    SearchServiceApplication createdSsa = null;
                    SPSecurity.RunWithElevatedPrivileges(delegate
                    {
                        SPIisWebServiceApplicationPool pool = FoundationProvisioner.EnsureApplicationPool(
                            createNewPool,
                            existingPoolName,
                            newPoolName,
                            managedAccount);

                        createdSsa = FoundationProvisioner.ProvisionSearchServiceApplication(
                            appName,
                            dbServer,
                            dbPrefix,
                            pool,
                            addToDefaultGroup,
                            addStartAddresses);
                    });

                    int comps = 0;
                    try
                    {
                        if (createdSsa != null && createdSsa.ActiveTopology != null)
                        {
                            comps = createdSsa.ActiveTopology.ComponentCount;
                        }
                    }
                    catch { }

                    targetUrl = BuildStatusQueryUrl(
                        "/_admin/SPF2013CA/FoundationServicesHub.aspx",
                        string.Format("Search Service Application '{0}' provisioned successfully with {1} active topology components.", appName, comps),
                        null);
                }
                catch (Exception ex)
                {
                    targetUrl = BuildStatusQueryUrl(
                        "/_admin/SPF2013CA/NewSearchServiceApp.aspx",
                        null,
                        "Search provisioning failed: " + ex.Message);
                }

                longOp.End(targetUrl);
            }
        }
    }
}
