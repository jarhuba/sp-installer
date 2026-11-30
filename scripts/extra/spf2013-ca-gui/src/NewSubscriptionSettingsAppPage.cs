using System;
using System.Collections.Generic;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace SPF2013.CentralAdminGui
{
    public class NewSubscriptionSettingsAppPage : FoundationCaBasePage
    {
        protected Label LblStatusOk;
        protected Label LblStatusError;
        protected Panel PnlExistingWarning;
        protected Literal LitExistingInfo;
        protected TextBox TxtServiceAppName;
        protected TextBox TxtDatabaseServer;
        protected TextBox TxtDatabaseName;
        protected RadioButton RadUseExistingPool;
        protected RadioButton RadCreateNewPool;
        protected DropDownList DdlExistingPool;
        protected TextBox TxtNewPoolName;
        protected DropDownList DdlManagedAccount;
        protected CheckBox ChkAddToDefaultProxyGroup;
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

                TxtServiceAppName.Text = "Subscription Settings Service";
                TxtDatabaseServer.Text = FoundationProvisioner.GetDefaultSqlServer();
                TxtDatabaseName.Text = "SP_SubscriptionSettings";
                TxtNewPoolName.Text = "SharePoint Web Services Default";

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
                for (int i = 0; i < DdlManagedAccount.Items.Count; i++)
                {
                    if (DdlManagedAccount.Items[i].Value.IndexOf("apppool", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        DdlManagedAccount.Items[i].Value.IndexOf("svc", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        DdlManagedAccount.SelectedIndex = i;
                        break;
                    }
                }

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

                SPServiceApplication existing = FoundationProvisioner.GetExistingSubscriptionSettingsApplication();
                if (existing != null && PnlExistingWarning != null && LitExistingInfo != null)
                {
                    PnlExistingWarning.Visible = true;
                    LitExistingInfo.Text = string.Format(
                        "Subscription Settings Service Application is already provisioned: <b>{0}</b> (Status: {1}). " +
                        "<a href=\"/_admin/ServiceApplications.aspx\">Manage Service Applications</a>",
                        HttpUtility.HtmlEncode(existing.DisplayName),
                        HttpUtility.HtmlEncode(existing.Status.ToString()));
                    BtnCreate.Enabled = false;
                }
            }
        }

        protected void BtnCreate_Click(object sender, EventArgs e)
        {
            ValidatePostSecurity();

            string appName = (TxtServiceAppName.Text ?? string.Empty).Trim();
            string dbServer = (TxtDatabaseServer.Text ?? string.Empty).Trim();
            string dbName = (TxtDatabaseName.Text ?? string.Empty).Trim();
            bool createNewPool = RadCreateNewPool.Checked;
            string existingPoolName = DdlExistingPool.SelectedValue;
            string newPoolName = (TxtNewPoolName.Text ?? string.Empty).Trim();
            string managedAccount = DdlManagedAccount.SelectedValue;
            bool addToDefaultGroup = ChkAddToDefaultProxyGroup.Checked;

            if (string.IsNullOrEmpty(appName) || string.IsNullOrEmpty(dbServer) || string.IsNullOrEmpty(dbName))
            {
                LblStatusError.Text = "Service Application Name, Database Server, and Database Name are required.";
                LblStatusError.Visible = true;
                return;
            }

            string targetUrl = null;
            using (SPLongOperation longOp = new SPLongOperation(this))
            {
                longOp.LeadingHTML = "Provisioning Subscription Settings Service Application and Proxy...";
                longOp.TrailingHTML = "Starting the Subscription Settings Service instance, creating the SQL database, service application, and proxy.";
                longOp.Begin();

                try
                {
                    SPSecurity.RunWithElevatedPrivileges(delegate
                    {
                        SPIisWebServiceApplicationPool pool = FoundationProvisioner.EnsureApplicationPool(
                            createNewPool,
                            existingPoolName,
                            newPoolName,
                            managedAccount);

                        FoundationProvisioner.ProvisionSubscriptionSettingsApplication(
                            appName,
                            dbServer,
                            dbName,
                            pool,
                            addToDefaultGroup);
                    });

                    targetUrl = BuildStatusQueryUrl(
                        "/_admin/SPF2013CA/FoundationServicesHub.aspx",
                        string.Format("Subscription Settings Service '{0}' (DB: {1}) and Proxy provisioned successfully.", appName, dbName),
                        null);
                }
                catch (Exception ex)
                {
                    targetUrl = BuildStatusQueryUrl(
                        "/_admin/SPF2013CA/NewSubscriptionSettingsApp.aspx",
                        null,
                        "Subscription Settings provisioning failed: " + ex.Message);
                }

                longOp.End(targetUrl);
            }
        }
    }
}
