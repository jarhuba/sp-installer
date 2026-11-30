using System;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace SPF2013.CentralAdminGui
{
    public class NewUsageServiceAppPage : FoundationCaBasePage
    {
        protected Label LblStatusOk;
        protected Label LblStatusError;
        protected Panel PnlExistingWarning;
        protected Literal LitExistingInfo;
        protected TextBox TxtServiceAppName;
        protected TextBox TxtDatabaseServer;
        protected TextBox TxtDatabaseName;
        protected CheckBox ChkEnableLogging;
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

                TxtServiceAppName.Text = "Usage and Health Data Collection";
                TxtDatabaseServer.Text = FoundationProvisioner.GetDefaultSqlServer();
                TxtDatabaseName.Text = "SP_UsageAndHealth";

                SPUsageApplication existing = SPUsageApplication.DefaultApplication;
                if (existing != null && PnlExistingWarning != null && LitExistingInfo != null)
                {
                    PnlExistingWarning.Visible = true;
                    LitExistingInfo.Text = string.Format(
                        "Usage and Health Data Collection is already provisioned: <b>{0}</b> (Status: {1}). " +
                        "<a href=\"/_admin/LogUsage.aspx\">Configure usage and health data collection</a>",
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
            bool enableLogging = ChkEnableLogging.Checked;

            if (string.IsNullOrEmpty(appName) || string.IsNullOrEmpty(dbServer) || string.IsNullOrEmpty(dbName))
            {
                LblStatusError.Text = "Service Application Name, Database Server, and Database Name are required.";
                LblStatusError.Visible = true;
                return;
            }

            string targetUrl = null;
            using (SPLongOperation longOp = new SPLongOperation(this))
            {
                longOp.LeadingHTML = "Provisioning Usage and Health Data Collection Service Application...";
                longOp.TrailingHTML = "Creating the Usage and Health logging database, service application, proxy, and timer jobs.";
                longOp.Begin();

                try
                {
                    SPSecurity.RunWithElevatedPrivileges(delegate
                    {
                        FoundationProvisioner.ProvisionUsageApplication(appName, dbServer, dbName, enableLogging);
                    });

                    targetUrl = BuildStatusQueryUrl(
                        "/_admin/SPF2013CA/FoundationServicesHub.aspx",
                        string.Format("Usage and Health Data Collection '{0}' (DB: {1}) provisioned successfully.", appName, dbName),
                        null);
                }
                catch (Exception ex)
                {
                    targetUrl = BuildStatusQueryUrl(
                        "/_admin/SPF2013CA/NewUsageServiceApp.aspx",
                        null,
                        "Usage Service provisioning failed: " + ex.Message);
                }

                longOp.End(targetUrl);
            }
        }
    }
}
