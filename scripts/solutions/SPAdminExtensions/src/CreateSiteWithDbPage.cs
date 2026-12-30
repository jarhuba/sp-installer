using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Text;
using System.Web;
using System.Web.Caching;
using System.Web.UI.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace SPAdminExtensions
{
    public class CreateSiteWithDbPage : LayoutsPageBase
    {
        protected Literal litPageTitle;
        protected Literal litPageHeading;
        protected Literal litPageDesc;
        protected Panel pnlMessage;
        protected Literal litMessage;

        protected DropDownList ddlWebApp;
        protected Literal litWebAppInfo;

        protected RadioButtonList rblSiteMode;
        protected Panel pnlHnscUrl;
        protected TextBox txtHnscUrl;
        protected Panel pnlPathUrl;
        protected Literal litPathBaseUrl;
        protected DropDownList ddlManagedPath;
        protected TextBox txtRelativePath;

        protected RadioButtonList rblDbMode;
        protected Panel pnlNewDb;
        protected TextBox txtSqlServer;
        protected TextBox txtNewDbName;
        protected TextBox txtWarnSites;
        protected TextBox txtMaxSites;
        protected HiddenField hfFarmPrefix;
        protected Panel pnlExistingDb;
        protected DropDownList ddlExistingDb;

        protected TextBox txtSiteTitle;
        protected TextBox txtSiteDescription;
        protected DropDownList ddlLanguage;
        protected DropDownList ddlTemplate;
        protected TextBox txtPrimaryAdmin;
        protected TextBox txtSecondaryAdmin;

        protected Button btnCreate;
        protected Button btnCancel;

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

            if (!IsPostBack)
            {
                string prefix = SPAdminExtensionsHelper.DetectFarmDbPrefix();
                hfFarmPrefix.Value = prefix;
                txtSqlServer.Text = SPAdminExtensionsHelper.DetectDefaultSqlServer();
                txtNewDbName.Text = (string.IsNullOrEmpty(prefix) ? "" : prefix) + "WSS_Content_NewSite";
                txtWarnSites.Text = "0";
                txtMaxSites.Text = "1";

                try
                {
                    if (SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.Web.CurrentUser != null)
                    {
                        string curLogin = SPContext.Current.Web.CurrentUser.LoginName;
                        int pipeIdx = curLogin.LastIndexOf('|');
                        txtPrimaryAdmin.Text = (pipeIdx >= 0 && pipeIdx < curLogin.Length - 1)
                            ? curLogin.Substring(pipeIdx + 1)
                            : curLogin;
                    }
                    else if (User != null && User.Identity != null)
                    {
                        txtPrimaryAdmin.Text = User.Identity.Name;
                    }
                }
                catch { }

                PopulateWebApplications();
                PopulateLanguages();
                PopulateTemplates();
                RestoreSavedFormStateIfPresent();
                UpdateSiteModePanels();
                UpdateManagedPathInputState();
                UpdateDbModePanels();
                ShowCreatedQueryBannerIfPresent();
            }
        }

        private void ApplyLocalizedControls()
        {
            if (litPageTitle != null) litPageTitle.Text = R("SitePageTitle");
            if (litPageHeading != null) litPageHeading.Text = R("SitePageTitle");
            if (litPageDesc != null) litPageDesc.Text = R("SitePageDesc");
            if (btnCreate != null) btnCreate.Text = SPAdminExtensionsHelper.ResRaw("SiteBtnCreate");
            if (btnCancel != null) btnCancel.Text = SPAdminExtensionsHelper.ResRaw("SiteBtnBack");

            if (rblSiteMode != null && rblSiteMode.Items.Count >= 2)
            {
                rblSiteMode.Items[0].Text = SPAdminExtensionsHelper.ResRaw("SiteOptHnsc");
                rblSiteMode.Items[1].Text = SPAdminExtensionsHelper.ResRaw("SiteOptPath");
            }
            if (rblDbMode != null && rblDbMode.Items.Count >= 2)
            {
                rblDbMode.Items[0].Text = SPAdminExtensionsHelper.ResRaw("SiteOptNewDb");
                rblDbMode.Items[1].Text = SPAdminExtensionsHelper.ResRaw("SiteOptExistingDb");
            }
        }

        private void ShowCreatedQueryBannerIfPresent()
        {
            if (string.Equals(Request.QueryString["created"], "1", StringComparison.OrdinalIgnoreCase))
            {
                string url = Request.QueryString["url"] ?? "";
                string db = Request.QueryString["db"] ?? "";
                bool isHnsc = string.Equals(Request.QueryString["hnsc"], "1", StringComparison.OrdinalIgnoreCase);
                bool newDb = string.Equals(Request.QueryString["newdb"], "1", StringComparison.OrdinalIgnoreCase);

                StringBuilder sb = new StringBuilder();
                sb.Append("<strong>").Append(R("SiteCreatedOk")).Append("</strong><br/>");
                sb.Append(R("SiteLblSiteUrl"));
                if (url.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || url.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
                {
                    string safeUrl = SPAdminExtensionsHelper.HtmlEncode(url);
                    sb.Append("<a href=\"").Append(safeUrl).Append("\" target=\"_blank\">").Append(safeUrl).Append("</a>");
                }
                else
                {
                    sb.Append(SPAdminExtensionsHelper.HtmlEncode(url));
                }
                sb.Append("<br/>");
                sb.Append(R(newDb ? "SiteLblNewDbCreated" : "SiteLblDbUsed"));
                sb.Append("<code>").Append(SPAdminExtensionsHelper.HtmlEncode(db)).Append("</code>");

                if (isHnsc)
                {
                    string hostOnly = "";
                    Uri uParsed;
                    if (Uri.TryCreate(url, UriKind.Absolute, out uParsed)) { hostOnly = uParsed.Host; }
                    sb.Append("<br/><span style='color:#444;'>");
                    sb.Append(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("SiteHnscTip", hostOnly)));
                    sb.Append("</span>");
                }
                ShowBanner(sb.ToString(), true);
            }
        }

        private void ShowBanner(string htmlMessage, bool isSuccess)
        {
            pnlMessage.Visible = true;
            pnlMessage.CssClass = isSuccess ? "spext-banner spext-ok" : "spext-banner spext-err";
            litMessage.Text = htmlMessage;
        }

        private void PopulateWebApplications()
        {
            ddlWebApp.Items.Clear();
            SPWebService contentSvc = SPWebService.ContentService;
            if (contentSvc == null) return;

            foreach (SPWebApplication wa in contentSvc.WebApplications)
            {
                if (wa == null || wa.IsAdministrationWebApplication) continue;
                string defUrl = "";
                try { defUrl = wa.GetResponseUri(SPUrlZone.Default).AbsoluteUri.TrimEnd('/'); } catch { }
                string label = string.Format(
                    CultureInfo.InvariantCulture,
                    "{0} — {1} ({2} DB)",
                    string.IsNullOrEmpty(wa.DisplayName) ? wa.Name : wa.DisplayName,
                    defUrl,
                    wa.ContentDatabases.Count);
                ddlWebApp.Items.Add(new ListItem(label, wa.Id.ToString()));
            }

            if (ddlWebApp.Items.Count > 0)
            {
                ddlWebApp.SelectedIndex = 0;
                PopulateWebAppDependents();
            }
        }

        private SPWebApplication GetSelectedWebApplication()
        {
            Guid waId;
            if (string.IsNullOrEmpty(ddlWebApp.SelectedValue) || !Guid.TryParse(ddlWebApp.SelectedValue, out waId))
            {
                return null;
            }
            SPWebService contentSvc = SPWebService.ContentService;
            return contentSvc != null ? contentSvc.WebApplications[waId] : null;
        }

        private void PopulateWebAppDependents()
        {
            ddlManagedPath.Items.Clear();
            ddlExistingDb.Items.Clear();
            litWebAppInfo.Text = "";

            SPWebApplication wa = GetSelectedWebApplication();
            if (wa == null) return;

            string defUrl = "";
            try { defUrl = wa.GetResponseUri(SPUrlZone.Default).AbsoluteUri.TrimEnd('/'); } catch { }
            litPathBaseUrl.Text = SPAdminExtensionsHelper.HtmlEncode(defUrl);

            string authLabel = wa.UseClaimsAuthentication ? "Claims" : "Classic";
            litWebAppInfo.Text = SPAdminExtensionsHelper.HtmlEncode(string.Format(
                CultureInfo.InvariantCulture,
                "{0} | {1} | {2}: {3}",
                defUrl,
                authLabel,
                SPAdminExtensionsHelper.ResRaw("SiteLblContentDbs"),
                wa.ContentDatabases.Count));

            foreach (SPPrefix pfx in wa.Prefixes)
            {
                if (pfx == null) continue;
                string pName = string.IsNullOrEmpty(pfx.Name) ? "/" : ("/" + pfx.Name.Trim('/') + "/");
                bool isWildcard = (pfx.PrefixType == SPPrefixType.WildcardInclusion);
                string modeStr = isWildcard ? "Wildcard" : "Explicit";
                string valToken = (isWildcard ? "W|" : "E|") + (pfx.Name ?? "").Trim('/');
                ddlManagedPath.Items.Add(new ListItem(pName + " (" + modeStr + ")", valToken));
            }
            ListItem sitesItem = ddlManagedPath.Items.FindByValue("W|sites");
            if (sitesItem != null)
            {
                ddlManagedPath.SelectedValue = "W|sites";
            }
            else
            {
                foreach (ListItem li in ddlManagedPath.Items)
                {
                    if (li.Value.StartsWith("W|", StringComparison.Ordinal))
                    {
                        ddlManagedPath.SelectedValue = li.Value;
                        break;
                    }
                }
            }
            UpdateManagedPathInputState();

            string sitesWord = SPAdminExtensionsHelper.ResRaw("SiteLblSitesCount");
            foreach (SPContentDatabase db in wa.ContentDatabases)
            {
                if (db == null) continue;
                string dbLabel = string.Format(
                    CultureInfo.InvariantCulture,
                    "{0} [{1}: {2}/{3}, {4}]",
                    db.Name,
                    sitesWord,
                    db.CurrentSiteCount,
                    db.MaximumSiteCount,
                    db.Status);
                ddlExistingDb.Items.Add(new ListItem(dbLabel, db.Id.ToString()));
            }
        }

        private void PopulateLanguages()
        {
            ddlLanguage.Items.Clear();
            int compatLevel = 15;
            try
            {
                if (SPFarm.Local != null && SPFarm.Local.BuildVersion != null && SPFarm.Local.BuildVersion.Major >= 15)
                {
                    compatLevel = SPFarm.Local.BuildVersion.Major;
                }
            }
            catch { }
            SPLanguageCollection langs = SPLanguageSettings.GetGlobalInstalledLanguages(compatLevel);
            if (langs != null)
            {
                foreach (SPLanguage lang in langs)
                {
                    ddlLanguage.Items.Add(new ListItem(
                        string.Format(CultureInfo.InvariantCulture, "{0} ({1})", lang.DisplayName, lang.LCID),
                        lang.LCID.ToString(CultureInfo.InvariantCulture)));
                }
            }
            string curLcidStr = SPAdminExtensionsHelper.GetCurrentUiLcid().ToString(CultureInfo.InvariantCulture);
            if (ddlLanguage.Items.FindByValue(curLcidStr) != null)
            {
                ddlLanguage.SelectedValue = curLcidStr;
            }
            else if (ddlLanguage.Items.FindByValue("1033") != null)
            {
                ddlLanguage.SelectedValue = "1033";
            }
        }

        private void PopulateTemplates()
        {
            ddlTemplate.Items.Clear();
            uint lcid = 1033;
            uint.TryParse(ddlLanguage.SelectedValue, out lcid);

            SPWebTemplateCollection templates = null;
            try
            {
                if (SPContext.Current != null && SPContext.Current.Site != null)
                {
                    templates = SPContext.Current.Site.GetWebTemplates(lcid);
                }
            }
            catch { }

            if (templates != null)
            {
                List<ListItem> items = new List<ListItem>();
                foreach (SPWebTemplate tpl in templates)
                {
                    if (tpl == null || tpl.IsHidden || tpl.Name.StartsWith("GLOBAL", StringComparison.OrdinalIgnoreCase)) continue;
                    string text = string.Format(CultureInfo.InvariantCulture, "{0} ({1})", tpl.Title, tpl.Name);
                    items.Add(new ListItem(text, tpl.Name));
                }
                items.Sort((a, b) => string.Compare(a.Text, b.Text, StringComparison.CurrentCultureIgnoreCase));
                foreach (ListItem li in items)
                {
                    ddlTemplate.Items.Add(li);
                }
            }

            if (ddlTemplate.Items.Count == 0)
            {
                ddlTemplate.Items.Add(new ListItem("Team Site (STS#0)", "STS#0"));
                ddlTemplate.Items.Add(new ListItem("Blank Site (STS#1)", "STS#1"));
                ddlTemplate.Items.Add(new ListItem("Blog (BLOG#0)", "BLOG#0"));
            }

            ListItem teamSite = ddlTemplate.Items.FindByValue("STS#0");
            if (teamSite != null) ddlTemplate.SelectedValue = "STS#0";
        }

        private void UpdateSiteModePanels()
        {
            bool isHnsc = string.Equals(rblSiteMode.SelectedValue, "HNSC", StringComparison.OrdinalIgnoreCase);
            pnlHnscUrl.Visible = isHnsc;
            pnlPathUrl.Visible = !isHnsc;
            UpdateManagedPathInputState();
        }

        private bool IsSelectedManagedPathWildcard()
        {
            string raw = ddlManagedPath != null ? (ddlManagedPath.SelectedValue ?? "") : "";
            return raw.StartsWith("W|", StringComparison.Ordinal);
        }

        private string GetSelectedManagedPathName()
        {
            string raw = ddlManagedPath != null ? (ddlManagedPath.SelectedValue ?? "") : "";
            if (raw.StartsWith("W|", StringComparison.Ordinal) || raw.StartsWith("E|", StringComparison.Ordinal))
            {
                return raw.Substring(2).Trim('/');
            }
            return raw.Trim('/');
        }

        private void UpdateManagedPathInputState()
        {
            if (txtRelativePath == null) return;
            bool isWildcard = IsSelectedManagedPathWildcard();
            txtRelativePath.Enabled = isWildcard;
            if (!isWildcard)
            {
                txtRelativePath.Text = "";
                txtRelativePath.Style["background"] = "#f1f3f5";
            }
            else
            {
                txtRelativePath.Style.Remove("background");
            }
        }

        private void RestoreSavedFormStateIfPresent()
        {
            string fk = (Request.QueryString["fk"] ?? "").Trim();
            if (string.IsNullOrEmpty(fk)) return;
            string cacheKey = "spext_siteform_" + fk;
            Dictionary<string, string> saved = HttpRuntime.Cache.Remove(cacheKey) as Dictionary<string, string>;
            if (saved == null) return;

            string v;
            if (saved.TryGetValue("waId", out v) && ddlWebApp.Items.FindByValue(v) != null)
            {
                ddlWebApp.SelectedValue = v;
                PopulateWebAppDependents();
            }
            if (saved.TryGetValue("siteMode", out v) && rblSiteMode.Items.FindByValue(v) != null) rblSiteMode.SelectedValue = v;
            if (saved.TryGetValue("hnscUrl", out v)) txtHnscUrl.Text = v;
            if (saved.TryGetValue("managedPath", out v) && ddlManagedPath.Items.FindByValue(v) != null) ddlManagedPath.SelectedValue = v;
            if (saved.TryGetValue("relPath", out v)) txtRelativePath.Text = v;
            if (saved.TryGetValue("dbMode", out v) && rblDbMode.Items.FindByValue(v) != null) rblDbMode.SelectedValue = v;
            if (saved.TryGetValue("sqlServer", out v)) txtSqlServer.Text = v;
            if (saved.TryGetValue("newDbName", out v)) txtNewDbName.Text = v;
            if (saved.TryGetValue("warnSites", out v)) txtWarnSites.Text = v;
            if (saved.TryGetValue("maxSites", out v)) txtMaxSites.Text = v;
            if (saved.TryGetValue("existingDb", out v) && ddlExistingDb.Items.FindByValue(v) != null) ddlExistingDb.SelectedValue = v;
            if (saved.TryGetValue("title", out v)) txtSiteTitle.Text = v;
            if (saved.TryGetValue("desc", out v)) txtSiteDescription.Text = v;
            if (saved.TryGetValue("lcid", out v) && ddlLanguage.Items.FindByValue(v) != null)
            {
                ddlLanguage.SelectedValue = v;
                PopulateTemplates();
            }
            if (saved.TryGetValue("template", out v) && ddlTemplate.Items.FindByValue(v) != null) ddlTemplate.SelectedValue = v;
            if (saved.TryGetValue("admin1", out v)) txtPrimaryAdmin.Text = v;
            if (saved.TryGetValue("admin2", out v)) txtSecondaryAdmin.Text = v;
        }

        private string SaveCurrentFormStateToCache()
        {
            string fk = Guid.NewGuid().ToString("N");
            Dictionary<string, string> state = new Dictionary<string, string>
            {
                { "waId", ddlWebApp.SelectedValue ?? "" },
                { "siteMode", rblSiteMode.SelectedValue ?? "HNSC" },
                { "hnscUrl", txtHnscUrl.Text ?? "" },
                { "managedPath", ddlManagedPath.SelectedValue ?? "" },
                { "relPath", txtRelativePath.Text ?? "" },
                { "dbMode", rblDbMode.SelectedValue ?? "NEW" },
                { "sqlServer", txtSqlServer.Text ?? "" },
                { "newDbName", txtNewDbName.Text ?? "" },
                { "warnSites", txtWarnSites.Text ?? "0" },
                { "maxSites", txtMaxSites.Text ?? "1" },
                { "existingDb", ddlExistingDb.SelectedValue ?? "" },
                { "title", txtSiteTitle.Text ?? "" },
                { "desc", txtSiteDescription.Text ?? "" },
                { "lcid", ddlLanguage.SelectedValue ?? "1033" },
                { "template", ddlTemplate.SelectedValue ?? "STS#0" },
                { "admin1", txtPrimaryAdmin.Text ?? "" },
                { "admin2", txtSecondaryAdmin.Text ?? "" }
            };
            HttpRuntime.Cache.Insert(
                "spext_siteform_" + fk,
                state,
                null,
                DateTime.UtcNow.AddMinutes(5),
                Cache.NoSlidingExpiration);
            return fk;
        }

        private void UpdateDbModePanels()
        {
            bool isNewDb = string.Equals(rblDbMode.SelectedValue, "NEW", StringComparison.OrdinalIgnoreCase);
            pnlNewDb.Visible = isNewDb;
            pnlExistingDb.Visible = !isNewDb;
        }

        protected void ddlWebApp_SelectedIndexChanged(object sender, EventArgs e)
        {
            PopulateWebAppDependents();
            PopulateTemplates();
        }

        protected void ddlLanguage_SelectedIndexChanged(object sender, EventArgs e)
        {
            PopulateTemplates();
        }

        protected void ddlManagedPath_SelectedIndexChanged(object sender, EventArgs e)
        {
            UpdateManagedPathInputState();
        }

        protected void rblSiteMode_SelectedIndexChanged(object sender, EventArgs e)
        {
            UpdateSiteModePanels();
        }

        protected void rblDbMode_SelectedIndexChanged(object sender, EventArgs e)
        {
            UpdateDbModePanels();
        }

        protected void btnCancel_Click(object sender, EventArgs e)
        {
            SPUtility.Redirect("/applications.aspx", SPRedirectFlags.Default, Context);
        }

        protected void btnCreate_Click(object sender, EventArgs e)
        {
            SPAdminExtensionsHelper.EnsureFarmAdministrator();
            if (!SPUtility.ValidateFormDigest())
            {
                ShowBanner(R("ErrFormDigest"), false);
                return;
            }

            SPWebApplication wa = GetSelectedWebApplication();
            if (wa == null)
            {
                ShowBanner(R("SiteErrSelectWebApp"), false);
                return;
            }

            bool isHnsc = string.Equals(rblSiteMode.SelectedValue, "HNSC", StringComparison.OrdinalIgnoreCase);
            bool isNewDb = string.Equals(rblDbMode.SelectedValue, "NEW", StringComparison.OrdinalIgnoreCase);

            string targetSiteUrl;
            string fullCheckUrl;
            if (isHnsc)
            {
                targetSiteUrl = (txtHnscUrl.Text ?? "").Trim().TrimEnd('/');
                Uri parsedUri;
                if (!Uri.TryCreate(targetSiteUrl, UriKind.Absolute, out parsedUri) ||
                    (!parsedUri.Scheme.Equals("http", StringComparison.OrdinalIgnoreCase) &&
                     !parsedUri.Scheme.Equals("https", StringComparison.OrdinalIgnoreCase)))
                {
                    ShowBanner(R("SiteErrInvalidHnscUrl"), false);
                    return;
                }
                fullCheckUrl = targetSiteUrl;
            }
            else
            {
                bool isWildcard = IsSelectedManagedPathWildcard();
                string prefixVal = GetSelectedManagedPathName();
                string relVal = (txtRelativePath.Text ?? "").Trim().Trim('/');
                if (!isWildcard && !string.IsNullOrEmpty(relVal))
                {
                    string dispPfx = string.IsNullOrEmpty(prefixVal) ? "/" : ("/" + prefixVal + "/");
                    ShowBanner(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("SiteErrExplicitNoSuffix", dispPfx, relVal)), false);
                    return;
                }
                if (!isWildcard)
                {
                    targetSiteUrl = string.IsNullOrEmpty(prefixVal) ? "/" : ("/" + prefixVal);
                }
                else if (string.IsNullOrEmpty(prefixVal) && string.IsNullOrEmpty(relVal))
                {
                    targetSiteUrl = "/";
                }
                else if (string.IsNullOrEmpty(prefixVal))
                {
                    targetSiteUrl = "/" + relVal;
                }
                else if (string.IsNullOrEmpty(relVal))
                {
                    targetSiteUrl = "/" + prefixVal;
                }
                else
                {
                    targetSiteUrl = "/" + prefixVal + "/" + relVal;
                }

                string waBase = "";
                try { waBase = wa.GetResponseUri(SPUrlZone.Default).AbsoluteUri.TrimEnd('/'); } catch { }
                fullCheckUrl = targetSiteUrl == "/" ? (waBase + "/") : (waBase + targetSiteUrl);
            }

            string siteTitle = (txtSiteTitle.Text ?? "").Trim();
            if (string.IsNullOrEmpty(siteTitle))
            {
                ShowBanner(R("SiteErrTitleRequired"), false);
                return;
            }
            string siteDesc = (txtSiteDescription.Text ?? "").Trim();

            string primaryAdmin = (txtPrimaryAdmin.Text ?? "").Trim();
            string secondaryAdmin = (txtSecondaryAdmin.Text ?? "").Trim();
            if (string.IsNullOrEmpty(primaryAdmin))
            {
                ShowBanner(R("SiteErrPrimaryAdminRequired"), false);
                return;
            }

            uint lcid = 1033;
            uint.TryParse(ddlLanguage.SelectedValue, out lcid);
            string templateName = ddlTemplate.SelectedValue;

            string sqlServer = (txtSqlServer.Text ?? "").Trim();
            string newDbName = (txtNewDbName.Text ?? "").Trim();
            int warnSites = 0;
            int maxSites = 1;
            Guid existingDbId = Guid.Empty;

            if (isNewDb)
            {
                if (string.IsNullOrEmpty(sqlServer))
                {
                    ShowBanner(R("SiteErrSqlServerRequired"), false);
                    return;
                }
                if (!SPAdminExtensionsHelper.IsValidSqlDbName(newDbName))
                {
                    ShowBanner(R("SiteErrInvalidDbName"), false);
                    return;
                }
                if (!int.TryParse((txtWarnSites.Text ?? "").Trim(), out warnSites) || warnSites < 0)
                {
                    warnSites = 0;
                }
                if (!int.TryParse((txtMaxSites.Text ?? "").Trim(), out maxSites) || maxSites < 1)
                {
                    maxSites = 1;
                }
                if (warnSites >= maxSites)
                {
                    ShowBanner(R("SiteErrWarnGeMax"), false);
                    return;
                }
            }
            else
            {
                if (string.IsNullOrEmpty(ddlExistingDb.SelectedValue) || !Guid.TryParse(ddlExistingDb.SelectedValue, out existingDbId))
                {
                    ShowBanner(R("SiteErrSelectExistingDb"), false);
                    return;
                }
            }

            Guid waId = wa.Id;

            // Pre-flight validation BEFORE entering SPLongOperation or creating any Content DB
            // (keeps all form fields intact and avoids creating/rolling back unnecessary SQL databases)
            string preflightErr = null;
            SPSecurity.RunWithElevatedPrivileges(delegate
            {
                try
                {
                    Uri chkUri;
                    if (Uri.TryCreate(fullCheckUrl, UriKind.Absolute, out chkUri))
                    {
                        if (SPSite.Exists(chkUri))
                        {
                            preflightErr = SPAdminExtensionsHelper.ResFormat("SiteErrUrlAlreadyExists", fullCheckUrl.TrimEnd('/'));
                            return;
                        }
                    }
                    if (isNewDb && SPWebService.ContentService != null)
                    {
                        foreach (SPWebApplication wChk in SPWebService.ContentService.WebApplications)
                        {
                            if (wChk == null) continue;
                            foreach (SPContentDatabase dChk in wChk.ContentDatabases)
                            {
                                if (dChk != null && string.Equals(dChk.Name, newDbName, StringComparison.OrdinalIgnoreCase))
                                {
                                    preflightErr = SPAdminExtensionsHelper.ResFormat("SiteErrDbAlreadyExists", newDbName);
                                    return;
                                }
                            }
                        }
                    }
                }
                catch { }
            });
            if (!string.IsNullOrEmpty(preflightErr))
            {
                ShowBanner("<strong>" + R("LblErrorPrefix") + "</strong>" + SPAdminExtensionsHelper.HtmlEncode(preflightErr), false);
                return;
            }

            string formKey = SaveCurrentFormStateToCache();
            string createdUrl = "";
            string usedDbName = "";
            string failureMessage = null;
            string rollbackNote = SPAdminExtensionsHelper.ResFormat("SiteErrRollbackNote", newDbName);

            using (SPLongOperation longOp = new SPLongOperation(this))
            {
                longOp.LeadingHTML = R("SiteLongOpTitle");
                longOp.TrailingHTML = R("SiteLongOpSub");
                longOp.Begin();

                SPSecurity.RunWithElevatedPrivileges(delegate
                {
                    SPContentDatabase newlyCreatedDb = null;
                    SPWebApplication elevWa = null;
                    try
                    {
                        elevWa = SPWebService.ContentService.WebApplications[waId];
                        if (elevWa == null)
                        {
                            throw new InvalidOperationException("Selected Web Application could not be found.");
                        }

                        SPContentDatabase targetDb;
                        if (isNewDb)
                        {
                            foreach (SPContentDatabase chkDb in elevWa.ContentDatabases)
                            {
                                if (chkDb != null && string.Equals(chkDb.Name, newDbName, StringComparison.OrdinalIgnoreCase))
                                {
                                    throw new InvalidOperationException("Content database '" + newDbName + "' already exists on this Web Application.");
                                }
                            }
                            targetDb = elevWa.ContentDatabases.Add(
                                sqlServer,
                                newDbName,
                                null,
                                null,
                                warnSites,
                                maxSites,
                                0);
                            newlyCreatedDb = targetDb;
                        }
                        else
                        {
                            targetDb = elevWa.ContentDatabases[existingDbId];
                            if (targetDb == null)
                            {
                                throw new InvalidOperationException("Selected Content Database was not found.");
                            }
                        }

                        usedDbName = targetDb.Name;

                        string secondaryOrNull = string.IsNullOrEmpty(secondaryAdmin) ? null : secondaryAdmin;
                        using (SPSite newSite = targetDb.Sites.Add(
                            targetSiteUrl,
                            siteTitle,
                            siteDesc,
                            lcid,
                            templateName,
                            primaryAdmin,
                            primaryAdmin,
                            null,
                            secondaryOrNull,
                            secondaryOrNull,
                            null,
                            isHnsc))
                        {
                            createdUrl = newSite.Url;
                        }
                    }
                    catch (Exception ex)
                    {
                        failureMessage = ex.GetBaseException().Message;
                        if (newlyCreatedDb != null)
                        {
                            try
                            {
                                Guid delId = newlyCreatedDb.Id;
                                string dropSrv = newlyCreatedDb.Server;
                                string dropName = newlyCreatedDb.Name;
                                if (newlyCreatedDb.CurrentSiteCount == 0)
                                {
                                    bool detached = false;
                                    if (elevWa != null)
                                    {
                                        try { elevWa.ContentDatabases.Delete(delId); detached = true; }
                                        catch (SqlException delEx)
                                        {
                                            if (delEx.Number == 229 && (delEx.Message ?? "").IndexOf("SiteCounts", StringComparison.OrdinalIgnoreCase) >= 0) { detached = true; }
                                        }
                                        catch { }
                                    }
                                    if (!detached)
                                    {
                                        try { newlyCreatedDb.Delete(); } catch { }
                                    }
                                    SqlConnection.ClearAllPools();
                                    TryDropEmptySqlDatabase(dropSrv, dropName);
                                    failureMessage += rollbackNote;
                                }
                            }
                            catch { }
                        }
                    }
                });

                if (string.IsNullOrEmpty(failureMessage))
                {
                    HttpRuntime.Cache.Remove("spext_siteform_" + formKey);
                    string redir = string.Format(
                        CultureInfo.InvariantCulture,
                        "/_admin/SPAdminExtensions/CreateSiteWithDb.aspx?created=1&url={0}&db={1}&hnsc={2}&newdb={3}",
                        SPHttpUtility.UrlKeyValueEncode(createdUrl),
                        SPHttpUtility.UrlKeyValueEncode(usedDbName),
                        isHnsc ? "1" : "0",
                        isNewDb ? "1" : "0");
                    longOp.End(redir);
                }
                else
                {
                    string errRedir = string.Format(
                        CultureInfo.InvariantCulture,
                        "/_admin/SPAdminExtensions/CreateSiteWithDb.aspx?err={0}&fk={1}",
                        SPHttpUtility.UrlKeyValueEncode(failureMessage),
                        SPHttpUtility.UrlKeyValueEncode(formKey));
                    longOp.End(errRedir);
                }
            }
        }

        private static void TryDropEmptySqlDatabase(string sqlServer, string dbName)
        {
            if (string.IsNullOrWhiteSpace(sqlServer) || string.IsNullOrWhiteSpace(dbName)) return;
            try
            {
                SqlConnectionStringBuilder csb = new SqlConnectionStringBuilder();
                csb.DataSource = sqlServer.Trim();
                csb.InitialCatalog = "master";
                csb.IntegratedSecurity = true;
                csb.ConnectTimeout = 5;
                csb.Pooling = false;
                string safeDb = dbName.Trim().Replace("]", "]]");
                using (SqlConnection conn = new SqlConnection(csb.ConnectionString))
                {
                    conn.Open();
                    using (SqlCommand cmd = conn.CreateCommand())
                    {
                        cmd.CommandTimeout = 15;
                        cmd.CommandText = "IF DB_ID(@db) IS NOT NULL BEGIN ALTER DATABASE [" + safeDb + "] SET SINGLE_USER WITH ROLLBACK IMMEDIATE; DROP DATABASE [" + safeDb + "]; END";
                        cmd.Parameters.AddWithValue("@db", dbName.Trim());
                        cmd.ExecuteNonQuery();
                    }
                }
            }
            catch { }
        }

        protected override void OnPreRender(EventArgs e)
        {
            base.OnPreRender(e);
            if (!IsPostBack && !string.IsNullOrEmpty(Request.QueryString["err"]))
            {
                ShowBanner("<strong>" + R("LblErrorPrefix") + "</strong>" +
                    SPAdminExtensionsHelper.HtmlEncode(Request.QueryString["err"]), false);
            }
        }
    }
}
