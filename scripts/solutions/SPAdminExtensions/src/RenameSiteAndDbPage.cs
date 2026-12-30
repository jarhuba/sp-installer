using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web;
using System.Web.Caching;
using System.Web.UI.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace SPAdminExtensions
{
    public class RenameSiteAndDbPage : LayoutsPageBase
    {
        private static readonly Regex ValidHostRegex = new Regex(@"^[A-Za-z0-9](?:[A-Za-z0-9\-]{0,61}[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9\-]{0,61}[A-Za-z0-9])?)*$", RegexOptions.Compiled);

        protected Literal litPageTitle;
        protected Literal litPageHeading;
        protected Literal litPageDesc;
        protected Panel pnlMessage;
        protected Literal litMessage;
        protected Panel pnlChecklist;
        protected Literal litChecklist;

        protected DropDownList ddlSite;
        protected Literal litSiteInfo;
        protected Panel pnlPathNotice;
        protected Literal litPathNotice;
        protected Panel pnlMultiSiteWarn;
        protected Literal litMultiSiteWarn;

        protected Literal litCurrentUrl;
        protected DropDownList ddlScheme;
        protected TextBox txtNewHost;
        protected Literal litPortAndPath;
        protected TextBox txtSiteTitle;

        protected HiddenField hfFarmPrefix;
        protected CheckBox chkRenameDb;
        protected Panel pnlRenameDb;
        protected Literal litCurDbInfo;
        protected TextBox txtNewDbName;

        protected CheckBox chkRecyclePool;
        protected Button btnApply;
        protected Button btnBack;

        protected override bool RequireSiteAdministrator { get { return false; } }

        protected string R(string key) { return SPAdminExtensionsHelper.Res(key); }

        private sealed class SiteMetaInfo
        {
            public Guid SiteId;
            public Guid WebAppId;
            public Guid ContentDbId;
            public string Url;
            public string Scheme;
            public string Host;
            public int Port;
            public string PathSuffix;
            public bool IsHnsc;
            public string Title;
            public string WebAppName;
            public string WebAppAuth;
            public bool WebAppUsesKerberos;
            public string AppPoolName;
            public string AppPoolAccount;
            public string IisSiteName;
            public string DbName;
            public string SqlServer;
            public int DbCurrentSites;
            public int DbWarnSites;
            public int DbMaxSites;
        }

        private sealed class RenameOutcomeInfo
        {
            public string OldUrl;
            public string NewUrl;
            public bool UrlChanged;
            public bool HostChanged;
            public bool SchemeChanged;
            public bool WasOldHttps;
            public bool IsNewHttps;
            public string OldHost;
            public string NewHost;
            public string OldTitle;
            public string NewTitle;
            public bool TitleChanged;
            public string OldDbName;
            public string NewDbName;
            public bool DbChanged;
            public int DbWarnSites;
            public int DbMaxSites;
            public string AppPoolName;
            public string AppPoolAccount;
            public string IisSiteName;
            public bool WebAppUsesKerberos;
            public bool RecycleRequested;
            public bool PoolRecycled;
            public string PoolRecycleNote;
        }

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
                hfFarmPrefix.Value = SPAdminExtensionsHelper.DetectFarmDbPrefix();
                PopulateSites();
                RestoreSavedFormStateIfPresent();
                BindSelectedSiteDetails(false);
                UpdateRenameDbPanel();
                ShowOutcomeFromCacheIfPresent();
            }
        }

        private void ApplyLocalizedControls()
        {
            if (litPageTitle != null) litPageTitle.Text = R("RenPageTitle");
            if (litPageHeading != null) litPageHeading.Text = R("RenPageTitle");
            if (litPageDesc != null) litPageDesc.Text = R("RenPageDesc");
            if (chkRenameDb != null) chkRenameDb.Text = SPAdminExtensionsHelper.ResRaw("RenChkRenameDb");
            if (chkRecyclePool != null) chkRecyclePool.Text = SPAdminExtensionsHelper.ResRaw("RenChkRecyclePool");
            if (btnApply != null) btnApply.Text = SPAdminExtensionsHelper.ResRaw("RenBtnApply");
            if (btnBack != null) btnBack.Text = SPAdminExtensionsHelper.ResRaw("RenBtnBack");
        }

        private void ShowBanner(string htmlMessage, bool isSuccess)
        {
            pnlMessage.Visible = true;
            pnlMessage.CssClass = isSuccess ? "spext-banner spext-ok" : "spext-banner spext-err";
            litMessage.Text = htmlMessage;
        }

        private List<SiteMetaInfo> LoadAllContentSites()
        {
            List<SiteMetaInfo> list = new List<SiteMetaInfo>();
            SPSecurity.RunWithElevatedPrivileges(delegate
            {
                SPWebService contentSvc = SPWebService.ContentService;
                if (contentSvc == null) return;

                foreach (SPWebApplication wa in contentSvc.WebApplications)
                {
                    if (wa == null || wa.IsAdministrationWebApplication) continue;
                    string waName = string.IsNullOrEmpty(wa.DisplayName) ? wa.Name : wa.DisplayName;
                    string authLabel = wa.UseClaimsAuthentication ? "Claims" : "Classic";
                    bool usesKerb = false;
                    try
                    {
                        SPIisSettings iisSet = wa.IisSettings[SPUrlZone.Default];
                        if (iisSet != null)
                        {
                            if (wa.UseClaimsAuthentication)
                            {
                                foreach (SPAuthenticationProvider prov in iisSet.ClaimsAuthenticationProviders)
                                {
                                    SPWindowsAuthenticationProvider wp = prov as SPWindowsAuthenticationProvider;
                                    if (wp != null && !wp.DisableKerberos) { usesKerb = true; break; }
                                }
                            }
                            else
                            {
                                usesKerb = !iisSet.DisableKerberos;
                            }
                        }
                    }
                    catch { }

                    string poolName = (wa.ApplicationPool != null && !string.IsNullOrEmpty(wa.ApplicationPool.Name)) ? wa.ApplicationPool.Name : "";
                    string poolAcct = (wa.ApplicationPool != null && !string.IsNullOrEmpty(wa.ApplicationPool.Username)) ? wa.ApplicationPool.Username : "";
                    string iisSiteName = waName;
                    try
                    {
                        SPIisSettings defIis = wa.IisSettings[SPUrlZone.Default];
                        if (defIis != null && !string.IsNullOrEmpty(defIis.ServerComment))
                        {
                            iisSiteName = defIis.ServerComment;
                        }
                    }
                    catch { }

                    foreach (SPContentDatabase cdb in wa.ContentDatabases)
                    {
                        if (cdb == null) continue;
                        foreach (SPSite s in cdb.Sites)
                        {
                            if (s == null) continue;
                            try
                            {
                                string sUrl = (s.Url ?? "").TrimEnd('/');
                                Uri u;
                                string sch = "http";
                                string host = "";
                                int port = 80;
                                string pathSfx = "";
                                if (Uri.TryCreate(sUrl, UriKind.Absolute, out u))
                                {
                                    sch = u.Scheme.ToLowerInvariant();
                                    host = u.Host;
                                    port = u.IsDefaultPort ? -1 : u.Port;
                                    pathSfx = (u.AbsolutePath ?? "").TrimEnd('/');
                                    if (pathSfx == "/") pathSfx = "";
                                }
                                string sTitle = "";
                                try
                                {
                                    if (s.RootWeb != null) { sTitle = s.RootWeb.Title ?? ""; }
                                }
                                catch { }

                                SiteMetaInfo info = new SiteMetaInfo();
                                info.SiteId = s.ID;
                                info.WebAppId = wa.Id;
                                info.ContentDbId = cdb.Id;
                                info.Url = sUrl;
                                info.Scheme = sch;
                                info.Host = host;
                                info.Port = port;
                                info.PathSuffix = pathSfx;
                                info.IsHnsc = s.HostHeaderIsSiteName;
                                info.Title = sTitle;
                                info.WebAppName = waName;
                                info.WebAppAuth = authLabel + (usesKerb ? " / Kerberos" : " / NTLM");
                                info.WebAppUsesKerberos = usesKerb;
                                info.AppPoolName = poolName;
                                info.AppPoolAccount = poolAcct;
                                info.IisSiteName = iisSiteName;
                                info.DbName = cdb.Name ?? "";
                                info.SqlServer = cdb.Server ?? "";
                                info.DbCurrentSites = cdb.CurrentSiteCount;
                                info.DbWarnSites = cdb.WarningSiteCount;
                                info.DbMaxSites = cdb.MaximumSiteCount;
                                list.Add(info);
                            }
                            finally
                            {
                                try { s.Dispose(); } catch { }
                            }
                        }
                    }
                }
            });

            list.Sort(delegate(SiteMetaInfo a, SiteMetaInfo b)
            {
                if (a.IsHnsc != b.IsHnsc) return a.IsHnsc ? -1 : 1;
                return string.Compare(a.Url, b.Url, StringComparison.OrdinalIgnoreCase);
            });
            return list;
        }

        private SiteMetaInfo FindSiteMeta(Guid siteId)
        {
            if (siteId == Guid.Empty) return null;
            List<SiteMetaInfo> all = LoadAllContentSites();
            foreach (SiteMetaInfo item in all)
            {
                if (item.SiteId == siteId) return item;
            }
            return null;
        }

        private void PopulateSites()
        {
            ddlSite.Items.Clear();
            List<SiteMetaInfo> sites = LoadAllContentSites();
            string sitesWord = SPAdminExtensionsHelper.ResRaw("SiteLblSitesCount");

            foreach (SiteMetaInfo s in sites)
            {
                string tag = s.IsHnsc ? "[HNSC]" : "[Path]";
                string titlePart = string.IsNullOrEmpty(s.Title) ? "" : (" — " + s.Title);
                string label = string.Format(
                    CultureInfo.InvariantCulture,
                    "{0} {1}{2}  [DB: {3}, {4}: {5}]",
                    tag,
                    s.Url,
                    titlePart,
                    s.DbName,
                    sitesWord,
                    s.DbCurrentSites);
                ddlSite.Items.Add(new ListItem(label, s.SiteId.ToString()));
            }

            if (ddlSite.Items.Count == 0)
            {
                ddlSite.Items.Add(new ListItem(SPAdminExtensionsHelper.ResRaw("RenNoSites"), ""));
                btnApply.Enabled = false;
            }
            else
            {
                btnApply.Enabled = true;
                string qsSite = (Request.QueryString["siteId"] ?? "").Trim();
                if (!string.IsNullOrEmpty(qsSite) && ddlSite.Items.FindByValue(qsSite) != null)
                {
                    ddlSite.SelectedValue = qsSite;
                }
                else
                {
                    ddlSite.SelectedIndex = 0;
                }
            }
        }

        private void BindSelectedSiteDetails(bool overwriteInputs)
        {
            pnlPathNotice.Visible = false;
            pnlMultiSiteWarn.Visible = false;
            litSiteInfo.Text = "";
            litCurrentUrl.Text = "";
            litPortAndPath.Text = "";
            litCurDbInfo.Text = "";

            Guid sid;
            if (string.IsNullOrEmpty(ddlSite.SelectedValue) || !Guid.TryParse(ddlSite.SelectedValue, out sid))
            {
                return;
            }

            SiteMetaInfo meta = FindSiteMeta(sid);
            if (meta == null) return;

            string typeTxt = SPAdminExtensionsHelper.ResRaw(meta.IsHnsc ? "RenTypeHnsc" : "RenTypePath");
            litSiteInfo.Text = SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat(
                "RenInfoSummary",
                typeTxt,
                meta.WebAppName,
                meta.WebAppAuth,
                meta.DbName,
                meta.SqlServer,
                meta.DbCurrentSites,
                meta.DbMaxSites));

            litCurrentUrl.Text = "<code>" + SPAdminExtensionsHelper.HtmlEncode(meta.Url) + "</code>";
            string suffix = "";
            if (meta.Port > 0) suffix += ":" + meta.Port.ToString(CultureInfo.InvariantCulture);
            if (!string.IsNullOrEmpty(meta.PathSuffix)) suffix += meta.PathSuffix;
            litPortAndPath.Text = SPAdminExtensionsHelper.HtmlEncode(suffix);

            litCurDbInfo.Text = "<code>" + SPAdminExtensionsHelper.HtmlEncode(meta.DbName) + "</code> (" +
                SPAdminExtensionsHelper.HtmlEncode(meta.SqlServer) + ")";

            ddlScheme.Enabled = meta.IsHnsc;
            txtNewHost.Enabled = meta.IsHnsc;
            if (!meta.IsHnsc)
            {
                pnlPathNotice.Visible = true;
                litPathNotice.Text = R("RenPathUrlNotice");
                txtNewHost.Style["background"] = "#f1f3f5";
            }
            else
            {
                txtNewHost.Style.Remove("background");
            }

            if (meta.DbCurrentSites > 1)
            {
                pnlMultiSiteWarn.Visible = true;
                litMultiSiteWarn.Text = SPAdminExtensionsHelper.HtmlEncode(
                    SPAdminExtensionsHelper.ResFormat("RenMultiSiteDbWarn", meta.DbName, meta.DbCurrentSites));
            }

            if (overwriteInputs || string.IsNullOrEmpty(txtNewHost.Text))
            {
                if (ddlScheme.Items.FindByValue(meta.Scheme) != null)
                {
                    ddlScheme.SelectedValue = meta.Scheme;
                }
                txtNewHost.Text = meta.Host;
                txtSiteTitle.Text = meta.Title;
                txtNewDbName.Text = meta.DbName;
            }
        }

        private void UpdateRenameDbPanel()
        {
            if (pnlRenameDb != null && chkRenameDb != null)
            {
                pnlRenameDb.Visible = chkRenameDb.Checked;
            }
        }

        protected void ddlSite_SelectedIndexChanged(object sender, EventArgs e)
        {
            BindSelectedSiteDetails(true);
            UpdateRenameDbPanel();
        }

        protected void chkRenameDb_CheckedChanged(object sender, EventArgs e)
        {
            UpdateRenameDbPanel();
            if (chkRenameDb.Checked)
            {
                Guid sid;
                if (Guid.TryParse(ddlSite.SelectedValue, out sid))
                {
                    SiteMetaInfo meta = FindSiteMeta(sid);
                    if (meta != null && string.Equals((txtNewDbName.Text ?? "").Trim(), meta.DbName, StringComparison.OrdinalIgnoreCase))
                    {
                        string targetHost = (txtNewHost.Text ?? "").Trim();
                        if (!string.IsNullOrEmpty(targetHost) && !string.Equals(targetHost, meta.Host, StringComparison.OrdinalIgnoreCase))
                        {
                            txtNewDbName.Text = SPAdminExtensionsHelper.BuildSuggestedContentDbName(hfFarmPrefix.Value, "http://" + targetHost);
                        }
                    }
                }
            }
        }

        protected void btnBack_Click(object sender, EventArgs e)
        {
            SPUtility.Redirect("/applications.aspx", SPRedirectFlags.Default, Context);
        }

        private string SaveCurrentFormStateToCache()
        {
            string fk = Guid.NewGuid().ToString("N");
            Dictionary<string, string> state = new Dictionary<string, string>
            {
                { "siteId", ddlSite.SelectedValue ?? "" },
                { "scheme", ddlScheme.SelectedValue ?? "http" },
                { "newHost", txtNewHost.Text ?? "" },
                { "title", txtSiteTitle.Text ?? "" },
                { "renameDb", chkRenameDb.Checked ? "1" : "0" },
                { "newDbName", txtNewDbName.Text ?? "" },
                { "recycle", chkRecyclePool.Checked ? "1" : "0" }
            };
            HttpRuntime.Cache.Insert(
                "spext_renameform_" + fk,
                state,
                null,
                DateTime.UtcNow.AddMinutes(5),
                Cache.NoSlidingExpiration);
            return fk;
        }

        private void RestoreSavedFormStateIfPresent()
        {
            string fk = (Request.QueryString["fk"] ?? "").Trim();
            if (string.IsNullOrEmpty(fk)) return;
            Dictionary<string, string> saved = HttpRuntime.Cache.Remove("spext_renameform_" + fk) as Dictionary<string, string>;
            if (saved == null) return;

            string v;
            if (saved.TryGetValue("siteId", out v) && ddlSite.Items.FindByValue(v) != null) ddlSite.SelectedValue = v;
            if (saved.TryGetValue("scheme", out v) && ddlScheme.Items.FindByValue(v) != null) ddlScheme.SelectedValue = v;
            if (saved.TryGetValue("newHost", out v)) txtNewHost.Text = v;
            if (saved.TryGetValue("title", out v)) txtSiteTitle.Text = v;
            if (saved.TryGetValue("renameDb", out v)) chkRenameDb.Checked = (v == "1");
            if (saved.TryGetValue("newDbName", out v)) txtNewDbName.Text = v;
            if (saved.TryGetValue("recycle", out v)) chkRecyclePool.Checked = (v == "1");
        }

        private void ShowOutcomeFromCacheIfPresent()
        {
            if (!string.Equals(Request.QueryString["done"], "1", StringComparison.OrdinalIgnoreCase)) return;
            string rk = (Request.QueryString["rk"] ?? "").Trim();
            if (string.IsNullOrEmpty(rk)) return;
            RenameOutcomeInfo res = HttpRuntime.Cache.Get("spext_renameres_" + rk) as RenameOutcomeInfo;
            if (res == null)
            {
                ShowBanner("<strong>" + R("RenDoneBanner") + "</strong>", true);
                return;
            }

            StringBuilder okSb = new StringBuilder();
            okSb.Append("<strong>").Append(R("RenDoneBanner")).Append("</strong><ul style='margin:6px 0 0 18px;padding:0;'>");
            if (res.UrlChanged)
            {
                okSb.Append("<li>").Append(SPAdminExtensionsHelper.HtmlEncode(
                    SPAdminExtensionsHelper.ResFormat("RenResUrlChanged", res.OldUrl, res.NewUrl))).Append(" &mdash; <a href=\"")
                    .Append(SPAdminExtensionsHelper.HtmlEncode(res.NewUrl)).Append("\" target=\"_blank\">")
                    .Append(SPAdminExtensionsHelper.HtmlEncode(res.NewUrl)).Append("</a></li>");
            }
            else
            {
                okSb.Append("<li>").Append(SPAdminExtensionsHelper.HtmlEncode(
                    SPAdminExtensionsHelper.ResFormat("RenResUrlUnchanged", res.NewUrl))).Append("</li>");
            }
            if (res.TitleChanged)
            {
                okSb.Append("<li>").Append(SPAdminExtensionsHelper.HtmlEncode(
                    SPAdminExtensionsHelper.ResFormat("RenResTitleChanged", res.OldTitle, res.NewTitle))).Append("</li>");
            }
            if (res.DbChanged)
            {
                okSb.Append("<li>").Append(SPAdminExtensionsHelper.HtmlEncode(
                    SPAdminExtensionsHelper.ResFormat("RenResDbChanged", res.OldDbName, res.NewDbName, res.DbWarnSites, res.DbMaxSites))).Append("</li>");
            }
            if (res.RecycleRequested && !string.IsNullOrEmpty(res.AppPoolName))
            {
                if (res.PoolRecycled)
                {
                    okSb.Append("<li>").Append(SPAdminExtensionsHelper.HtmlEncode(
                        SPAdminExtensionsHelper.ResFormat("RenResPoolRecycled", res.AppPoolName))).Append("</li>");
                }
                else
                {
                    okSb.Append("<li>").Append(SPAdminExtensionsHelper.HtmlEncode(
                        SPAdminExtensionsHelper.ResFormat("RenResPoolNote", res.AppPoolName, res.PoolRecycleNote ?? ""))).Append("</li>");
                }
            }
            okSb.Append("</ul>");
            ShowBanner(okSb.ToString(), true);

            // Render tailored IIS / DNS / Kerberos SPN / Search checklist
            if (res.UrlChanged || res.DbChanged || !res.PoolRecycled)
            {
                StringBuilder chk = new StringBuilder();
                chk.Append("<div class='spext-sec'>");
                chk.Append("<div class='spext-sec-hdr'>").Append(R("RenChecklistTitle")).Append("</div>");
                chk.Append("<div class='spext-sec-body'><ol class='spext-chklist'>");

                if (res.HostChanged)
                {
                    chk.Append("<li>").Append(SPAdminExtensionsHelper.HtmlEncode(
                        SPAdminExtensionsHelper.ResFormat("RenChkDnsStep", res.NewHost))).Append("</li>");

                    string acct = string.IsNullOrEmpty(res.AppPoolAccount) ? "DOMAIN\\sp-apppool" : res.AppPoolAccount;
                    chk.Append("<li>").Append(SPAdminExtensionsHelper.HtmlEncode(
                        SPAdminExtensionsHelper.ResFormat("RenChkSpnStep", res.NewHost)));
                    chk.Append("<pre class='spext-pre'>");
                    chk.Append("setspn.exe -S HTTP/").Append(SPAdminExtensionsHelper.HtmlEncode(res.NewHost)).Append(" ").Append(SPAdminExtensionsHelper.HtmlEncode(acct)).Append("\r\n");
                    if (!string.IsNullOrEmpty(res.OldHost))
                    {
                        chk.Append("# Optional (if old host is no longer used):\r\nsetspn.exe -D HTTP/").Append(SPAdminExtensionsHelper.HtmlEncode(res.OldHost)).Append(" ").Append(SPAdminExtensionsHelper.HtmlEncode(acct));
                    }
                    chk.Append("</pre>");
                    chk.Append("<a class='spext-link-btn' href='/_admin/SPAdminExtensions/KerberosDiagnostics.aspx'>")
                       .Append(R("RenBtnOpenKerbDiag")).Append("</a></li>");
                }

                if (res.IsNewHttps && (res.SchemeChanged || res.HostChanged))
                {
                    chk.Append("<li>").Append(SPAdminExtensionsHelper.HtmlEncode(
                        SPAdminExtensionsHelper.ResFormat("RenChkIisHttpsStep", res.NewHost, res.IisSiteName))).Append("</li>");
                }

                if ((res.IsNewHttps || res.WasOldHttps) && (res.SchemeChanged || res.HostChanged))
                {
                    StringBuilder psRedir = new StringBuilder();
                    psRedir.AppendLine("Import-Module WebAdministration");
                    if (res.IsNewHttps)
                    {
                        psRedir.AppendLine("New-WebBinding -Name \"SP-HTTPS-Redirect\" -Protocol http -IPAddress \"*\" -Port 80 -HostHeader \"" + res.NewHost + "\"");
                    }
                    if (res.WasOldHttps && (res.HostChanged || !res.IsNewHttps) && !string.IsNullOrEmpty(res.OldHost))
                    {
                        psRedir.AppendLine("Remove-WebBinding -Name \"SP-HTTPS-Redirect\" -Protocol http -Port 80 -HostHeader \"" + res.OldHost + "\"");
                    }
                    chk.Append("<li>").Append(R("RenChkRedirectStep"));
                    chk.Append("<pre class='spext-pre'>").Append(SPAdminExtensionsHelper.HtmlEncode(psRedir.ToString().TrimEnd())).Append("</pre></li>");
                }

                if (!res.PoolRecycled && !string.IsNullOrEmpty(res.AppPoolName))
                {
                    string psPool = "Import-Module WebAdministration\r\nRestart-WebAppPool -Name \"" + res.AppPoolName + "\"\r\nRestart-Service SPTimerV4";
                    chk.Append("<li><pre class='spext-pre'>").Append(SPAdminExtensionsHelper.HtmlEncode(psPool)).Append("</pre></li>");
                }

                if (res.UrlChanged)
                {
                    chk.Append("<li>").Append(R("RenChkSearchStep")).Append("</li>");
                }

                chk.Append("</ol></div></div>");
                pnlChecklist.Visible = true;
                litChecklist.Text = chk.ToString();
            }
        }

        protected void btnApply_Click(object sender, EventArgs e)
        {
            SPAdminExtensionsHelper.EnsureFarmAdministrator();
            if (!SPUtility.ValidateFormDigest())
            {
                ShowBanner(R("ErrFormDigest"), false);
                return;
            }

            Guid siteId;
            if (string.IsNullOrEmpty(ddlSite.SelectedValue) || !Guid.TryParse(ddlSite.SelectedValue, out siteId))
            {
                ShowBanner(R("RenErrSelectSite"), false);
                return;
            }

            SiteMetaInfo meta = FindSiteMeta(siteId);
            if (meta == null)
            {
                ShowBanner(R("RenErrSelectSite"), false);
                return;
            }

            // Compute requested URL change (HNSC only)
            string targetUrl = meta.Url;
            string targetScheme = meta.Scheme;
            string targetHost = meta.Host;
            if (meta.IsHnsc)
            {
                targetScheme = string.Equals(ddlScheme.SelectedValue, "https", StringComparison.OrdinalIgnoreCase) ? "https" : "http";
                targetHost = (txtNewHost.Text ?? "").Trim().TrimEnd('/').ToLowerInvariant();
                if (targetHost.StartsWith("http://", StringComparison.OrdinalIgnoreCase)) targetHost = targetHost.Substring(7);
                if (targetHost.StartsWith("https://", StringComparison.OrdinalIgnoreCase)) targetHost = targetHost.Substring(8);
                int sl = targetHost.IndexOf('/');
                if (sl >= 0) targetHost = targetHost.Substring(0, sl);
                targetHost = targetHost.Trim().TrimEnd('.');

                if (string.IsNullOrEmpty(targetHost) || !ValidHostRegex.IsMatch(targetHost))
                {
                    ShowBanner(R("RenErrInvalidHost"), false);
                    return;
                }

                string portPart = (meta.Port > 0 && !((targetScheme == "http" && meta.Port == 80) || (targetScheme == "https" && meta.Port == 443)))
                    ? (":" + meta.Port.ToString(CultureInfo.InvariantCulture))
                    : "";
                targetUrl = targetScheme + "://" + targetHost + portPart + meta.PathSuffix;
                Uri parsedTarget;
                if (!Uri.TryCreate(targetUrl, UriKind.Absolute, out parsedTarget) ||
                    (!parsedTarget.Scheme.Equals("http", StringComparison.OrdinalIgnoreCase) &&
                     !parsedTarget.Scheme.Equals("https", StringComparison.OrdinalIgnoreCase)))
                {
                    ShowBanner(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("RenErrInvalidUrl", targetUrl)), false);
                    return;
                }
            }

            bool urlChanged = meta.IsHnsc && !string.Equals(meta.Url, targetUrl, StringComparison.OrdinalIgnoreCase);
            bool hostChanged = meta.IsHnsc && !string.Equals(meta.Host, targetHost, StringComparison.OrdinalIgnoreCase);
            bool schemeChanged = meta.IsHnsc && !string.Equals(meta.Scheme, targetScheme, StringComparison.OrdinalIgnoreCase);

            string newTitle = (txtSiteTitle.Text ?? "").Trim();
            bool titleChanged = !string.IsNullOrEmpty(newTitle) && !string.Equals(meta.Title ?? "", newTitle, StringComparison.Ordinal);

            bool wantDbRename = chkRenameDb.Checked;
            string newDbName = wantDbRename ? (txtNewDbName.Text ?? "").Trim() : meta.DbName;
            bool dbChanged = wantDbRename && !string.Equals(meta.DbName, newDbName, StringComparison.OrdinalIgnoreCase);

            if (!urlChanged && !titleChanged && !dbChanged)
            {
                ShowBanner(R("RenErrNoChanges"), false);
                return;
            }

            if (dbChanged && !SPAdminExtensionsHelper.IsValidSqlDbName(newDbName))
            {
                ShowBanner(R("RenErrInvalidDbName"), false);
                return;
            }

            bool recycleRequested = chkRecyclePool.Checked;

            // Pre-flight checks BEFORE entering SPLongOperation or touching DB/site
            string preErr = null;
            SPSecurity.RunWithElevatedPrivileges(delegate
            {
                try
                {
                    if (urlChanged)
                    {
                        Uri uChk;
                        if (Uri.TryCreate(targetUrl, UriKind.Absolute, out uChk) && SPSite.Exists(uChk))
                        {
                            preErr = SPAdminExtensionsHelper.ResFormat("RenErrTargetExists", targetUrl);
                            return;
                        }
                    }

                    if (dbChanged)
                    {
                        if (SPWebService.ContentService != null)
                        {
                            foreach (SPWebApplication wChk in SPWebService.ContentService.WebApplications)
                            {
                                if (wChk == null) continue;
                                foreach (SPContentDatabase dChk in wChk.ContentDatabases)
                                {
                                    if (dChk != null && string.Equals(dChk.Name, newDbName, StringComparison.OrdinalIgnoreCase))
                                    {
                                        preErr = SPAdminExtensionsHelper.ResFormat("RenErrDbExistsInSp", newDbName);
                                        return;
                                    }
                                }
                            }
                        }

                        preErr = PreFlightSqlDbRename(meta.SqlServer, meta.DbName, newDbName);
                    }
                }
                catch (Exception ex)
                {
                    preErr = ex.GetBaseException().Message;
                }
            });

            if (!string.IsNullOrEmpty(preErr))
            {
                ShowBanner("<strong>" + R("LblErrorPrefix") + "</strong>" + SPAdminExtensionsHelper.HtmlEncode(preErr), false);
                return;
            }

            string formKey = SaveCurrentFormStateToCache();
            string failureMessage = null;
            RenameOutcomeInfo outcome = new RenameOutcomeInfo();
            outcome.OldUrl = meta.Url;
            outcome.NewUrl = targetUrl;
            outcome.UrlChanged = urlChanged;
            outcome.HostChanged = hostChanged;
            outcome.SchemeChanged = schemeChanged;
            outcome.WasOldHttps = string.Equals(meta.Scheme, "https", StringComparison.OrdinalIgnoreCase);
            outcome.IsNewHttps = string.Equals(targetScheme, "https", StringComparison.OrdinalIgnoreCase);
            outcome.OldHost = meta.Host;
            outcome.NewHost = targetHost;
            outcome.OldTitle = meta.Title;
            outcome.NewTitle = titleChanged ? newTitle : meta.Title;
            outcome.TitleChanged = titleChanged;
            outcome.OldDbName = meta.DbName;
            outcome.NewDbName = newDbName;
            outcome.DbChanged = dbChanged;
            outcome.DbWarnSites = meta.DbWarnSites;
            outcome.DbMaxSites = meta.DbMaxSites;
            outcome.AppPoolName = meta.AppPoolName;
            outcome.AppPoolAccount = meta.AppPoolAccount;
            outcome.IisSiteName = meta.IisSiteName;
            outcome.WebAppUsesKerberos = meta.WebAppUsesKerberos;
            outcome.RecycleRequested = recycleRequested;

            Guid waId = meta.WebAppId;
            Guid dbId = meta.ContentDbId;
            string sqlServer = meta.SqlServer;
            string oldDbName = meta.DbName;
            int currentSites = meta.DbCurrentSites;
            int warnSites = meta.DbWarnSites;
            int maxSites = meta.DbMaxSites;

            using (SPLongOperation longOp = new SPLongOperation(this))
            {
                longOp.LeadingHTML = R("RenLongOpTitle");
                longOp.TrailingHTML = R("RenLongOpSub");
                longOp.Begin();

                SPSecurity.RunWithElevatedPrivileges(delegate
                {
                    try
                    {
                        // Step 1: Rename HNSC URL and/or Site Title on the live mounted site first
                        if (urlChanged)
                        {
                            using (SPSite elevSite = new SPSite(siteId))
                            {
                                elevSite.Rename(new Uri(targetUrl));
                            }
                        }
                        if (titleChanged)
                        {
                            using (SPSite elevTitleSite = new SPSite(siteId))
                            {
                                if (elevTitleSite.RootWeb != null)
                                {
                                    elevTitleSite.RootWeb.Title = newTitle;
                                    elevTitleSite.RootWeb.Update();
                                }
                            }
                        }

                        // Step 2: Optional SQL Content Database rename (Dismount -> SQL MODIFY NAME -> Mount)
                        if (dbChanged)
                        {
                            SPWebApplication elevWa = SPWebService.ContentService.WebApplications[waId];
                            if (elevWa == null)
                            {
                                throw new InvalidOperationException("Target Web Application not found.");
                            }
                            SPContentDatabase elevDb = elevWa.ContentDatabases[dbId];
                            if (elevDb == null)
                            {
                                throw new InvalidOperationException("Target Content Database '" + oldDbName + "' not found.");
                            }

                            // 2a. Dismount from SharePoint (does NOT drop SQL data)
                            try
                            {
                                elevWa.ContentDatabases.Delete(dbId);
                            }
                            catch (SqlException delSqlEx)
                            {
                                // Known SP2013 CU bug: SPDataAccess only has SELECT (not DELETE) on ConfigDB.dbo.SiteCounts.
                                // SPContentDatabase.Delete() already removes the DB from SPWebApplication before executing the SiteCounts cleanup.
                                SPWebApplication verifyWa = SPWebService.ContentService.WebApplications[waId];
                                bool stillAttached = (verifyWa != null && verifyWa.ContentDatabases[dbId] != null);
                                if (delSqlEx.Number != 229 || stillAttached || (delSqlEx.Message ?? "").IndexOf("SiteCounts", StringComparison.OrdinalIgnoreCase) < 0)
                                {
                                    throw;
                                }
                            }

                            // Release pooled SQL connections in Central Admin (w3wp) and local Web App pool before SQL MODIFY NAME
                            SqlConnection.ClearAllPools();
                            if (recycleRequested && !string.IsNullOrEmpty(meta.AppPoolName))
                            {
                                string preRecNote;
                                TryRecycleLocalIisAppPool(meta.AppPoolName, out preRecNote);
                                Thread.Sleep(1000);
                            }

                            // 2b. Rename in SQL Server (single_user -> modify name -> multi_user)
                            bool sqlRenamed = false;
                            try
                            {
                                ExecuteSqlDbRename(sqlServer, oldDbName, newDbName);
                                sqlRenamed = true;
                                SqlConnection.ClearAllPools();

                                // 2c. Re-fetch Web Application and mount renamed DB with original site limits
                                int appliedWarn, appliedMax;
                                MountContentDatabasePreservingLimits(waId, sqlServer, newDbName, currentSites, warnSites, maxSites, out appliedWarn, out appliedMax);
                                outcome.DbWarnSites = appliedWarn;
                                outcome.DbMaxSites = appliedMax;
                            }
                            catch (Exception dbEx)
                            {
                                string origErr = dbEx.GetBaseException().Message;
                                // Rollback: restore SQL name if already renamed, ensure MULTI_USER, and re-mount original DB
                                try
                                {
                                    SqlConnection.ClearAllPools();
                                    if (sqlRenamed)
                                    {
                                        ExecuteSqlDbRename(sqlServer, newDbName, oldDbName);
                                    }
                                    else
                                    {
                                        TryEnsureMultiUser(sqlServer, oldDbName);
                                    }
                                    SqlConnection.ClearAllPools();
                                    int rbWarn, rbMax;
                                    MountContentDatabasePreservingLimits(waId, sqlServer, oldDbName, currentSites, warnSites, maxSites, out rbWarn, out rbMax);
                                    throw new InvalidOperationException(
                                        SPAdminExtensionsHelper.ResFormat("RenErrDbRollbackOk", origErr, oldDbName));
                                }
                                catch (InvalidOperationException)
                                {
                                    throw;
                                }
                                catch (Exception rbEx)
                                {
                                    throw new InvalidOperationException(
                                        SPAdminExtensionsHelper.ResFormat("RenErrDbRollbackFail", origErr, oldDbName, rbEx.GetBaseException().Message));
                                }
                            }
                        }

                        // Step 3: Refresh Web Application HNSC routing cache & optionally recycle local IIS AppPool
                        try
                        {
                            SPWebApplication refreshWa = SPWebService.ContentService.WebApplications[waId];
                            if (refreshWa != null)
                            {
                                refreshWa.Update();
                            }
                        }
                        catch { }

                        if (recycleRequested && !string.IsNullOrEmpty(meta.AppPoolName))
                        {
                            string recNote;
                            outcome.PoolRecycled = TryRecycleLocalIisAppPool(meta.AppPoolName, out recNote);
                            outcome.PoolRecycleNote = recNote;
                        }
                    }
                    catch (Exception ex)
                    {
                        failureMessage = ex.GetBaseException().Message;
                    }
                });

                if (string.IsNullOrEmpty(failureMessage))
                {
                    HttpRuntime.Cache.Remove("spext_renameform_" + formKey);
                    string rk = Guid.NewGuid().ToString("N");
                    HttpRuntime.Cache.Insert(
                        "spext_renameres_" + rk,
                        outcome,
                        null,
                        DateTime.UtcNow.AddMinutes(15),
                        Cache.NoSlidingExpiration);
                    string okRedir = string.Format(
                        CultureInfo.InvariantCulture,
                        "/_admin/SPAdminExtensions/RenameSiteAndDb.aspx?done=1&rk={0}&siteId={1}",
                        SPHttpUtility.UrlKeyValueEncode(rk),
                        SPHttpUtility.UrlKeyValueEncode(siteId.ToString()));
                    longOp.End(okRedir);
                }
                else
                {
                    string errRedir = string.Format(
                        CultureInfo.InvariantCulture,
                        "/_admin/SPAdminExtensions/RenameSiteAndDb.aspx?err={0}&fk={1}",
                        SPHttpUtility.UrlKeyValueEncode(failureMessage),
                        SPHttpUtility.UrlKeyValueEncode(formKey));
                    longOp.End(errRedir);
                }
            }
        }

        private static void MountContentDatabasePreservingLimits(
            Guid waId,
            string sqlServer,
            string dbName,
            int currentSites,
            int warnSites,
            int maxSites,
            out int appliedWarn,
            out int appliedMax)
        {
            // SPContentDatabaseCollection.Add() and SPContentDatabase.Update() strictly enforce
            // maximumSiteCount > existingSiteCount (unless unlimited=0) and warningSiteCount < maximumSiteCount.
            // When mounting a 1/1 isolated HNSC DB that already holds 1 site, SharePoint requires max >= 2.
            int effMax = (maxSites > 0 && maxSites <= currentSites) ? (currentSites + 1) : maxSites;
            int effWarn = (effMax > 0) ? Math.Min(Math.Max(0, warnSites), effMax - 1) : Math.Max(0, warnSites);
            SPWebApplication mountWa = SPWebService.ContentService.WebApplications[waId];
            SPContentDatabase mountedDb = mountWa.ContentDatabases.Add(sqlServer, dbName, null, null, effWarn, effMax, 0);
            appliedWarn = mountedDb != null ? mountedDb.WarningSiteCount : effWarn;
            appliedMax = mountedDb != null ? mountedDb.MaximumSiteCount : effMax;
        }

        private static SqlConnection OpenMasterSqlConnection(string sqlServer)
        {
            SqlConnectionStringBuilder csb = new SqlConnectionStringBuilder();
            csb.DataSource = sqlServer.Trim();
            csb.InitialCatalog = "master";
            csb.IntegratedSecurity = true;
            csb.ConnectTimeout = 10;
            csb.Pooling = false;
            SqlConnection conn = new SqlConnection(csb.ConnectionString);
            conn.Open();
            return conn;
        }

        private static string PreFlightSqlDbRename(string sqlServer, string oldDbName, string newDbName)
        {
            try
            {
                using (SqlConnection conn = OpenMasterSqlConnection(sqlServer))
                {
                    using (SqlCommand cmd = conn.CreateCommand())
                    {
                        cmd.CommandTimeout = 15;
                        cmd.CommandText = "SELECT DB_ID(@newDb) AS NewId, HAS_PERMS_BY_NAME(@oldDb, 'DATABASE', 'ALTER') AS CanAlter";
                        cmd.Parameters.AddWithValue("@newDb", newDbName.Trim());
                        cmd.Parameters.AddWithValue("@oldDb", oldDbName.Trim());
                        using (SqlDataReader rdr = cmd.ExecuteReader())
                        {
                            if (rdr.Read())
                            {
                                if (!rdr.IsDBNull(0))
                                {
                                    return SPAdminExtensionsHelper.ResFormat("RenErrDbExistsInSql", newDbName, sqlServer);
                                }
                                int canAlter = rdr.IsDBNull(1) ? 0 : Convert.ToInt32(rdr.GetValue(1), CultureInfo.InvariantCulture);
                                if (canAlter != 1)
                                {
                                    return SPAdminExtensionsHelper.ResFormat("RenErrDbNoAlterPerm", oldDbName, sqlServer);
                                }
                            }
                        }
                    }
                }
                return null;
            }
            catch (Exception ex)
            {
                return SPAdminExtensionsHelper.ResFormat("RenErrSqlProbeFailed", sqlServer, ex.GetBaseException().Message);
            }
        }

        private static void ExecuteSqlDbRename(string sqlServer, string oldDbName, string newDbName)
        {
            string safeOld = oldDbName.Trim().Replace("]", "]]");
            string safeNew = newDbName.Trim().Replace("]", "]]");
            Exception lastErr = null;
            for (int attempt = 1; attempt <= 3; attempt++)
            {
                try
                {
                    using (SqlConnection conn = OpenMasterSqlConnection(sqlServer))
                    {
                        bool renamedThisTry = false;
                        try
                        {
                            using (SqlCommand c1 = conn.CreateCommand())
                            {
                                c1.CommandTimeout = 30;
                                c1.CommandText = "SET DEADLOCK_PRIORITY HIGH; ALTER DATABASE [" + safeOld + "] SET SINGLE_USER WITH ROLLBACK IMMEDIATE;";
                                c1.ExecuteNonQuery();
                            }
                            using (SqlCommand c2 = conn.CreateCommand())
                            {
                                c2.CommandTimeout = 30;
                                c2.CommandText = "ALTER DATABASE [" + safeOld + "] MODIFY NAME = [" + safeNew + "];";
                                c2.ExecuteNonQuery();
                                renamedThisTry = true;
                            }
                            using (SqlCommand c3 = conn.CreateCommand())
                            {
                                c3.CommandTimeout = 30;
                                c3.CommandText = "ALTER DATABASE [" + safeNew + "] SET MULTI_USER;";
                                c3.ExecuteNonQuery();
                            }
                            return;
                        }
                        catch
                        {
                            try
                            {
                                string restoreTarget = renamedThisTry ? safeNew : safeOld;
                                using (SqlCommand cRec = conn.CreateCommand())
                                {
                                    cRec.CommandTimeout = 15;
                                    cRec.CommandText = "ALTER DATABASE [" + restoreTarget + "] SET MULTI_USER;";
                                    cRec.ExecuteNonQuery();
                                }
                            }
                            catch { }
                            throw;
                        }
                    }
                }
                catch (Exception ex)
                {
                    lastErr = ex;
                    if (attempt < 3)
                    {
                        SqlConnection.ClearAllPools();
                        Thread.Sleep(1500);
                    }
                }
            }
            if (lastErr != null) throw lastErr;
        }

        private static void TryEnsureMultiUser(string sqlServer, string dbName)
        {
            try
            {
                string safeDb = dbName.Trim().Replace("]", "]]");
                using (SqlConnection conn = OpenMasterSqlConnection(sqlServer))
                {
                    using (SqlCommand cmd = conn.CreateCommand())
                    {
                        cmd.CommandTimeout = 15;
                        cmd.CommandText = "IF DB_ID(@db) IS NOT NULL ALTER DATABASE [" + safeDb + "] SET MULTI_USER;";
                        cmd.Parameters.AddWithValue("@db", dbName.Trim());
                        cmd.ExecuteNonQuery();
                    }
                }
            }
            catch { }
        }

        private static bool TryRecycleLocalIisAppPool(string appPoolName, out string note)
        {
            note = "";
            if (string.IsNullOrWhiteSpace(appPoolName))
            {
                note = "No IIS Application Pool name.";
                return false;
            }
            try
            {
                string sysRoot = Environment.GetEnvironmentVariable("SystemRoot") ?? @"C:\Windows";
                string mwaPath = Path.Combine(sysRoot, @"System32\inetsrv\Microsoft.Web.Administration.dll");
                if (!File.Exists(mwaPath))
                {
                    note = "Microsoft.Web.Administration.dll not present on this server.";
                    return false;
                }
                Assembly mwaAsm = Assembly.LoadFrom(mwaPath);
                Type smType = mwaAsm.GetType("Microsoft.Web.Administration.ServerManager", true);
                object sm = Activator.CreateInstance(smType);
                try
                {
                    object pools = smType.GetProperty("ApplicationPools").GetValue(sm, null);
                    PropertyInfo idxProp = pools.GetType().GetProperty("Item", new Type[] { typeof(string) });
                    object pool = idxProp != null ? idxProp.GetValue(pools, new object[] { appPoolName }) : null;
                    if (pool == null)
                    {
                        note = "AppPool '" + appPoolName + "' not found on local IIS.";
                        return false;
                    }
                    MethodInfo recMethod = pool.GetType().GetMethod("Recycle", Type.EmptyTypes);
                    if (recMethod != null)
                    {
                        recMethod.Invoke(pool, null);
                        return true;
                    }
                    note = "Recycle method unavailable.";
                    return false;
                }
                finally
                {
                    IDisposable disp = sm as IDisposable;
                    if (disp != null) disp.Dispose();
                }
            }
            catch (Exception ex)
            {
                note = ex.GetBaseException().Message;
                return false;
            }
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
