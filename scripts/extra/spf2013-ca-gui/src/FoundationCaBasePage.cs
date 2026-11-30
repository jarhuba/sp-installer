using System;
using System.Web;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace SPF2013.CentralAdminGui
{
    public abstract class FoundationCaBasePage : LayoutsPageBase
    {
        protected override bool RequireSiteAdministrator
        {
            get { return true; }
        }

        protected override bool AllowAnonymousAccess
        {
            get { return false; }
        }

        protected override void OnInit(EventArgs e)
        {
            base.OnInit(e);
            EnsureFarmAdminAccess();
        }

        protected void EnsureFarmAdminAccess()
        {
            SPFarm farm = SPFarm.Local;
            if (farm == null || !farm.CurrentUserIsAdministrator(true))
            {
                SPUtility.HandleAccessDenied(new UnauthorizedAccessException("Farm Administrator privileges are required to access this page."));
            }
        }

        protected void ValidatePostSecurity()
        {
            EnsureFarmAdminAccess();
            if (!SPUtility.ValidateFormDigest())
            {
                throw new SPException("The security validation for this page is invalid. Please refresh the page and try again.");
            }
        }

        protected string BuildStatusQueryUrl(string pagePath, string okMessage, string errMessage)
        {
            if (!string.IsNullOrEmpty(okMessage))
            {
                return pagePath + "?ok=" + HttpUtility.UrlEncode(okMessage);
            }
            if (!string.IsNullOrEmpty(errMessage))
            {
                string trimmed = errMessage.Length > 600 ? errMessage.Substring(0, 600) : errMessage;
                return pagePath + "?err=" + HttpUtility.UrlEncode(trimmed);
            }
            return pagePath;
        }
    }
}
