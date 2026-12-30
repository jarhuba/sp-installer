using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace SPAdminExtensions
{
    public sealed class PowerShellExecResult
    {
        public bool Success { get; set; }
        public string Output { get; set; }
        public string ErrorText { get; set; }
    }

    public static class SPAdminExtensionsHelper
    {
        private const string ResourceFile = "SPAdminExtensions";
        private static readonly Regex ValidSqlNameRegex = new Regex(@"^[A-Za-z0-9_.\-]{1,120}$", RegexOptions.Compiled);
        private static readonly Regex NonSlugRegex = new Regex(@"[^A-Za-z0-9]+", RegexOptions.Compiled);

        public static uint GetCurrentUiLcid()
        {
            try
            {
                if (CultureInfo.CurrentUICulture != null && CultureInfo.CurrentUICulture.LCID > 0)
                {
                    return (uint)CultureInfo.CurrentUICulture.LCID;
                }
            }
            catch { }
            try
            {
                if (SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.Web.Language > 0)
                {
                    return SPContext.Current.Web.Language;
                }
            }
            catch { }
            return 1033;
        }

        public static string ResRaw(string key)
        {
            if (string.IsNullOrEmpty(key)) return "";
            uint lcid = GetCurrentUiLcid();
            string token = "$Resources:" + ResourceFile + "," + key + ";";
            try
            {
                string val = SPUtility.GetLocalizedString(token, ResourceFile, lcid);
                if (!string.IsNullOrEmpty(val) && !string.Equals(val, token, StringComparison.Ordinal))
                {
                    return val;
                }
                if (lcid != 1033)
                {
                    string fb = SPUtility.GetLocalizedString(token, ResourceFile, 1033);
                    if (!string.IsNullOrEmpty(fb) && !string.Equals(fb, token, StringComparison.Ordinal))
                    {
                        return fb;
                    }
                }
            }
            catch { }
            return key;
        }

        public static string Res(string key)
        {
            return SPHttpUtility.HtmlEncode(ResRaw(key));
        }

        public static string ResFormat(string key, params object[] args)
        {
            string fmt = ResRaw(key);
            if (args == null || args.Length == 0) return fmt;
            try
            {
                return string.Format(CultureInfo.CurrentUICulture, fmt, args);
            }
            catch
            {
                return fmt;
            }
        }

        public static void EnsureFarmAdministrator()
        {
            SPFarm farm = SPFarm.Local;
            if (farm == null || !farm.CurrentUserIsAdministrator())
            {
                SPUtility.HandleAccessDenied(new UnauthorizedAccessException(
                    "Access denied. Farm Administrator privileges are required."));
            }
        }

        public static string DetectFarmDbPrefix()
        {
            try
            {
                SPAdministrationWebApplication ca = SPAdministrationWebApplication.Local;
                if (ca != null && ca.ContentDatabases != null && ca.ContentDatabases.Count > 0)
                {
                    string adminDbName = (ca.ContentDatabases[0].Name ?? "").Trim();
                    if (adminDbName.EndsWith("_AdminContent", StringComparison.OrdinalIgnoreCase) && adminDbName.Length > 13)
                    {
                        string prefix = adminDbName.Substring(0, adminDbName.Length - 12);
                        if (!prefix.Equals("SharePoint_", StringComparison.OrdinalIgnoreCase))
                        {
                            return prefix;
                        }
                    }
                }
                SPWebService contentSvc = SPWebService.ContentService;
                if (contentSvc != null)
                {
                    foreach (SPWebApplication wa in contentSvc.WebApplications)
                    {
                        if (wa == null || wa.IsAdministrationWebApplication) continue;
                        foreach (SPContentDatabase cdb in wa.ContentDatabases)
                        {
                            if (cdb == null || string.IsNullOrEmpty(cdb.Name)) continue;
                            int idx = cdb.Name.IndexOf("_WSS_Content", StringComparison.OrdinalIgnoreCase);
                            if (idx > 0)
                            {
                                return cdb.Name.Substring(0, idx + 1);
                            }
                        }
                    }
                }
            }
            catch { }
            return "";
        }

        public static string DetectDefaultSqlServer()
        {
            try
            {
                SPAdministrationWebApplication ca = SPAdministrationWebApplication.Local;
                if (ca != null && ca.ContentDatabases != null && ca.ContentDatabases.Count > 0 &&
                    !string.IsNullOrEmpty(ca.ContentDatabases[0].Server))
                {
                    return ca.ContentDatabases[0].Server.Trim();
                }
                SPWebService contentSvc = SPWebService.ContentService;
                if (contentSvc != null)
                {
                    foreach (SPWebApplication wa in contentSvc.WebApplications)
                    {
                        if (wa != null && wa.ContentDatabases != null && wa.ContentDatabases.Count > 0 &&
                            !string.IsNullOrEmpty(wa.ContentDatabases[0].Server))
                        {
                            return wa.ContentDatabases[0].Server.Trim();
                        }
                    }
                }
            }
            catch { }
            return "sql-server";
        }

        public static string DetectDefaultAppDomain()
        {
            try
            {
                string dnsDom = System.Net.NetworkInformation.IPGlobalProperties.GetIPGlobalProperties().DomainName;
                if (!string.IsNullOrEmpty(dnsDom))
                {
                    return "apps." + dnsDom.Trim().ToLowerInvariant();
                }
            }
            catch { }
            return "apps.contoso.local";
        }

        public static bool IsValidSqlDbName(string name)
        {
            return !string.IsNullOrWhiteSpace(name) && ValidSqlNameRegex.IsMatch(name.Trim());
        }

        public static string BuildSuggestedContentDbName(string prefix, string siteUrlOrSlug)
        {
            string cleanSlug = "";
            if (!string.IsNullOrWhiteSpace(siteUrlOrSlug))
            {
                string raw = siteUrlOrSlug.Trim();
                Uri parsed;
                if (Uri.TryCreate(raw, UriKind.Absolute, out parsed))
                {
                    string hostPart = (parsed.Host ?? "").Trim();
                    string pathPart = (parsed.AbsolutePath ?? "").Trim('/');
                    if (!string.IsNullOrEmpty(pathPart))
                    {
                        string[] segs = pathPart.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
                        cleanSlug = segs.Length > 0 ? segs[segs.Length - 1] : hostPart;
                    }
                    else
                    {
                        int dotIdx = hostPart.IndexOf('.');
                        cleanSlug = dotIdx > 0 ? hostPart.Substring(0, dotIdx) : hostPart;
                    }
                }
                else
                {
                    cleanSlug = raw.Trim('/');
                }
                cleanSlug = NonSlugRegex.Replace(cleanSlug, "_").Trim('_');
            }
            if (string.IsNullOrEmpty(cleanSlug))
            {
                cleanSlug = "Site";
            }
            string basePrefix = string.IsNullOrEmpty(prefix) ? "" : prefix;
            string full = basePrefix + "WSS_Content_" + cleanSlug;
            return full.Length > 100 ? full.Substring(0, 100) : full;
        }

        public static string HtmlEncode(string value)
        {
            return SPHttpUtility.HtmlEncode(value ?? "");
        }

        private static string FormatPsLiteral(object value)
        {
            if (value == null) return "$null";
            if (value is bool) return ((bool)value) ? "$true" : "$false";
            if (value is int || value is long || value is uint || value is double || value is decimal)
            {
                return Convert.ToString(value, CultureInfo.InvariantCulture);
            }
            string s = Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
            return "'" + s.Replace("'", "''") + "'";
        }

        public static PowerShellExecResult RunSharePointPowerShell(string scriptBody, IDictionary<string, object> variables)
        {
            PowerShellExecResult result = new PowerShellExecResult
            {
                Success = false,
                Output = "",
                ErrorText = ""
            };

            // Run out-of-process in windows powershell.exe so SharePoint 2013's legacyCasModel="true"
            // ASP.NET AppDomain never triggers "Dynamic operations can only be performed in homogenous AppDomain".
            SPSecurity.RunWithElevatedPrivileges(delegate
            {
                StringBuilder fullScript = new StringBuilder();
                fullScript.AppendLine("$ErrorActionPreference = 'Stop'");
                fullScript.AppendLine("try {");
                fullScript.AppendLine("  if (-not (Get-PSSnapin -Name 'Microsoft.SharePoint.PowerShell' -ErrorAction SilentlyContinue)) {");
                fullScript.AppendLine("    Add-PSSnapin 'Microsoft.SharePoint.PowerShell' -ErrorAction Stop");
                fullScript.AppendLine("  }");
                if (variables != null)
                {
                    foreach (KeyValuePair<string, object> kv in variables)
                    {
                        if (string.IsNullOrWhiteSpace(kv.Key)) continue;
                        fullScript.Append("  $").Append(kv.Key.Trim()).Append(" = ").AppendLine(FormatPsLiteral(kv.Value));
                    }
                }
                fullScript.AppendLine(scriptBody ?? "");
                fullScript.AppendLine("} catch {");
                fullScript.AppendLine("  [Console]::Error.WriteLine($_.Exception.Message)");
                fullScript.AppendLine("  exit 1");
                fullScript.AppendLine("}");

                string winDir = Environment.GetEnvironmentVariable("SystemRoot") ?? @"C:\Windows";
                string psExe = Path.Combine(winDir, @"System32\WindowsPowerShell\v1.0\powershell.exe");
                string encoded = Convert.ToBase64String(Encoding.Unicode.GetBytes(fullScript.ToString()));

                StringBuilder outSb = new StringBuilder();
                StringBuilder errSb = new StringBuilder();
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo
                    {
                        FileName = psExe,
                        Arguments = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -EncodedCommand " + encoded,
                        UseShellExecute = false,
                        RedirectStandardOutput = true,
                        RedirectStandardError = true,
                        CreateNoWindow = true,
                        StandardOutputEncoding = Encoding.UTF8,
                        StandardErrorEncoding = Encoding.UTF8
                    };
                    using (Process proc = new Process())
                    {
                        proc.StartInfo = psi;
                        proc.OutputDataReceived += delegate(object sender, DataReceivedEventArgs e)
                        {
                            if (e.Data != null) { lock (outSb) { outSb.AppendLine(e.Data); } }
                        };
                        proc.ErrorDataReceived += delegate(object sender, DataReceivedEventArgs e)
                        {
                            if (e.Data != null) { lock (errSb) { errSb.AppendLine(e.Data); } }
                        };
                        proc.Start();
                        proc.BeginOutputReadLine();
                        proc.BeginErrorReadLine();
                        bool exited = proc.WaitForExit(900000); // 15 min max for Search provisioning
                        if (!exited)
                        {
                            try { proc.Kill(); } catch { }
                            result.Success = false;
                            result.ErrorText = "PowerShell operation timed out after 15 minutes.";
                            return;
                        }
                        proc.WaitForExit();
                        result.Output = outSb.ToString().Trim();
                        result.ErrorText = errSb.ToString().Trim();
                        result.Success = (proc.ExitCode == 0);
                        if (!result.Success && string.IsNullOrEmpty(result.ErrorText))
                        {
                            result.ErrorText = "PowerShell exited with code " + proc.ExitCode + ".";
                        }
                    }
                }
                catch (Exception ex)
                {
                    result.Success = false;
                    result.ErrorText = ex.GetBaseException().Message;
                }
            });

            return result;
        }
    }
}
