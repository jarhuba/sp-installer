using System;
using System.Collections.Generic;
using System.DirectoryServices;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.NetworkInformation;
using System.Net.Sockets;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.UI.WebControls;
using System.Xml;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.Win32;

namespace SPAdminExtensions
{
    public class KerberosDiagnosticsPage : LayoutsPageBase
    {
        protected Literal litPageTitle;
        protected Literal litPageHeading;
        protected Literal litPageDesc;
        protected Panel pnlMessage;
        protected Literal litMessage;

        protected Literal litKpiStrip;
        protected Literal litWebAppsTable;
        protected Literal litHostsTable;
        protected Literal litSqlTable;

        protected Literal litCurrentUser;
        protected DropDownList ddlSpnAccount;
        protected Literal litSpnPermBanner;
        protected Panel pnlCallerCreds;
        protected TextBox txtCallerPwd;
        protected Literal litAccountSpnTable;
        protected TextBox txtNewSpn;
        protected Button btnAddSpn;
        protected Button btnAddMissingSpns;
        protected HiddenField hfMissingSpnsCsv;
        protected HiddenField hfDeleteSpn;
        protected Button btnHiddenDeleteSpn;

        protected DropDownList ddlTargetWebApp;
        protected Button btnEnableKerberos;
        protected Button btnSwitchNtlm;
        protected Button btnRefresh;
        protected Button btnBack;

        protected TextBox txtAdCommands;
        protected TextBox txtWfeCommands;

        protected override bool RequireSiteAdministrator { get { return false; } }

        protected string R(string key) { return SPAdminExtensionsHelper.Res(key); }
        protected string RJs(string key) { return SPHttpUtility.EcmaScriptStringLiteralEncode(SPAdminExtensionsHelper.ResRaw(key)); }

        #region DNS P/Invoke (A vs CNAME detection)
        private const ushort DNS_TYPE_CNAME = 0x0005;
        private const uint DNS_QUERY_BYPASS_CACHE = 0x00000008;

        [StructLayout(LayoutKind.Sequential)]
        private struct DnsRecordCname
        {
            public IntPtr pNext;
            public IntPtr pName;
            public ushort wType;
            public ushort wDataLength;
            public uint flags;
            public uint dwTtl;
            public uint dwReserved;
            public IntPtr pNameHost;
        }

        [DllImport("dnsapi.dll", EntryPoint = "DnsQuery_W", CharSet = CharSet.Unicode, SetLastError = true, ExactSpelling = true)]
        private static extern int DnsQuery(
            string pszName,
            ushort wType,
            uint options,
            IntPtr pExtra,
            ref IntPtr ppQueryResults,
            IntPtr pReserved);

        [DllImport("dnsapi.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern void DnsRecordListFree(IntPtr pRecordList, int freeType);

        private sealed class DnsLookupInfo
        {
            public bool Resolved;
            public bool IsCname;
            public string CnameTarget;
            public List<string> IpAddresses = new List<string>();
        }

        private static DnsLookupInfo ProbeHostDns(string hostName)
        {
            DnsLookupInfo info = new DnsLookupInfo();
            if (string.IsNullOrWhiteSpace(hostName)) return info;
            string cleanHost = hostName.Trim().TrimEnd('.');

            IntPtr ptr = IntPtr.Zero;
            try
            {
                int rc = DnsQuery(cleanHost, DNS_TYPE_CNAME, DNS_QUERY_BYPASS_CACHE, IntPtr.Zero, ref ptr, IntPtr.Zero);
                if (rc == 0 && ptr != IntPtr.Zero)
                {
                    IntPtr cur = ptr;
                    while (cur != IntPtr.Zero)
                    {
                        DnsRecordCname rec = (DnsRecordCname)Marshal.PtrToStructure(cur, typeof(DnsRecordCname));
                        if (rec.wType == DNS_TYPE_CNAME && rec.pNameHost != IntPtr.Zero)
                        {
                            string target = Marshal.PtrToStringUni(rec.pNameHost);
                            if (!string.IsNullOrEmpty(target))
                            {
                                info.IsCname = true;
                                info.CnameTarget = target.TrimEnd('.');
                                break;
                            }
                        }
                        cur = rec.pNext;
                    }
                }
            }
            catch { }
            finally
            {
                if (ptr != IntPtr.Zero)
                {
                    try { DnsRecordListFree(ptr, 1); } catch { }
                }
            }

            try
            {
                IPAddress[] addrs = Dns.GetHostAddresses(cleanHost);
                if (addrs != null)
                {
                    foreach (IPAddress ip in addrs)
                    {
                        if (ip != null && ip.AddressFamily == AddressFamily.InterNetwork)
                        {
                            string ipStr = ip.ToString();
                            if (!info.IpAddresses.Contains(ipStr)) info.IpAddresses.Add(ipStr);
                        }
                    }
                    if (info.IpAddresses.Count == 0)
                    {
                        foreach (IPAddress ip in addrs)
                        {
                            if (ip != null)
                            {
                                string ipStr = ip.ToString();
                                if (!info.IpAddresses.Contains(ipStr)) info.IpAddresses.Add(ipStr);
                            }
                        }
                    }
                }
                info.Resolved = info.IpAddresses.Count > 0;
            }
            catch
            {
                info.Resolved = false;
            }
            return info;
        }
        #endregion

        #region AD LDAP & IIS Helpers
        private sealed class AdAccountInfo
        {
            public bool Found;
            public string SamAccountName;
            public string DistinguishedName;
            public int EncTypes;
            public int UserAccountControl;
            public List<string> Spns = new List<string>();
            public List<string> AllowedToDelegate = new List<string>();
        }

        private sealed class IisWinAuthInfo
        {
            public bool Readable;
            public bool Enabled;
            public bool UseKernelMode = true;
            public bool UseAppPoolCredentials;
            public List<string> Providers = new List<string>();
        }

        private sealed class HostProbeRow
        {
            public string HostName;
            public string SampleUrl;
            public string WebAppName;
            public string TypeKey;
            public string ExpectedAccount;
            public bool WebAppUsesKerberos;
        }

        private static string EscapeLdapFilter(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";
            StringBuilder sb = new StringBuilder(input.Length + 8);
            foreach (char c in input)
            {
                switch (c)
                {
                    case '\\': sb.Append("\\5c"); break;
                    case '*': sb.Append("\\2a"); break;
                    case '(': sb.Append("\\28"); break;
                    case ')': sb.Append("\\29"); break;
                    case '\0': sb.Append("\\00"); break;
                    default: sb.Append(c); break;
                }
            }
            return sb.ToString();
        }

        private static string ExtractSamName(string accountName)
        {
            if (string.IsNullOrWhiteSpace(accountName)) return "";
            string s = accountName.Trim();
            int bs = s.IndexOf('\\');
            if (bs >= 0 && bs < s.Length - 1) s = s.Substring(bs + 1);
            int at = s.IndexOf('@');
            if (at > 0) s = s.Substring(0, at);
            return s.Trim();
        }

        private static bool SamNamesMatch(string a, string b)
        {
            string na = ExtractSamName(a).TrimEnd('$');
            string nb = ExtractSamName(b).TrimEnd('$');
            return !string.IsNullOrEmpty(na) && string.Equals(na, nb, StringComparison.OrdinalIgnoreCase);
        }

        private static string ResolveDefaultNamingContext(out string errorMessage)
        {
            errorMessage = null;
            string nc = null;
            string err = null;
            SPSecurity.RunWithElevatedPrivileges(delegate
            {
                try
                {
                    using (DirectoryEntry rootDse = new DirectoryEntry("LDAP://RootDSE"))
                    {
                        object v = rootDse.Properties["defaultNamingContext"].Value;
                        if (v != null) nc = v.ToString();
                    }
                }
                catch (Exception ex)
                {
                    err = ex.GetBaseException().Message;
                }
            });
            errorMessage = err;
            return nc;
        }

        private static AdAccountInfo QueryAdAccount(string baseDn, string accountName)
        {
            AdAccountInfo info = new AdAccountInfo();
            string sam = ExtractSamName(accountName);
            if (string.IsNullOrEmpty(baseDn) || string.IsNullOrEmpty(sam)) return info;
            string samNoDollar = sam.TrimEnd('$');

            SPSecurity.RunWithElevatedPrivileges(delegate
            {
                try
                {
                    using (DirectoryEntry root = new DirectoryEntry("LDAP://" + baseDn))
                    using (DirectorySearcher ds = new DirectorySearcher(root))
                    {
                        ds.Filter = string.Format(
                            CultureInfo.InvariantCulture,
                            "(|(sAMAccountName={0})(sAMAccountName={0}$))",
                            EscapeLdapFilter(samNoDollar));
                        ds.PropertiesToLoad.Add("sAMAccountName");
                        ds.PropertiesToLoad.Add("distinguishedName");
                        ds.PropertiesToLoad.Add("servicePrincipalName");
                        ds.PropertiesToLoad.Add("msDS-SupportedEncryptionTypes");
                        ds.PropertiesToLoad.Add("userAccountControl");
                        ds.PropertiesToLoad.Add("msDS-AllowedToDelegateTo");

                        SearchResult sr = ds.FindOne();
                        if (sr != null)
                        {
                            info.Found = true;
                            if (sr.Properties["sAMAccountName"].Count > 0) info.SamAccountName = Convert.ToString(sr.Properties["sAMAccountName"][0], CultureInfo.InvariantCulture);
                            if (sr.Properties["distinguishedName"].Count > 0) info.DistinguishedName = Convert.ToString(sr.Properties["distinguishedName"][0], CultureInfo.InvariantCulture);
                            if (sr.Properties["msDS-SupportedEncryptionTypes"].Count > 0)
                            {
                                int et;
                                if (int.TryParse(Convert.ToString(sr.Properties["msDS-SupportedEncryptionTypes"][0], CultureInfo.InvariantCulture), out et)) info.EncTypes = et;
                            }
                            if (sr.Properties["userAccountControl"].Count > 0)
                            {
                                int uac;
                                if (int.TryParse(Convert.ToString(sr.Properties["userAccountControl"][0], CultureInfo.InvariantCulture), out uac)) info.UserAccountControl = uac;
                            }
                            foreach (object spn in sr.Properties["servicePrincipalName"])
                            {
                                if (spn != null) info.Spns.Add(spn.ToString());
                            }
                            foreach (object del in sr.Properties["msDS-AllowedToDelegateTo"])
                            {
                                if (del != null) info.AllowedToDelegate.Add(del.ToString());
                            }
                        }
                    }
                }
                catch { }
            });
            return info;
        }

        private static List<string> QuerySpnOwners(string baseDn, string exactSpn)
        {
            List<string> owners = new List<string>();
            if (string.IsNullOrEmpty(baseDn) || string.IsNullOrEmpty(exactSpn)) return owners;

            SPSecurity.RunWithElevatedPrivileges(delegate
            {
                try
                {
                    using (DirectoryEntry root = new DirectoryEntry("LDAP://" + baseDn))
                    using (DirectorySearcher ds = new DirectorySearcher(root))
                    {
                        ds.Filter = "(servicePrincipalName=" + EscapeLdapFilter(exactSpn) + ")";
                        ds.PropertiesToLoad.Add("sAMAccountName");
                        ds.PropertiesToLoad.Add("cn");
                        using (SearchResultCollection results = ds.FindAll())
                        {
                            foreach (SearchResult sr in results)
                            {
                                string name = sr.Properties["sAMAccountName"].Count > 0
                                    ? Convert.ToString(sr.Properties["sAMAccountName"][0], CultureInfo.InvariantCulture)
                                    : (sr.Properties["cn"].Count > 0 ? Convert.ToString(sr.Properties["cn"][0], CultureInfo.InvariantCulture) : "?");
                                if (!owners.Contains(name)) owners.Add(name);
                            }
                        }
                    }
                }
                catch { }
            });
            return owners;
        }

        private static List<string> QuerySqlSpnsByHostPrefix(string baseDn, string sqlHostShort, string sqlHostFqdn)
        {
            List<string> found = new List<string>();
            if (string.IsNullOrEmpty(baseDn) || string.IsNullOrEmpty(sqlHostShort)) return found;

            SPSecurity.RunWithElevatedPrivileges(delegate
            {
                try
                {
                    using (DirectoryEntry root = new DirectoryEntry("LDAP://" + baseDn))
                    using (DirectorySearcher ds = new DirectorySearcher(root))
                    {
                        string f1 = "(servicePrincipalName=MSSQLSvc/" + EscapeLdapFilter(sqlHostShort) + "*)";
                        string f2 = (!string.IsNullOrEmpty(sqlHostFqdn) && !string.Equals(sqlHostShort, sqlHostFqdn, StringComparison.OrdinalIgnoreCase))
                            ? "(servicePrincipalName=MSSQLSvc/" + EscapeLdapFilter(sqlHostFqdn) + "*)"
                            : "";
                        ds.Filter = string.IsNullOrEmpty(f2) ? f1 : ("(|" + f1 + f2 + ")");
                        ds.PropertiesToLoad.Add("sAMAccountName");
                        ds.PropertiesToLoad.Add("servicePrincipalName");
                        using (SearchResultCollection results = ds.FindAll())
                        {
                            foreach (SearchResult sr in results)
                            {
                                string acct = sr.Properties["sAMAccountName"].Count > 0
                                    ? Convert.ToString(sr.Properties["sAMAccountName"][0], CultureInfo.InvariantCulture)
                                    : "?";
                                foreach (object spnObj in sr.Properties["servicePrincipalName"])
                                {
                                    string spn = spnObj != null ? spnObj.ToString() : "";
                                    if (spn.StartsWith("MSSQLSvc/", StringComparison.OrdinalIgnoreCase) &&
                                        (spn.IndexOf(sqlHostShort, StringComparison.OrdinalIgnoreCase) >= 0 ||
                                         (!string.IsNullOrEmpty(sqlHostFqdn) && spn.IndexOf(sqlHostFqdn, StringComparison.OrdinalIgnoreCase) >= 0)))
                                    {
                                        string entry = spn + " (" + acct + ")";
                                        if (!found.Contains(entry)) found.Add(entry);
                                    }
                                }
                            }
                        }
                    }
                }
                catch { }
            });
            return found;
        }

        private static XmlDocument LoadApplicationHostConfig()
        {
            string winDir = Environment.GetEnvironmentVariable("SystemRoot") ?? @"C:\Windows";
            string cfgPath = Path.Combine(winDir, @"System32\inetsrv\config\applicationHost.config");
            if (!File.Exists(cfgPath)) return null;

            try
            {
                XmlDocument doc = new XmlDocument();
                doc.XmlResolver = null;
                doc.Load(cfgPath);
                return doc;
            }
            catch { }

            XmlDocument elevDoc = null;
            SPSecurity.RunWithElevatedPrivileges(delegate
            {
                try
                {
                    XmlDocument d = new XmlDocument();
                    d.XmlResolver = null;
                    d.Load(cfgPath);
                    elevDoc = d;
                }
                catch { }
            });
            return elevDoc;
        }

        private static IisWinAuthInfo ParseIisWinAuth(XmlDocument appHostDoc, string iisSiteName)
        {
            IisWinAuthInfo info = new IisWinAuthInfo();
            if (appHostDoc == null || string.IsNullOrWhiteSpace(iisSiteName)) return info;
            info.Readable = true;

            XmlNode globalWin = appHostDoc.SelectSingleNode("/configuration/system.webServer/security/authentication/windowsAuthentication");
            ApplyWinAuthXmlNode(globalWin, info);

            XmlNodeList locs = appHostDoc.SelectNodes("/configuration/location");
            if (locs != null)
            {
                foreach (XmlNode loc in locs)
                {
                    XmlAttribute pathAttr = loc.Attributes != null ? loc.Attributes["path"] : null;
                    if (pathAttr != null && string.Equals(pathAttr.Value, iisSiteName, StringComparison.OrdinalIgnoreCase))
                    {
                        XmlNode siteWin = loc.SelectSingleNode("system.webServer/security/authentication/windowsAuthentication");
                        ApplyWinAuthXmlNode(siteWin, info);
                    }
                }
            }
            return info;
        }

        private static void ApplyWinAuthXmlNode(XmlNode node, IisWinAuthInfo info)
        {
            if (node == null) return;
            if (node.Attributes != null)
            {
                XmlAttribute aEn = node.Attributes["enabled"];
                if (aEn != null) { bool b; if (bool.TryParse(aEn.Value, out b)) info.Enabled = b; }

                XmlAttribute aKm = node.Attributes["useKernelMode"];
                if (aKm != null) { bool b; if (bool.TryParse(aKm.Value, out b)) info.UseKernelMode = b; }

                XmlAttribute aCred = node.Attributes["useAppPoolCredentials"];
                if (aCred != null) { bool b; if (bool.TryParse(aCred.Value, out b)) info.UseAppPoolCredentials = b; }
            }
            XmlNode provsNode = node.SelectSingleNode("providers");
            if (provsNode != null)
            {
                foreach (XmlNode child in provsNode.ChildNodes)
                {
                    if (child.NodeType != XmlNodeType.Element) continue;
                    if (string.Equals(child.Name, "clear", StringComparison.OrdinalIgnoreCase))
                    {
                        info.Providers.Clear();
                    }
                    else if (string.Equals(child.Name, "add", StringComparison.OrdinalIgnoreCase) && child.Attributes != null && child.Attributes["value"] != null)
                    {
                        string v = child.Attributes["value"].Value;
                        if (!string.IsNullOrEmpty(v) && !info.Providers.Contains(v)) info.Providers.Add(v);
                    }
                    else if (string.Equals(child.Name, "remove", StringComparison.OrdinalIgnoreCase) && child.Attributes != null && child.Attributes["value"] != null)
                    {
                        string v = child.Attributes["value"].Value;
                        info.Providers.RemoveAll(delegate(string s) { return string.Equals(s, v, StringComparison.OrdinalIgnoreCase); });
                    }
                }
            }
        }

        private static string ResolveSqlAliasTarget(string aliasOrServer)
        {
            if (string.IsNullOrWhiteSpace(aliasOrServer)) return "";
            string key = aliasOrServer.Trim();
            string raw = null;
            foreach (string regPath in new[] {
                @"SOFTWARE\Microsoft\MSSQLServer\Client\ConnectTo",
                @"SOFTWARE\WOW6432Node\Microsoft\MSSQLServer\Client\ConnectTo"
            })
            {
                try
                {
                    using (RegistryKey rk = Registry.LocalMachine.OpenSubKey(regPath, false))
                    {
                        if (rk != null)
                        {
                            object v = rk.GetValue(key);
                            if (v != null && !string.IsNullOrWhiteSpace(v.ToString()))
                            {
                                raw = v.ToString().Trim();
                                break;
                            }
                        }
                    }
                }
                catch { }
            }
            if (string.IsNullOrEmpty(raw)) return key;
            if (raw.StartsWith("DBMSSOCN,", StringComparison.OrdinalIgnoreCase))
            {
                return raw.Substring(9).Trim();
            }
            int comma = raw.IndexOf(',');
            return (comma >= 0 && comma < raw.Length - 1) ? raw.Substring(comma + 1).Trim() : raw;
        }

        private static string ExtractSqlHostName(string sqlTarget)
        {
            if (string.IsNullOrWhiteSpace(sqlTarget)) return "";
            string s = sqlTarget.Trim();
            int comma = s.IndexOf(',');
            if (comma > 0) s = s.Substring(0, comma);
            int slash = s.IndexOf('\\');
            if (slash > 0) s = s.Substring(0, slash);
            if (s == "." || string.Equals(s, "(local)", StringComparison.OrdinalIgnoreCase) || string.Equals(s, "localhost", StringComparison.OrdinalIgnoreCase))
            {
                return Environment.MachineName;
            }
            return s.Trim();
        }

        private static string DecodeEncTypes(int enc)
        {
            if (enc == 0) return "0";
            List<string> parts = new List<string>();
            if ((enc & 0x04) != 0) parts.Add("RC4");
            if ((enc & 0x08) != 0) parts.Add("AES128");
            if ((enc & 0x10) != 0) parts.Add("AES256");
            return parts.Count > 0 ? string.Join("+", parts.ToArray()) : enc.ToString(CultureInfo.InvariantCulture);
        }
        #endregion

        private static readonly Guid SpnAttributeGuid = new Guid("f3a64788-5306-11d1-a9c5-0000f80367c1");
        private static readonly Guid UserClassGuid = new Guid("bf967aba-0de6-11d0-a285-00aa003049e2");
        private static readonly Regex ValidSpnRegex = new Regex(@"^[A-Za-z0-9][A-Za-z0-9._\-]{0,63}/[A-Za-z0-9._\-]+(?::[A-Za-z0-9._\-]+)?(?:/[A-Za-z0-9._\-]+)?$", RegexOptions.Compiled);

        private sealed class SpnPermissionInfo
        {
            public bool AccountFound;
            public bool CanWrite;
            public bool DirectImpersonationOk;
            public bool NeedsDoubleHopPassword;
        }

        private string GetCurrentCallerLogin()
        {
            try
            {
                WindowsIdentity wi = WindowsIdentity.GetCurrent();
                if (wi != null && !string.IsNullOrEmpty(wi.Name)) return wi.Name;
            }
            catch { }
            try
            {
                if (Context != null && Context.User != null && Context.User.Identity != null && !string.IsNullOrEmpty(Context.User.Identity.Name))
                {
                    string n = Context.User.Identity.Name;
                    int pipe = n.LastIndexOf('|');
                    return (pipe >= 0 && pipe < n.Length - 1) ? n.Substring(pipe + 1) : n;
                }
            }
            catch { }
            return "";
        }

        private SpnPermissionInfo CheckCallerSpnWritePermission(string accountDn)
        {
            SpnPermissionInfo res = new SpnPermissionInfo();
            if (string.IsNullOrEmpty(accountDn)) return res;
            res.AccountFound = true;

            // 1. Authoritative check directly against AD using caller's impersonated Windows token (allowedAttributesEffective)
            try
            {
                using (DirectoryEntry de = new DirectoryEntry("LDAP://" + accountDn))
                {
                    de.RefreshCache(new[] { "allowedAttributesEffective" });
                    PropertyValueCollection eff = de.Properties["allowedAttributesEffective"];
                    bool canWrite = false;
                    if (eff != null)
                    {
                        foreach (object val in eff)
                        {
                            if (val != null && string.Equals(val.ToString(), "servicePrincipalName", StringComparison.OrdinalIgnoreCase))
                            {
                                canWrite = true;
                                break;
                            }
                        }
                    }
                    res.CanWrite = canWrite;
                    res.DirectImpersonationOk = true;
                    return res;
                }
            }
            catch
            {
                // Expected when Central Admin NTLM session cannot forward caller credentials to DC (double-hop).
                // Fall back to evaluating the AD object's DACL against caller's WindowsIdentity SIDs.
            }

            try
            {
                WindowsIdentity wi = WindowsIdentity.GetCurrent();
                if (wi == null || wi.User == null) return res;

                HashSet<string> callerSids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                callerSids.Add(wi.User.Value);
                if (wi.Groups != null)
                {
                    foreach (IdentityReference grp in wi.Groups)
                    {
                        if (grp != null && !string.IsNullOrEmpty(grp.Value))
                        {
                            callerSids.Add(grp.Value);
                        }
                    }
                }

                bool explicitAllow = false;
                bool explicitDeny = false;
                SPSecurity.RunWithElevatedPrivileges(delegate
                {
                    try
                    {
                        using (DirectoryEntry de = new DirectoryEntry("LDAP://" + accountDn))
                        {
                            object sidObj = de.Properties["objectSid"].Value;
                            if (sidObj is byte[])
                            {
                                SecurityIdentifier objSid = new SecurityIdentifier((byte[])sidObj, 0);
                                if (string.Equals(objSid.Value, wi.User.Value, StringComparison.OrdinalIgnoreCase))
                                {
                                    callerSids.Add("S-1-5-10"); // NT AUTHORITY\SELF
                                }
                            }
                            ActiveDirectorySecurity acl = de.ObjectSecurity;
                            AuthorizationRuleCollection rules = acl.GetAccessRules(true, true, typeof(SecurityIdentifier));
                            foreach (AuthorizationRule rawRule in rules)
                            {
                                ActiveDirectoryAccessRule rule = rawRule as ActiveDirectoryAccessRule;
                                if (rule == null || rule.IdentityReference == null) continue;
                                if (!callerSids.Contains(rule.IdentityReference.Value)) continue;
                                if ((rule.PropagationFlags & PropagationFlags.InheritOnly) != 0) continue;
                                if (rule.InheritanceType == ActiveDirectorySecurityInheritance.Descendents &&
                                    rule.InheritedObjectType != Guid.Empty &&
                                    rule.InheritedObjectType != UserClassGuid)
                                {
                                    continue;
                                }

                                bool coversSpn = (rule.ObjectType == Guid.Empty) || (rule.ObjectType == SpnAttributeGuid);
                                if (!coversSpn) continue;

                                ActiveDirectoryRights rights = rule.ActiveDirectoryRights;
                                bool isWrite = ((rights & ActiveDirectoryRights.WriteProperty) != 0) ||
                                               ((rights & ActiveDirectoryRights.GenericWrite) != 0) ||
                                               ((rights & ActiveDirectoryRights.GenericAll) != 0);
                                if (!isWrite) continue;

                                if (rule.AccessControlType == AccessControlType.Deny) explicitDeny = true;
                                else if (rule.AccessControlType == AccessControlType.Allow) explicitAllow = true;
                            }
                        }
                    }
                    catch { }
                });

                res.CanWrite = explicitAllow && !explicitDeny;
                res.DirectImpersonationOk = false;
                res.NeedsDoubleHopPassword = res.CanWrite;
            }
            catch { }

            return res;
        }

        private string WriteSpnChangesAsCaller(string accountDn, IList<string> spnsToAdd, string spnToRemove, bool useDirectImpersonation, string callerLogin, string callerPassword)
        {
            DirectoryEntry de = null;
            try
            {
                if (useDirectImpersonation)
                {
                    de = new DirectoryEntry("LDAP://" + accountDn);
                }
                else
                {
                    de = new DirectoryEntry("LDAP://" + accountDn, callerLogin, callerPassword, AuthenticationTypes.Secure);
                }

                PropertyValueCollection pvc = de.Properties["servicePrincipalName"];
                if (spnsToAdd != null)
                {
                    foreach (string addSpn in spnsToAdd)
                    {
                        bool existsHere = false;
                        foreach (object existing in pvc)
                        {
                            if (existing != null && string.Equals(existing.ToString(), addSpn, StringComparison.OrdinalIgnoreCase))
                            {
                                existsHere = true;
                                break;
                            }
                        }
                        if (!existsHere)
                        {
                            pvc.Add(addSpn);
                        }
                    }
                }
                if (!string.IsNullOrEmpty(spnToRemove))
                {
                    object matchedObj = null;
                    foreach (object existing in pvc)
                    {
                        if (existing != null && string.Equals(existing.ToString(), spnToRemove, StringComparison.OrdinalIgnoreCase))
                        {
                            matchedObj = existing;
                            break;
                        }
                    }
                    if (matchedObj != null)
                    {
                        pvc.Remove(matchedObj);
                    }
                }
                de.CommitChanges();
                return null;
            }
            catch (Exception ex)
            {
                return ex.GetBaseException().Message;
            }
            finally
            {
                if (de != null) { try { de.Dispose(); } catch { } }
            }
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
                PopulateTargetWebApps();
                PopulateSpnAccounts();
                ShowQueryBannerIfPresent();
            }

            RunAndRenderDiagnostics();
        }

        private void ApplyLocalizedControls()
        {
            if (litPageTitle != null) litPageTitle.Text = R("KerbPageTitle");
            if (litPageHeading != null) litPageHeading.Text = R("KerbPageTitle");
            if (litPageDesc != null) litPageDesc.Text = R("KerbPageDesc");
            if (btnRefresh != null) btnRefresh.Text = SPAdminExtensionsHelper.ResRaw("KerbBtnRefresh");
            if (btnBack != null) btnBack.Text = SPAdminExtensionsHelper.ResRaw("KerbBtnBack");
            if (btnEnableKerberos != null) btnEnableKerberos.Text = SPAdminExtensionsHelper.ResRaw("KerbBtnEnableKerberos");
            if (btnSwitchNtlm != null) btnSwitchNtlm.Text = SPAdminExtensionsHelper.ResRaw("KerbBtnSwitchNtlm");
            if (btnAddSpn != null) btnAddSpn.Text = SPAdminExtensionsHelper.ResRaw("KerbBtnAddSpn");
        }

        private void ShowQueryBannerIfPresent()
        {
            if (string.Equals(Request.QueryString["ok"], "1", StringComparison.OrdinalIgnoreCase) && !string.IsNullOrEmpty(Request.QueryString["msg"]))
            {
                ShowBanner("<strong>" + R("LblSuccessPrefix") + "</strong>" + SPAdminExtensionsHelper.HtmlEncode(Request.QueryString["msg"]), true);
            }
            else if (!string.IsNullOrEmpty(Request.QueryString["warn"]))
            {
                ShowBanner(SPAdminExtensionsHelper.HtmlEncode(Request.QueryString["warn"]), false);
            }
            else if (!string.IsNullOrEmpty(Request.QueryString["err"]))
            {
                ShowBanner("<strong>" + R("LblErrorPrefix") + "</strong>" + SPAdminExtensionsHelper.HtmlEncode(Request.QueryString["err"]), false);
            }
        }

        private void ShowBanner(string htmlMsg, bool isOk)
        {
            pnlMessage.Visible = true;
            pnlMessage.CssClass = isOk ? "spext-banner spext-ok" : "spext-banner spext-err";
            litMessage.Text = htmlMsg;
        }

        private void PopulateTargetWebApps()
        {
            ddlTargetWebApp.Items.Clear();
            SPWebService contentSvc = SPWebService.ContentService;
            if (contentSvc == null) return;

            foreach (SPWebApplication wa in contentSvc.WebApplications)
            {
                if (wa == null || wa.IsAdministrationWebApplication) continue;
                string url = "";
                try { url = wa.GetResponseUri(SPUrlZone.Default).AbsoluteUri.TrimEnd('/'); } catch { }
                string lbl = string.Format(CultureInfo.InvariantCulture, "{0} ({1})",
                    string.IsNullOrEmpty(wa.DisplayName) ? wa.Name : wa.DisplayName,
                    url);
                ddlTargetWebApp.Items.Add(new ListItem(lbl, wa.Id.ToString()));
            }
            if (ddlTargetWebApp.Items.Count > 0)
            {
                ddlTargetWebApp.SelectedIndex = 0;
            }
        }

        private void PopulateSpnAccounts()
        {
            if (ddlSpnAccount == null) return;
            ddlSpnAccount.Items.Clear();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            try
            {
                if (SPWebService.ContentService != null)
                {
                    foreach (SPWebApplication wa in SPWebService.ContentService.WebApplications)
                    {
                        if (wa == null || wa.IsAdministrationWebApplication || wa.ApplicationPool == null) continue;
                        string acct = (wa.ApplicationPool.Username ?? "").Trim();
                        if (!string.IsNullOrEmpty(acct) && seen.Add(acct))
                        {
                            string waName = string.IsNullOrEmpty(wa.DisplayName) ? wa.Name : wa.DisplayName;
                            ddlSpnAccount.Items.Add(new ListItem(acct + " (" + waName + ")", acct));
                        }
                    }
                }
                SPAdministrationWebApplication ca = SPAdministrationWebApplication.Local;
                if (ca != null && ca.ApplicationPool != null)
                {
                    string caAcct = (ca.ApplicationPool.Username ?? "").Trim();
                    if (!string.IsNullOrEmpty(caAcct) && seen.Add(caAcct))
                    {
                        ddlSpnAccount.Items.Add(new ListItem(caAcct + " (Central Administration)", caAcct));
                    }
                }
                if (SPFarm.Local != null)
                {
                    SPFarmManagedAccountCollection maCol = new SPFarmManagedAccountCollection(SPFarm.Local);
                    foreach (SPManagedAccount ma in maCol)
                    {
                        if (ma == null || string.IsNullOrEmpty(ma.Username)) continue;
                        string maAcct = ma.Username.Trim();
                        if (seen.Add(maAcct))
                        {
                            ddlSpnAccount.Items.Add(new ListItem(maAcct + " (Managed Account)", maAcct));
                        }
                    }
                }
            }
            catch { }

            string qsAcct = (Request.QueryString["acct"] ?? "").Trim();
            if (!string.IsNullOrEmpty(qsAcct))
            {
                ListItem match = ddlSpnAccount.Items.FindByValue(qsAcct);
                if (match != null)
                {
                    ddlSpnAccount.SelectedValue = match.Value;
                }
            }
        }

        protected void ddlSpnAccount_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (txtNewSpn != null) txtNewSpn.Text = "";
            RunAndRenderDiagnostics();
        }

        protected void btnAddSpn_Click(object sender, EventArgs e)
        {
            SPAdminExtensionsHelper.EnsureFarmAdministrator();
            if (!SPUtility.ValidateFormDigest())
            {
                ShowBanner(R("ErrFormDigest"), false);
                return;
            }

            string targetAcct = ddlSpnAccount != null ? (ddlSpnAccount.SelectedValue ?? "").Trim() : "";
            string newSpn = txtNewSpn != null ? (txtNewSpn.Text ?? "").Trim() : "";
            if (string.IsNullOrEmpty(newSpn) || !ValidSpnRegex.IsMatch(newSpn))
            {
                ShowBanner(R("KerbErrInvalidSpn"), false);
                return;
            }

            string adErr;
            string baseDn = ResolveDefaultNamingContext(out adErr);
            if (string.IsNullOrEmpty(baseDn))
            {
                ShowBanner(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbNoAdDomain", adErr ?? "")), false);
                return;
            }

            AdAccountInfo acctInfo = QueryAdAccount(baseDn, targetAcct);
            if (!acctInfo.Found || string.IsNullOrEmpty(acctInfo.DistinguishedName))
            {
                ShowBanner(R("KerbPermAcctNotFound"), false);
                return;
            }

            SpnPermissionInfo perm = CheckCallerSpnWritePermission(acctInfo.DistinguishedName);
            if (!perm.CanWrite)
            {
                ShowBanner(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbErrNoSpnPerm", targetAcct)), false);
                return;
            }

            string callerPwd = txtCallerPwd != null ? (txtCallerPwd.Text ?? "") : "";
            if (!perm.DirectImpersonationOk && string.IsNullOrEmpty(callerPwd))
            {
                ShowBanner(R("KerbErrNeedPwdDoubleHop"), false);
                return;
            }

            List<string> existingOwners = QuerySpnOwners(baseDn, newSpn);
            if (existingOwners.Count > 0)
            {
                ShowBanner(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbErrSpnExists", newSpn, string.Join(", ", existingOwners.ToArray()))), false);
                return;
            }

            string writeErr = WriteSpnChangesAsCaller(acctInfo.DistinguishedName, new[] { newSpn }, null, perm.DirectImpersonationOk, GetCurrentCallerLogin(), callerPwd);
            if (!string.IsNullOrEmpty(writeErr))
            {
                ShowBanner(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbErrSpnWriteFailed", writeErr)), false);
                return;
            }

            string okMsg = SPAdminExtensionsHelper.ResFormat("KerbSpnAddedOk", newSpn, targetAcct);
            SPUtility.Redirect(
                "/_admin/SPAdminExtensions/KerberosDiagnostics.aspx?acct=" + SPHttpUtility.UrlKeyValueEncode(targetAcct) +
                "&ok=1&msg=" + SPHttpUtility.UrlKeyValueEncode(okMsg),
                SPRedirectFlags.Default,
                Context);
        }

        protected void btnAddMissingSpns_Click(object sender, EventArgs e)
        {
            SPAdminExtensionsHelper.EnsureFarmAdministrator();
            if (!SPUtility.ValidateFormDigest())
            {
                ShowBanner(R("ErrFormDigest"), false);
                return;
            }

            string targetAcct = ddlSpnAccount != null ? (ddlSpnAccount.SelectedValue ?? "").Trim() : "";
            string rawCsv = hfMissingSpnsCsv != null ? (hfMissingSpnsCsv.Value ?? "").Trim() : "";
            List<string> candidates = new List<string>();
            foreach (string part in rawCsv.Split(new[] { '|' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string s = part.Trim();
                if (!string.IsNullOrEmpty(s) && ValidSpnRegex.IsMatch(s) && !candidates.Contains(s))
                {
                    candidates.Add(s);
                }
            }
            if (candidates.Count == 0)
            {
                ShowBanner(R("KerbErrNoMissingSpns"), false);
                return;
            }

            string adErr;
            string baseDn = ResolveDefaultNamingContext(out adErr);
            if (string.IsNullOrEmpty(baseDn))
            {
                ShowBanner(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbNoAdDomain", adErr ?? "")), false);
                return;
            }

            AdAccountInfo acctInfo = QueryAdAccount(baseDn, targetAcct);
            if (!acctInfo.Found || string.IsNullOrEmpty(acctInfo.DistinguishedName))
            {
                ShowBanner(R("KerbPermAcctNotFound"), false);
                return;
            }

            SpnPermissionInfo perm = CheckCallerSpnWritePermission(acctInfo.DistinguishedName);
            if (!perm.CanWrite)
            {
                ShowBanner(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbErrNoSpnPerm", targetAcct)), false);
                return;
            }

            string callerPwd = txtCallerPwd != null ? (txtCallerPwd.Text ?? "") : "";
            if (!perm.DirectImpersonationOk && string.IsNullOrEmpty(callerPwd))
            {
                ShowBanner(R("KerbErrNeedPwdDoubleHop"), false);
                return;
            }

            List<string> toAdd = new List<string>();
            foreach (string spn in candidates)
            {
                List<string> owners = QuerySpnOwners(baseDn, spn);
                if (owners.Count == 0)
                {
                    toAdd.Add(spn);
                }
            }
            if (toAdd.Count == 0)
            {
                ShowBanner(R("KerbErrNoMissingSpns"), false);
                return;
            }

            string writeErr = WriteSpnChangesAsCaller(acctInfo.DistinguishedName, toAdd, null, perm.DirectImpersonationOk, GetCurrentCallerLogin(), callerPwd);
            if (!string.IsNullOrEmpty(writeErr))
            {
                ShowBanner(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbErrSpnWriteFailed", writeErr)), false);
                return;
            }

            string okMsg = SPAdminExtensionsHelper.ResFormat("KerbSpnAddedBulkOk", toAdd.Count, targetAcct, string.Join(", ", toAdd.ToArray()));
            SPUtility.Redirect(
                "/_admin/SPAdminExtensions/KerberosDiagnostics.aspx?acct=" + SPHttpUtility.UrlKeyValueEncode(targetAcct) +
                "&ok=1&msg=" + SPHttpUtility.UrlKeyValueEncode(okMsg),
                SPRedirectFlags.Default,
                Context);
        }

        protected void btnDeleteSpn_Click(object sender, EventArgs e)
        {
            SPAdminExtensionsHelper.EnsureFarmAdministrator();
            if (!SPUtility.ValidateFormDigest())
            {
                ShowBanner(R("ErrFormDigest"), false);
                return;
            }

            string targetAcct = ddlSpnAccount != null ? (ddlSpnAccount.SelectedValue ?? "").Trim() : "";
            string spnToDelete = hfDeleteSpn != null ? (hfDeleteSpn.Value ?? "").Trim() : "";
            if (string.IsNullOrEmpty(spnToDelete))
            {
                return;
            }

            string adErr;
            string baseDn = ResolveDefaultNamingContext(out adErr);
            if (string.IsNullOrEmpty(baseDn))
            {
                ShowBanner(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbNoAdDomain", adErr ?? "")), false);
                return;
            }

            AdAccountInfo acctInfo = QueryAdAccount(baseDn, targetAcct);
            if (!acctInfo.Found || string.IsNullOrEmpty(acctInfo.DistinguishedName))
            {
                ShowBanner(R("KerbPermAcctNotFound"), false);
                return;
            }

            SpnPermissionInfo perm = CheckCallerSpnWritePermission(acctInfo.DistinguishedName);
            if (!perm.CanWrite)
            {
                ShowBanner(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbErrNoSpnPerm", targetAcct)), false);
                return;
            }

            string callerPwd = txtCallerPwd != null ? (txtCallerPwd.Text ?? "") : "";
            if (!perm.DirectImpersonationOk && string.IsNullOrEmpty(callerPwd))
            {
                ShowBanner(R("KerbErrNeedPwdDoubleHop"), false);
                return;
            }

            string writeErr = WriteSpnChangesAsCaller(acctInfo.DistinguishedName, null, spnToDelete, perm.DirectImpersonationOk, GetCurrentCallerLogin(), callerPwd);
            if (!string.IsNullOrEmpty(writeErr))
            {
                ShowBanner(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbErrSpnWriteFailed", writeErr)), false);
                return;
            }

            string okMsg = SPAdminExtensionsHelper.ResFormat("KerbSpnDeletedOk", spnToDelete, targetAcct);
            SPUtility.Redirect(
                "/_admin/SPAdminExtensions/KerberosDiagnostics.aspx?acct=" + SPHttpUtility.UrlKeyValueEncode(targetAcct) +
                "&ok=1&msg=" + SPHttpUtility.UrlKeyValueEncode(okMsg),
                SPRedirectFlags.Default,
                Context);
        }

        protected void ddlTargetWebApp_SelectedIndexChanged(object sender, EventArgs e)
        {
            RunAndRenderDiagnostics();
        }

        protected void btnRefresh_Click(object sender, EventArgs e)
        {
            pnlMessage.Visible = false;
            RunAndRenderDiagnostics();
        }

        protected void btnBack_Click(object sender, EventArgs e)
        {
            SPUtility.Redirect("/security.aspx", SPRedirectFlags.Default, Context);
        }

        protected void btnEnableKerberos_Click(object sender, EventArgs e)
        {
            SwitchWebAppAuth(true);
        }

        protected void btnSwitchNtlm_Click(object sender, EventArgs e)
        {
            SwitchWebAppAuth(false);
        }

        private void SwitchWebAppAuth(bool enableKerberos)
        {
            SPAdminExtensionsHelper.EnsureFarmAdministrator();
            if (!SPUtility.ValidateFormDigest())
            {
                ShowBanner(R("ErrFormDigest"), false);
                return;
            }

            Guid waId;
            if (string.IsNullOrEmpty(ddlTargetWebApp.SelectedValue) || !Guid.TryParse(ddlTargetWebApp.SelectedValue, out waId))
            {
                ShowBanner(R("KerbErrSelectWebApp"), false);
                return;
            }

            SPWebApplication wa = SPWebService.ContentService != null ? SPWebService.ContentService.WebApplications[waId] : null;
            if (wa == null || wa.IsAdministrationWebApplication)
            {
                ShowBanner(R("KerbErrSelectWebApp"), false);
                return;
            }

            string waName = string.IsNullOrEmpty(wa.DisplayName) ? wa.Name : wa.DisplayName;
            string waUrl = "";
            string iisSiteName = "";
            string appPoolName = "";
            try { waUrl = wa.GetResponseUri(SPUrlZone.Default).AbsoluteUri; } catch { }
            try
            {
                SPIisSettings iisSet = wa.IisSettings[SPUrlZone.Default];
                if (iisSet != null) iisSiteName = iisSet.ServerComment;
            }
            catch { }
            try { if (wa.ApplicationPool != null) appPoolName = wa.ApplicationPool.Name; } catch { }

            string spErr = null;
            SPSecurity.RunWithElevatedPrivileges(delegate
            {
                try
                {
                    SPWebApplication elevWa = SPWebService.ContentService != null
                        ? SPWebService.ContentService.WebApplications[waId]
                        : null;
                    if (elevWa == null)
                    {
                        spErr = "Web Application not found.";
                        return;
                    }
                    if (elevWa.UseClaimsAuthentication && elevWa.IisSettings.ContainsKey(SPUrlZone.Default) &&
                        elevWa.IisSettings[SPUrlZone.Default].WindowsClaimsAuthenticationProvider != null)
                    {
                        elevWa.IisSettings[SPUrlZone.Default].WindowsClaimsAuthenticationProvider.DisableKerberos = !enableKerberos;
                    }
                    else if (elevWa.IisSettings.ContainsKey(SPUrlZone.Default))
                    {
                        elevWa.IisSettings[SPUrlZone.Default].DisableKerberos = !enableKerberos;
                    }
                    elevWa.Update();
                    try { elevWa.ProvisionGlobally(); } catch { }
                }
                catch (Exception ex)
                {
                    spErr = ex.GetBaseException().Message;
                }
            });

            if (!string.IsNullOrEmpty(spErr))
            {
                string errUrl = "/_admin/SPAdminExtensions/KerberosDiagnostics.aspx?err=" +
                    SPHttpUtility.UrlKeyValueEncode(spErr);
                SPUtility.Redirect(errUrl, SPRedirectFlags.Default, Context);
                return;
            }

            if (!string.IsNullOrWhiteSpace(iisSiteName))
            {
                string iisErr = ApplyLocalIisWinAuthInProcess(iisSiteName, appPoolName, enableKerberos);
                if (!string.IsNullOrEmpty(iisErr))
                {
                    string warnMsg = SPAdminExtensionsHelper.ResFormat("KerbSwitchIisWarn", waName, iisErr);
                    SPUtility.Redirect("/_admin/SPAdminExtensions/KerberosDiagnostics.aspx?warn=" + SPHttpUtility.UrlKeyValueEncode(warnMsg), SPRedirectFlags.Default, Context);
                    return;
                }
            }

            string okMsg = SPAdminExtensionsHelper.ResFormat(enableKerberos ? "KerbSwitchKerbOk" : "KerbSwitchNtlmOk", waName);
            SPUtility.Redirect("/_admin/SPAdminExtensions/KerberosDiagnostics.aspx?ok=1&msg=" + SPHttpUtility.UrlKeyValueEncode(okMsg), SPRedirectFlags.Default, Context);
        }

        private static string ApplyLocalIisWinAuthInProcess(string iisSiteName, string appPoolName, bool enableKerberos)
        {
            // Runs in-process on the impersonated caller thread (local Administrator when opened in elevated Edge)
            // using Microsoft.Web.Administration.ServerManager via reflection — avoids CreateProcess token downgrade.
            string winDir = Environment.GetEnvironmentVariable("SystemRoot") ?? @"C:\Windows";
            string mwaPath = Path.Combine(winDir, @"System32\inetsrv\Microsoft.Web.Administration.dll");
            if (!File.Exists(mwaPath)) return "Microsoft.Web.Administration.dll not found";

            IDisposable smDisp = null;
            try
            {
                Assembly mwaAsm = Assembly.LoadFrom(mwaPath);
                Type smType = mwaAsm.GetType("Microsoft.Web.Administration.ServerManager", true);
                object sm = Activator.CreateInstance(smType);
                smDisp = sm as IDisposable;

                object appHostCfg = smType.GetMethod("GetApplicationHostConfiguration", Type.EmptyTypes).Invoke(sm, null);
                MethodInfo getSec = appHostCfg.GetType().GetMethod("GetSection", new[] { typeof(string), typeof(string) });
                object winAuthSec = getSec.Invoke(appHostCfg, new object[] { "system.webServer/security/authentication/windowsAuthentication", iisSiteName });

                PropertyInfo indexer = winAuthSec.GetType().GetProperty("Item", new[] { typeof(string) });
                indexer.SetValue(winAuthSec, enableKerberos, new object[] { "useAppPoolCredentials" });

                object provCol = winAuthSec.GetType().GetMethod("GetCollection", new[] { typeof(string) }).Invoke(winAuthSec, new object[] { "providers" });
                provCol.GetType().GetMethod("Clear", Type.EmptyTypes).Invoke(provCol, null);

                MethodInfo createEl = provCol.GetType().GetMethod("CreateElement", new[] { typeof(string) });
                MethodInfo addEl = null;
                foreach (MethodInfo mi in provCol.GetType().GetMethods())
                {
                    if (mi.Name == "Add" && mi.GetParameters().Length == 1) { addEl = mi; break; }
                }
                string[] desiredProviders = enableKerberos ? new[] { "Negotiate", "NTLM" } : new[] { "NTLM" };
                foreach (string provName in desiredProviders)
                {
                    object el = createEl.Invoke(provCol, new object[] { "add" });
                    PropertyInfo elIdx = el.GetType().GetProperty("Item", new[] { typeof(string) });
                    elIdx.SetValue(el, provName, new object[] { "value" });
                    addEl.Invoke(provCol, new object[] { el });
                }

                smType.GetMethod("CommitChanges", Type.EmptyTypes).Invoke(sm, null);

                if (!string.IsNullOrWhiteSpace(appPoolName))
                {
                    try
                    {
                        object pools = smType.GetProperty("ApplicationPools").GetValue(sm, null);
                        PropertyInfo poolIdx = pools.GetType().GetProperty("Item", new[] { typeof(string) });
                        object targetPool = poolIdx.GetValue(pools, new object[] { appPoolName });
                        if (targetPool != null)
                        {
                            targetPool.GetType().GetMethod("Recycle", Type.EmptyTypes).Invoke(targetPool, null);
                        }
                    }
                    catch { }
                }
                return null;
            }
            catch (Exception ex)
            {
                return ex.GetBaseException().Message;
            }
            finally
            {
                if (smDisp != null) { try { smDisp.Dispose(); } catch { } }
            }
        }

        private void RunAndRenderDiagnostics()
        {
            string adError;
            string baseDn = ResolveDefaultNamingContext(out adError);
            bool adReachable = !string.IsNullOrEmpty(baseDn);

            string dnsDomain = "";
            try { dnsDomain = IPGlobalProperties.GetIPGlobalProperties().DomainName ?? ""; } catch { }

            XmlDocument appHostDoc = LoadApplicationHostConfig();

            List<SPWebApplication> allWebApps = new List<SPWebApplication>();
            try
            {
                if (SPWebService.ContentService != null)
                {
                    foreach (SPWebApplication wa in SPWebService.ContentService.WebApplications)
                    {
                        if (wa != null) allWebApps.Add(wa);
                    }
                }
                SPAdministrationWebApplication ca = SPAdministrationWebApplication.Local;
                if (ca != null)
                {
                    bool alreadyIn = false;
                    foreach (SPWebApplication w in allWebApps) { if (w.Id == ca.Id) { alreadyIn = true; break; } }
                    if (!alreadyIn) allWebApps.Add(ca);
                }
            }
            catch { }

            Dictionary<string, AdAccountInfo> adAccountCache = new Dictionary<string, AdAccountInfo>(StringComparer.OrdinalIgnoreCase);
            List<HostProbeRow> hostRows = new List<HostProbeRow>();
            HashSet<string> seenHosts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int contentWaCount = 0;
            int hnscCount = 0;

            StringBuilder waSb = new StringBuilder();
            waSb.Append("<table class='spext-tbl'><thead><tr>");
            waSb.Append("<th>").Append(R("KerbColWebApp")).Append("</th>");
            waSb.Append("<th>").Append(R("KerbColPoolAcct")).Append("</th>");
            waSb.Append("<th>").Append(R("KerbColSpAuth")).Append("</th>");
            waSb.Append("<th>").Append(R("KerbColIisCfg")).Append("</th>");
            waSb.Append("<th>").Append(R("KerbColAdEnc")).Append("</th>");
            waSb.Append("<th>").Append(R("KerbColRegSpns")).Append("</th>");
            waSb.Append("</tr></thead><tbody>");

            string selectedWaUrlForCmd = "";
            string selectedIisSiteForCmd = "";

            foreach (SPWebApplication wa in allWebApps)
            {
                bool isCa = wa.IsAdministrationWebApplication;
                if (!isCa) contentWaCount++;

                string waName = string.IsNullOrEmpty(wa.DisplayName) ? wa.Name : wa.DisplayName;
                string defUrl = "";
                try { defUrl = wa.GetResponseUri(SPUrlZone.Default).AbsoluteUri.TrimEnd('/'); } catch { }

                string poolName = wa.ApplicationPool != null ? wa.ApplicationPool.Name : "";
                string poolAcct = wa.ApplicationPool != null ? (wa.ApplicationPool.Username ?? "") : "";

                bool usesKerberos = false;
                string spAuthLabel = "Classic";
                string iisSiteName = "";
                try
                {
                    SPIisSettings iisSet = wa.IisSettings[SPUrlZone.Default];
                    if (iisSet != null)
                    {
                        iisSiteName = iisSet.ServerComment ?? "";
                        if (wa.UseClaimsAuthentication)
                        {
                            SPWindowsAuthenticationProvider wp = iisSet.WindowsClaimsAuthenticationProvider;
                            if (wp != null)
                            {
                                usesKerberos = !wp.DisableKerberos;
                                spAuthLabel = usesKerberos ? "Claims Kerberos (Negotiate)" : "Claims NTLM";
                            }
                            else
                            {
                                spAuthLabel = "Claims";
                            }
                        }
                        else
                        {
                            usesKerberos = !iisSet.DisableKerberos;
                            spAuthLabel = usesKerberos ? "Classic Kerberos" : "Classic NTLM";
                        }
                    }
                }
                catch { }

                if (!isCa && ddlTargetWebApp != null && string.Equals(ddlTargetWebApp.SelectedValue, wa.Id.ToString(), StringComparison.OrdinalIgnoreCase))
                {
                    selectedWaUrlForCmd = defUrl;
                    selectedIisSiteForCmd = iisSiteName;
                }

                // IIS config
                IisWinAuthInfo iisInfo = ParseIisWinAuth(appHostDoc, iisSiteName);
                string iisCellHtml;
                if (!iisInfo.Readable)
                {
                    iisCellHtml = "<span class='spext-badge-muted'>" + R("KerbIisNoAccess") + "</span>";
                }
                else
                {
                    string provStr = iisInfo.Providers.Count > 0 ? string.Join(", ", iisInfo.Providers.ToArray()) : R("KerbNone");
                    bool negFirst = iisInfo.Providers.Count > 0 && string.Equals(iisInfo.Providers[0], "Negotiate", StringComparison.OrdinalIgnoreCase);
                    bool iisReadyForKerb = (!iisInfo.UseKernelMode || iisInfo.UseAppPoolCredentials) && negFirst;
                    string iisBadge = usesKerberos
                        ? (iisReadyForKerb ? "spext-badge-ok" : "spext-badge-err")
                        : "spext-badge-muted";
                    StringBuilder isb = new StringBuilder();
                    isb.Append("<span class='").Append(iisBadge).Append("'>Providers: ").Append(SPAdminExtensionsHelper.HtmlEncode(provStr)).Append("</span><br/>");
                    isb.Append("<span style='font-size:11.5px;color:#444;'>useAppPoolCredentials=").Append(iisInfo.UseAppPoolCredentials ? "True" : "False");
                    isb.Append(", kernelMode=").Append(iisInfo.UseKernelMode ? "True" : "False").Append("</span>");
                    if (usesKerberos && iisInfo.UseKernelMode && !iisInfo.UseAppPoolCredentials)
                    {
                        isb.Append("<br/><span class='spext-badge-err'>").Append(R("KerbIisCredsWarn")).Append("</span>");
                    }
                    iisCellHtml = isb.ToString();
                }

                // AD Account info
                AdAccountInfo adAcct = null;
                if (adReachable && !string.IsNullOrEmpty(poolAcct))
                {
                    if (!adAccountCache.TryGetValue(poolAcct, out adAcct))
                    {
                        adAcct = QueryAdAccount(baseDn, poolAcct);
                        adAccountCache[poolAcct] = adAcct;
                    }
                }

                string encCellHtml = "<span class='spext-badge-muted'>" + R("KerbNone") + "</span>";
                string spnsCellHtml = "<span class='spext-badge-muted'>" + R("KerbNone") + "</span>";
                if (adAcct != null && adAcct.Found)
                {
                    bool hasAes = (adAcct.EncTypes & 0x18) != 0;
                    string encTxt = DecodeEncTypes(adAcct.EncTypes);
                    StringBuilder esb = new StringBuilder();
                    if (hasAes)
                    {
                        esb.Append("<span class='spext-badge-ok'>").Append(SPAdminExtensionsHelper.HtmlEncode(encTxt)).Append("</span>");
                    }
                    else
                    {
                        esb.Append("<span class='spext-badge-warn'>").Append(R("KerbEncWarn")).Append(" (").Append(SPAdminExtensionsHelper.HtmlEncode(encTxt)).Append(")</span>");
                    }
                    if ((adAcct.UserAccountControl & 0x80000) != 0)
                    {
                        esb.Append("<br/><span class='spext-badge-warn'>Unconstrained Delegation</span>");
                    }
                    if ((adAcct.UserAccountControl & 0x1000000) != 0)
                    {
                        esb.Append("<br/><span class='spext-badge-muted'>Protocol Transition</span>");
                    }
                    if (adAcct.AllowedToDelegate.Count > 0)
                    {
                        esb.Append("<br/><span style='font-size:11px;color:#334e68;'>Constrained: ")
                           .Append(SPAdminExtensionsHelper.HtmlEncode(string.Join(", ", adAcct.AllowedToDelegate.ToArray())))
                           .Append("</span>");
                    }
                    encCellHtml = esb.ToString();

                    if (adAcct.Spns.Count > 0)
                    {
                        StringBuilder spb = new StringBuilder();
                        foreach (string spn in adAcct.Spns)
                        {
                            spb.Append("<code class='spext-code'>").Append(SPAdminExtensionsHelper.HtmlEncode(spn)).Append("</code><br/>");
                        }
                        spnsCellHtml = spb.ToString();
                    }
                }

                string spAuthCss = isCa
                    ? (usesKerberos ? "spext-badge-warn" : "spext-badge-ok")
                    : (usesKerberos ? "spext-badge-ok" : "spext-badge-muted");

                waSb.Append("<tr>");
                waSb.Append("<td><strong>").Append(SPAdminExtensionsHelper.HtmlEncode(waName)).Append("</strong><br/><span style='font-size:11.5px;color:#5f6b7a;'>").Append(SPAdminExtensionsHelper.HtmlEncode(defUrl)).Append("</span>");
                if (isCa) waSb.Append("<br/><span style='font-size:11px;color:#2e7d32;'>").Append(R("KerbCaNtlmNote")).Append("</span>");
                waSb.Append("</td>");
                waSb.Append("<td>").Append(SPAdminExtensionsHelper.HtmlEncode(poolName)).Append("<br/><code>").Append(SPAdminExtensionsHelper.HtmlEncode(poolAcct)).Append("</code></td>");
                waSb.Append("<td><span class='").Append(spAuthCss).Append("'>").Append(SPAdminExtensionsHelper.HtmlEncode(spAuthLabel)).Append("</span></td>");
                waSb.Append("<td>").Append(iisCellHtml).Append("</td>");
                waSb.Append("<td>").Append(encCellHtml).Append("</td>");
                waSb.Append("<td>").Append(spnsCellHtml).Append("</td>");
                waSb.Append("</tr>");

                // Collect hosts for content Web Applications (AAMs + HNSC sites)
                if (!isCa)
                {
                    try
                    {
                        foreach (SPAlternateUrl aam in wa.AlternateUrls)
                        {
                            if (aam == null || aam.Uri == null) continue;
                            string h = aam.Uri.Host;
                            string key = wa.Id.ToString() + "|" + h;
                            if (!string.IsNullOrEmpty(h) && seenHosts.Add(key))
                            {
                                hostRows.Add(new HostProbeRow
                                {
                                    HostName = h,
                                    SampleUrl = aam.Uri.AbsoluteUri.TrimEnd('/'),
                                    WebAppName = waName,
                                    TypeKey = "KerbTypeWebApp",
                                    ExpectedAccount = poolAcct,
                                    WebAppUsesKerberos = usesKerberos
                                });
                            }
                        }
                    }
                    catch { }

                    try
                    {
                        foreach (SPSite sc in wa.Sites)
                        {
                            if (sc == null) continue;
                            try
                            {
                                if (sc.HostHeaderIsSiteName)
                                {
                                    hnscCount++;
                                    Uri u;
                                    if (Uri.TryCreate(sc.Url, UriKind.Absolute, out u))
                                    {
                                        string key = wa.Id.ToString() + "|" + u.Host;
                                        if (seenHosts.Add(key))
                                        {
                                            hostRows.Add(new HostProbeRow
                                            {
                                                HostName = u.Host,
                                                SampleUrl = sc.Url,
                                                WebAppName = waName,
                                                TypeKey = "KerbTypeHnsc",
                                                ExpectedAccount = poolAcct,
                                                WebAppUsesKerberos = usesKerberos
                                            });
                                        }
                                    }
                                }
                            }
                            finally { sc.Dispose(); }
                        }
                    }
                    catch { }
                }
            }
            waSb.Append("</tbody></table>");
            litWebAppsTable.Text = waSb.ToString();

            // Section 2: Hostnames DNS + AD SPN status
            int spnOkCount = 0;
            int spnMissingCount = 0;
            int spnConflictCount = 0;
            int dnsIssueCount = 0;
            List<string> adCmdLines = new List<string>();
            HashSet<string> addedSpnCmds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, List<string>> missingSpnsByAcct = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

            StringBuilder hostSb = new StringBuilder();
            if (!adReachable)
            {
                hostSb.Append("<div class='spext-warn-box'>")
                      .Append(SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbNoAdDomain", adError ?? "")))
                      .Append("</div>");
            }
            hostSb.Append("<table class='spext-tbl'><thead><tr>");
            hostSb.Append("<th>").Append(R("KerbColHost")).Append("</th>");
            hostSb.Append("<th>").Append(R("KerbColType")).Append("</th>");
            hostSb.Append("<th>").Append(R("KerbColExpectedAcct")).Append("</th>");
            hostSb.Append("<th>").Append(R("KerbColDns")).Append("</th>");
            hostSb.Append("<th>").Append(R("KerbColSpnStatus")).Append("</th>");
            hostSb.Append("</tr></thead><tbody>");

            foreach (HostProbeRow hr in hostRows)
            {
                DnsLookupInfo dns = ProbeHostDns(hr.HostName);
                string dnsHtml;
                if (!dns.Resolved)
                {
                    dnsIssueCount++;
                    dnsHtml = "<span class='spext-badge-err'>" + R("KerbDnsFailed") + "</span>";
                }
                else if (dns.IsCname)
                {
                    dnsIssueCount++;
                    string ips = string.Join(", ", dns.IpAddresses.ToArray());
                    dnsHtml = "<span class='spext-badge-warn'>" + SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbDnsCnameNote", dns.CnameTarget, ips)) + "</span>";
                }
                else
                {
                    string ips = string.Join(", ", dns.IpAddresses.ToArray());
                    dnsHtml = "<span class='spext-badge-ok'>" + SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbDnsAOk", ips)) + "</span>";
                }

                string reqSpn = "HTTP/" + hr.HostName;
                string spnHtml;
                if (!adReachable)
                {
                    spnHtml = "<span class='spext-badge-muted'>N/A</span>";
                }
                else
                {
                    List<string> owners = QuerySpnOwners(baseDn, reqSpn);
                    if (owners.Count == 0)
                    {
                        spnMissingCount++;
                        string css = hr.WebAppUsesKerberos ? "spext-badge-err" : "spext-badge-warn";
                        string key = hr.WebAppUsesKerberos ? "KerbStatusMissingKerb" : "KerbStatusMissingNtlm";
                        spnHtml = "<span class='" + css + "'>" + R(key) + "</span><br/><code class='spext-code'>" + SPAdminExtensionsHelper.HtmlEncode(reqSpn) + "</code>";
                        if (!string.IsNullOrEmpty(hr.ExpectedAccount) && addedSpnCmds.Add(reqSpn))
                        {
                            adCmdLines.Add("setspn.exe -S \"" + reqSpn + "\" \"" + hr.ExpectedAccount + "\"");
                            List<string> missList;
                            if (!missingSpnsByAcct.TryGetValue(hr.ExpectedAccount, out missList))
                            {
                                missList = new List<string>();
                                missingSpnsByAcct[hr.ExpectedAccount] = missList;
                            }
                            if (!missList.Contains(reqSpn)) missList.Add(reqSpn);
                        }
                    }
                    else if (owners.Count > 1)
                    {
                        spnConflictCount++;
                        string dupText = SPAdminExtensionsHelper.ResFormat("KerbStatusDuplicate", owners.Count, string.Join(", ", owners.ToArray()));
                        spnHtml = "<span class='spext-badge-err'>" + SPAdminExtensionsHelper.HtmlEncode(dupText) + "</span><br/><code class='spext-code'>" + SPAdminExtensionsHelper.HtmlEncode(reqSpn) + "</code>";
                        foreach (string own in owners)
                        {
                            if (!SamNamesMatch(own, hr.ExpectedAccount))
                            {
                                adCmdLines.Add("# Remove duplicate SPN from wrong account:");
                                adCmdLines.Add("setspn.exe -D \"" + reqSpn + "\" \"" + own + "\"");
                            }
                        }
                    }
                    else if (!SamNamesMatch(owners[0], hr.ExpectedAccount))
                    {
                        spnConflictCount++;
                        string confText = SPAdminExtensionsHelper.ResFormat("KerbStatusConflict", owners[0]);
                        spnHtml = "<span class='spext-badge-err'>" + SPAdminExtensionsHelper.HtmlEncode(confText) + "</span><br/><code class='spext-code'>" + SPAdminExtensionsHelper.HtmlEncode(reqSpn) + "</code>";
                        adCmdLines.Add("setspn.exe -D \"" + reqSpn + "\" \"" + owners[0] + "\"");
                        if (!string.IsNullOrEmpty(hr.ExpectedAccount) && addedSpnCmds.Add(reqSpn))
                        {
                            adCmdLines.Add("setspn.exe -S \"" + reqSpn + "\" \"" + hr.ExpectedAccount + "\"");
                            List<string> missList;
                            if (!missingSpnsByAcct.TryGetValue(hr.ExpectedAccount, out missList))
                            {
                                missList = new List<string>();
                                missingSpnsByAcct[hr.ExpectedAccount] = missList;
                            }
                            if (!missList.Contains(reqSpn)) missList.Add(reqSpn);
                        }
                    }
                    else
                    {
                        spnOkCount++;
                        spnHtml = "<span class='spext-badge-ok'>" + R("KerbStatusOk") + "</span> <code class='spext-code'>" + SPAdminExtensionsHelper.HtmlEncode(reqSpn) + "</code>";
                    }
                }

                hostSb.Append("<tr>");
                hostSb.Append("<td><strong>").Append(SPAdminExtensionsHelper.HtmlEncode(hr.HostName)).Append("</strong><br/>");
                hostSb.Append("<a href=\"").Append(SPAdminExtensionsHelper.HtmlEncode(hr.SampleUrl)).Append("\" target=\"_blank\" style='font-size:11.5px;'>")
                      .Append(SPAdminExtensionsHelper.HtmlEncode(hr.SampleUrl)).Append("</a></td>");
                hostSb.Append("<td>").Append(R(hr.TypeKey)).Append("<br/><span style='font-size:11px;color:#5f6b7a;'>").Append(SPAdminExtensionsHelper.HtmlEncode(hr.WebAppName)).Append("</span></td>");
                hostSb.Append("<td><code>").Append(SPAdminExtensionsHelper.HtmlEncode(hr.ExpectedAccount)).Append("</code></td>");
                hostSb.Append("<td>").Append(dnsHtml).Append("</td>");
                hostSb.Append("<td>").Append(spnHtml).Append("</td>");
                hostSb.Append("</tr>");
            }
            hostSb.Append("</tbody></table>");
            litHostsTable.Text = hostSb.ToString();

            // Section 2B: Per-Account Active Directory SPN Viewer & Editor (with current-user write permission detection)
            RenderSpnManagerSection(adReachable, baseDn, adAccountCache, missingSpnsByAcct);

            // Section 3: SQL Server Alias & MSSQLSvc SPNs
            string farmSqlAlias = SPAdminExtensionsHelper.DetectDefaultSqlServer();
            string resolvedSqlTarget = ResolveSqlAliasTarget(farmSqlAlias);
            string sqlHost = ExtractSqlHostName(resolvedSqlTarget);
            string sqlFqdn = sqlHost;
            try
            {
                if (!string.IsNullOrEmpty(sqlHost))
                {
                    IPHostEntry he = Dns.GetHostEntry(sqlHost);
                    if (he != null && !string.IsNullOrEmpty(he.HostName)) sqlFqdn = he.HostName;
                }
            }
            catch { }
            DnsLookupInfo sqlDns = ProbeHostDns(sqlHost);
            List<string> sqlSpns = adReachable ? QuerySqlSpnsByHostPrefix(baseDn, sqlHost, sqlFqdn) : new List<string>();

            StringBuilder sqlSb = new StringBuilder();
            sqlSb.Append("<table class='spext-tbl'><thead><tr>");
            sqlSb.Append("<th>").Append(R("KerbColSqlAlias")).Append("</th>");
            sqlSb.Append("<th>").Append(R("KerbColSqlTarget")).Append("</th>");
            sqlSb.Append("<th>").Append(R("KerbColSqlSpn")).Append("</th>");
            sqlSb.Append("</tr></thead><tbody><tr>");
            sqlSb.Append("<td><code>").Append(SPAdminExtensionsHelper.HtmlEncode(farmSqlAlias)).Append("</code></td>");
            sqlSb.Append("<td><strong>").Append(SPAdminExtensionsHelper.HtmlEncode(resolvedSqlTarget)).Append("</strong>");
            if (!string.Equals(sqlFqdn, sqlHost, StringComparison.OrdinalIgnoreCase))
            {
                sqlSb.Append(" (").Append(SPAdminExtensionsHelper.HtmlEncode(sqlFqdn)).Append(")");
            }
            if (sqlDns.Resolved)
            {
                sqlSb.Append("<br/><span class='spext-badge-ok'>").Append(SPAdminExtensionsHelper.HtmlEncode(string.Join(", ", sqlDns.IpAddresses.ToArray()))).Append("</span>");
            }
            sqlSb.Append("</td>");
            if (sqlSpns.Count > 0)
            {
                sqlSb.Append("<td>");
                foreach (string s in sqlSpns)
                {
                    sqlSb.Append("<span class='spext-badge-ok'>OK</span> <code class='spext-code'>").Append(SPAdminExtensionsHelper.HtmlEncode(s)).Append("</code><br/>");
                }
                sqlSb.Append("</td>");
            }
            else
            {
                sqlSb.Append("<td><span class='spext-badge-muted'>").Append(R("KerbSqlSpnNone")).Append("</span></td>");
            }
            sqlSb.Append("</tr></tbody></table>");
            litSqlTable.Text = sqlSb.ToString();

            // KPI Strip
            StringBuilder kpi = new StringBuilder();
            kpi.Append("<div class='spext-kpi-grid'>");
            AppendKpiCard(kpi, R("KerbKpiServer"), Environment.MachineName + (string.IsNullOrEmpty(dnsDomain) ? "" : (" / " + dnsDomain)), "spext-kpi-neutral");
            AppendKpiCard(kpi, R("KerbKpiWebApps"), contentWaCount.ToString(CultureInfo.InvariantCulture) + " / " + hnscCount.ToString(CultureInfo.InvariantCulture), "spext-kpi-neutral");
            AppendKpiCard(kpi, R("KerbKpiSpns"), spnOkCount.ToString(CultureInfo.InvariantCulture) + " / " + spnMissingCount.ToString(CultureInfo.InvariantCulture), spnMissingCount > 0 ? "spext-kpi-warn" : "spext-kpi-ok");
            AppendKpiCard(kpi, R("KerbKpiDuplicates"), spnConflictCount.ToString(CultureInfo.InvariantCulture), spnConflictCount > 0 ? "spext-kpi-err" : "spext-kpi-ok");
            AppendKpiCard(kpi, R("KerbKpiDns"), dnsIssueCount.ToString(CultureInfo.InvariantCulture), dnsIssueCount > 0 ? "spext-kpi-warn" : "spext-kpi-ok");
            kpi.Append("</div>");
            litKpiStrip.Text = kpi.ToString();

            // Section 4: Copyable Remediation Commands
            if (adCmdLines.Count > 0)
            {
                adCmdLines.Add("setspn.exe -X");
                txtAdCommands.Text = string.Join("\r\n", adCmdLines.ToArray());
            }
            else
            {
                txtAdCommands.Text = "# " + SPAdminExtensionsHelper.ResRaw("KerbAllSpnsOk") + "\r\nsetspn.exe -X";
            }

            string effWaUrl = !string.IsNullOrEmpty(selectedWaUrlForCmd) ? selectedWaUrlForCmd : ("http://" + Environment.MachineName.ToLowerInvariant() + "/");
            string effSiteName = !string.IsNullOrEmpty(selectedIisSiteForCmd) ? selectedIisSiteForCmd : "SharePoint - 80";
            StringBuilder wfeCmd = new StringBuilder();
            wfeCmd.AppendLine("Add-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue");
            wfeCmd.AppendLine("$wa = Get-SPWebApplication '" + effWaUrl.Replace("'", "''") + "'");
            wfeCmd.AppendLine("$ap = New-SPAuthenticationProvider -UseWindowsIntegratedAuthentication -DisableKerberos:$false");
            wfeCmd.AppendLine("Set-SPWebApplication -Identity $wa -AuthenticationProvider $ap -Zone Default");
            wfeCmd.AppendLine("");
            wfeCmd.AppendLine("Import-Module WebAdministration");
            wfeCmd.AppendLine("$site = '" + effSiteName.Replace("'", "''") + "'");
            wfeCmd.AppendLine("Set-WebConfigurationProperty -PSPath 'MACHINE/WEBROOT/APPHOST' -Location $site -Filter 'system.webServer/security/authentication/windowsAuthentication' -Name 'useAppPoolCredentials' -Value $true");
            wfeCmd.AppendLine("Clear-WebConfiguration -PSPath 'MACHINE/WEBROOT/APPHOST' -Location $site -Filter 'system.webServer/security/authentication/windowsAuthentication/providers'");
            wfeCmd.AppendLine("Add-WebConfigurationProperty -PSPath 'MACHINE/WEBROOT/APPHOST' -Location $site -Filter 'system.webServer/security/authentication/windowsAuthentication/providers' -Name '.' -Value @{ value = 'Negotiate' }");
            wfeCmd.AppendLine("Add-WebConfigurationProperty -PSPath 'MACHINE/WEBROOT/APPHOST' -Location $site -Filter 'system.webServer/security/authentication/windowsAuthentication/providers' -Name '.' -Value @{ value = 'NTLM' }");
            wfeCmd.Append("iisreset /noforce");
            txtWfeCommands.Text = wfeCmd.ToString();
        }

        private void RenderSpnManagerSection(
            bool adReachable,
            string baseDn,
            Dictionary<string, AdAccountInfo> adAccountCache,
            Dictionary<string, List<string>> missingSpnsByAcct)
        {
            if (litCurrentUser != null)
            {
                litCurrentUser.Text = SPAdminExtensionsHelper.HtmlEncode(GetCurrentCallerLogin());
            }

            string selectedAcct = (ddlSpnAccount != null && ddlSpnAccount.SelectedItem != null)
                ? (ddlSpnAccount.SelectedValue ?? "").Trim()
                : "";

            AdAccountInfo acctInfo = null;
            if (adReachable && !string.IsNullOrEmpty(selectedAcct))
            {
                if (!adAccountCache.TryGetValue(selectedAcct, out acctInfo))
                {
                    acctInfo = QueryAdAccount(baseDn, selectedAcct);
                    adAccountCache[selectedAcct] = acctInfo;
                }
            }

            SpnPermissionInfo perm = new SpnPermissionInfo();
            if (adReachable && acctInfo != null && acctInfo.Found && !string.IsNullOrEmpty(acctInfo.DistinguishedName))
            {
                perm = CheckCallerSpnWritePermission(acctInfo.DistinguishedName);
            }

            if (litSpnPermBanner != null)
            {
                if (!adReachable)
                {
                    litSpnPermBanner.Text = "<span class='spext-badge-muted'>N/A</span>";
                }
                else if (acctInfo == null || !acctInfo.Found)
                {
                    litSpnPermBanner.Text = "<span class='spext-badge-err'>" + R("KerbPermAcctNotFound") + "</span>";
                }
                else if (perm.CanWrite && perm.DirectImpersonationOk)
                {
                    litSpnPermBanner.Text = "<span class='spext-badge-ok'>&#10003; " + R("KerbPermCanEditDirect") + "</span>";
                }
                else if (perm.CanWrite && perm.NeedsDoubleHopPassword)
                {
                    litSpnPermBanner.Text = "<span class='spext-badge-warn'>&#9888; " + R("KerbPermCanEditDoubleHop") + "</span>";
                }
                else
                {
                    litSpnPermBanner.Text = "<span class='spext-badge-err'>&#10005; " + R("KerbPermDenied") + "</span>";
                }
            }

            if (pnlCallerCreds != null)
            {
                pnlCallerCreds.Visible = perm.CanWrite && perm.NeedsDoubleHopPassword;
            }
            if (txtNewSpn != null)
            {
                txtNewSpn.Enabled = perm.CanWrite;
            }
            if (btnAddSpn != null)
            {
                btnAddSpn.Enabled = perm.CanWrite;
            }

            // Populate bulk "Add All Missing HTTP SPNs" button if selected account has missing HTTP SPNs
            List<string> missingForAcct = null;
            if (!string.IsNullOrEmpty(selectedAcct) && missingSpnsByAcct != null)
            {
                foreach (KeyValuePair<string, List<string>> kv in missingSpnsByAcct)
                {
                    if (SamNamesMatch(kv.Key, selectedAcct) && kv.Value != null && kv.Value.Count > 0)
                    {
                        missingForAcct = kv.Value;
                        break;
                    }
                }
            }
            if (hfMissingSpnsCsv != null)
            {
                hfMissingSpnsCsv.Value = (missingForAcct != null && missingForAcct.Count > 0)
                    ? string.Join("|", missingForAcct.ToArray())
                    : "";
            }
            if (btnAddMissingSpns != null)
            {
                bool showBulk = perm.CanWrite && missingForAcct != null && missingForAcct.Count > 0;
                btnAddMissingSpns.Visible = showBulk;
                if (showBulk)
                {
                    btnAddMissingSpns.Text = SPAdminExtensionsHelper.ResFormat("KerbBtnAddMissingSpns", missingForAcct.Count);
                }
            }
            if (txtNewSpn != null && !IsPostBack && string.IsNullOrEmpty(txtNewSpn.Text) && missingForAcct != null && missingForAcct.Count > 0)
            {
                txtNewSpn.Text = missingForAcct[0];
            }

            if (litAccountSpnTable != null)
            {
                StringBuilder sb = new StringBuilder();
                sb.Append("<table class='spext-tbl'><thead><tr>");
                sb.Append("<th>").Append(R("KerbColSpnValue")).Append("</th>");
                sb.Append("<th>").Append(R("KerbColSpnHealth")).Append("</th>");
                sb.Append("<th style='width:120px;'>").Append(R("KerbColSpnActions")).Append("</th>");
                sb.Append("</tr></thead><tbody>");

                if (acctInfo == null || !acctInfo.Found || acctInfo.Spns.Count == 0)
                {
                    sb.Append("<tr><td colspan='3'><span class='spext-badge-muted'>").Append(R("KerbNoSpnsOnAcct")).Append("</span></td></tr>");
                }
                else
                {
                    string delBtnLbl = R("KerbBtnDeleteSpn");
                    foreach (string spn in acctInfo.Spns)
                    {
                        List<string> owners = QuerySpnOwners(baseDn, spn);
                        string healthHtml = (owners.Count <= 1)
                            ? ("<span class='spext-badge-ok'>" + R("KerbStatusOk") + "</span>")
                            : ("<span class='spext-badge-err'>" + SPAdminExtensionsHelper.HtmlEncode(SPAdminExtensionsHelper.ResFormat("KerbStatusDuplicate", owners.Count, string.Join(", ", owners.ToArray()))) + "</span>");

                        sb.Append("<tr>");
                        sb.Append("<td><code class='spext-code'>").Append(SPAdminExtensionsHelper.HtmlEncode(spn)).Append("</code></td>");
                        sb.Append("<td>").Append(healthHtml).Append("</td>");
                        if (perm.CanWrite)
                        {
                            string confirmTxt = SPAdminExtensionsHelper.ResFormat("KerbConfirmDeleteSpn", spn, selectedAcct);
                            sb.Append("<td><button type='button' class='spext-btn-del' onclick=\"spextDeleteSpn('")
                              .Append(SPHttpUtility.EcmaScriptStringLiteralEncode(spn)).Append("','")
                              .Append(SPHttpUtility.EcmaScriptStringLiteralEncode(confirmTxt))
                              .Append("');\">").Append(delBtnLbl).Append("</button></td>");
                        }
                        else
                        {
                            sb.Append("<td><button type='button' class='spext-btn-del' disabled='disabled'>").Append(delBtnLbl).Append("</button></td>");
                        }
                        sb.Append("</tr>");
                    }
                }
                sb.Append("</tbody></table>");
                litAccountSpnTable.Text = sb.ToString();
            }
        }

        private static void AppendKpiCard(StringBuilder sb, string labelHtml, string valueText, string cssClass)
        {
            sb.Append("<div class='spext-kpi ").Append(cssClass).Append("'>");
            sb.Append("<div class='spext-kpi-lbl'>").Append(labelHtml).Append("</div>");
            sb.Append("<div class='spext-kpi-val'>").Append(SPAdminExtensionsHelper.HtmlEncode(valueText)).Append("</div>");
            sb.Append("</div>");
        }
    }
}
