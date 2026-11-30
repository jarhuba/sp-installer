using System;
using System.Collections.Generic;
using System.Reflection;
using System.Threading;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.Topology;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace SPF2013.CentralAdminGui
{
    public sealed class ServiceInstanceSummary
    {
        public Guid Id { get; set; }
        public string TypeName { get; set; }
        public string ServerName { get; set; }
        public string Status { get; set; }
        public string TypeFullName { get; set; }
    }

    public sealed class SearchComponentSummary
    {
        public string Name { get; set; }
        public string ComponentType { get; set; }
        public string ServerName { get; set; }
    }

    public static class FoundationProvisioner
    {
        private static readonly Guid AcidWss = new Guid("9ff54ebc-8c12-47d7-854f-3865d4be8118");
        private static readonly Guid AcidSharePointServer = new Guid("3fdfbcc8-b3e4-4482-91fa-122c6432805c");
        private static readonly Guid AcidSharePointEnterprise = new Guid("d5595f62-449b-4061-b0b2-0cbada410bb6");
        private static readonly Guid MonitoredAppsSiteFeatureId = new Guid("345ff4f9-f706-41e1-92bc-3f0ec2d9f6ea");
        private static readonly Guid MonitoredAppsUiWebFeatureId = new Guid("8a7d4f12-6b3e-4e2a-9d1c-5f8b2e4a1020");

        public static string GetEditionLabel()
        {
            SPFarm farm = SPFarm.Local;
            if (farm == null)
            {
                return "Unknown";
            }
            bool hasEnt = false;
            bool hasStd = false;
            bool hasWss = false;
            foreach (Guid pid in farm.Products)
            {
                if (pid == AcidSharePointEnterprise) hasEnt = true;
                else if (pid == AcidSharePointServer) hasStd = true;
                else if (pid == AcidWss) hasWss = true;
            }
            if (hasEnt) return "SharePoint Server 2013 Enterprise";
            if (hasStd) return "SharePoint Server 2013 Standard";
            if (hasWss) return "SharePoint Foundation 2013";
            return "SharePoint 2013";
        }

        public static bool IsFoundationOnly()
        {
            SPFarm farm = SPFarm.Local;
            if (farm == null) return false;
            bool hasWss = false;
            foreach (Guid pid in farm.Products)
            {
                if (pid == AcidSharePointEnterprise || pid == AcidSharePointServer) return false;
                if (pid == AcidWss) hasWss = true;
            }
            return hasWss;
        }

        public static string GetDefaultSqlServer()
        {
            SPFarm farm = SPFarm.Local;
            if (farm == null) return string.Empty;
            try
            {
                if (SPWebService.ContentService != null && SPWebService.ContentService.DefaultDatabaseInstance != null)
                {
                    string ds = SPWebService.ContentService.DefaultDatabaseInstance.NormalizedDataSource;
                    if (!string.IsNullOrEmpty(ds)) return ds;
                }
            }
            catch { }

            try
            {
                if (SPWebService.AdministrationService != null)
                {
                    foreach (SPWebApplication wa in SPWebService.AdministrationService.WebApplications)
                    {
                        foreach (SPContentDatabase cdb in wa.ContentDatabases)
                        {
                            if (cdb != null && cdb.ServiceInstance != null && !string.IsNullOrEmpty(cdb.ServiceInstance.NormalizedDataSource))
                            {
                                return cdb.ServiceInstance.NormalizedDataSource;
                            }
                        }
                    }
                }
            }
            catch { }

            return Environment.MachineName;
        }

        public static List<string> GetManagedAccountNames()
        {
            List<string> list = new List<string>();
            SPFarm farm = SPFarm.Local;
            if (farm == null) return list;
            SPFarmManagedAccountCollection accts = new SPFarmManagedAccountCollection(farm);
            foreach (SPManagedAccount ma in accts)
            {
                if (ma != null && !string.IsNullOrEmpty(ma.Username))
                {
                    list.Add(ma.Username);
                }
            }
            list.Sort(StringComparer.OrdinalIgnoreCase);
            return list;
        }

        public static List<SPIisWebServiceApplicationPool> GetServiceApplicationPools()
        {
            List<SPIisWebServiceApplicationPool> list = new List<SPIisWebServiceApplicationPool>();
            SPFarm farm = SPFarm.Local;
            if (farm == null) return list;
            SPPersistedTypeCollection<SPIisWebServiceApplicationPool> pools =
                new SPPersistedTypeCollection<SPIisWebServiceApplicationPool>(farm);
            foreach (SPIisWebServiceApplicationPool pool in pools)
            {
                if (pool != null)
                {
                    list.Add(pool);
                }
            }
            list.Sort(delegate(SPIisWebServiceApplicationPool a, SPIisWebServiceApplicationPool b)
            {
                return StringComparer.OrdinalIgnoreCase.Compare(a.Name, b.Name);
            });
            return list;
        }

        private static SPIisWebServiceApplicationPool FindApplicationPool(string poolName)
        {
            if (string.IsNullOrEmpty(poolName)) return null;
            foreach (SPIisWebServiceApplicationPool pool in GetServiceApplicationPools())
            {
                if (string.Equals(pool.Name, poolName, StringComparison.OrdinalIgnoreCase))
                {
                    return pool;
                }
            }
            return null;
        }

        public static SPIisWebServiceApplicationPool EnsureApplicationPool(bool createNew, string existingPoolName, string newPoolName, string managedAccountUsername)
        {
            if (!createNew)
            {
                if (string.IsNullOrEmpty(existingPoolName))
                {
                    throw new InvalidOperationException("Please select an existing Service Application Pool or create a new one.");
                }
                SPIisWebServiceApplicationPool existing = FindApplicationPool(existingPoolName);
                if (existing == null)
                {
                    throw new InvalidOperationException("Selected Service Application Pool was not found: " + existingPoolName);
                }
                return existing;
            }

            string targetName = (newPoolName ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(targetName))
            {
                throw new InvalidOperationException("Application pool name is required when creating a new pool.");
            }

            SPIisWebServiceApplicationPool already = FindApplicationPool(targetName);
            if (already != null)
            {
                return already;
            }

            SPManagedAccount chosenMa = null;
            SPFarmManagedAccountCollection accts = new SPFarmManagedAccountCollection(SPFarm.Local);
            foreach (SPManagedAccount ma in accts)
            {
                if (ma != null && string.Equals(ma.Username, managedAccountUsername, StringComparison.OrdinalIgnoreCase))
                {
                    chosenMa = ma;
                    break;
                }
            }
            if (chosenMa == null)
            {
                throw new InvalidOperationException("Managed account was not found in the farm: " + managedAccountUsername);
            }

            SPProcessAccount procAcct = SPProcessAccount.LookupManagedAccount(chosenMa.Sid);
            MethodInfo mCreate = typeof(SPIisWebServiceApplicationPool).GetMethod(
                "Create",
                BindingFlags.Static | BindingFlags.NonPublic | BindingFlags.Public,
                null,
                new Type[] { typeof(SPFarm), typeof(string), typeof(SPProcessAccount) },
                null);
            if (mCreate == null)
            {
                throw new MissingMethodException("SPIisWebServiceApplicationPool.Create(SPFarm, string, SPProcessAccount) not found.");
            }

            SPIisWebServiceApplicationPool created = (SPIisWebServiceApplicationPool)InvokeUnwrap(
                mCreate,
                null,
                new object[] { SPFarm.Local, targetName, procAcct });
            if (FindApplicationPool(targetName) == null)
            {
                created.Update();
            }
            return FindApplicationPool(targetName) ?? created;
        }

        public static List<ServiceInstanceSummary> GetRelevantServiceInstances()
        {
            List<ServiceInstanceSummary> result = new List<ServiceInstanceSummary>();
            SPServer local = SPServer.Local;
            if (local == null) return result;
            foreach (SPServiceInstance inst in local.ServiceInstances)
            {
                if (inst == null) continue;
                string full = inst.GetType().FullName;
                if (full == "Microsoft.Office.Server.Search.Administration.SearchServiceInstance" ||
                    full == "Microsoft.Office.Server.Search.Administration.SearchRuntimeServiceInstance" ||
                    full == "Microsoft.Office.Server.Search.Administration.SearchQueryAndSiteSettingsServiceInstance" ||
                    full == "Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceInstance" ||
                    full == "Microsoft.SharePoint.Administration.SPUsageServiceInstance" ||
                    full == "Microsoft.SharePoint.SPSubscriptionSettingsServiceInstance")
                {
                    ServiceInstanceSummary s = new ServiceInstanceSummary();
                    s.Id = inst.Id;
                    s.TypeName = inst.TypeName;
                    s.ServerName = local.Name;
                    s.Status = inst.Status.ToString();
                    s.TypeFullName = full;
                    result.Add(s);
                }
            }
            result.Sort(delegate(ServiceInstanceSummary a, ServiceInstanceSummary b)
            {
                return StringComparer.OrdinalIgnoreCase.Compare(a.TypeName, b.TypeName);
            });
            return result;
        }

        public static void StartServiceInstanceById(Guid instanceId, int timeoutSeconds)
        {
            SPServiceInstance inst = SPFarm.Local.GetObject(instanceId) as SPServiceInstance;
            if (inst == null)
            {
                throw new InvalidOperationException("Service instance not found: " + instanceId);
            }
            EnsureInstanceOnline(inst, timeoutSeconds);
        }

        public static void EnsureLocalServiceInstanceOnlineByTypeName(string typeFullName, int timeoutSeconds)
        {
            SPServer local = SPServer.Local;
            if (local == null) return;
            foreach (SPServiceInstance inst in local.ServiceInstances)
            {
                if (inst != null && string.Equals(inst.GetType().FullName, typeFullName, StringComparison.Ordinal))
                {
                    EnsureInstanceOnline(inst, timeoutSeconds);
                    return;
                }
            }
        }

        private static void EnsureInstanceOnline(SPServiceInstance inst, int timeoutSeconds)
        {
            if (inst == null) return;
            SPServiceInstance fresh = SPFarm.Local.GetObject(inst.Id) as SPServiceInstance;
            if (fresh != null) inst = fresh;
            if (inst.Status == SPObjectStatus.Online) return;

            inst.Provision();

            DateTime deadline = DateTime.UtcNow.AddSeconds(timeoutSeconds);
            while (DateTime.UtcNow < deadline)
            {
                SPServiceInstance cur = SPFarm.Local.GetObject(inst.Id) as SPServiceInstance;
                if (cur != null && cur.Status == SPObjectStatus.Online)
                {
                    return;
                }
                Thread.Sleep(2000);
            }
        }

        public static SearchServiceApplication GetExistingSearchApplication()
        {
            SearchService ss = SearchService.Service;
            if (ss == null) return null;
            foreach (SPServiceApplication app in ss.SearchApplications)
            {
                SearchServiceApplication ssa = app as SearchServiceApplication;
                if (ssa != null) return ssa;
            }
            return null;
        }

        public static List<SearchComponentSummary> GetActiveSearchComponents(SearchServiceApplication ssa)
        {
            List<SearchComponentSummary> list = new List<SearchComponentSummary>();
            if (ssa == null) return list;
            try
            {
                ISearchTopology active = ssa.ActiveTopology;
                if (active == null) return list;
                foreach (ISearchComponent comp in active.GetComponents())
                {
                    if (comp == null) continue;
                    SearchComponentSummary item = new SearchComponentSummary();
                    item.Name = comp.Name;
                    item.ComponentType = comp.GetType().Name;
                    item.ServerName = comp.ServerName;
                    list.Add(item);
                }
            }
            catch { }
            return list;
        }

        public static SPServiceApplication GetExistingSubscriptionSettingsApplication()
        {
            SPFarm farm = SPFarm.Local;
            if (farm == null) return null;
            foreach (SPService svc in farm.Services)
            {
                if (svc != null && svc.GetType().FullName == "Microsoft.SharePoint.SPSubscriptionSettingsService")
                {
                    foreach (SPServiceApplication app in svc.Applications)
                    {
                        if (app != null) return app;
                    }
                }
            }
            return null;
        }

        public static SPServiceApplicationProxy GetExistingSubscriptionSettingsProxy()
        {
            SPFarm farm = SPFarm.Local;
            if (farm == null) return null;
            foreach (SPServiceProxy sp in farm.ServiceProxies)
            {
                if (sp != null && sp.GetType().FullName == "Microsoft.SharePoint.SPSubscriptionSettingsServiceProxy")
                {
                    foreach (SPServiceApplicationProxy px in sp.ApplicationProxies)
                    {
                        if (px != null) return px;
                    }
                }
            }
            return null;
        }

        public static SPServiceApplication GetExistingAppManagementApplication()
        {
            SPFarm farm = SPFarm.Local;
            if (farm == null) return null;
            foreach (SPService svc in farm.Services)
            {
                if (svc != null && svc.GetType().FullName == "Microsoft.SharePoint.AppManagement.AppManagementService")
                {
                    foreach (SPServiceApplication app in svc.Applications)
                    {
                        if (app != null) return app;
                    }
                }
            }
            return null;
        }

        public static bool IsMonitoredAppsEnabled(SPSite caSite, SPWeb caWeb)
        {
            if (caSite == null || caWeb == null) return false;
            return caSite.Features[MonitoredAppsSiteFeatureId] != null &&
                   caWeb.Features[MonitoredAppsUiWebFeatureId] != null;
        }

        public static SPUsageApplication ProvisionUsageApplication(string appName, string dbServer, string dbName, bool enableLogging)
        {
            string cleanName = (appName ?? string.Empty).Trim();
            string cleanServer = (dbServer ?? string.Empty).Trim();
            string cleanDb = (dbName ?? string.Empty).Trim();

            if (string.IsNullOrEmpty(cleanName)) throw new InvalidOperationException("Service Application name is required.");
            if (string.IsNullOrEmpty(cleanServer)) throw new InvalidOperationException("Database server is required.");
            if (string.IsNullOrEmpty(cleanDb)) throw new InvalidOperationException("Database name is required.");

            SPUsageService usageSvc = SPUsageService.Local;
            if (usageSvc == null)
            {
                throw new InvalidOperationException("SPUsageService was not found in the local SharePoint farm.");
            }
            if (SPUsageApplication.DefaultApplication != null)
            {
                throw new InvalidOperationException("A Usage and Health Data Collection Service Application already exists: " + SPUsageApplication.DefaultApplication.DisplayName);
            }

            EnsureLocalServiceInstanceOnlineByTypeName("Microsoft.SharePoint.Administration.SPUsageServiceInstance", 60);

            SPDatabaseParameters dbParams = SPDatabaseParameters.CreateParameters(cleanDb, cleanServer, SPDatabaseParameterOptions.None);
            MethodInfo mProv = typeof(SPUsageService).GetMethod(
                "ProvisionApplicationAndProxy",
                BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public,
                null,
                new Type[] { typeof(string), typeof(SPDatabaseParameters) },
                null);
            if (mProv == null)
            {
                throw new MissingMethodException("SPUsageService.ProvisionApplicationAndProxy(string, SPDatabaseParameters) not found.");
            }

            SPUsageApplication app = (SPUsageApplication)InvokeUnwrap(mProv, usageSvc, new object[] { cleanName, dbParams });
            if (enableLogging)
            {
                SPUsageManager mgr = SPUsageManager.Local;
                if (mgr != null && !mgr.LoggingEnabled)
                {
                    mgr.LoggingEnabled = true;
                    mgr.Update();
                }
            }
            return app ?? SPUsageApplication.DefaultApplication;
        }

        public static SPServiceApplication ProvisionSubscriptionSettingsApplication(
            string appName,
            string dbServer,
            string dbName,
            SPIisWebServiceApplicationPool pool,
            bool addToDefaultProxyGroup)
        {
            string cleanName = (appName ?? string.Empty).Trim();
            string cleanServer = (dbServer ?? string.Empty).Trim();
            string cleanDb = (dbName ?? string.Empty).Trim();

            if (string.IsNullOrEmpty(cleanName)) throw new InvalidOperationException("Service Application name is required.");
            if (string.IsNullOrEmpty(cleanServer)) throw new InvalidOperationException("Database server is required.");
            if (string.IsNullOrEmpty(cleanDb)) throw new InvalidOperationException("Database name is required.");
            if (pool == null) throw new InvalidOperationException("A valid Service Application Pool is required.");

            if (GetExistingSubscriptionSettingsApplication() != null)
            {
                throw new InvalidOperationException("A Subscription Settings Service Application already exists in this farm.");
            }

            EnsureLocalServiceInstanceOnlineByTypeName("Microsoft.SharePoint.SPSubscriptionSettingsServiceInstance", 90);

            SPFarm farm = SPFarm.Local;
            Assembly spAsm = typeof(SPFarm).Assembly;

            SPService subSvc = null;
            foreach (SPService s in farm.Services)
            {
                if (s != null && s.GetType().FullName == "Microsoft.SharePoint.SPSubscriptionSettingsService")
                {
                    subSvc = s;
                    break;
                }
            }
            if (subSvc == null)
            {
                throw new InvalidOperationException("Microsoft.SharePoint.SPSubscriptionSettingsService is not registered in this farm.");
            }

            SPDatabaseParameters dbParams = SPDatabaseParameters.CreateParameters(cleanDb, cleanServer, SPDatabaseParameterOptions.None);
            Type dbType = spAsm.GetType("Microsoft.SharePoint.SPSubscriptionSettingsDatabase", true);
            MethodInfo mCreateDb = dbType.GetMethod(
                "Create",
                BindingFlags.Static | BindingFlags.NonPublic | BindingFlags.Public,
                null,
                new Type[] { typeof(SPDatabaseParameters), typeof(string) },
                null);
            if (mCreateDb == null)
            {
                throw new MissingMethodException("SPSubscriptionSettingsDatabase.Create not found.");
            }
            SPDatabase db = (SPDatabase)InvokeUnwrap(mCreateDb, null, new object[] { dbParams, null });
            db.Provision();

            Type appType = spAsm.GetType("Microsoft.SharePoint.SPSubscriptionSettingsServiceApplication", true);
            MethodInfo mCreateApp = appType.GetMethod(
                "Create",
                BindingFlags.Static | BindingFlags.NonPublic | BindingFlags.Public,
                null,
                new Type[] { typeof(string), subSvc.GetType(), dbType, typeof(SPIisWebServiceApplicationPool) },
                null);
            if (mCreateApp == null)
            {
                throw new MissingMethodException("SPSubscriptionSettingsServiceApplication.Create not found.");
            }
            SPIisWebServiceApplication app = (SPIisWebServiceApplication)InvokeUnwrap(mCreateApp, null, new object[] { cleanName, subSvc, db, pool });
            app.Provision();

            Type svcProxyType = spAsm.GetType("Microsoft.SharePoint.SPSubscriptionSettingsServiceProxy", true);
            SPIisWebServiceProxy svcProxy = null;
            foreach (SPServiceProxy sp in farm.ServiceProxies)
            {
                if (sp != null && sp.GetType() == svcProxyType)
                {
                    svcProxy = sp as SPIisWebServiceProxy;
                    break;
                }
            }
            if (svcProxy == null)
            {
                svcProxy = (SPIisWebServiceProxy)Activator.CreateInstance(
                    svcProxyType,
                    BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic,
                    null,
                    new object[] { string.Empty, farm },
                    null);
                svcProxy.Update();
            }

            Type appProxyType = spAsm.GetType("Microsoft.SharePoint.SPSubscriptionSettingsServiceApplicationProxy", true);
            ConstructorInfo proxyCtor = appProxyType.GetConstructor(
                BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic,
                null,
                new Type[] { typeof(string), typeof(SPIisWebServiceProxy), typeof(Uri) },
                null);
            if (proxyCtor == null)
            {
                throw new MissingMethodException("SPSubscriptionSettingsServiceApplicationProxy constructor not found.");
            }
            SPServiceApplicationProxy appProxy = (SPServiceApplicationProxy)InvokeCtorUnwrap(
                proxyCtor,
                new object[] { cleanName + " Proxy", svcProxy, app.Uri });
            appProxy.Provision();

            if (addToDefaultProxyGroup)
            {
                SPServiceApplicationProxyGroup defGroup = SPServiceApplicationProxyGroup.Default;
                if (defGroup != null)
                {
                    defGroup.Add(appProxy);
                    defGroup.Update();
                }
            }

            return app;
        }

        public static SearchServiceApplication ProvisionSearchServiceApplication(
            string appName,
            string dbServer,
            string dbPrefix,
            SPIisWebServiceApplicationPool pool,
            bool addToDefaultProxyGroup,
            bool addWebAppStartAddresses)
        {
            string cleanName = (appName ?? string.Empty).Trim();
            string cleanServer = (dbServer ?? string.Empty).Trim();
            string cleanPrefix = (dbPrefix ?? string.Empty).Trim();

            if (string.IsNullOrEmpty(cleanName)) throw new InvalidOperationException("Search Service Application name is required.");
            if (string.IsNullOrEmpty(cleanServer)) throw new InvalidOperationException("Database server is required.");
            if (string.IsNullOrEmpty(cleanPrefix)) throw new InvalidOperationException("Database name prefix is required.");
            if (pool == null) throw new InvalidOperationException("A valid Service Application Pool is required.");

            SearchService ss = SearchService.Service;
            if (ss == null)
            {
                throw new InvalidOperationException("SearchService (OSearch15) was not found in the local SharePoint farm.");
            }

            foreach (SPServiceApplication existing in ss.SearchApplications)
            {
                if (existing != null && string.Equals(existing.DisplayName, cleanName, StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException("A Search Service Application with this name already exists: " + cleanName);
                }
            }

            // Ensure required local Search service instances are running
            EnsureLocalServiceInstanceOnlineByTypeName("Microsoft.Office.Server.Search.Administration.SearchRuntimeServiceInstance", 120);
            EnsureLocalServiceInstanceOnlineByTypeName("Microsoft.Office.Server.Search.Administration.SearchServiceInstance", 120);
            EnsureLocalServiceInstanceOnlineByTypeName("Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceInstance", 90);
            EnsureLocalServiceInstanceOnlineByTypeName("Microsoft.Office.Server.Search.Administration.SearchQueryAndSiteSettingsServiceInstance", 90);

            SPDatabaseParameterOptions dbOpt = SPDatabaseParameterOptions.None;
            SPDatabaseParameters adminDb = SPDatabaseParameters.CreateParameters(cleanPrefix, cleanServer, dbOpt);
            SPDatabaseParameters propDb = SPDatabaseParameters.CreateParameters(cleanPrefix + "_PropertyStore", cleanServer, dbOpt);
            SPDatabaseParameters crawlDb = SPDatabaseParameters.CreateParameters(cleanPrefix + "_CrawlStore", cleanServer, dbOpt);
            SPDatabaseParameters analyticsDb = SPDatabaseParameters.CreateParameters(cleanPrefix + "_AnalyticsReportingStore", cleanServer, dbOpt);
            SPDatabaseParameters linksDb = SPDatabaseParameters.CreateParameters(cleanPrefix + "_LinksStore", cleanServer, dbOpt);

            SearchServiceApplication ssa = ss.CreateApplication(
                cleanName,
                adminDb,
                propDb,
                crawlDb,
                analyticsDb,
                linksDb,
                pool,
                pool);
            ssa.Provision();

            SearchServiceApplicationProxy proxy = ss.CreateProxy(cleanName + " Proxy", ssa);
            proxy.Provision();

            if (addToDefaultProxyGroup)
            {
                SPServiceApplicationProxyGroup defGroup = SPServiceApplicationProxyGroup.Default;
                if (defGroup != null)
                {
                    defGroup.Add(proxy);
                    defGroup.Update();
                }
            }

            // Re-fetch persisted SSA and initialize native SPF 2013 single-server 6-component default topology
            SearchServiceApplication freshSsa = SPFarm.Local.GetObject(ssa.Id) as SearchServiceApplication;
            if (freshSsa != null) ssa = freshSsa;

            SearchServiceInstance localSearchInst = null;
            foreach (SPServiceInstance si in SPServer.Local.ServiceInstances)
            {
                SearchServiceInstance ssi = si as SearchServiceInstance;
                if (ssi != null)
                {
                    localSearchInst = ssi;
                    break;
                }
            }

            int compCount = 0;
            try
            {
                if (ssa.ActiveTopology != null) compCount = ssa.ActiveTopology.ComponentCount;
            }
            catch { }

            if (compCount < 6)
            {
                BindingFlags bf = BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public;
                MethodInfo mInitDef = typeof(SearchServiceApplication).GetMethod("InitDefaultTopology", bf, null, new Type[] { typeof(SearchServiceInstance) }, null);
                if (mInitDef != null && localSearchInst != null)
                {
                    InvokeUnwrap(mInitDef, ssa, new object[] { localSearchInst });
                }
                else
                {
                    MethodInfo mActDef = typeof(SearchServiceApplication).GetMethod("ActivateDefaultSearchTopology", bf, null, new Type[] { typeof(string) }, null);
                    if (mActDef != null)
                    {
                        InvokeUnwrap(mActDef, ssa, new object[] { Environment.MachineName });
                    }
                }

                // Wait briefly for topology components to register in ActiveTopology
                DateTime deadline = DateTime.UtcNow.AddSeconds(90);
                while (DateTime.UtcNow < deadline)
                {
                    try
                    {
                        SearchServiceApplication refreshed = SPFarm.Local.GetObject(ssa.Id) as SearchServiceApplication;
                        if (refreshed != null && refreshed.ActiveTopology != null && refreshed.ActiveTopology.ComponentCount >= 6)
                        {
                            ssa = refreshed;
                            break;
                        }
                    }
                    catch { }
                    Thread.Sleep(3000);
                }
            }

            // Trigger immediate SearchServiceApplication.Synchronize() so ContentDistributor and
            // default 'Local SharePoint sites' content source are provisioned without waiting for timer job.
            try
            {
                SearchServiceApplication syncTarget = SPFarm.Local.GetObject(ssa.Id) as SearchServiceApplication;
                if (syncTarget != null) ssa = syncTarget;
                MethodInfo mSync = typeof(SearchServiceApplication).GetMethod(
                    "Synchronize",
                    BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public,
                    null,
                    Type.EmptyTypes,
                    null);
                if (mSync != null)
                {
                    InvokeUnwrap(mSync, ssa, new object[0]);
                }
            }
            catch
            {
                // Non-fatal: SPTimerV4 Application Server Administration Service Timer Job also syncs automatically
            }

            if (addWebAppStartAddresses)
            {
                try
                {
                    Content content = new Content(ssa);
                    SharePointContentSource localSites = null;
                    foreach (ContentSource cs in content.ContentSources)
                    {
                        SharePointContentSource spcs = cs as SharePointContentSource;
                        if (spcs != null)
                        {
                            localSites = spcs;
                            break;
                        }
                    }
                    if (localSites != null && SPWebService.ContentService != null)
                    {
                        bool changed = false;
                        foreach (SPWebApplication wa in SPWebService.ContentService.WebApplications)
                        {
                            if (wa == null || wa.IsAdministrationWebApplication) continue;
                            Uri uri = wa.GetResponseUri(SPUrlZone.Default);
                            if (uri != null && !localSites.StartAddresses.Exists(uri))
                            {
                                localSites.StartAddresses.Add(uri);
                                changed = true;
                            }
                        }
                        if (changed)
                        {
                            localSites.Update();
                        }
                    }
                }
                catch
                {
                    // Non-fatal: content source start addresses can also be adjusted later in Search Administration
                }
            }

            return ssa;
        }

        private static object InvokeUnwrap(MethodInfo method, object target, object[] args)
        {
            try
            {
                return method.Invoke(target, args);
            }
            catch (TargetInvocationException tie)
            {
                if (tie.InnerException != null) throw tie.InnerException;
                throw;
            }
        }

        private static object InvokeCtorUnwrap(ConstructorInfo ctor, object[] args)
        {
            try
            {
                return ctor.Invoke(args);
            }
            catch (TargetInvocationException tie)
            {
                if (tie.InnerException != null) throw tie.InnerException;
                throw;
            }
        }
    }
}
