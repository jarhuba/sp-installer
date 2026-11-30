# Instalacja SharePoint 2013 Stand-alone (Tryb 2): Windows Server 2016–2025 względem Windows Server 2012 R2

*Wersja językowa: **Polski** | [English](STANDALONE-WS2016-VS-WS2012R2.en.md) | [Macierz kompatybilności](UNSUPPORTED-SHAREPOINT-EDITIONS.pl.md) | [Powrót do README](README.md)*

Ten dokument zawiera szczegółowe zestawienie różnic architektonicznych oraz kompletną instrukcję krok po kroku („runbook”), pozwalającą **ręcznie odtworzyć** cały proces instalacji i konfiguracji **SharePoint 2013 (Foundation / Server) w trybie Stand-alone (Tryb 2)** na systemie **Windows Server 2016** (oraz nowszych: **2019 / 2022 / 2025**) w porównaniu do **Windows Server 2012 R2**.

---

## 1. Podsumowanie różnic: Windows Server 2016 względem Windows Server 2012 R2

| Obszar / Etap | Windows Server 2012 R2 (Build 9600) | Windows Server 2016 (Build 14393) | Dlaczego zmiana jest konieczna na WS2016? |
| :--- | :--- | :--- | :--- |
| **1. Rola `Application-Server`** | Wymagana rola `Application-Server` wraz z podfunkcjami (`AS-NET-Framework`, `AS-WAS-Support`, `AS-TCP-Port-Sharing`, `AS-Web-Support`, `AS-Named-Pipes`, `AS-HTTP-Activation`, `AS-TCP-Activation`). | **Rola `Application-Server` została całkowicie usunięta z systemu.** Instalowane są wyłącznie role `WAS`, `Web-Server` (IIS), `NET-WCF-*`, `Windows-Identity-Foundation` oraz `Server-Media-Foundation`. | Wywołanie `Install-WindowsFeature Application-Server` lub uruchomienie oryginalnego `PrerequisiteInstaller.exe` kończy się błędem krytycznym, ponieważ rola nie istnieje w obrazie WS2016+. |
| **2. Aktualizacje OS i .NET Framework** | Wymaga WMF 5.1 (`KB3191564`), instalatora `.NET 4.8` (`KB4486105`) oraz pakietu 11 łatek systemowych (m.in. `KB2999226` UCRT, `KB3172614`, `KB5031419`, `KB3126434` dla Sync Framework). | Posiada wbudowany PowerShell 5.1 oraz `.NET 4.6.2`. Instalowane są tylko: SSU (`KB5005698` / `KB5029368`), `.NET 4.8` (`NDP48-x86-x64-AllOS-ENU.exe` / `KB4486129`) oraz CU (`KB5066796`). Łatka `KB3126434` jest pomijana. | Windows Server 2016 ma już zintegrowany UCRT i WMF 5.1, a łatki z gałęzi `Windows8.1-KB*` (np. `KB3126434`) nie pasują do jądra `NT 10.0`. |
| **3. Instalator SharePoint 2013 a `.NET 4.6+` (KB3087184: `wsssetup.dll` vs `svrsetup.dll`)** | Na czystym systemie działa `.NET 4.5.1`, więc oryginalny instalator SP2013 SP1 przechodzi weryfikację wersji .NET i rejestruje biblioteki w GAC. | Windows Server 2016 ma od startu `.NET 4.6.2+` (docelowo `.NET 4.8`). Wymagane jest zintegrowanie **SP1 Mark 2 (`KB2880551` / `KB2880552`)** oraz wstrzyknięcie poprawionej biblioteki silnika instalatora (**KB3087184**, wersja `15.0.4709.1000`): **`wsssetup.dll`** (dla **SharePoint Foundation 2013**, z `wsssetup_15-0-4709-1000_x64.zip`) lub **`svrsetup.dll`** (dla **SharePoint Server 2013**, z `svrsetup_15-0-4709-1000_x64.zip`) do podfolderu `\updates` oraz katalogu głównego nośnika. | Oryginalny `wsssetup.dll` (Foundation) oraz `svrsetup.dll` (Server) przy obecności `.NET 4.6+` przerywa instalację błędem *"This product requires Microsoft .Net Framework 4.5"* (KB3087184) lub wycofuje instalację przy rejestracji GAC 4.0. Wstrzyknięcie wersji `15.0.4709.1000` usuwa tę blokadę. |
| **4. Silnik SQL w trybie Stand-alone (`dbwrap.exe` vs SQL 2016–2025 Express)** | Oryginalnie `setup.exe` uruchamia `dbwrap.exe`, który instaluje przestarzały SQL Server 2008 R2 SP1 Express (lub w naszym potoku od razu instalowany jest SQL 2017 Express z maskowaniem rejestru). | Przed instalacją SharePoint instalowany jest nowoczesny SQL Express (`MSSQL$SHAREPOINT` — SQL 2016/2022 Express na WS2016, SQL 2025 Express na WS2019–WS2025), a w rejestrze tymczasowo ustawiana jest wersja `10.50.6000.34` (maskowanie dla `dbwrap.exe`). | Wbudowany w nośnik SP2013 instalator SQL 2008 R2 SP1 Express nie jest wspierany na WS2016+ i nie obsługuje TLS 1.2. Maskowanie klucza `CurrentVersion` na `10.50.6000.34` sprawia, że `dbwrap.exe` uznaje bazę za gotową i nie nadpisuje nowoczesnej instancji SQL. |
| **5. Błąd SDDL `G:DU` przy tworzeniu udziału `Analytics_*` w WORKGROUP** | Parser SDDL w Windows Server 2012 R2 łagodniej traktuje deskryptor `G:DU` (*Domain Users*) podczas tworzenia udziału SMB w grupie roboczej. | W Windows Server 2016+ (`NT 10.0`) metoda `CommonSecurityDescriptor(..., sddlForm)` rzuca wyjątek `ArgumentException: sddlForm` na maszynie w `WORKGROUP`, ponieważ SID `G:DU` (*Domain Users*) nie istnieje bez domeny AD. | Przed (oraz w trakcie) działania `psconfig.exe` trzeba **wyprzedzająco utworzyć udział SMB `\\<NAZWA_SERWERA>\Analytics_<GUID>`** wraz z podkatalogami `EventStore` i `AE`. Gdy udział już istnieje, `psconfig` pomija wadliwe wywołanie `CreateAnalyticsUNCShare`. |
| **6. Distributed Cache (AppFabric 1.1) na WS2016 / VM** | Zapora systemu łagodniej traktuje ruch lokalny, ale w trybie Stand-alone `psconfig` również zostawia wyłączoną zaślepkę `SPDistributedCacheServiceInstance`. | Na WS2016 domyślnie zablokowany jest **ICMPv4 Echo Request (Ping)**, którego AppFabric używa do sprawdzania żywotności hosta. Ponadto w trybie Stand-alone pozostawiona w stanie `Disabled` instancja generuje błędy **Event ID 2137** i **2138**. | Wymagane jest otwarcie reguły ICMPv4 (Ping) oraz portów TCP `22233-22236`, ustawienie zależności `AppFabricCachingService` od `MSSQL$SHAREPOINT`, a także przebudowa (`Remove` -> `Delete` -> `Add-SPDistributedCacheServiceInstance`) lub wyrejestrowanie zatrzymanej instancji. |
| **7. Błąd `SPKernel32.ReOpenFile` (`SECURITY_SQOS_PRESENT`) na Windows Server 2019–2025 (`Build >= 17763`)** | Jądra Windows Server 2012 R2 (`Build 9600`) oraz Windows Server 2016 (`Build 14393`) ignorują niedozwoloną flagę `SECURITY_SQOS_PRESENT` (`0x00100000`) przekazywaną w `dwFlagsAndAttributes` do Win32 `ReOpenFile`. | Na **Windows Server 2019 / 2022 / 2025 (`Build >= 17763`)** jądro odrzuca wywołanie `SPKernel32.ReOpenFile` z flagą `0x00100000` błędem `ERROR_INVALID_PARAMETER` (`87` -> `0x80004005`). Podczas `psconfig.exe` przy parsowaniu `seattle.master` (po przekroczeniu 5 MB bufora RAM w `SPCoordinatedStreamBufferFactory`) powoduje to awarię `0x80020009` / `onetutil.dll` `0xC0000005`. | Przed uruchomieniem `psconfig.exe` na Windows Server 2019+ zainstaluj bezinwazyjny shim **`SP2013.ReOpenFileShim` (`v1.0.1.0`)** przez [`Install-SP2013ReOpenFileShim.ps1`](../scripts/extra/Install-SP2013ReOpenFileShim.ps1) (patrz Krok 7b). Plik `Microsoft.SharePoint.dll` pozostaje **w 100% nietknięty** z oryginalnymi podpisami Authenticode i Strong Name. |

---

## 2. Ręczne odtworzenie instalacji krok po kroku na Windows Server 2016 (Tryb Stand-alone)

Poniższe kroki wykonuj w konsoli **PowerShell uruchomionej jako Administrator**.

### Krok 1: Włączenie .NET Framework 3.5 (`NetFx3`) z lokalnego źródła SxS
Na Windows Server 2016 pliki binarne `.NET 3.5` nie znajdują się w pamięci podręcznej WinSxS. Zamontuj obraz ISO Windows Server 2016 (np. jako dysk `D:`) lub wskaż katalog `sources\sxs`:

```powershell
dism.exe /Online /Enable-Feature /FeatureName:NetFx3 /All /LimitAccess /Source:"D:\sources\sxs" /NoRestart
```

---

### Krok 2: Instalacja ról i funkcji systemowych (bez usuniętej roli `Application-Server`)
W przeciwieństwie do Windows Server 2012 R2 **nie wolno** podawać nazwy `Application-Server` ani podfunkcji `AS-*`. Wykonaj:

```powershell
Install-WindowsFeature -Name @(
    # 1. WAS (Windows Process Activation Service)
    'WAS', 'WAS-Process-Model', 'WAS-NET-Environment', 'WAS-Config-APIs',

    # 2. IIS Core & Performance
    'Web-Server', 'Web-WebServer', 'Web-Common-Http', 'Web-Static-Content',
    'Web-Default-Doc', 'Web-Dir-Browsing', 'Web-Http-Errors', 'Web-Http-Redirect',
    'Web-Performance', 'Web-Stat-Compression', 'Web-Dyn-Compression',

    # 3. IIS Application Development (.NET 3.5 i .NET 4.5+)
    'Web-App-Dev', 'Web-Net-Ext', 'Web-Net-Ext45',
    'Web-Asp-Net', 'Web-Asp-Net45', 'Web-ISAPI-Ext', 'Web-ISAPI-Filter',

    # 4. IIS Health, Diagnostics & Security
    'Web-Health', 'Web-Http-Logging', 'Web-Log-Libraries', 'Web-Request-Monitor', 'Web-Http-Tracing',
    'Web-Security', 'Web-Basic-Auth', 'Web-Windows-Auth', 'Web-Filtering',
    'Web-Digest-Auth', 'Web-Client-Auth', 'Web-Cert-Auth', 'Web-Url-Auth', 'Web-IP-Security',

    # 5. IIS Management Tools & IIS 6 Compatibility (Metabase / WMI - wymagane przez instalator SP2013!)
    'Web-Mgmt-Tools', 'Web-Mgmt-Console', 'Web-Scripting-Tools',
    'Web-Mgmt-Compat', 'Web-Metabase', 'Web-WMI', 'Web-Lgcy-Scripting', 'Web-Lgcy-Mgmt-Console',

    # 6. WCF Activation (.NET 3.5 oraz .NET 4.5+)
    'NET-HTTP-Activation', 'NET-Non-HTTP-Activ',
    'NET-WCF-HTTP-Activation45', 'NET-WCF-TCP-Activation45', 'NET-WCF-Pipe-Activation45',

    # 7. Windows Identity Foundation 3.5 & Server Media Foundation
    'Windows-Identity-Foundation',
    'Server-Media-Foundation'
) -IncludeManagementTools
```
*Po zainstalowaniu ról (oraz ewentualnym zainstalowaniu `.NET Framework 4.8` — `NDP48-x86-x64-AllOS-ENU.exe /q /norestart` i aktualizacji SSU/CU dla WS2016) **uruchom ponownie serwer**.*

---

### Krok 3: Ręczna instalacja komponentów Prerequisite (z pominięciem `PrerequisiteInstaller.exe`)
Ponieważ `PrerequisiteInstaller.exe` na WS2016 próbuje włączyć nieistniejącą rolę `Application-Server`, wszystkie pakiety należy zainstalować bezpośrednio z przełącznikami wiersza poleceń (i z pominięciem łatki `KB3126434`, która dotyczy wyłącznie WS2012R2):

```powershell
# 1. SQL Server 2012 Native Client (z obsługą TLS 1.2 - v11.4.7507.2)
msiexec.exe /i "sqlncli.msi" IACCEPTSQLNCLILICENSETERMS=YES ADDLOCAL=SQL_SNAC_CORE,SQL_SNAC_SDK /passive /norestart

# 2. Microsoft Sync Framework Runtime v1.0 SP1 (x64)
msiexec.exe /i "Synchronization.msi" /passive /norestart

# 3. Microsoft Identity Extensions (x64)
msiexec.exe /i "MicrosoftIdentityExtensions-64.msi" /passive /norestart

# 4. Microsoft Information Protection and Control (MSIPC) Client 2.1
msiexec.exe /i "setup_msipc.msi" /passive /norestart

# 5. WCF Data Services 5.0 oraz 5.6
Start-Process -FilePath "WcfDataServices.exe" -ArgumentList "/passive /norestart" -Wait
Start-Process -FilePath "WcfDataServices56.exe" -ArgumentList "/passive /norestart" -Wait

# 6. Windows Server AppFabric 1.1 RTM (WAŻNE: musi być zainstalowany z przełącznikiem /gac!)
Start-Process -FilePath "WindowsServerAppFabricSetup_x64.exe" -ArgumentList "/i CacheClient,CachingService,CacheAdmin /gac" -Wait

# 7. Aktualizacje AppFabric 1.1: CU1 (KB2671763), CU7 (KB3092423) oraz Hotfix (KB3199763)
Start-Process -FilePath "AppFabric1.1-RTM-KB2671763-x64-ENU.exe" -ArgumentList "/passive /norestart" -Wait
Start-Process -FilePath "AppFabric-KB3092423-x64-ENU.exe" -ArgumentList "/passive /norestart" -Wait
Start-Process -FilePath "AppFabric-KB3199763-x64-ENU.exe" -ArgumentList "/passive /norestart" -Wait

# 8. Dodanie modułów PowerShell AppFabric do zmiennej środowiskowej PSModulePath
$afMod = "C:\Program Files\AppFabric 1.1 for Windows Server\PowershellModules"
$machMod = [Environment]::GetEnvironmentVariable("PSModulePath", "Machine")
if ($machMod -notlike "*$afMod*") {
    [Environment]::SetEnvironmentVariable("PSModulePath", "$machMod;$afMod", "Machine")
    $env:PSModulePath = "$env:PSModulePath;$afMod"
}
```
*Po instalacji AppFabric wykonaj **restart systemu**.*

---

### Krok 4: Instalacja i optymalizacja SQL Server 2016 SP3 Express (instancja `SHAREPOINT`)
W trybie Stand-alone SharePoint wymaga lokalnej instancji o nazwie **`SHAREPOINT`** działającej na koncie `NT AUTHORITY\NETWORK SERVICE` (`ZARZĄDZANIE NT\USŁUGA SIECIOWA` w polskiej wersji językowej — dlatego zawsze tłumaczymy konto po identyfikatorze SID `S-1-5-20`) oraz sortowania **`Latin1_General_CI_AS_KS_WS`**:

```powershell
# 1. Rozpoznanie zlokalizowanej nazwy konta NETWORK SERVICE i Administrators po SID
$netSvcAcc = (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")).Translate([System.Security.Principal.NTAccount]).Value
$adminsAcc = (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value

# 2. Instalacja SQL Server 2016 SP3 Express with Tools jako instancji SHAREPOINT
.\SQLEXPR_2016_x64_ENU\SETUP.EXE /QS /ACTION=Install /FEATURES=SQL,Tools `
    /INSTANCENAME=SHAREPOINT `
    /SQLSVCACCOUNT="$netSvcAcc" `
    /SQLSYSADMINACCOUNTS="$adminsAcc" "$netSvcAcc" `
    /SQLCOLLATION="Latin1_General_CI_AS_KS_WS" `
    /IACCEPTSQLSERVERLICENSETERMS /TCPENABLED=1 /NPENABLED=1 `
    /BROWSERSVCSTARTUPTYPE=Automatic /SQLTEMPDBFILECOUNT=2 `
    /SkipRules=RebootRequiredCheck

# 3. Instalacja łatki bezpieczeństwa SQL Server 2016 SP3 GDR (KB5102340 -> 13.0.6500.1)
.\SQLServer2016-KB5102340-x64.exe /qs /IAcceptSQLServerLicenseTerms /Action=Patch /AllInstances /SkipRules=RebootRequiredCheck

# 4. Optymalizacja SQL (MAXDOP = 1, Max Memory = 4192 MB) oraz nadanie uprawnień w msdb (odpowiednik dbwrap.exe)
$sqlQueries = @"
EXEC sp_configure 'show advanced options', 1; RECONFIGURE WITH OVERRIDE;
EXEC sp_configure 'max server memory (MB)', 4192; RECONFIGURE WITH OVERRIDE;
EXEC sp_configure 'max degree of parallelism', 1; RECONFIGURE WITH OVERRIDE;
ALTER DATABASE model SET COMPATIBILITY_LEVEL = 120;
GO
USE [msdb];
GRANT EXEC ON dbo.sp_add_job TO [public];
GRANT EXEC ON dbo.sp_add_jobstep TO [public];
GRANT EXEC ON dbo.sp_update_job TO [public];
GRANT EXEC ON dbo.sp_add_jobschedule TO [public];
GRANT EXEC ON dbo.sp_add_jobserver TO [public];
GO
"@
$sqlQueries | & "C:\Program Files\Microsoft SQL Server\Client SDK\ODBC\130\Tools\Binn\sqlcmd.exe" -S "localhost\SHAREPOINT" -E
```

---

### Krok 5: Maskowanie wersji rejestru SQL dla `dbwrap.exe` (`Spoof2008R2`)
Instalator SharePoint 2013 w trybie Stand-alone (`SERVERROLE=SINGLESERVER`) uruchamia narzędzie `dbwrap.exe`, które sprawdza klucz:
`HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\SHAREPOINT\MSSQLServer\CurrentVersion -> CurrentVersion`
za pomocą warunku `CurrentVersion.StartsWith("10")` oraz wersji `>= 10.50.2500.0`. Jeśli zobaczy wersję `13.0.xxxx` (SQL 2016), uzna, że SQL 2008 R2 nie jest zainstalowany i spróbuje nadpisać instancję starym SQL 2008 R2 SP1!

Przed uruchomieniem instalatora SharePoint Core oraz pakietów językowych wykonaj:

```powershell
$regPath = "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\SHAREPOINT\MSSQLServer\CurrentVersion"
$curVer  = (Get-ItemProperty -LiteralPath $regPath).CurrentVersion
if ($curVer -notlike "10.*") {
    Set-ItemProperty -LiteralPath $regPath -Name "OriginalCurrentVersion" -Value $curVer -Force
}
Set-ItemProperty -LiteralPath $regPath -Name "CurrentVersion" -Value "10.50.6000.34" -Force
Set-ItemProperty -LiteralPath $regPath -Name "CSDVersion" -Value "10.50.6000.0" -Force
Set-ItemProperty -LiteralPath $regPath -Name "CSDVersionNumber" -Value 768 -Type DWord -Force
```
*(W repozytorium realizuje to polecenie: [`.\scripts\Set-SPSqlStandaloneRegistry.ps1`](../scripts/Set-SPSqlStandaloneRegistry.ps1) `-Action Spoof2008R2`).*

---

### Krok 6: Przygotowanie nośnika SharePoint 2013 (SP1 Mark 2 + wstrzyknięcie `wsssetup.dll` / `svrsetup.dll` 15.0.4709.1000 wg KB3087184) i instalacja binariów
Aby instalator SharePoint 2013 (**Foundation**, **Server** oraz **Language Packs**) działał z `.NET Framework 4.6.2 / 4.8` na Windows Server 2016 i nie przerywał pracy komunikatem *"This product requires Microsoft .Net Framework 4.5"*:

> **Ważne — KB3087184 (`wsssetup.dll` dla Foundation vs `svrsetup.dll` dla Server)**:
> W oficjalnym artykule **Microsoft KB3087184** opublikowano **dwa osobne pakiety ZIP** z poprawioną biblioteką silnika instalatora (`Server Setup Engine`, wersja **`15.0.4709.1000`**):
> - **`wsssetup_15-0-4709-1000_x64.zip`** (zawiera **`wsssetup.dll`**) — przeznaczony dla **SharePoint Foundation 2013 z SP1** (gdzie nośnik `sharepoint.exe` ładuje `wsssetup.dll`).
> - **`svrsetup_15-0-4709-1000_x64.zip`** (zawiera **`svrsetup.dll`**) — przeznaczony dla **SharePoint Server 2013 z SP1** oraz Project Server 2013 (gdzie nośnik `officeserver.img` ładuje `svrsetup.dll`).
>
> *(Wskazówka techniczna: obie biblioteki `wsssetup.dll` i `svrsetup.dll` w kompilacji `15.0.4709.1000` to ten sam skompilowany moduł `Server Setup Engine` — jeśli dysponujesz tylko plikiem `wsssetup.dll` `15.0.4709.1000`, skopiowanie go do `\updates` oraz katalogu głównego zarówno jako `wsssetup.dll`, jak i `svrsetup.dll` obsłuży obie edycje).*

1. **Wyodrębnij bazowy nośnik instalacyjny SharePoint 2013 z SP1**:
   - **Foundation 2013**: `sharepoint.exe /extract:"C:\SP2013" /quiet` (lub `sharepoint_sp1_<lang>.exe`)
   - **Server 2013**: wypakuj obraz `officeserver.img` / `officeserver_<lang>.img` przez `7z.exe x ... -o"C:\SP2013"`
2. **Wyodrębnij pakiet SP1 Mark 2 do podfolderu `C:\SP2013\updates`**:
   - **Foundation 2013 (`KB2880551`)**:
     ```powershell
     7z.exe x "sharepointsp2013-kb2880551-fullfile-x64-pl-pl.exe" -o"C:\SP2013\updates" -aoa
     ```
   - **Server 2013 (`KB2880552`)**:
     ```powershell
     7z.exe x "officeserversp2013-kb2880552-fullfile-x64-pl-pl.exe" -o"C:\SP2013\updates" -aoa
     ```
3. **Wstrzyknij `wsssetup.dll` (Foundation) oraz/lub `svrsetup.dll` (Server) w wersji `15.0.4709.1000` (KB3087184) do folderu `\updates` oraz katalogu głównego nośnika**:
   - **Dla SharePoint Foundation 2013 (`wsssetup.dll`)**:
     ```powershell
     Expand-Archive -Path "wsssetup_15-0-4709-1000_x64.zip" -DestinationPath "C:\SP2013\updates" -Force
     Copy-Item -Path "C:\SP2013\updates\wsssetup.dll" -Destination "C:\SP2013\wsssetup.dll" -Force
     ```
   - **Dla SharePoint Server 2013 (`svrsetup.dll` oraz `wsssetup.dll`)**:
     ```powershell
     # Jeśli masz svrsetup_15-0-4709-1000_x64.zip:
     Expand-Archive -Path "svrsetup_15-0-4709-1000_x64.zip" -DestinationPath "C:\SP2013\updates" -Force
     Copy-Item -Path "C:\SP2013\updates\svrsetup.dll" -Destination "C:\SP2013\svrsetup.dll" -Force

     # (Alternatywnie, jeśli masz tylko wsssetup_15-0-4709-1000_x64.zip - skopiuj go pod obiema nazwami):
     Expand-Archive -Path "wsssetup_15-0-4709-1000_x64.zip" -DestinationPath "C:\SP2013\updates" -Force
     Copy-Item -Path "C:\SP2013\updates\wsssetup.dll" -Destination "C:\SP2013\wsssetup.dll" -Force
     Copy-Item -Path "C:\SP2013\updates\wsssetup.dll" -Destination "C:\SP2013\updates\svrsetup.dll" -Force
     Copy-Item -Path "C:\SP2013\updates\wsssetup.dll" -Destination "C:\SP2013\svrsetup.dll" -Force
     ```
   *(Analogicznie dla każdego rozpakowanego pakietu językowego wypakuj `KB2880555` [Foundation LP] lub `KB2880554` [Server LP] do `<FolderLP>\updates` i skopiuj `wsssetup.dll` / `svrsetup.dll` `15.0.4709.1000` do `<FolderLP>\updates\` oraz `<FolderLP>\`. Na Windows Server 2025 / Build `26100+` pamiętaj o pominięciu usuniętej roli `Web-Lgcy-Mgmt-Console` w Kroku 2 oraz o resecie dostawcy `Perflib` `OSRVmanifest.man` podczas nakładania `coreservermuisp-*.msp`/`wssmui`.)*
4. **Utwórz plik konfiguracyjny `standalone.xml`**:
   - Dla **SharePoint Server 2013** ([`config/sps-2013/sps-2013-standalone-enterprise.xml`](../config/sps-2013/sps-2013-standalone-enterprise.xml)):
     ```xml
     <Configuration>
         <Package Id="sts">
             <Setting Id="LAUNCHEDBYSETUPEXE" Value="YES" />
         </Package>
         <Package Id="sserver">
             <Setting Id="LAUNCHEDBYSETUPEXE" Value="YES" />
         </Package>
         <PIDKEY Value="NQTMW-K63MQ-39G6H-B2CH9-FRDWJ" />
         <Setting Id="SERVERROLE" Value="SINGLESERVER" />
         <Setting Id="USINGUIINSTALLMODE" Value="1" />
         <Setting Id="SETUPTYPE" Value="CLEAN_INSTALL" />
         <Display Level="basic" CompletionNotice="no" AcceptEula="yes" />
         <Setting Id="INSTALLLOCATION" Value="C:\Program Files\Microsoft Office Servers" />
         <Setting Id="SETUPCALLED" Value="1" />
     </Configuration>
     ```
   - Dla **SharePoint Foundation 2013** ([`config/spf-2013/spf-2013-standalone.xml`](../config/spf-2013/spf-2013-standalone.xml)) — tylko pakiet `sts`, bez `sserver` i bez `PIDKEY`:
     ```xml
     <Configuration>
         <Package Id="sts">
             <Setting Id="LAUNCHEDBYSETUPEXE" Value="YES" />
         </Package>
         <Setting Id="SERVERROLE" Value="SINGLESERVER" />
         <Setting Id="USINGUIINSTALLMODE" Value="1" />
         <Setting Id="SETUPTYPE" Value="CLEAN_INSTALL" />
         <Display Level="basic" CompletionNotice="no" AcceptEula="yes" />
         <Setting Id="INSTALLLOCATION" Value="C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\15" />
         <Setting Id="SETUPCALLED" Value="1" />
     </Configuration>
     ```
5. **Uruchom instalację binariów SharePoint Core, pakietów językowych, poprawek Proofing Tools (`KB2920730`) oraz kwietniowego Cumulative Update 2023** (`KB5002381` dla Server lub `KB5002379` dla Foundation -> `15.0.5545.1000`):
   ```powershell
   Start-Process -FilePath "C:\SP2013\setup.exe" -ArgumentList '/config "C:\SP2013\standalone.xml"' -Wait
   Stop-Process -Name "psconfigui", "PSConfig" -Force -ErrorAction SilentlyContinue
   ```

---

### Krok 7: Przywrócenie prawdziwej wersji SQL Server 2016 w rejestrze (`RestoreTrueVersion`)
Gdy binaria SharePoint Core i Language Packs są już zainstalowane (ale **przed** uruchomieniem `psconfig.exe`!), należy przywrócić prawdziwy numer wersji SQL Server 2016 (`13.0.6500.1`), aby kreator konfiguracji SharePoint prawidłowo rozpoznawał wersję silnika bazy danych:

```powershell
$regPath = "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\SHAREPOINT\MSSQLServer\CurrentVersion"
$origVer = (Get-ItemProperty -LiteralPath $regPath -ErrorAction SilentlyContinue).OriginalCurrentVersion
if (-not $origVer -or $origVer -like "10.*") { $origVer = "13.0.6500.1" }
Set-ItemProperty -LiteralPath $regPath -Name "CurrentVersion" -Value $origVer -Force
Set-ItemProperty -LiteralPath $regPath -Name "CSDVersion" -Value "13.0.6300.2" -Force
Remove-ItemProperty -LiteralPath $regPath -Name "OriginalCurrentVersion" -ErrorAction SilentlyContinue
Remove-ItemProperty -LiteralPath $regPath -Name "OriginalCSDVersion" -ErrorAction SilentlyContinue
```
*(W repozytorium realizuje to polecenie: [`.\scripts\Set-SPSqlStandaloneRegistry.ps1`](../scripts/Set-SPSqlStandaloneRegistry.ps1) `-Action RestoreTrueVersion`).*

---

### Krok 7b (tylko dla Windows Server 2019+ / Build >= 17763): Instalacja bezinwazyjnego shimu `SP2013.ReOpenFileShim` (bez modyfikacji DLL)
Na systemach **Windows Server 2019 / 2022 / 2025 (`Build >= 17763`)** kreator `psconfig.exe` ulega awarii podczas zadania 2 z 10 (`Creating the configuration database...`) przy tworzeniu kolekcji witryn Central Administration i parsowaniu pliku `seattle.master` (`Exception from HRESULT: 0x80020009 (DISP_E_EXCEPTION)` / `Access Violation 0xC0000005` w `onetutil.dll`).

Przyczyną jest przekazywanie przez metodę `Microsoft.SharePoint.Win32.SPKernel32.ReOpenFile` w `Microsoft.SharePoint.dll` niedozwolonej flagi `SECURITY_SQOS_PRESENT` (`0x00100000`) do funkcji Win32 `ReOpenFile` w momencie, gdy `SPCoordinatedStreamBufferFactory` przekracza próg 5 MB buforowania w pamięci RAM i przełącza się na plik tymczasowy (`SPCoordinatedStreamBufferOnFile`). Jądro Windows `Build >= 17763` odrzuca tę flagę błędem `ERROR_INVALID_PARAMETER (87)`.

Zamiast modyfikacji binarnej `Microsoft.SharePoint.dll` i wyłączania weryfikacji Strong Name, instalator automatycznie instaluje otwarty shim `.NET 4.x` `AppDomainManager` (`SP2013.ReOpenFileShim`) przez funkcję [`Repair-SP2013WindowsServer2019ReOpenFileBug`](../scripts/steps/Steps.SharePoint.ps1#L3516), która wywołuje [`scripts/extra/Install-SP2013ReOpenFileShim.ps1`](../scripts/extra/Install-SP2013ReOpenFileShim.ps1):

```powershell
# Kompiluje lokalnie SP2013.ReOpenFileShim.dll ze źródła scripts/extra/sp2013-reopenfile-shim/SP2013ReOpenFileShim.cs,
# rejestruje ją w .NET 4.x GAC i konfiguruje <appDomainManagerAssembly> w plikach:
#   - 15\BIN\psconfig.exe.config, psconfigui.exe.config, OWSTIMER.EXE.config, STSADM.EXE.config
#   - Framework64\v4.0.30319\aspnet.config (dla IIS w3wp.exe)
# Plik Microsoft.SharePoint.dll pozostaje w 100% nietknięty (oryginalne podpisy Authenticode i Strong Name Microsoftu).
.\scripts\extra\Install-SP2013ReOpenFileShim.ps1 -Action Install

# Sprawdzenie statusu lub czysta deinstalacja w dowolnym momencie:
.\scripts\extra\Install-SP2013ReOpenFileShim.ps1 -Action Status
.\scripts\extra\Install-SP2013ReOpenFileShim.ps1 -Action Uninstall
```

---

### Krok 8: Obejście błędu SDDL (`sddlForm` / `G:DU`) na Windows Server 2016 w grupie roboczej (WORKGROUP) i uruchomienie `psconfig.exe`
To najważniejsza różnica podczas samej konfiguracji (`psconfig.exe -cmd standaloneconfig`) na Windows Server 2016+:
- Podczas kroku 8 (`provisionowanie usług i danych przykładowych`), usługa wyszukiwania tworzy obiekt `SearchServiceApplication` (o losowym identyfikatorze `<GUID>`) i wywołuje metodę `CreateAnalyticsUNCShare`.
- Metoda ta próbuje utworzyć udział sieciowy `\\<NAZWA_SERWERA>\Analytics_<GUID>`, przekazując łańcuch SDDL zawierający **`G:DU`** (*Group: Domain Users*).
- Na serwerze w **WORKGROUP** z systemem **Windows Server 2016+** wywołanie to natychmiast kończy się wyjątkiem:
  `System.ArgumentException: Wartość nie mieści się w oczekiwanym zakresie (Nazwa parametru: sddlForm)`.
- **Rozwiązanie**: Jeżeli udział SMB `\\<NAZWA_SERWERA>\Analytics_<GUID>` (wskazujący na `C:\Program Files\Windows SharePoint Services\15.0\Data\Analytics_<GUID>` wraz z podfolderami `EventStore` i `AE`) **zostanie utworzony zanim `psconfig.exe` wywoła `CreateAnalyticsUNCShare`** (lub przed ponowieniem `psconfig.exe`), SharePoint wykrywa istniejący udział i całkowicie pomija wadliwy kod SDDL!

Aby wykonać `psconfig.exe -cmd standaloneconfig` ręcznie na Windows Server 2016 w WORKGROUP, uruchom w tle pętlę monitorującą, która w momencie pojawienia się obiektu `SearchServiceApplication` w bazie `SharePoint_Config*` natychmiast wystawia udział SMB `Analytics_<GUID>`, a następnie wywołaj `psconfig.exe`:

```powershell
# 1. Upewnij się, że usługa Serwer (LanmanServer) działa
Set-Service -Name "LanmanServer" -StartupType Automatic
Start-Service -Name "LanmanServer"

# 2. Uruchom w tle zadanie (Job) automatycznie wystawiające udział SMB Analytics_<GUID>
$sddlJob = Start-Job -ScriptBlock {
    $everyone = (New-Object System.Security.Principal.SecurityIdentifier("S-1-1-0")).Translate([System.Security.Principal.NTAccount]).Value
    $dataRoot = "C:\Program Files\Windows SharePoint Services\15.0\Data"
    if (-not (Test-Path $dataRoot)) { New-Item -ItemType Directory -Path $dataRoot -Force | Out-Null }

    while ($true) {
        try {
            $conn = New-Object System.Data.SqlClient.SqlConnection("Server=localhost\SHAREPOINT;Database=master;Integrated Security=True")
            $conn.Open()
            $cmdDb = $conn.CreateCommand()
            $cmdDb.CommandText = "SELECT name FROM sys.databases WHERE state_desc='ONLINE' AND name LIKE 'SharePoint_Config%'"
            $rDb = $cmdDb.ExecuteReader()
            $dbs = @()
            while ($rDb.Read()) { $dbs += $rDb.GetString(0) }
            $rDb.Close()

            foreach ($db in $dbs) {
                $cmd = $conn.CreateCommand()
                $cmd.CommandText = "SELECT Id, CAST(Properties AS nvarchar(max)) AS Props FROM [$db].[dbo].[Objects] WITH (NOLOCK) WHERE Properties LIKE '%SearchServiceApplication%'"
                $r = $cmd.ExecuteReader()
                while ($r.Read()) {
                    $xml = [string]$r["Props"]
                    $guid = if ($xml -match 'name="m_ApplicationName"[^>]*>([^<]+)<') { $matches[1].Trim() } else { $r["Id"].ToString() }
                    if ($guid) {
                        $shareName = "Analytics_$guid"
                        $dirPath   = Join-Path $dataRoot $shareName
                        foreach ($sub in @("", "EventStore", "AE")) {
                            $p = if ($sub) { Join-Path $dirPath $sub } else { $dirPath }
                            if (-not (Test-Path $p)) { New-Item -ItemType Directory -Path $p -Force | Out-Null }
                        }
                        if (-not (Get-SmbShare -Name $shareName -ErrorAction SilentlyContinue)) {
                            New-SmbShare -Name $shareName -Path $dirPath -FullAccess $everyone -ErrorAction SilentlyContinue | Out-Null
                        }
                    }
                }
                $r.Close()
            }
            $conn.Close()
        } catch {}
        Start-Sleep -Milliseconds 400
    }
}

# 3. Uruchom konfigurację Stand-alone (PSConfig)
$psconfig = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\15\BIN\psconfig.exe"
& $psconfig -cmd standaloneconfig

# 4. Zatrzymaj zadanie pomocnicze po zakończeniu PSConfig
Stop-Job -Job $sddlJob -ErrorAction SilentlyContinue
Remove-Job -Job $sddlJob -Force -ErrorAction SilentlyContinue
```

---

### Krok 9: Naprawa powykonawcza (Usługi, Event Viewer, Distributed Cache na VM oraz Przykładowa Witryna)
Po zakończeniu `psconfig.exe -cmd standaloneconfig` na Windows Server 2016 należy wykonać pięć czynności finalizujących (automatyzowanych przez [`Invoke-SPPostConfigVerifyAndSite.ps1`](../scripts/Invoke-SPPostConfigVerifyAndSite.ps1) oraz [`Repair-SPDistributedCache.ps1`](../scripts/extra/Repair-SPDistributedCache.ps1)):

```powershell
Add-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue

# 1. Włączenie i uruchomienie usługi Administracji SharePoint (SPAdminV4), którą standaloneconfig zostawia w trybie Manual/Stopped
Set-Service -Name "SPAdminV4" -StartupType Automatic
Start-Service -Name "SPAdminV4"

# 2. Otwarcie w zaporze Windows reguły ICMPv4 Echo Request (Ping) oraz portów 22233-22236 dla Distributed Cache
netsh advfirewall firewall add rule name="SharePoint-AppFabric-ICMPv4-In" dir=in action=allow protocol=icmpv4:8,any profile=any
netsh advfirewall firewall add rule name="SharePoint-DistributedCache-22233-22236" dir=in action=allow protocol=TCP localport=22233-22236 profile=any

# 3. Ustawienie zależności startowej AppFabricCachingService od MSSQL$SHAREPOINT (zapobiega awarii przy restarcie VM)
sc.exe config AppFabricCachingService depend= "MSSQL`$SHAREPOINT"

# 4. Naprawa Distributed Cache (eliminacja błędów Event ID 2137 oraz 2138 w Podglądzie Zdarzeń)
& ".\scripts\extra\Repair-SPDistributedCache.ps1" -InstallMode 2

# 5. Naprawa uprawnień Search Host Controller (Event ID 2548), katalogu logów Usage (Event ID 8313)
#    oraz weryfikacja/utworzenie i uruchomienie Administracji Centralnej i przykładowej witryny (Port 80)
& ".\scripts\Invoke-SPPostConfigVerifyAndSite.ps1" -InstallMode 2
```
