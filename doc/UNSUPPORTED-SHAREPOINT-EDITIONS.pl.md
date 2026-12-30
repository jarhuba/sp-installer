# Macierz kompatybilności, obejścia `sp-installer` i analiza techniczna blokad (SharePoint 2010 – Subscription Edition)

*Wersja językowa: **Polski** | [English](UNSUPPORTED-SHAREPOINT-EDITIONS.en.md) | [Wycofane instalki i technologie](RETIRED-SHAREPOINT-FEATURES-AND-MEDIA.pl.md) | [Instrukcja GUI Kerberos](KERBEROS-SPF2013-SEARCH-GUI.pl.md) | [Powrót do README](README.md)*

Dokument opisuje pełną macierz kompatybilności projektu **`sp-installer`** dla edycji **Microsoft SharePoint** (`SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`, `SPS2016`, `SPS2019`, `SPSSE`) na systemach **Windows Server** (`2012 R2`, `2016`, `2019`, `2022`, `2025`) oraz **konsumenckich Windows** (`Windows 7 SP1`, `Windows 8.1`, `Windows 10`, `Windows 11`), wyjaśniając:
1. które kombinacje są **zablokowane technicznie (`❌`)** i dlaczego nie mogą zostać zainstalowane bez naruszania podpisanych cyfrowo binariów instalatora,
2. jakie **automatyczne obejścia kompatybilności (`✅*`)** stosuje `sp-installer` dla wdrożeń laboratoryjnych/testowych na systemach nowszych niż oficjalna macierz wsparcia Microsoft (zweryfikowane end-to-end na maszynach wirtualnych z bazami bazowymi, `UPDATED` oraz `ESU`).

> [!CAUTION]
> **Ostrzeżenie prawne i licencyjne (domyślna blokada wariantów `✅*` w `sp-installer`):**
> - **Domyślnie `sp-installer` blokuje uruchamianie instalacji we wszystkich wariantach oznaczonych gwiazdką (`✅*`)** — w tym na wszystkich konsumenckich/klienckich systemach Windows (`Windows 7 SP1`, `8.1`, `10`, `11`), na systemach Windows Server wykraczających poza oficjalną macierz danej edycji SharePoint oraz w trybie *Stand-alone* (`Mode 2`) wykorzystującym mostek rejestru dla `dbwrap.exe`.
> - **SharePoint Foundation (`SPF2010` / `SPF2013`) NIE jest darmowym oprogramowaniem typu *freeware*** — prawnie stanowi oprogramowanie dodatkowe (*Supplemental Software*) licencjonowane wyłącznie z ważną licencją systemu **Windows Server** (wraz z CAL) lub subskrypcją deweloperską **MSDN / Visual Studio Subscription**. Z kolei umowa EULA klienckiego systemu Windows zabrania hostowania wieloużytkownikowych usług serwerowych, a pominięcie blokad `setup.exe` (np. instalacja MSI/MSP pakietów językowych `2013` na stacji roboczej) narusza klauzulę MSLT zakazującą *obchodzenia ograniczeń technicznych w oprogramowaniu*.
> - W fabrycznej konfiguracji narzędzia instalacja bez zastrzeżeń działa **wyłącznie na oficjalnie wspieranych przez Microsoft kombinacjach `Windows Server`** (`✅`). Ewentualne odblokowanie wariantów `✅*` wymaga świadomego zmodyfikowania pliku konfiguracyjnego [`config/license-override.ini`](../config/license-override.ini) (odkomentowania dyrektywy przejęcia odpowiedzialności) — co przenosi pełną i wyłączną odpowiedzialność prawną oraz licencyjną na osobę modyfikującą konfigurację; po odblokowaniu decyzja jest zapamiętywana w ustawieniach instalatora pomiędzy restartami i aktualizacjami.

---

## 1. Zbiorcza macierz kompatybilności (`sp-installer`: SharePoint vs Windows)

| System operacyjny Windows | Kod OS | Build NT | `SPF2010` | `SPS2010` | `SPF2013` | `SPS2013` | `SPS2016` | `SPS2019` | `SPSSE` | Lokalny silnik SQL Server (`Mode 2 / 3`) |
| :--- | :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :--- |
| **Windows 7 SP1 x64** | `WIN7SP1` | `6.1.7601` | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ❌ | ❌ | ❌ | **SQL Server 2014 SP3** (`12.0` + CU4 GDR) |
| **Windows 8.1 x64** | `WIN81` | `6.3.9600` | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ❌ | ❌ | ❌ | **SQL Server 2017** (`14.0` + CU31 GDR) |
| **Windows 10 x64** (`22H2`) | `WIN10` | `10.0.19045` | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ❌ | ❌ | ❌ | **SQL Server 2022** (`16.0` + CU28 GDR) |
| **Windows 11 x64** (`21H2–26H2`) | `WIN11` | `10.0.22000–26300` | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ✅* *(Client)* | ❌ | ❌ | ❌ | **SQL Server 2025** (`17.0` + CU11 GDR) |
| **Windows Server 2012 R2** | `WS2012R2` | `6.3.9600` | ✅ *(SP2)* | ✅* *(SP2)* | ✅ *(SP1)* | ✅ *(SP1)* | ✅ | ❌ | ❌ | **SQL Server 2017** (`14.0` + CU31 GDR) |
| **Windows Server 2016** | `WS2016` | `10.0.14393` | ✅* *(Lab)* | ✅* *(Lab)* | ✅* *(SP1+)* | ✅* *(SP1+)* | ✅ | ✅ | ❌ | **SQL Server 2022** (`16.0` + CU28 GDR) |
| **Windows Server 2019** | `WS2019` | `10.0.17763` | ✅* *(Lab)* | ✅* *(Lab)* | ✅* *(ReOpenFile)* | ✅* *(ReOpenFile)* | ✅ | ✅ | ✅ | **SQL Server 2025** (`17.0` + CU11 GDR) |
| **Windows Server 2022** | `WS2022` | `10.0.20348` | ✅* *(Lab)* | ✅* *(Lab)* | ✅* *(ReOpenFile)* | ✅* *(ReOpenFile)* | ✅* *(Lab)* | ✅ | ✅ | **SQL Server 2025** (`17.0` + CU11 GDR) |
| **Windows Server 2025** | `WS2025` | `10.0.26100` | ✅* *(Lab)* | ✅* *(Lab)* | ✅* *(ReOpenFile)* | ✅* *(ReOpenFile)* | ✅* *(Lab)* | ✅* *(Lab)* | ✅ | **SQL Server 2025** (`17.0` + CU11 GDR) |

*\*Legenda: `✅` — oficjalnie wspierana kombinacja; `✅*` — kombinacja wspierana w `sp-installer` dzięki automatycznym poprawkom kompatybilności (sekcje 2 i 3); `❌` — instalacja zablokowana technicznie.*

---

## 2. Analiza blokad i obejść według systemu operacyjnego Windows

### 2.1. Windows Server 2012 R2 (`WS2012R2`, NT 6.3, Build 9600)
- **Wspierane edycje**: `SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`, `SPS2016`
- **Niewspierane edycje**: `SPS2019`, `SPSSE`

#### Dlaczego `SPS2019` nie działa na Windows Server 2012 R2:
1. **Twarda weryfikacja wersji jądra systemu (`NT 10.0`, `Build >= 14393`)**: Zarówno `prerequisiteinstaller.exe`, jak i biblioteka instalatora `svrsetup.dll` (`16.0.10337.12109`) w SharePoint Server 2019 sprawdzają numer kompilacji systemu operacyjnego i przerywają działanie na systemach starszych niż Windows Server 2016 (`NT 6.3 Build 9600` jest odrzucany komunikatem o niewspieranym systemie).
2. **Wymaganie IIS 10.0 oraz HTTP/2**: SharePoint Server 2019 wymaga funkcji serwera IIS 10.0 oraz natywnych bibliotek systemowych wprowadzonych w Windows Server 2016, których brak w IIS 8.5 na Windows Server 2012 R2.

#### Dlaczego `SPSSE` (Subscription Edition) nie działa na Windows Server 2012 R2:
1. **Wymaganie minimum Windows Server 2019 (`Build >= 17763`)**: Instalator SharePoint Server Subscription Edition (`16.0.14326.20450`) wymusza co najmniej Windows Server 2019.
2. **Nowoczesny stos kryptograficzny (TLS 1.3 / Schannel / CNG) oraz IIS 10**: Komponenty uwierzytelniania OIDC (OpenID Connect), nowoczesny Search oraz usługi MinRole w `SPSSE` korzystają z API systemowych niedostępnych w jądrze NT 6.3.

> **Uwaga techniczna (`SPS2010`, `.NET 3.5` oraz `KB4294429` gMSA na `WS2012R2`)**:
> - Bazowy nośnik `SharePointServer.exe` (`SPS2010`) zawiera kontroler RTM `svrsetup.dll` (`14.0.4755.1000`), który wywołuje usunięte w WS2012+ narzędzie `ServerManagerCmd.exe`. Funkcja `Repair-SPS2010CoreSetupFiles` automatycznie aktualizuje `updates\svrsetup.dll` oraz `svrsetup.dll` do oficjalnej, podpisanej przez Microsoft wersji SP2 **`14.0.7011.1000`** (wyodrębnianej z pakietu językowego SP2), używającej `Add-WindowsFeature`.
> - Na zaktualizowanych serwerach `WS2012R2` (`UPDATED` / `ESU`) z zainstalowanymi łatkami `.NET 3.5` (np. `KB5029915` w stanie `Resolved`) instalator automatycznie dostarcza brakujące źródła SxS/CAB, zapobiegając błędowi `0x800f081f` (`CBS_E_SOURCE_MISSING`).
> - W `Trybie 3` (`Single-Server Farm` z kontrolerem domeny AD DS i SQL Server 2017 na koncie gMSA na `WS2012R2`) instalator usuwa zakleszczenie SCM/LSASS (**Microsoft KB4294429**), konfigurując usługę `KdsSvc` jako `Automatic` (z zależnościami `RpcSs/NTDS/Netlogon/DNS/Kdc` i autorestartem) oraz dodając zależności `NTDS/Netlogon/KdsSvc` i `DelayedAutostart = 0` dla usług SQL.

---

### 2.2. Windows Server 2016 (`WS2016`, NT 10.0, Build 14393)
- **Wspierane edycje w `sp-installer`**: `SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`, `SPS2016`, `SPS2019`
- **Niewspierane edycje**: `SPSSE`

#### Dlaczego `SPSSE` (Subscription Edition) nie działa na Windows Server 2016:
1. **Blokada wersji kompilacji (`Build 14393 < 17763`)**: Instalator `setup.exe` (`svrsetup.dll` `16.0.14326+`) oraz `prerequisiteinstaller.exe` wymagają co najmniej Windows Server 2019 (`Build >= 17763`) i natychmiast blokują instalację na Windows Server 2016.

> **Automatyczne obejścia `sp-installer` na Windows Server 2016 (`SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`)**:
> - **Usunięta rola `Application-Server`**: Zamiast wycofanej roli `Application-Server` instalator aktywuje bezpośrednio wymagane funkcje IIS, WAS, `.NET 3.5/4.x`, WCF Activation oraz natywną funkcję `Windows-Identity-Foundation`.
> - **SharePoint 2013 z `.NET Framework 4.6+ / 4.8`**: Wstrzykiwane są zaktualizowane kontrolery `wsssetup.dll` / `svrsetup.dll` **`15.0.4709.1000`** (`KB3087184`) oraz poprawka uprawnień SDDL dla udziału `Analytics_*` w grupie roboczej (`WORKGROUP`).
> - **SharePoint 2010 na jądrze NT 10.0 (`PplWfe.MSI` i `oserver.MSI`)**: Na NT 10.0 `CreateServiceW` odrzuca pusty `StartName = "\\"` kodem `1057` (`ERROR_INVALID_SERVICE_ACCOUNT`, błąd MSI `1923` dla `FIMSynchronizationService`). `sp-installer` konfiguruje w XML konto startowe `NT AUTHORITY\System` dla pakietu `PplWfe`, chroni `oserver.MSI` przed kolizją `GetTickCount()` w `ArpWrite` (`Protect-SPOserverMsiArpTick`) na szybkich procesorach oraz mostkuje wersję instancji SQL Server (`10.50.6000.34`) dla narzędzia `dbwrap.exe` w trybie Stand-alone.

---

### 2.3. Windows Server 2019 (`WS2019`, NT 10.0, Build 17763)
- **Wspierane edycje w `sp-installer`**: **Wszystkie 7 edycji** (`SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`, `SPS2016`, `SPS2019`, `SPSSE`)
- **Niewspierane edycje**: *Brak*

> **Uwaga techniczna dla `SPF2013` i `SPS2013` na Windows Server 2019+ (`Build >= 17763`)**:
> - W czystym SharePoint 2013 metoda `Microsoft.SharePoint.Win32.SPKernel32.ReOpenFile` przekazuje do Win32 `ReOpenFile` niedozwoloną flagę `SECURITY_SQOS_PRESENT` (`0x00100000`) w `dwFlagsAndAttributes`. Jądro `Build >= 17763` odrzuca to wywołanie błędem `ERROR_INVALID_PARAMETER` (`87`), co podczas parsowania `seattle.master` w `PSConfig` (powyżej progu 5 MB bufora RAM `LargestMemoryBufferedFile`) powoduje awarię `0x80020009` / `0xC0000005` w `onetutil.dll`, a w IIS `w3wp.exe` przerywa upload plików > 5 MB.
> - Funkcja `Repair-SP2013WindowsServer2019ReOpenFileBug` rozwiązuje ten problem **bez jakiejkolwiek modyfikacji binarnej plików Microsoftu i bez wyłączania weryfikacji Strong Name**: wywołuje [`scripts/extra/Install-SP2013ReOpenFileShim.ps1`](../scripts/extra/Install-SP2013ReOpenFileShim.ps1), który lokalnie kompiluje [`SP2013ReOpenFileShim.cs`](../scripts/extra/sp2013-reopenfile-shim/SP2013ReOpenFileShim.cs) (`v1.0.1.0`, odczytujący prawdziwy numer kompilacji jądra przez `ntdll.dll!RtlGetVersion`, dzięki czemu niemanifestowane binarki SP2013 nie widzą zafałszowanego `6.2.9200`) do `.NET 4.x` GAC i konfiguruje standardowy `<appDomainManagerAssembly>` w plikach `psconfig.exe.config`, `psconfigui.exe.config`, `OWSTIMER.EXE.config` (z zachowaniem delegacji `HostSecurityManager` do `Microsoft.SharePoint.SPAppDomainManager`), `STSADM.EXE.config` oraz `aspnet.config` (dla IIS `w3wp.exe`), a Stage-2, PostConfig i `$PROFILE` PowerShell ładują shim automatycznie. W domyślnej domenie procesu (`Default AppDomain`) shim podmienia wyłącznie pojedynczy 8-bajtowy wskaźnik IAT `kernel32.dll!ReOpenFile` (przez standardowy `Marshal.GetFunctionPointerForDelegate`), aby wyzerować flagę `0x00100000` przed przekazaniem wywołania do `kernelbase.dll!ReOpenFile`. Plik `Microsoft.SharePoint.dll` zachowuje w 100% oryginalne podpisy Authenticode i Strong Name Microsoftu, shim przetrwa instalację aktualizacji zbiorczych (CU), nie powoduje alertów Windows Defender i można go czysto usunąć poleceniem `-Action Uninstall`. Uruchamianie SharePoint 2013 na `Build >= 17763` pozostaje poza oficjalną macierzą wsparcia Microsoftu (zalecane do środowisk testowych/laboratoryjnych).
> - Dla `SPS2013` po instalacji kwietniowego CU 2023 (`KB5002381`, `CVE-2022-41064`) funkcja `Ensure-SP2013DocumentConversionsAppServerAck` ustawia `AcknowledgedRunningOnAppServer = 1`, zapobiegając 180-sekundowemu timeoutowi usługi `DCLauncher15` podczas `PSConfig`.

---

### 2.4. Windows Server 2022 (`WS2022`, NT 10.0, Build 20348)
- **Wspierane edycje w `sp-installer`**: **Wszystkie 7 edycji** (`SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`, `SPS2016`, `SPS2019`, `SPSSE`)
- **Niewspierane edycje**: *Brak*

> **Automatyczne uzupełnienia `sp-installer` dla `SPS2016` / `SPS2019` / `SPSSE` (`Hive 16`) na Windows Server 2022 i 2025 (`Tryb 1 / Tryb 3`)**:
> 1. **Rejestracja bibliotek WCF Data Services 5.6.0 w GAC CLR v4 (`Ensure-SPWcfDataServices56GacRegistered`)**: W `SPS2016` / `SPS2019` instalator narzędziowy `WcfDataServices56.exe` (`5.6.0.61587`) wypakowuje pliki `Microsoft.Data.{Edm,OData,Services,Services.Client}.dll` oraz `System.Spatial.dll` do `Program Files (x86)\Microsoft WCF Data Services\5.6\bin\.NETFramework` bez rejestracji w `.NET 4.0` GAC (`C:\Windows\Microsoft.NET\assembly\GAC_MSIL`), co podczas wykonywania `SPSiteWssSequence` w `psconfig.exe -cmd configdb` wywołuje wyjątek `SPUpgradeException: One or more types failed to load` (`Microsoft.Data.Edm, Version=5.6.0.0`). `sp-installer` automatycznie rejestruje wszystkie 5 bibliotek w GAC CLR v4.
> 2. **Zgodność MinRole (`SingleServerFarm`, `Custom` + `Search`) i rejestracja usług (`-cmd services -install`)**: W linii `16.0` Project Server jest zintegrowany bezpośrednio z SharePoint Server (`ProjectCalcServiceInstance`), a wywołanie `-cmd services -provision` poza trybem standalone rzuca `NullReferenceException` przy braku aplikacji Project Server. `sp-installer` przekazuje `-localserverrole SingleServerFarm` w `Trybie 3`, obsługuje parę **MinRole `Custom`** (WFE/App/usługi Enterprise) + **MinRole `Search`** (dedykowany serwer Search 6/6 Active przez `-cmd configdb -connect`) w `Trybie 1` oraz wywołuje `-cmd services -install`.
> 3. **Specyfika SharePoint Server Subscription Edition (`SPSSE`)**: automatyczne przekazywanie obowiązkowego przełącznika `/IAcceptTheLicenseTerms` do `setup.exe /config` (eliminacja kodu `30203`), dodawanie `-dbencryption Optional` w `psconfig.exe -cmd configdb -create` / `-connect` (wymagane w `KB5002953` `16.0.20326.20440`), podwójny strażnik `Add-PSSnapin Microsoft.SharePoint.PowerShell` (`Get-Command Get-SPFarm`) oraz obsługa wbudowanego Distributed Cache (bez osobnego AppFabric 1.1).
> 4. **Pakiety językowe i aktualizacje zbiorcze (CU) dla linii `16.0`**: Konfiguracja XML używa `<Package Id="spswfe">` dla rdzenia oraz `<Setting Id="OSERVERLPK" Value="1"/>` dla pakietów językowych (`serverlanguagepack2016_*.exe`, `serverlanguagepack2019_*.exe`, `serverlanguagepackSE_*.iso`), a krok `sp-cu-update` instaluje w sekwencji poprawkę rdzenia (`sts*`) oraz wielojęzyczną (`wssloc*`, sierpień 2026 CU: `KB5002905` + `KB5002906` dla `SPS2016` -> `16.0.5565.1001` oraz `KB5002894` + `KB5002896` dla `SPS2019` -> `16.0.10417.20198`; dla `SPSSE` ujednolicony Unified CU `KB5002953` -> `16.0.20326.20440`).

---

### 2.5. Windows Server 2025 (`WS2025`, NT 10.0, Build 26100)
- **Wspierane edycje w `sp-installer`**: **Wszystkie 7 edycji** (`SPF2010`, `SPS2010`, `SPF2013`, `SPS2013`, `SPS2016`, `SPS2019`, `SPSSE`)
- **Niewspierane edycje**: *Brak*

> **Uwagi techniczne dla farm wieloserwerowych, `SPS2016`/`SPS2019`/`SPSSE` oraz `KB5070568` na Windows Server 2025 (`Build 26100`)**:
> - Oryginalne, podpisane cyfrowo biblioteki `svrsetup.dll` w `SPS2016` (`16.0.4351.1000`) oraz `SPS2019` (`16.0.10337.12109`) sprawdzają minimalną wersję jądra warunkiem większościowym (`>= 6.3` dla `SPS2016`, `>= 10.0.14393` dla `SPS2019`) i wymagają wyłącznie edycji serwerowej (`VER_NT_SERVER` / `VER_NT_DOMAIN_CONTROLLER`), dzięki czemu instalują się natywnie na Windows Server 2025 bez modyfikacji binariów. Wszystkie 6 topologii 2-serwerowych (`SPF2010`, `SPF2013`, `SPS2013`, `SPS2016`, `SPS2019`, `SPSSE` — WFE + dedykowany Search, Kerberos, SQL Server 2025 gMSA) zostały zweryfikowane E2E na WS2025.
> - **Ochrona duplikatów Machine SID w Windows Server 2025 `KB5070568` (`LsaSrv` Event ID `6167`)**: Sklonowane VM WS2025 o identycznym lokalnym Machine SID nie mogą wzajemnie uwierzytelniać się przez Kerberos/NTLM (blokada Search WCF i Distributed Cache). Przed dołączeniem sklonowanej maszyny do domeny wymagany jest `sysprep /generalize`; `Invoke-SPPostConfigVerifyAndSite.ps1` proaktywnie ostrzega po wykryciu zdarzeń `LsaSrv 6167`.
> - **Uprawnienia Enterprise Search (`DefaultApplicationsPath` i `TempPath`)**: Dla wszystkich edycji SharePoint Server (`SPS2013`–`SPSSE`) `Show-SPConfigWizard.ps1` oraz `SPInstaller.ConfigWizard.ps1` synchronizują `Search\Global\Gathering Manager\DefaultApplicationsPath`, tworzą zapisywalny katalog `SearchTemp` (ACL `WSS_WPG` + konto usługi Search) i ustawiają `TempPath` przed uruchomieniem usług Search — eliminując błędy `Event ID 1313` (`0x80070660`) oraz `mssdmn.exe` (`0x80070057`).
> - W `Trybie 3` (`Single-Server Farm`) automatyczna promocja kontrolera domeny Active Directory (`Install-ADDSForest`) na `WS2025` zawiera ochronę przed kolizją nazwy NetBIOS domeny w podsieci LAN, przypięcie adresu hosta udziału SMB w `drivers\etc\hosts` przed przełączeniem DNS na `127.0.0.1`, zadanie wznawiające oparte na grupie `BUILTIN\Administrators` (`S-1-5-32-544`) oraz ponowną synchronizację `Winlogon` `AutoAdminLogon` po zakończeniu `Install-ADDSForest`.

> **Dodatkowe automatyczne obejścia `sp-installer` dla `SPF2010` / `SPS2010` na `Build >= 26100` (`WS2025` oraz `WIN11` 24H2–26H2)**:
> 1. **Konflikt WIF CLR 4.0 w GAC CLR 2.0 (`BadImageFormatException`)**: W `Build >= 26100` funkcja `Windows-Identity-Foundation` rejestruje bibliotekę `Microsoft.IdentityModel.dll` skompilowaną dla CLR 4.0 (`v4.0.30319`) wewnątrz GAC CLR 2.0 (`C:\Windows\assembly\GAC_MSIL`), co blokuje oparty na CLR 2.0 (`v2.0.50727`) `psconfig.exe` SharePoint 2010. Funkcja `Ensure-SP2010Clr2GacCompatibility` zachowuje kopię CLR 4.0 w `Microsoft.NET\assembly` i odtwarza oryginalne biblioteki CLR 2.0 z oficjalnej paczki `Windows6.1-KB974405-x64.msu`.
> 2. **Usunięcie funkcji opcjonalnej `MicrosoftWindowsPowerShellV2` (`Build >= 26100` / `26200`)**: W Windows Server 2025 oraz Windows 11 25H2/26H2 usunięto klucz `HKLM:\SOFTWARE\Microsoft\PowerShell\1\PowerShellEngine` oraz projekcję `System.Management.Automation 1.0.0.0` do `GAC_MSIL` (choć pliki DLL nadal znajdują się w `C:\Windows\WinSxS\msil_*_1.0.0.0_*` skompresowane formatem `DCS\x01` LZMS). `sp-installer` automatycznie dekompresuje je przez `cabinet.dll` (`SPWinSxSDcsExpander`) do `GAC_MSIL` i rejestruje metadane `PowerShellVersion = "2.0"`, dzięki czemu instalator i przystawki SP2010 działają bez błędów.
> 3. **Usunięta przystawka `IIS-LegacySnapIn` oraz zamykanie CLR 2.0 w `stsadm.exe`**: Na `WS2025` i `WIN11` pomijana jest wycofana przystawka MMC IIS 6 (`hasIisLegacyMgmtConsole = false`, przy zachowaniu wymaganego `IIS-Metabase` / `IIS-IIS6ManagementCompatibility`), a monitor procesów zabezpiecza `stsadm.exe` przed zawieszeniem w `CorExitProcess` podczas instalacji pakietów językowych SP2010.

---

### 2.6. Systemy konsumenckie: Windows 7 SP1, Windows 8.1, Windows 10 oraz Windows 11 x64 (`WIN7SP1`, `WIN81`, `WIN10`, `WIN11`)
- **Wspierane edycje**:
  - **`SPF2010` oraz `SPS2010`** — na wszystkich czterech systemach konsumenckich (`Windows 7 SP1`, `Windows 8.1`, `Windows 10` oraz `Windows 11 x64`, w trybach `Standalone` oraz `Complete`, z `<Setting Id="AllowWindowsClientInstall" Value="True"/>`)
  - **`SPF2013` oraz `SPS2013` (SharePoint Foundation / Server 2013 z SP1)** — na wszystkich czterech systemach konsumenckich (`Windows 7 SP1`, `Windows 8.1`, `Windows 10` oraz `Windows 11 x64`, w trybach `Standalone` oraz `Complete`, z `<Setting Id="ALLOWINSTALLONWINDOWSCLIENT" Value="True"/>` i bezpośrednim łańcuchem `.msi` + `.msp` dla pakietów językowych)
- **Niewspierane edycje**: `SPS2016`, `SPS2019`, `SPSSE` na wszystkich systemach konsumenckich (a także `Tryb 3: Single-Server Farm`, który wymaga serwerowej roli kontrolera domeny `AD DS`)

#### Dlaczego `SPF2010` i `SPS2010` DZIAŁAJĄ na konsumenckich Windows 7 SP1, 8.1, 10 oraz **Windows 11 x64 (`21H2–26H2`, `Build 22000–26300`)**:
1. **Warunek `VER_GREATER_EQUAL` w `AllowWindowsClientInstall` (linia `14.0`)**: Oryginalne, podpisane cyfrowo biblioteki `wsssetup.dll` oraz `svrsetup.dll` (`14.0.7011.1000` z SP2) przy ustawieniu `<Setting Id="AllowWindowsClientInstall" Value="True"/>` sprawdzają wersję systemu operacyjnego warunkiem `>= 6.1 SP1` (`VER_GREATER_EQUAL`), dzięki czemu natywnie akceptują Windows 7 SP1, Windows 8.1, Windows 10 oraz Windows 11 (zarówno dla rdzenia, jak i pakietów językowych z `Display Level="basic"` i `SETUPCALLED="1"`).
2. **Automatyczne uzupełnienia `sp-installer` na systemach klienckich**:
   - Na **Windows 7 SP1 (`WIN7SP1`)**: automatyczna instalacja `.NET 4.8` + `WMF 5.1` (`KB3191566`) z zachowaniem `network_source.json` pod PowerShell 2.0 oraz dobór **SQL Server 2014 SP3** (`12.0` + `KB5029185`), ponieważ SQL Server 2017+ nie wspiera jądra `NT 6.1`.
   - Na wszystkich systemach klienckich (`WIN7SP1`–`WIN11`): weryfikacja pełnego zestawu funkcji DISM (`IIS-Metabase`, `IIS-WindowsAuthentication`, `WCF-*`, `Windows-Identity-Foundation`) oraz utworzenie i inicjalizacja katalogu `<DATADIR>\Config` (`...\14.0\Data\Config` / `...\15.0\Data\Config`) pomijanego przez MSI w trybie klienckim.
   - Na **Windows 11 (`WIN11`, w tym 24H2/25H2/26H2 `Build 26100–26300`)**: grupa równoważności pakietu `.NET 3.5` OnDemand CAB (`[26100, 26200, 26300]`), odtworzenie CLR 2.0 WIF (`KB974405`) w `GAC_MSIL` oraz projekcja PowerShell 2.0 z `WinSxS` — identycznie jak na `WS2025` — z lokalnym silnikiem **SQL Server 2025**.

#### Dlaczego `SPF2013` i `SPS2013` DZIAŁAJĄ na **Windows 7 SP1 (`WIN7SP1`)**, **Windows 8.1 (`WIN81`)**, **Windows 10 (`WIN10`)** oraz **Windows 11 (`WIN11`)** bez modyfikacji podpisanych binariów:
1. **Natywna akceptacja `6.1 SP1` oraz emulacja `6.2` w `PreCheckOs` (`VerifyVersionInfoW`) i `PreCheckServerPrereqs`**:
   - Zarówno w `SPF2013` (`sharepoint.exe`), jak i w `SPS2013` (`officeserver.img`), plik wykonywalny `setup.exe` deklaruje w manifeście `<compatibility>` wyłącznie identyfikator GUID systemu Windows 7 (`{35138b9a-5d96-4fbd-8e2d-a2440225f93a}`) i nie zawiera GUID-ów Windows 8.1 ani Windows 10/11.
   - Oryginalne, podpisane cyfrowo biblioteki `wsssetup.dll` oraz `svrsetup.dll` (`15.0.4709.1000`) w funkcji `PreCheckOs` przy ustawieniu `<Setting Id="ALLOWINSTALLONWINDOWSCLIENT" Value="True"/>` wykonują dwa sprawdzenia `KERNEL32!VerifyVersionInfoW`:
     - **`6.1` z `SPMajor = 1` (`VER_EQUAL`)** — przechodzi natywnie na **Windows 7 SP1 (`6.1.7601`)**,
     - **`6.2` z `SPMajor = 0` (`VER_EQUAL`)** — przechodzi natywnie na **Windows 8.1 (`6.3.9600`)**, **Windows 10 (`10.0.19045`)** oraz **Windows 11 (`10.0.22000–26300`)**, ponieważ dla procesów bez manifestu Win8.1/Win10 system zwraca emulowaną wersję **`6.2.9200`**.
   - Jednocześnie funkcja `PreCheckServerPrereqs` zachowuje flagę kliencką zarówno dla **`SKU 0x1110` (`SPF2013`)**, jak i **`SKU 0x110D` (`SPS2013`)**, pomijając kontrolę ról serwerowych Windows Server, a żaden z 39 pakietów `.msi` wewnątrz `officeserver.img` nie wymusza `ServerNT` / `ProductType != 1`.
2. **Bezpośrednia instalacja pakietów językowych `SPF2013` i `SPS2013` (`Install-SP2013ClientLanguagePack`)**:
   - Ponieważ `PreCheckServerPrereqs` zeruje flagę kliencką wyłącznie dla pakietów językowych (`SKU 0x1119` `WSSLPK` oraz `SKU 0x1112` `OSMui`), `sp-installer` na systemach klienckich instaluje oryginalne, podpisane przez Microsoft pakiety `.msi` (`wsslpk.msi` + 3 MUI + `svrproof.*` dla `SPF2013`; `osmui.msi` -> `Office15.OSMui.<kultura>` + 19 MUI + `svrproof.*` dla `SPS2013`) z `LAUNCHEDBYSETUPEXE=1`, nakłada pasujące łatki SP1 Mark 2 `.msp` (`KB2880555` / `KB2880554`) oraz wykonuje komendy `stsadm.exe -o mergejsstrings` i `stsadm.exe updateproductinfo`, po czym kwietniowe CU 2023 (`KB5002379` / `KB5002381`, `15.0.5545.1000`) i `PSConfig` wykonują się natywnie.
3. **Automatyczne uzupełnienia środowiskowe na `WIN7SP1`, `WIN10` oraz `WIN11` dla SharePoint 2013**:
   - Na **Windows 7 SP1 (`WIN7SP1`)**: nazwy cech DISM z gałęzi `6.1` (`IIS-ASPNET`, `WCF-HTTP-Activation`), rejestracja handlerów `.NET 4.0` w IIS 7.5 (`ServiceModelReg.exe -ia` + `aspnet_regiis.exe -iru` zgodnie z `KB2015129` dla warunku `runtimeVersionv2.0`), instalacja `Windows6.1-KB974405-x64.msu` (`WIF`) przed `MicrosoftIdentityExtensions-64.msi` oraz tworzenie udziału `Analytics_*` przez `Win32_Share` / `net.exe share` (wobec braku modułu `SmbShare` w Windows 7).
   - Na **Windows 10 (`WIN10`)**, **Windows 11 (`WIN11`, `Build 22000–26300`)** oraz **Windows Server 2025 (`WS2025`, `Build 26100`)**: automatyczna poprawka `Repair-SP2013WindowsServer2019ReOpenFileBug` (`SP2013.ReOpenFileShim v1.0.1.0`, `Build >= 17763`), poprawka SDDL udziału `Analytics_*` w `WORKGROUP`, `AcknowledgedRunningOnAppServer = 1` dla `SPS2013` `KB5002381`, pełna rejestracja Catalyst ARP / *Zarządzanie stanem poprawek* (`_admin/PatchStatus.aspx`) dla pakietów klienckich, `MSIFASTINSTALL=7` + restart bezczynnego `msiserver` (`3,2×` szybsza instalacja wielu LP na Build `26100+`) oraz — na jądrze `Build >= 26100` (`WS2025` oraz `WIN11` 24H2–26H2) — tymczasowy reset wpisu `Perflib` `_V2Providers\{23de4b5f-b724-4b36-9843-7d237f851a5f}` (`unlodctr.exe /m:OSRVmanifest.man`, przywracany w `finally`) zarówno dla `coreservermuisp-*.msp`, jak i `wssmui` (`{90150000-1015-...}`), eliminujący błąd `0x8007000d` (`ERROR_INVALID_DATA` / MSI `1603`). Wszystkie **342 / 342** oficjalne pakiety językowe Microsoftu we wszystkich 7 edycjach (w tym bośniacki łaciński `bs-Latn-BA` LCID `5146` oraz wszystkie 6 LIP-ów SP2013) zostały zweryfikowane na żywo.

#### Dlaczego linia `16.0` (`SPS2016`, `SPS2019`, `SPSSE`) nie działa na systemach konsumenckich:
1. **Całkowita blokada `wProductType == VER_NT_WORKSTATION` w SharePoint 2016 / 2019 / Subscription Edition (`16.0`)**:
   - W linii `16.0` usunięto wszelkie przełączniki klienckie; zarówno `prerequisiteinstaller.exe`, jak i `svrsetup.dll` bezwarunkowo wymagają edycji serwerowej Windows (`VER_NT_SERVER` lub `VER_NT_DOMAIN_CONTROLLER`).

---

## 3. Podsumowanie według wersji SharePoint

| Kod edycji | Pełna nazwa | Wspierane systemy Windows w `sp-installer` | Niewspierane systemy Windows | Lokalny SQL Server (`Standalone` / `Single-Server Farm`) |
| :--- | :--- | :--- | :--- | :--- |
| **`SPF2010`** | SharePoint Foundation 2010 z SP2 | `WS2012R2`, `WS2016`, `WS2019`, `WS2022`, `WS2025`, `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | *Brak (tryb 3 niedostępny na OS konsumenckich)* | **SQL Express Adv**: `2014 SP3` (`WIN7SP1`), `2017` (`WS2012R2`/`WIN81`), `2022` (`WS2016`/`WIN10`), `2025` (`WS2019`–`WS2025`/`WIN11`) |
| **`SPS2010`** | SharePoint Server 2010 z SP2 | `WS2012R2`, `WS2016`, `WS2019`, `WS2022`, `WS2025`, `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | *Brak (tryb 3 niedostępny na OS konsumenckich)* | **SQL Full (Dev/Eval)**: `2014 SP3` (`WIN7SP1`), `2017` (`WS2012R2`/`WIN81`), `2022` (`WS2016`/`WIN10`), `2025` (`WS2019`–`WS2025`/`WIN11`) |
| **`SPF2013`** | SharePoint Foundation 2013 z SP1 | `WS2012R2`, `WS2016`, `WS2019`, `WS2022`, `WS2025`, `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | *Brak (tryb 3 niedostępny na OS konsumenckich)* | **SQL Express Adv**: `2014 SP3` (`WIN7SP1`), `2017` (`WS2012R2`/`WIN81`), `2022` (`WS2016`/`WIN10`), `2025` (`WS2019`–`WS2025`/`WIN11`) |
| **`SPS2013`** | SharePoint Server 2013 z SP1 | `WS2012R2`, `WS2016`, `WS2019`, `WS2022`, `WS2025`, `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | *Brak (tryb 3 niedostępny na OS konsumenckich)* | **SQL Express Adv** (`WS*` `Standalone`) / **SQL Full** (`WIN*` oraz `Single-Server Farm`): `2014 SP3` (`WIN7SP1`), `2017` (`WS2012R2`/`WIN81`), `2022` (`WS2016`/`WIN10`), `2025` (`WS2019`–`WS2025`/`WIN11`) |
| **`SPS2016`** | SharePoint Server 2016 | `WS2012R2`, `WS2016`, `WS2019`, `WS2022`, `WS2025` | `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | **SQL Full**: `2017` (`WS2012R2`), `2022` (`WS2016`), `2025` (`WS2019`–`WS2025`) |
| **`SPS2019`** | SharePoint Server 2019 | `WS2016`, `WS2019`, `WS2022`, `WS2025` | `WS2012R2`, `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | **SQL Full**: `2022` (`WS2016`), `2025` (`WS2019`–`WS2025`) |
| **`SPSSE`** | SharePoint Server Subscription Edition | `WS2019`, `WS2022`, `WS2025` | `WS2012R2`, `WS2016`, `WIN7SP1`, `WIN81`, `WIN10`, `WIN11` | **SQL Full**: `2025` (`WS2019`/`WS2022`/`WS2025`) |
