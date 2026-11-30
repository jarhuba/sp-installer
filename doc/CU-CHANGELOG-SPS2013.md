# SharePoint Server 2013 (`SPS2013`) — Historia Service Packów i Cumulative Updates (`2012` – `2023`)

*Nawigacja: [README](README.md) | [Changelog instalatora](CHANGELOG.md) | [SPF2010](CU-CHANGELOG-SPF2010.md) · [SPS2010](CU-CHANGELOG-SPS2010.md) · [SPF2013](CU-CHANGELOG-SPF2013.md) · **SPS2013** · [SPS2016](CU-CHANGELOG-SPS2016.md) · [SPS2019](CU-CHANGELOG-SPS2019.md) · [SPSSE](CU-CHANGELOG-SPSSE.md)*

> [!IMPORTANT]
> **Status cyklu życia:** Wsparcie dodatkowe (*Extended Support*) dla SharePoint Server 2013 zakończyło się **11 kwietnia 2023 r.** Ostatnią wydaną przez Microsoft aktualizacją zbiorczą w historii produktu jest **kwiecień 2023 CU — kompilacja `15.0.5545.1000` (`KB5002381`, `ubersrv2013-kb5002381-fullfile-x64-glb.exe`)**. Katalog [`config/links-sp-server-2013.json`](../config/links-sp-server-2013.json) w `sp-installer` automatyzuje pełny łańcuch: **SP1 Mark 2 (`KB2880552` + LP `KB2880554`)**, zaktualizowany kontroler **`svrsetup.dll` `15.0.4709.1000` (`KB3087184`)**, **Proofing Tools (`KB2920730`)** oraz końcowe **April 2023 Uber CU (`KB5002381`)**.

---

## 1. Podsumowanie wydań bazowych i pakietów w `sp-installer`

| Parametr | Wartość |
|---|---|
| Linia wydawnicza / Hive | **`15.0`** (`C:\Program Files\Microsoft Office Servers\15.0` + `...\Web Server Extensions\15`) |
| Wydanie RTM | Październik / Listopad 2012 — **`15.0.4420.1017`** (`officeserver.img`) |
| March 2013 Public Update | Marzec 2013 — **`15.0.4481.1005`** (`KB2767999` + `KB2768000`) |
| Service Pack 1 (SP1 Mark 1 — wycofany) | Luty 2014 — **`15.0.4569.1506`** (`KB2817429` — wycofany w kwietniu 2014 r.) |
| **Service Pack 1 Mark 2 (wymagana baza)** | **Kwiecień 2014 — `15.0.4571.1502`** (**`KB2880552`** Server, **`KB2880554`** Server LP) |
| Poprawka instalatora dla `.NET 4.6+` | Wrzesień 2015 — **`15.0.4709.1000`** (**`KB3087184`** — zaktualizowany `svrsetup.dll`) |
| Koniec wsparcia podstawowego (*Mainstream*) | 10 kwietnia 2018 |
| **Koniec wsparcia dodatkowego (*EOL*)** | **11 kwietnia 2023** |
| **Ostatnie CU w `sp-installer`** | **Kwiecień 2023 — `15.0.5545.1000` (`KB5002381`, `ubersrv2013-kb5002381-fullfile-x64-glb.exe`)** |

---

## 2. Historia kluczowych Cumulative Updates i poprawek bezpieczeństwa (od najnowszych do RTM)

Pakiet *Uber* (`ubersrv2013-*`) aktualizuje jednocześnie rdzeń Foundation oraz wszystkie aplikacje usługowe edycji Standard i Enterprise (*Managed Metadata*, *User Profile Service*, *Enterprise Search*, *Secure Store*, *Excel Calculation Services*, *PowerPivot / BI*, *PerformancePoint*, *Visio Services*, *Word Automation*, *Machine Translation*, *Work Management*, *eDiscovery*).

| Data wydania | Kompilacja (`Build`) | Artykuł KB (Server Uber CU) | Typ wydania | Najważniejsze zmiany, funkcje hybrydowe i załatane podatności (CVE) |
|---|---|---|---|---|
| **2023-04** *(EOL)* | **`15.0.5545.1000`** | **`KB5002381`** *(Project: `KB5002380`)* | **Final Cumulative Update** | **Ostatnia aktualizacja w historii SPS2013** (zintegrowana w `sp-installer`). Załatano luki RCE w *Word Automation Services*, *Excel Services* i kontrolkach witryn publikowania (`CVE-2023-28295`, `CVE-2023-24950`). *(Po kwietniu 2023 r. luki takie jak `CVE-2023-24955` nie były już łatane dla linii `15.0`).* |
| **2023-03** | `15.0.5537.1000` | `KB5002357` | Cumulative Update | Poprawki uwierzytelniania OAuth/S2S, hybrydowego wyszukiwania (*Cloud Hybrid Search*) i stabilności indeksowania. |
| **2023-01** | `15.0.5519.1000` | `KB5002331` | Cumulative Update | Poprawki bezpieczeństwa STS/certyfikatów (`CVE-2023-21743`) oraz renderowania nowoczesnych czcionek w *Word Automation*. |
| **2022-11** | `15.0.5501.1000` | `KB5002302` | Security / CU | Utwardzenie usługi *Document Conversions Launcher (`DCLauncher15`)* po lukach bezpieczeństwa (`CVE-2022-41064`) — usługa na serwerze aplikacyjnym wymaga odtąd jawnego klucza rejestru `AcknowledgedRunningOnAppServer = 1` (automatycznie ustawianego w `sp-installer`, aby uniknąć 180 s timeoutu w `PSConfig`). |
| **2022-05** | `15.0.5445.1000` | `KB5002197` | Security / CU | Załatanie luk RCE w analizie widoków list, *Excel Services* i *Visio Services* (`CVE-2022-29108`, `CVE-2022-29107`). |
| **2021-11** | `15.0.5397.1000` | `KB5002057` | Security / CU | Załatanie krytycznych luk RCE w imporcie pakietów projektowych (*Design Manager*) i usługach BI (`CVE-2021-42294`). |
| **2021-05** | **`15.0.5345.1000`** | **`KB5001933`** | **Krytyczne Security / CU** | Załatanie krytycznej podatności **RCE `CVE-2021-28474`** (*Server-Side Control Interpretation Conflict*) na stronach publikowania i układach stron (*Page Layouts*). |
| **2020-07** | **`15.0.5249.1000`** | **`KB4484443`** | **Krytyczne Security / CU** | Załatanie głośnej luki **RCE `CVE-2020-1147`** (deserializacja `DataSet` / `DataTable` w *PerformancePoint*, *Excel Services*, *BDC* i Web Partach) oraz luki **RCE `ToolPane.aspx` (`CVE-2020-1023` / `CVE-2020-1444`)**. |
| **2020-02** | `15.0.5215.1000` | `KB4484265` | Cumulative Update | Wprowadzenie obsługi `SameSite=None` dla ciasteczek uwierzytelniania SAML/ADFS/OIDC i integracji z aplikacjami *Provider-Hosted Add-ins*. |
| **2019-02** | **`15.0.5111.1001`** | **`KB4462152`** | **Krytyczne Security / CU** | Załatanie aktywnie wykorzystywanej podatności **RCE `CVE-2019-0604`** (deserializacja XML w `PickerDialog` / *Business Connectivity Services*). |
| **2018-03** | `15.0.5023.1000` | `KB4018336` | Cumulative Update | Wejście w gałąź `15.0.5xxx`; poprawki hybrydowej taksonomii, *User Profile Active Directory Import (AD Import)* oraz pełnego szyfrowania **TLS 1.2**. |
| **2016-09** | `15.0.4859.1000` | `KB3118289` | Milestone (**WS2016**) | Oficjalne wsparcie dla hostowania SharePoint Server 2013 z SP1 na **Windows Server 2016** oraz udoskonalenia *Cloud Search Service Application (Cloud SSA)*. |
| **2015-08 / 2015-12** | `15.0.4745.1000` – `4779.1000` | `KB3055009` / `KB3114340` | Milestone (**Cloud Hybrid Search & TLS 1.2**) | Dodanie usługi **Cloud Search Service Application (*Cloud Hybrid Search*)** umożliwiającej indeksowanie lokalnych zasobów SPS2013 bezpośrednio do indeksu wyszukiwania Office 365 oraz wsparcie **TLS 1.2**. |
| **2015-09** | **`15.0.4709.1000`** | **`KB3087184`** | **Setup Engine Hotfix** | Zaktualizowany kontroler instalatora **`svrsetup.dll`** usuwający blokadę `.NET Framework 4.6+` podczas uruchamiania `setup.exe` na zaktualizowanych serwerach i WS2016–WS2025. |
| **2014-04** | **`15.0.4571.1502`** | **`KB2880552`** *(LP: `KB2880554`)* | **Service Pack 1 Mark 2** | **Obowiązkowy poziom bazowy.** Zastępuje wycofany SP1 Mark 1 (`KB2817429`); dodaje wsparcie dla **Windows Server 2012 R2**, **SQL Server 2014**, przełącznik integracji społecznościowej *Yammer* zamiast *Newsfeed*, łącznik chmurowy *OneDrive for Business* oraz ulepszenia *SkyDrive Pro / OData JSON Light*. *(6 dodatkowych LIP-ów `az/bs/cy/ga/mk/prs` wydano jako zintegrowane obrazy post-SP1 `15.0.4607.1000`, obsługiwane w `sp-installer`).* |
| **2014-02** | `15.0.4569.1506` | `KB2817429` | Service Pack 1 *(Mark 1)* | Pierwsze wydanie SP1 (wycofane z pobierania w kwietniu 2014 r. i zastąpione przez `KB2880552`). |
| **2013-03** | `15.0.4481.1005` | `KB2768000` | March 2013 Public Update | Pierwsza obowiązkowa aktualizacja bazowa po RTM stabilizująca nowy silnik *FAST-integrated Enterprise Search (`OSearch15`)*, *Distributed Cache* i *Social Feeds*. |
| **2012-10** | `15.0.4420.1017` | — | **RTM** | Pierwsze wydanie SharePoint Server 2013: natywne połączenie klasycznego wyszukiwania SharePoint i **FAST Search** w jeden 6-komponentowy silnik `OSearch15` (*Continuous Crawl*, *Query Rules*, *Display Templates*), *Cross-Site Publishing*, *Managed Navigation*, *Community Sites*, *eDiscovery Center*, *Machine Translation*, *Work Management* oraz integracja z *Workflow Manager 1.0* i *Office Web Apps Server 2013*. |

---

## 3. Specyfika instalacji i utrzymania CU `SPS2013` w `sp-installer`

1. **Automatyczny slipstream SP1 Mark 2 + `KB3087184` zarówno dla rdzenia, jak i każdego Language Packa (`\updates`)**:
   - **Rdzeń (`SPS2013` Core):** ponieważ oficjalne obrazy `officeserver_<lang>.img` mają bazę RTM (`15.0.4420.1017`), `sp-installer` przed uruchomieniem `setup.exe` rozpakowuje odpowiedni pakiet **SP1 Mark 2 (`KB2880552`)** do `<Core>\updates\` i wstrzykuje `svrsetup.dll` (`15.0.4709.1000`, `KB3087184`) do `<Core>\` oraz `<Core>\updates\`.
   - **Pakiety językowe (`svr_lpk_sp1_x64_<lang>.img`):** analogicznie podczas rozpakowywania każdego wybranego pakietu językowego (`Steps.OS.ps1`) `sp-installer` **wypakowuje odpowiedni pakiet LP SP1 Mark 2 (`KB2880554`) bezpośrednio do folderu `InstallersUnpacked\svr_lpk_sp1_x64_<lang>\updates\`** oraz kopiuje `svrsetup.dll` (`15.0.4709.1000`) do katalogu głównego LP i jego `\updates\`. Instalator `setup.exe` danego LP wgrywa łatki SP1 Mark 2 wprost ze swojego folderu `\updates` w trakcie instalacji, a `Ensure-SP2013SlipstreamUpdatesApplied` dodatkowo weryfikuje wszystkie pliki `.msp` z `\updates` (i nakłada je bezpośrednio w trybie klienckim Windows 7–11; 6 pakietów LIP `az/bs/cy/ga/mk/prs` ma już zintegrowaną bazę post-SP1 `15.0.4607.1000`).
   - **Proofing Tools i końcowe CU:** po doprowadzeniu rdzenia i pakietów językowych do bazy SP1 Mark 2 (`15.0.4571.1502`) instalator nakłada łatki **Proofing Tools (`KB2920730`)**, a następnie końcowy pakiet **April 2023 Uber CU (`KB5002381`, `15.0.5545.1000`)**.
2. **Automatyczne poprawki `DCLauncher15`, `Managed Metadata` i `SearchTemp`**:
   - Kreator `sp-installer` automatycznie ustawia `AcknowledgedRunningOnAppServer = 1` (wymagane od `KB5002302`/`KB5002381`), uruchamia Stage-2 z `-NonInteractive` oraz przygotowuje katalogi `DefaultApplicationsPath` i `SearchTemp` z uprawnieniami dla konta `OSearch15`, eliminując błąd `Event ID 1313` przy pełnym indeksowaniu.
3. **Weryfikacja wersji po aktualizacji**:
   ```powershell
   Add-PSSnapin Microsoft.SharePoint.PowerShell
   (Get-SPFarm).BuildVersion   # Oczekiwane po pełnej instalacji: 15.0.5545.1000
   ```
