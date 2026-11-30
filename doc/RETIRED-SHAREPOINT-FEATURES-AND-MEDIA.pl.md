# Wycofane instalki, aktualizacje i technologie ekosystemu Microsoft SharePoint (`2010` – `Subscription Edition`)

*Wersja językowa: **Polski** | [English](RETIRED-SHAREPOINT-FEATURES-AND-MEDIA.en.md) | [Macierz kompatybilności](UNSUPPORTED-SHAREPOINT-EDITIONS.pl.md) | [Powrót do README](README.md)*

Dokument zestawia w jednym miejscu dwie grupy wycofań w ekosystemie lokalnym i hybrydowym **Microsoft SharePoint**:
1. **Binaria, obrazy instalacyjne, pakiety CU i narzędzia usunięte przez Microsoft z publicznej dystrybucji** (wraz ze sposobem, w jaki radzi sobie z nimi [`sp-installer`](README.md)),
2. **Technologie, aplikacje usługowe i funkcje wyłączone lub usunięte** w kolejnych generacjach SharePoint (`2010` → `2013` → `2016` → `2019` → `Subscription Edition`).

---

## 1. Wycofane i usunięte pliki instalacyjne oraz kanały dystrybucji

### 1.1. Obrazy bazowe i pakiety językowe usunięte z Microsoft Download Center

| Produkt / Pakiet | Co zostało wycofane z dystrybucji | Stan na serwerach Microsoft i obsługa w `sp-installer` |
|---|---|---|
| **`SharePoint Server 2013` — 15 z 25 zlokalizowanych instalek bazowych (`id=16631`, `officeserver_<lang>.img`)** | Strona pobierania `id=16631` została całkowicie usunięta, a z CDN skasowano obrazy bazowe dla **15 języków**: **`pl-PL` (polski)**, `cs-CZ`, `da-DK`, `el-GR`, `fi-FI`, `hu-HU`, `ko-KR`, `nb-NO`, `nl-NL`, `pt-BR`, `pt-PT`, `sv-SE`, `th-TH`, `tr-TR`, `zh-TW`. | Na `download.microsoft.com` przetrwało wyłącznie **10 obrazów RTM (`15.0.4420.1017`)**: `en-US`, `ar-SA`, `de-DE`, `es-ES`, `fr-FR`, `he-IL`, `it-IT`, `ja-JP`, `ru-RU`, `zh-CN` ([`config/links-sp-server-2013.json`](../config/links-sp-server-2013.json)). Co ciekawe, na CDN nadal leżą wszystkie **25** zlokalizowanych aktualizacji SP1 Mark 2 (`KB2880552`), lecz bez brakującego obrazu bazowego (np. `officeserver_pl-pl.img` z dawnego MSDN/VLSC) polskie środowisko `SPS2013` buduje się z bazy `en-US` + polskiego Language Packa `svr_lpk_sp1_x64_pl-pl.img` + `KB2880554`. |
| **Zintegrowany obraz `SharePoint Server 2013 with SP1` (`ISO`)** | Nigdy nie udostępniony (lub wycofany) z publicznego Download Center — dostępny wyłącznie dla subskrybentów VLSC / MSDN. | `sp-installer` automatycznie wykonuje slipstream pakietu **SP1 Mark 2 (`KB2880552`)** oraz zaktualizowanego `svrsetup.dll` (`KB3087184`) do folderu `\updates` obrazu RTM przed startem `setup.exe`. |
| **Wadliwe wydania *Service Pack 1 Mark 1* dla SharePoint 2013 (`2014-02`, `15.0.4569.1506`)** | Pakiety **`KB2817439`** (`SPF2013`) oraz **`KB2817429`** (`SPS2013`) wycofano awaryjnie w kwietniu 2014 r., gdyż uniemożliwiały instalację późniejszych aktualizacji zbiorczych. | Zastąpione w katalogach `sp-installer` obowiązkowym wydaniem **SP1 Mark 2 (`15.0.4571.1502`)**: `KB2880551`/`KB2880555` (`SPF2013`) oraz `KB2880552`/`KB2880554` (`SPS2013`). |
| **Selektor języka Bośniackiego (`bs-Latn-BA`, LCID `5146`) oraz brakujące pakiety LP / Proofing** | Na stronach Download Center formularz wyboru języka kierował do błędnego kodu `/bs-ba/` (`404 Not Found`); ponadto Microsoft nigdy nie wydał 5 pakietów LP w `SPS2010` (`45/50`), 1 pakietu LP w `SPSSE` (`49/50`), osobnych łatek SP1 Mark 2 dla 6 LIP-ów SP2013 (`az`, `bs`, `cy`, `ga`, `mk`, `prs`) ani słownika Proofing `KB2920730` dla Dari (`prs-AF`). | `sp-installer` odwołuje się bezpośrednio do zweryfikowanych po `SHA-256` ścieżek CDN `/bs-latn-ba/`, pokrywając **342 / 342** wszystkich wydanych kiedykolwiek przez Microsoft oficjalnych pakietów językowych. |

---

### 1.2. Czystka podpisów *SHA-1* (`sierpień 2020`) oraz zamknięcie *Hotfix Request Service*

W sierpniu 2020 r. Microsoft usunął z Download Center tysiące starszych plików binarnych podpisanych wyłącznie algorytmem SHA-1 oraz wyłączył usługę wysyłania paczek *Hotfix / Full CU* na e-mail:

1. **Wszystkie pełne instalatory `.exe` *Full Server / Uber CU* dla `SharePoint 2010`** — w tym nawet ostatni kwietniowy pakiet `KB4504742` (`2021-04`) oraz wszystkie wcześniejsze pełne pakiety CU z lat `2010–2020` (zobacz [CU-CHANGELOG-SPS2010.md](CU-CHANGELOG-SPS2010.md)). W publicznym *Microsoft Update Catalog* przetrwały wyłącznie pojedyncze paczki bezpieczeństwa `.cab` (`KB4504709` WSS + 48× `wssmui-*`, `KB4504701` Word Automation, `KB4486736` Excel Services), z których korzysta [`config/links-sp-server-2010.json`](../config/links-sp-server-2010.json).
2. **Historyczne aktualizacje CU dla `SharePoint 2013` sprzed ok. 2018 r.** — zastąpione w całości przez ostatnie kumulatywne pakiety z kwietnia 2023 r. (`KB5002379` dla `SPF2013` i `KB5002381` dla `SPS2013`, kompilacja `15.0.5545.1000`).
3. **Martwe linki zaszyte w oryginalnym `prerequisiteinstaller.exe` (`2010` i `2013`)** — stare przekierowania `go.microsoft.com` do części wymagań wstępnych (m.in. poprawki WCF Data Services `Windows6.1-KB976462-v2-x64.msu` na Windows 7/2008 R2, starszych kompilacji *SQL Server 2008 R2 Native Client*, *ADOMD.NET*, *Chart Controls*, *Filter Pack 2.0*, *AppFabric 1.1*) zwracają dziś błąd `404`, przez co uruchomienie natywnego `prerequisiteinstaller.exe` online bez przygotowanego katalogu lokalnego kończy się niepowodzeniem (`sp-installer` pobiera zaktualizowane, podpisane SHA-2 odpowiedniki bezpośrednio z zweryfikowanych adresów w `config/links-prerequisites.json`).

---

### 1.3. Wycofane całe linie produktowe i narzędzia instalacyjne

- **Edycja *SharePoint Foundation* (wcześniej *Windows SharePoint Services 2.0 / 3.0*)** — całkowicie wycofana po wersji **2013**. Od *SharePoint Server 2016* nie istnieje żadna bezpłatna edycja bazowa dołączana do licencji Windows Server.
- **Search Server 2008 / 2010 Express** oraz samodzielny **FAST Search Server 2010 for SharePoint** — zlikwidowane (silnik FAST zintegrowano wewnątrz `OSearch15` w SharePoint 2013, a bezpłatny Search Server Express wycofano bez następcy).
- **Kanał *Microsoft Web Platform Installer (`WebPI`)* (wyłączony `31 grudnia 2022 r.`)** — zamknięcie feedów XML WebPI uniemożliwiło standardową instalację **Workflow Manager 1.0** dla przepływów pracy SharePoint 2013 (wymuszając migrację na osobno wydany *SharePoint Workflow Manager*).
- **Publiczne nośniki *Office Web Apps 2010 / 2013* oraz *Office Online Server (`OOS`)*** — usunięte z otwartego Download Center (dostępne wyłącznie w VLSC / subskrypcjach Visual Studio; dodatkowo wsparcie dla lokalnego **Office Online Server kończy się 31 grudnia 2026 r.** bez nowego odpowiednika on-premises).
- **Windows Server AppFabric 1.1 for Windows Server** — zakończył wsparcie w 2017 r. (utrzymywany jedynie w kontekście SharePoint 2013–2019), a w **SharePoint Server Subscription Edition** został całkowicie usunięty z dystrybucji i zastąpiony wbudowaną usługą Distributed Cache.
- **SharePoint Designer 2010 / 2013** oraz **InfoPath 2010 / 2013** — brak nowych wersji od 2013 r.; koniec wsparcia obu narzędzi **14 lipca 2026 r.**
- **Forefront Protection 2010 for SharePoint** — wycofany dedykowany antywirus serwerowy (w SP2019 `KB5002358` i `SPSSE` zastąpiony integracją ze standardowym interfejsem **Windows AMSI** i Microsoft Defender).
- **Bezpośrednie publiczne obrazy ISO SQL Server 2014 SP3 Full oraz wybranych łatek GDR** (`KB5029185`) — usunięte z otwartych linków pobierania (`downloadUrl: null` w [`config/links-sql.json`](../config/links-sql.json)).

---

## 2. Technologie, usługi i funkcje wyłączone przez Microsoft w SharePoint

### 2.1. Synchronizacja plików i „dyski sieciowe”

| Technologia | Moment wyłączenia / usunięcia | Szczegóły i następca |
|---|---|---|
| **SkyDrive Pro oraz klient synchronizacji `groove.exe`** *(dawny SharePoint Workspace 2010)* | Zmiana nazwy `2014`; deprecjacja w `SPS2019`; blokada w M365 `2021`; usunięcie w `SPSSE` | Po przegranym sporze o znak towarowy *SkyDrive* z nadawcą BSkyB usługa przyjęła nazwę *OneDrive for Business*, a problematyczny silnik synchronizacji `groove.exe` (ograniczony do 20 000 elementów i podatny na uszkodzenia cache) został zastąpiony klientem nowej generacji **`onedrive.exe`**. |
| **„Otwórz w Eksploratorze” (*Open with Explorer* / mapowanie WebDAV z przeglądarki)** | `2022` – `2023` *(wyłączenie IE11)* | Funkcja opierała się na Internet Explorerze 11, kontrolkach ActiveX (`Stssync` / `OWSSUPP.DLL`) i usłudze `WebClient`. Po usunięciu IE11 w nowoczesnych przeglądarkach zastąpiona synchronizacją `onedrive.exe`. |

---

### 2.2. Sklep z aplikacjami, model rozszerzeń i rozwiązania niestandardowe

| Technologia | Moment wyłączenia / usunięcia | Szczegóły i następca |
|---|---|---|
| **Publiczny *SharePoint Store* (sklep z apkami) + model *SharePoint Add-ins (`Apps`)* + *Azure ACS*** | Wygaszanie `2023–2025`; **całkowite zamknięcie 2 kwietnia 2026 r.** | Microsoft zamknął możliwość pobierania i kupowania aplikacji z publicznego *SharePoint Store* (zarówno w chmurze, jak i na serwerach lokalnych `SPS2013`–`SPSSE`!), wyłączył usługę uwierzytelniania *Azure Access Control Service (ACS)* i uśmiercił model `.app` w SharePoint Online. Na serwerach on-premises działają wyłącznie paczki `.app` wdrożone ręcznie do lokalnego *App Catalog*; docelowym modelem jest **SharePoint Framework (`SPFx`)**. |
| **Sandboxed Solutions z kodem zarządzanym (`.wsp` z C#/VB.NET)** | Deprecjacja `2014`; blokada w SPO `2016`; usunięcie w `SPS2019` i `SPSSE` | Wykonywanie własnego kodu .NET w procesie `SPUCWorkerProcess.exe` było źródłem powtarzających się luk zdalnego wykonania kodu (RCE) i zostało całkowicie zablokowane. |

---

### 2.3. Formularze, aplikacje bazodanowe i przepływy pracy

| Technologia | Moment wyłączenia / usunięcia | Szczegóły i następca |
|---|---|---|
| **Access Services (`2010` oraz `2013`)** *(bazy Access jako aplikacje WWW w SharePoint)* | Wyłączone w SPO `2018`; **usunięte w `SPS2019` i `SPSSE`** | Całkowicie usunięte z architektury on-premises; Microsoft zaleca migrację na *Power Apps*, *Dataverse* lub nowoczesne *Listy SharePoint*. |
| **InfoPath Forms Services** | Koniec wsparcia **14 lipca 2026 r.** *(również na `SPSSE`)* | Po 14 lipca 2026 r. usługa renderowania formularzy XML InfoPath nie jest już wspierana ani łatana pod kątem bezpieczeństwa. |
| **Silniki przepływów pracy *Workflow 2010* oraz *Workflow 2013*** | SPO: wyłączone `11.2020` (`WF 2010`) i `04.2026` (`WF 2013`); koniec wsparcia SPD 2013 `07.2026` | W chmurze całkowicie zastąpione przez *Power Automate*; w środowiskach lokalnych wymagają migracji lub przejścia na *SharePoint Workflow Manager* / zewnętrzne silniki BPM. |

---

### 2.4. Usługi aplikacyjne, BI, Silverlight i funkcje społecznościowe

| Technologia | Moment wyłączenia / usunięcia | Szczegóły i następca |
|---|---|---|
| **Work Management Service** *(agregacja zadań z Exchange, Project i SharePoint)* | **Usunięte w `SPS2016`** | Usługa obecna wyłącznie w jednej wersji (SharePoint Server 2013); wycofana na rzecz chmurowego *Planner / Microsoft To Do*. |
| **Machine Translation Service** *(maszynowe tłumaczenie dokumentów Word/XLIFF)* | **Usunięte w `SPS2019` i `SPSSE`** | Przestała działać po wyłączeniu przez Microsoft starszego backendu chmurowego *Bing Translator API v2*. |
| **Wbudowany *Excel Services*** | **Usunięte z rdzenia w `SPS2016`** | Przeniesione z wewnętrznej aplikacji usługowej SharePointa do zewnętrznego serwera **Office Online Server (`OOS`)**. |
| **PerformancePoint Services, galerie *PowerPivot Silverlight*, *Visio Silverlight* i *Silverlight Web Part*** | Koniec Silverlight: `10.2021`; PerformancePoint EOL: `2026` | Śmierć wtyczki przeglądarkowej Silverlight wyłączyła interaktywne galerie karuzelowe BI i starsze wizualizacje; następcą raportowym jest *Power BI Report Server*. |
| **Usługi konwersji dokumentów (*Document Conversions* — `DCLoadBalancer` / `DCLauncher`)** | Deprecjacja w `SPS2019`; blokada domyślna od `11.2022` (`KB5002302`) | Wieloletnie źródło luk bezpieczeństwa; od listopada 2022 r. wymaga ręcznego potwierdzenia kluczem rejestru `AcknowledgedRunningOnAppServer = 1`. |
| **Publiczne witryny WWW (*Public Websites* w SharePoint Online)** | Wyłączone `2015` – `2018` | Całkowicie zlikwidowana możliwość hostowania publicznych stron firmowych na SharePoint Online. |
| **Tagi i Notatki (*Tags & Notes*) oraz mikroblog *Aggregated Newsfeed*** | Tags & Notes: `SPS2016`/`2019`; Newsfeed: tylko do odczytu w `SPS2019`, usunięty w `SPSSE` | Wycofane funkcje społecznościowe z epoki SharePoint 2010/2013 na rzecz *Yammer / Viva Engage*. |

---

### 2.5. Architektura farmy, synchronizacja profili i protokoły bezpieczeństwa

| Technologia | Moment wyłączenia / usunięcia | Szczegóły i następca |
|---|---|---|
| **Tryb instalacji *Stand-alone* (z wbudowanym SQL Server Express)** | **Usunięty w `SPS2016`** | Zastąpiony architekturą **MinRole (`SingleServerFarm`)** wymagającą pełnej instancji SQL Server. |
| **User Profile Synchronization Service oparty na FIM (`miiserver.exe`)** | **Usunięty w `SPS2016`** | Zintegrowany dwukierunkowy silnik Forefront Identity Manager zastąpiono szybkim jednokierunkowym **Active Directory Import (*AD Import*)** lub zewnętrznym serwerem *Microsoft Identity Manager (MIM)*. |
| **Klasyczne uwierzytelnianie (*Classic Mode Auth*), *Digest Auth*, *NTLMv1* oraz *TLS 1.0 / 1.1*** | `SPS2019` – `SPSSE` | Zastąpione uwierzytelnianiem opartym na oświadczeniach (*Claims*: Kerberos, SAML, **OpenID Connect 1.0** z zaszyfrowanymi tokenami JWE w `SPSSE` `26H1`) oraz szyfrowaniem **TLS 1.2 / TLS 1.3** (w tym komunikacją SQL po **TDS 8.0** od `SPSSE` `25H1`). |
