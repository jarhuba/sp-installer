# SharePoint Server 2016 (`SPS2016`) — Historia Feature Packów i Cumulative Updates (`2016` – `2026`)

*Nawigacja: [README](README.md) | [Changelog instalatora](CHANGELOG.md) | [SPF2010](CU-CHANGELOG-SPF2010.md) · [SPS2010](CU-CHANGELOG-SPS2010.md) · [SPF2013](CU-CHANGELOG-SPF2013.md) · [SPS2013](CU-CHANGELOG-SPS2013.md) · **SPS2016** · [SPS2019](CU-CHANGELOG-SPS2019.md) · [SPSSE](CU-CHANGELOG-SPSSE.md)*

> [!IMPORTANT]
> **Status cyklu życia:** Wsparcie dodatkowe (*Extended Support*) dla SharePoint Server 2016 zakończyło się **14 lipca 2026 r.** (z domknięciem cyklu poprawek bezpieczeństwa w **sierpniu 2026 r.**). Ostatnią aktualizacją zbiorczą zintegrowaną w katalogu [`config/links-sp-server-2016.json`](../config/links-sp-server-2016.json) jest **sierpień 2026 CU — kompilacja `16.0.5565.1001`**, składająca się z pary pakietów: **niezależnego językowo rdzenia `KB5002905` (`sts2016-kb5002905-fullfile-x64-glb.exe`)** oraz **pakietu językowego MUI/Loc `KB5002906` (`wssloc2016-kb5002906-fullfile-x64-glb.exe`)**.

---

## 1. Podsumowanie wydań bazowych i pakietów w `sp-installer`

| Parametr | Wartość |
|---|---|
| Linia wydawnicza / Hive | **`16.0`** (`16.0.4xxx` – `16.0.5xxx`, `C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\16`) |
| Wydanie RTM | Marzec / Maj 2016 — **`16.0.4351.1000`** (`officeserver2016.img`, 25 zlokalizowanych obrazów bazowych + **50** pakietów LP) |
| **Feature Pack 1 (`FP1`)** | **Listopad 2016 — `16.0.4456.1002`** (**`KB3127940`** — połączone role MinRole dla małych farm, *Admin Actions Logging*, hybrydowa taksonomia/audyt, OneDrive API 2.0) |
| **Feature Pack 2 (`FP2`)** | **Wrzesień 2017 — `16.0.4588.1000`** (**`KB4011127`** — natywne wsparcie **SharePoint Framework (`SPFx`)** dla Web Partów po stronie klienta) |
| Model dystrybucji CU | **Dwupakietowy (*Dual-Package*):** rdzeń `sts2016-kb*-fullfile-x64-glb.exe` *(Language-Independent)* + zasoby lokalizacyjne `wssloc2016-kb*-fullfile-x64-glb.exe` *(Language-Dependent)* |
| Koniec wsparcia podstawowego (*Mainstream*) | 13 lipca 2021 |
| **Koniec wsparcia dodatkowego (*EOL*)** | **14 lipca 2026** *(ostatnie poprawki bezpieczeństwa: sierpień 2026)* |
| **Ostatnie CU w `sp-installer`** | **Sierpień 2026 — `16.0.5565.1001` (`KB5002905` Core + `KB5002906` MUI/Loc)** |

> [!NOTE]
> W odróżnieniu od wersji 2010 i 2013, dla SharePoint Server 2016 **nie wydawano tradycyjnych dodatków Service Pack** — nowe funkcje dostarczano w formie kumulatywnych **Feature Packów (`FP1`, `FP2`)**, wbudowanych automatycznie we wszystkie późniejsze pakiety miesięczne `sts2016` + `wssloc2016`. W wersji 2016 zlikwidowano także osobną edycję *SharePoint Foundation* oraz wbudowany profil SQL Express *Stand-alone* (zastąpiony rolą **MinRole `SingleServerFarm`** na pełnym SQL Serverze).

---

## 2. Historia kluczowych Cumulative Updates, Feature Packów i poprawek bezpieczeństwa (od najnowszych do RTM)

| Data wydania | Kompilacja (`Build`) | Artykuł KB (`sts2016` + `wssloc2016`) | Typ wydania | Najważniejsze zmiany, funkcje i załatane podatności (CVE) |
|---|---|---|---|---|
| **2026-08** *(Final)* | **`16.0.5565.1001`** | **`KB5002905`** + **`KB5002906`** | **Final Security / CU** | **Ostatnia aktualizacja w historii SPS2016** (zintegrowana w `sp-installer`). Domknięcie poprawek bezpieczeństwa deserializacji i walidacji żądań HTTP/SOAP oraz zasobów językowych MUI dla wszystkich 50 pakietów LP. |
| **2026-07** *(EOL)* | `16.0.5561.1001` | `KB5002891` + `KB5002892` | Security / CU | Aktualizacja z miesiąca oficjalnego zakończenia *Extended Support*; poprawki bezpieczeństwa stron Web Part i parsowania dokumentów Office. |
| **2026-06** | `16.0.5556.1005` | `KB5002880` + `KB5002881` | Security / CU | Poprawki bezpieczeństwa wywołań REST/CSOM, *Business Connectivity Services* oraz lokalizacji interfejsu. |
| **2026-05** | `16.0.5552.1002` | `KB5002868` + `KB5002869` | Security / CU | Poprawki bezpieczeństwa walidacji tokenów i renderowania formularzy list klasycznych. |
| **2026-04** | `16.0.5548.1003` | `KB5002861` + `KB5002862` | Security / CU | Utwardzenie deserializacji typów .NET w usługach aplikacyjnych oraz poprawki stabilności `OWSTIMER`. |
| **2026-01 – 2026-03** | `16.0.5535.1001` – `5543.1000` | `KB5002828`/`27`, `KB5002841`/`40`, `KB5002850`/`51` | Security / CU | Kwartalny zestaw poprawek bezpieczeństwa RCE/Spoofing, stabilności indeksowania `OSearch16` i zgodności z nowoczesnymi przeglądarkami Chromium/Edge. |
| **2025-09 – 2025-12** | `16.0.5517.1000` – `5530.1000` | `KB5002778`/`77`, `KB5002788`/`87`, `KB5002805`, `KB5002821`/`04` | Security / CU | Dalsze utwardzenie ochrony przed łańcuchami *ToolShell*, walidacji nagłówków `Referer`/ścieżek `/_layouts/15/ToolPane.aspx` oraz zaleceń rotacji kluczy `MachineKey` (`Update-SPMachineKey`). |
| **2025-07 / 2025-08** | **`16.0.5513.1001` – `5513.1002`** | **`KB5002760` + `KB5002759`** *(Out-of-Band 21.07)* / `KB5002771` + `KB5002772` | **Emergency Zero-Day Security** | **Awaryjna poprawka na aktywnie wykorzystywaną w internecie lukę zero-day *ToolShell* (`CVE-2025-53770` RCE + `CVE-2025-53771` Spoofing, stanowiące obejście wcześniejszych `CVE-2025-49704` i `CVE-2025-49706`)**, która pozwalała nieuwierzytelnionemu atakującemu wykonać kod i wykraść klucze kryptograficzne `MachineKey` (`ValidationKey` / `DecryptionKey`). |
| **2024-07 / 2024-09** | `16.0.5456.1000` – `5465.1000` | Miesięczne `sts2016` / `wssloc2016` | **Krytyczne Security / CU** | Załatanie krytycznych podatności RCE i ominięcia blokad deserializacji właściwości Web Partów (`CVE-2024-38094` — wykorzystywana w atakach, `CVE-2024-38018`, `CVE-2024-30044`). |
| **2023-06** | **`16.0.5395.1000`** | **`KB5002402`** | **Krytyczne Security / CU** | Załatanie głośnej luki **podniesienia uprawnień i ominięcia uwierzytelniania OAuth/JWT (`CVE-2023-29357`, CVSS 9.8 — akceptacja niepodpisanych tokenów JWT z `"alg": "none"`)**, łączonej w łańcuchy RCE z **`CVE-2023-24955`**. |
| **2022-05 – 2022-12** | `16.0.5342.1000` – `5378.1000` | Miesięczne `sts2016` / `wssloc2016` | Security / CU | Poprawki luk RCE w analizatorze widoków XSLT/DataFormWebPart (`CVE-2022-29108`), usłudze *Visio Graphics Service* oraz utwardzenie `DCLauncher16` (`AcknowledgedRunningOnAppServer`). |
| **2021-05** | **`16.0.5161.1000`** | **`KB5001916`** | **Krytyczne Security / CU** | Załatanie krytycznej luki **RCE `CVE-2021-28474`** (*Server-Side Control Interpretation Conflict*) umożliwiającej zdalne wykonanie kodu przez spreparowane szablony stron. |
| **2020-07** | **`16.0.5032.1000`** | **`KB4484440`** | **Krytyczne Security / CU** | Załatanie krytycznej podatności **RCE `CVE-2020-1147`** (deserializacja XML w `DataSet` / `DataTable`) oraz luk RCE w `ToolPane.aspx` (`CVE-2020-1023` / `CVE-2020-1444`). |
| **2020-02** | `16.0.4966.1000` | `KB4484255` | Cumulative Update | Wprowadzenie atrybutu `SameSite=None; Secure` dla ciasteczek sesyjnych FedAuth/SAML w związku ze zmianami polityki przeglądarek Chromium 80+. |
| **2019-02** | **`16.0.4810.1000`** | **`KB4462171`** | **Krytyczne Security / CU** | Załatanie masowo eksploatowanej podatności **RCE `CVE-2019-0604`** w deserializacji XML komponentu `EntityInstanceIdEncoder` (*PickerDialog* / BDC). |
| **2017-09** | **`16.0.4588.1000`** | **`KB4011127`** + `KB4011121` | **Feature Pack 2 (`FP2`)** | Wprowadzenie natywnej obsługi **SharePoint Framework (`SPFx`)** w środowiskach lokalnych (*on-premises*) — możliwość wdrażania nowoczesnych składników Web Part opartych na TypeScript/React w Katalogu aplikacji (*App Catalog*) na stronach klasycznych. |
| **2016-11** | **`16.0.4456.1002`** | **`KB3127940`** *(Grudzień: `16.0.4471.1000`)* | **Feature Pack 1 (`FP1`)** | Pierwszy pakiet funkcjonalny: **połączone role MinRole (`Front-end with Distributed Cache` oraz `Application with Search`)** redukujące minimalną farmę HA MinRole z 4 do 2 serwerów, **Administrative Actions Logging**, niestandardowe kafelki w *App Launcherze*, **Hybrid Taxonomy (Preview)** i **Hybrid Auditing (Preview)**, **OneDrive API 2.0** oraz odświeżony nowoczesny interfejs *OneDrive for Business*. |
| **2016-03 / 2016-05** | `16.0.4351.1000` | — | **RTM** | Pierwsze wydanie SharePoint Server 2016: architektura **MinRole** (`Front-end`, `Application`, `DistributedCache`, `Search`, `SingleServerFarm`, `Custom`), **Zero Downtime Patching (`ZDP`)**, *Fast Site Creation*, *Durable Links*, powiększony limit rozmiaru pliku do **10 GB**, natywne szyfrowanie **TLS 1.2**, *Data Loss Prevention (`DLP`)*, wycofanie wbudowanego *Excel Services* na rzecz zewnętrznego **Office Online Server (`OOS`)** oraz *Cloud Hybrid Search*. |

---

## 3. Specyfika instalacji i utrzymania CU `SPS2016` w `sp-installer`

1. **Obowiązkowa para pakietów (`sts2016` + `wssloc2016`)**:
   - W SharePoint Server 2016 zasoby niejęzykowe (`sts2016-kb5002905`) oraz zależne od języka (`wssloc2016-kb5002906` — wymagane także przy pojedynczym języku bazowym dla aktualizacji plików `.resx`/MUI i *Feature Packów*) dostarczane są w dwóch osobnych plikach `.exe`.
   - `sp-installer` pobiera i instaluje **oba pakiety** automatycznie po wdrożeniu rdzenia `16.0.4351.1000` i wszystkich wybranych pakietów językowych (`serverlanguagepack2016_*.exe`), a przed uruchomieniem `PSConfig.exe`.
2. **Brak modyfikacji binariów na Windows Server 2016 – 2025**:
   - Silnik Hive `16.0` nie cierpi na błąd `ReOpenFile` z linii 2013 i działa na Windows Server 2016 / 2019 / 2022 / 2025 w **100% na niemodyfikowanych binariach Microsoftu** (`Microsoft.SharePoint.dll` zachowuje ważny podpis Authenticode, bez wyłączania weryfikacji Strong Name). Na Windows Server 2025 instalator dba jedynie o dostarczenie wycofanych z obrazu OS komponentów systemowych (`.NET CLR 2.0` / `WIF 3.5` / `PowerShell 2.0` / reset Perflib V2 podczas MSI).
3. **Weryfikacja wersji po aktualizacji**:
   ```powershell
   Add-PSSnapin Microsoft.SharePoint.PowerShell
   (Get-SPFarm).BuildVersion   # Oczekiwane po pełnej instalacji: 16.0.5565.1001
   ```
   > **Wskazówka po aktualizacji istniejącej farmy (po `CVE-2025-53770`):** na farmach produkcyjnych eksponowanych wcześniej bez łatek z lipca 2025 r. Microsoft zaleca po wgraniu CU i uruchomieniu `PSConfig` jednorazową rotację kluczy kryptograficznych farmy poleceniem `Update-SPMachineKey` oraz restart `iisreset`.
