# SharePoint Server 2019 (`SPS2019`) — Historia Cumulative Updates i funkcji bezpieczeństwa (`2018` – `2026`)

*Nawigacja: [README](README.md) | [Changelog instalatora](CHANGELOG.md) | [SPF2010](CU-CHANGELOG-SPF2010.md) · [SPS2010](CU-CHANGELOG-SPS2010.md) · [SPF2013](CU-CHANGELOG-SPF2013.md) · [SPS2013](CU-CHANGELOG-SPS2013.md) · [SPS2016](CU-CHANGELOG-SPS2016.md) · **SPS2019** · [SPSSE](CU-CHANGELOG-SPSSE.md)*

> [!IMPORTANT]
> **Status cyklu życia:** Wsparcie dodatkowe (*Extended Support*) dla SharePoint Server 2019 zakończyło się **14 lipca 2026 r.** (równocześnie z SharePoint Server 2016, z domknięciem cyklu poprawek bezpieczeństwa w **sierpniu 2026 r.**). Ostatnią aktualizacją zbiorczą zintegrowaną w katalogu [`config/links-sp-server-2019.json`](../config/links-sp-server-2019.json) jest **sierpień 2026 CU — kompilacja `16.0.10417.20198`**, obejmująca parę pakietów: **niezależny językowo rdzeń `KB5002894` (`sts2019-kb5002894-fullfile-x64-glb.exe`)** oraz **pakiet językowy MUI/Loc `KB5002896` (`wssloc2019-kb5002896-fullfile-x64-glb.exe`)**.

---

## 1. Podsumowanie wydań bazowych i pakietów w `sp-installer`

| Parametr | Wartość |
|---|---|
| Linia wydawnicza / Hive | **`16.0`** (`16.0.103xx` – `16.0.104xx`, `C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\16`) |
| Wydanie RTM | Październik 2018 — **`16.0.10337.12109`** (`officeserver2019.img`, 25 zlokalizowanych obrazów bazowych + **50** pakietów LP) |
| Model dystrybucji CU | **Dwupakietowy (*Dual-Package*):** rdzeń `sts2019-kb*-fullfile-x64-glb.exe` *(Language-Independent)* + zasoby lokalizacyjne `wssloc2019-kb*-fullfile-x64-glb.exe` *(Language-Dependent)* |
| Kluczowy kamień milowy bezpieczeństwa | **Marzec 2023 (`KB5002358`, `16.0.10396.20000`)** — backport natywnej integracji **AMSI (*Antimalware Scan Interface*)** dla żądań HTTP z edycji Subscription Edition (włączonej domyślnie od września 2025 r., `KB5002775`) |
| Koniec wsparcia podstawowego (*Mainstream*) | 9 stycznia 2024 |
| **Koniec wsparcia dodatkowego (*EOL*)** | **14 lipca 2026** *(ostatnie poprawki bezpieczeństwa: sierpień 2026)* |
| **Ostatnie CU w `sp-installer`** | **Sierpień 2026 — `16.0.10417.20198` (`KB5002894` Core + `KB5002896` MUI/Loc)** |

---

## 2. Historia kluczowych Cumulative Updates i poprawek bezpieczeństwa (od najnowszych do RTM)

| Data wydania | Kompilacja (`Build`) | Artykuł KB (`sts2019` + `wssloc2019`) | Typ wydania | Najważniejsze zmiany, funkcje i załatane podatności (CVE) |
|---|---|---|---|---|
| **2026-08** *(Final)* | **`16.0.10417.20198`** | **`KB5002894`** + **`KB5002896`** | **Final Security / CU** | **Ostatnia aktualizacja w historii SPS2019** (zintegrowana w `sp-installer`). Końcowe poprawki bezpieczeństwa walidacji wywołań REST/CSOM, stron Web Part i zasobów MUI dla wszystkich 50 pakietów językowych. |
| **2026-07** *(EOL)* | `16.0.10417.20175` | `KB5002883` *(+ Loc)* | Security / CU | Aktualizacja z miesiąca oficjalnego zakończenia *Extended Support*; poprawki bezpieczeństwa analizy zapytań i deserializacji. |
| **2026-06** | `16.0.10417.20153` | `KB5002874` *(+ Loc)* | Security / CU | Poprawki bezpieczeństwa interfejsu Modern UI, *Business Connectivity Services* oraz stabilności usług wyszukiwania. |
| **2025-10 – 2026-05** | `16.0.10417.20059` – `2013x` | `KB5002796` i kolejne miesięczne CU | Security / CU | Kontynuacja utwardzania filtrów AMSI, walidacji ścieżek `/_layouts/15/` oraz poprawek niezawodności Modern Lists/Libraries i `OSearch16`. |
| **2025-09** | **`16.0.10417.20047`** | **`KB5002775`** + **`KB5002774`** | **Milestone Security / CU** | **Domyślne włączenie integracji skanowania AMSI** dla aplikacji webowych SharePoint 2019 po fali ataków *ToolShell* oraz dodanie reguły Health Analyzera `Test-DefenderAndAmsiWorkProperly` weryfikującej współpracę z Microsoft Defender Antivirus. |
| **2025-07 / 2025-08** | **`16.0.10417.2002x` – `2003x`** | Lipiec 2025 Out-of-Band *(20.07)* + Sierpień 2025 CU | **Emergency Zero-Day Security** | **Awaryjna poprawka na aktywnie eksploatowany w sieci łańcuch zero-day *ToolShell* (`CVE-2025-53770` RCE + `CVE-2025-53771` Spoofing, obejście `CVE-2025-49704` / `CVE-2025-49706`)**, chroniąca przed nieuwierzytelnionym wykonaniem kodu przez `ToolPane.aspx` i kradzieżą kluczy `MachineKey`. |
| **2024-09** | `16.0.10414.20002` | `KB5002639` *(+ Loc)* | **Krytyczne Security / CU** | Załatanie krytycznych luk zdalnego wykonania kodu i obejścia filtrów deserializacji Web Partów (`CVE-2024-38018`, `CVE-2024-38094`, `CVE-2024-43464`). |
| **2024-03** | `16.0.10408.20000` | `KB5002562` *(+ Loc)* | Security / CU | Załatanie luki RCE `CVE-2024-21426` oraz poprawki renderowania nowoczesnych list i bibliotek dokumentów. |
| **2023-06 / 2023-09** | `16.0.10399.20000` – `10402.20016` | Czerwiec 2023 CU / `KB5002472` | **Krytyczne Security / CU** | Załatanie krytycznego **ominięcia uwierzytelniania JWT/OAuth (`CVE-2023-29357`, CVSS 9.8 — tokeny `"alg": "none"`)**, luki RCE `CVE-2023-24955` oraz wrześniowej luki RCE `CVE-2023-36764`. |
| **2023-03** | **`16.0.10396.20000`** | **`KB5002358`** *(+ Loc)* | **Milestone (**AMSI Backport**)** | **Przeniesienie natywnej integracji z Windows Antimalware Scan Interface (`AMSI`)** z edycji Subscription Edition do SharePoint Server 2019 — inspekcja nagłówków i adresów URI przychodzących żądań HTTP pod kątem znanych ładunków RCE (np. złośliwej deserializacji) przed ich przetworzeniem przez potok ASP.NET/SharePoint. |
| **2022-05 – 2022-11** | `16.0.10386.20000` – `10393.20000` | m.in. `KB5002294` *(Listopad 2022)* | Security / CU | Poprawki luk RCE w widokach list (`CVE-2022-29108`), utwardzenie `DCLauncher16`, poprawki dostępności (WCAG) w Modern UI oraz niezawodności synchronizacji OneDrive. |
| **2021-05** | **`16.0.10374.20003`** | Maj 2021 `sts2019` / `wssloc2019` | **Krytyczne Security / CU** | Załatanie krytycznej podatności **RCE `CVE-2021-28474`** (*Server-Side Control Interpretation Conflict*) oraz poprawki People Pickera dla nietypowych sufiksów UPN. |
| **2020-07 / 2020-09** | **`16.0.10363.12107`** – `10366.12106` | **`KB4484453`** / `KB4484505` | **Krytyczne Security / CU** | Załatanie głośnej luki **RCE `CVE-2020-1147`** (deserializacja XML `DataSet` / `DataTable`) oraz podatności RCE w `ToolPane.aspx` (`CVE-2020-1023` / `CVE-2020-1444`). |
| **2020-02** | `16.0.10356.20006` | Luty 2020 `sts2019` / `wssloc2019` | Cumulative Update | Obsługa `SameSite=None; Secure` dla uwierzytelniania SAML/ADFS oraz poprawki nawigacji *Hub-like / Mega Menu* w nowoczesnych witrynach komunikacyjnych. |
| **2019-10 – 2019-12** | `16.0.10351.20010` – `10353.20001` | `KB4484110` / `KB4484142` / `KB4484177` | Cumulative Update | Rozszerzenia nowoczesnych bibliotek dokumentów, formatowania kolumn JSON, integracji z PowerApps/Flow (Power Automate) oraz udoskonalenia Modern Search. |
| **2019-02** | **`16.0.10341.20000`** | Luty 2019 `sts2019` / `wssloc2019` | **Krytyczne Security / CU** | Załatanie aktywnie wykorzystywanej podatności **RCE `CVE-2019-0604`** w deserializacji XML komponentów BDC / `PickerDialog`. |
| **2018-10** | `16.0.10337.12109` | — | **RTM** | Pierwsze wydanie SharePoint Server 2019 (wspierane od Windows Server 2016 wzwyż): natywne **Modern Experience** — nowoczesne witryny zespołowe (**`STS#3`**) i komunikacyjne (**`SITEPAGEPUBLISHING#0`**), nowoczesne listy, biblioteki i strony, **Modern Search**, **SharePoint Framework (`SPFx`) `1.4.1`**, obsługa klienta synchronizacji nowej generacji **OneDrive (`onedrive.exe`)** dla zasobów lokalnych, limit pliku **15 GB**, obsługa znaków `#` i `%` w nazwach plików/folderów (`400` znaków ścieżki URL), **uwierzytelniane SMTP przez TLS** oraz wbudowany łącznik *SharePoint Hybrid Status Bar / Power Automate & Power Apps*. Wycofano m.in. uwierzytelnianie Sandbox Code z kodem zarządzanym oraz *Digest Authentication*. |

---

## 3. Specyfika instalacji i utrzymania CU `SPS2019` w `sp-installer`

1. **Dwupakietowa aktualizacja (`sts2019` + `wssloc2019`) i nowoczesne szablony `STS#3`**:
   - W SharePoint Server 2019 wiele elementów interfejsu *Modern UI* (paczki JavaScript/SPFx, nowoczesne strony i tłumaczenia `wssloc2019`) dostarczanych jest wyłącznie w pakiecie językowym CU (`wssloc2019-kb5002896-fullfile-x64-glb.exe`, `941,67 MB` — większym niż sam pakiet rdzenia `sts2019-kb5002894`, `450,79 MB`!). Pominięcie `wssloc2019` skutkuje pustymi białymi stronami Modern UI po uruchomieniu `PSConfig`.
   - `sp-installer` zawsze pobiera i instaluje **oba pakiety (`KB5002894` + `KB5002896`)** przed uruchomieniem kreatora konfiguracji farmy i wspiera automatyczne tworzenie zarówno nowoczesnych witryn `STS#3`, jak i klasycznych `STS#0` we wszystkich 50 językach.
2. **Pełna integralność binariów na Windows Server 2019 / 2022 / 2025**:
   - `SPS2019` działa na WS2019, WS2022 oraz WS2025 bez jakichkolwiek modyfikacji plików DLL Microsoftu (ważny podpis Authenticode na `Microsoft.SharePoint.dll`, aktywne skanowanie AMSI z Windows Defenderem).
3. **Weryfikacja wersji po aktualizacji**:
   ```powershell
   Add-PSSnapin Microsoft.SharePoint.PowerShell
   (Get-SPFarm).BuildVersion   # Oczekiwane po pełnej instalacji: 16.0.10417.20198
   ```
