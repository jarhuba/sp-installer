# SharePoint Server Subscription Edition (`SPSSE`) — Historia Feature Updates i Unified Cumulative Updates (`2021` – `2026+`)

*Nawigacja: [README](README.md) | [Changelog instalatora](CHANGELOG.md) | [SPF2010](CU-CHANGELOG-SPF2010.md) · [SPS2010](CU-CHANGELOG-SPS2010.md) · [SPF2013](CU-CHANGELOG-SPF2013.md) · [SPS2013](CU-CHANGELOG-SPS2013.md) · [SPS2016](CU-CHANGELOG-SPS2016.md) · [SPS2019](CU-CHANGELOG-SPS2019.md) · **SPSSE***

> [!IMPORTANT]
> **Status cyklu życia:** SharePoint Server Subscription Edition objęty jest **ciągłym modelem wsparcia *Modern Lifecycle Policy*** (aktywnie rozwijany i wspierany na **Windows Server 2019, Windows Server 2022 oraz Windows Server 2025**). Nowe funkcje dostarczane są dwa razy w roku w półrocznych wydaniach **Feature Update (`YYH1` wiosną i `YYH2` jesienią)** w ramach pierścieni *Early Release* i *Standard Release*, a poprawki bezpieczeństwa i jakości ukazują się co miesiąc. Katalog [`config/links-sp-server-se.json`](../config/links-sp-server-se.json) w `sp-installer` integruje zunifikowany pakiet **grudzień 2026 Unified CU (`26H2`) — kompilacja `16.0.20326.20440` (`KB5002953`, `uber-subscription-kb5002953-fullfile-x64-glb.exe`)**.

---

## 1. Podsumowanie wydań bazowych i pakietów w `sp-installer`

| Parametr | Wartość |
|---|---|
| Linia wydawnicza / Hive | **`16.0`** (`16.0.14326` – `16.0.20326+`, `C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\16`) |
| Wydanie RTM | Listopad 2021 — **`16.0.14326.20450`** (`officeserverSE.iso`, 25 zlokalizowanych obrazów ISO + **49** pakietów LP ISO, w tym `bs-Latn-BA`) |
| Wspierane systemy OS (natywnie przez Microsoft) | **Windows Server 2019**, **Windows Server 2022**, **Windows Server 2025** |
| Przełom w pakietowaniu CU (`23H1`, marzec 2023) | Przejście z dwóch plików (`sts` + `wssloc`) na **pojedynczy zunifikowany instalator *Unified („Uber”) CU***: `uber-subscription-kb*-fullfile-x64-glb.exe` (rdzeń + wszystkie pakiety językowe w jednym pliku!) |
| Przełom w komunikacji SQL (`25H1`, marzec 2025) | Przejście na sterownik **`Microsoft.Data.SqlClient`** z obsługą **TDS 8.0 / TLS 1.3** do SQL Servera oraz obowiązkowym parametrem **`-dbencryption` (`Optional` / `Mandatory` / `Strict`)** w `psconfig.exe` |
| Polityka wsparcia | **Modern Lifecycle Policy — wsparcie aktywne i ciągłe** |
| **Aktualne CU w `sp-installer`** | **Grudzień 2026 (`26H2`) — `16.0.20326.20440` (`KB5002953`, `uber-subscription-kb5002953-fullfile-x64-glb.exe`)** |

---

## 2. Historia półrocznych Feature Updates (`22H2` – `26H2`) oraz kluczowych Cumulative Updates (od najnowszych do RTM)

W SharePoint Server Subscription Edition trzeci człon numeru kompilacji (`16.0.<gałąź>.2xxxx`) zmienia się co pół roku wraz z kolejnym **Feature Update**:
- `14326` = RTM (`21H2`), `15601` = `22H2`, `16130` = `23H1`, `16731` = `23H2`, `17328` = `24H1`, `17928` = `24H2`, `18526` = `25H1`, `19127` = `25H2`, `19725` = `26H1`, `20326` = **`26H2`**.

| Data wydania | Wersja / Pierścień | Kompilacja (`Build`) | Artykuł KB | Najważniejsze nowości funkcjonalne (*Feature Updates*) i poprawki bezpieczeństwa (CVE) |
|---|---|---|---|---|
| **2026-12** *(Aktualne w `sp-installer`)* | **Version `26H2` + Dec 2026 PU** | **`16.0.20326.20440`** | **`KB5002953`** *(Unified Uber)* | **Aktualny pakiet zintegrowany w `sp-installer`.** Zawiera wszystkie funkcje `26H2` oraz grudniowe (8.12.2026) krytyczne poprawki bezpieczeństwa (w tym RCE i EoP) oraz stabilności farmy i wyszukiwania `OSearch16`. |
| **2026-11** | Version `26H2` + Nov 2026 PU | `16.0.20326.20278` | `KB5002945` *(Unified Uber)* | Listopadowe poprawki bezpieczeństwa, stabilności Modern UI, OIDC i wyszukiwania `OSearch16`. |
| **2026-10** | Version `26H2` + Oct 2026 PU | `16.0.20326.20190` | `KB5002927` *(Unified Uber)* | Październikowe poprawki bezpieczeństwa, niezawodności skanowania treści AMSI oraz wyszukiwania hybrydowego. |
| **2026-09** | **Feature Update `26H2`** | **`16.0.20326.20136`** | **`KB5002908`** *(Unified Uber)* | **Półroczna aktualizacja funkcjonalna `26H2`:** domyślne przełączenie **skanowania treści żądań AMSI w tryb *Full Mode*** (pełna inspekcja ciał żądań HTTP POST i przesyłanych strumieni), przełącznik wykluczania globalnego oświadczenia `"Everyone"` z podpowiedzi *People Pickera* oraz mechanizm dławienia (*throttling*) nadmiarowych zapytań People Pickera do Active Directory. |
| **2026-06 – 2026-08** | **Feature Update `26H1`** + PUs | `16.0.19725.20434` – `20522` | m.in. `KB5002882`, `KB5002893` | **Aktualizacja funkcjonalna `26H1`:** natywna obsługa **zaszyfrowanych tokenów JWE (*JSON Web Encryption*)** wystawianych przez **Microsoft Entra ID** w uwierzytelnianiu OIDC 1.0, przeciąganie i upuszczanie (*drag-and-drop*) składników Web Part między strefami na klasycznych stronach publikowania (*Publishing Pages*) oraz ulepszenia dostępności (WCAG) w nowoczesnym *Text Web Part*. |
| **2025-09** | **Feature Update `25H2`** | **`16.0.19127.20xxx`** | **`KB5002784`** *(Unified Uber)* | **Aktualizacja funkcjonalna `25H2`:** wymuszenie ochronnej linii bazowej AMSI po incydentach z lipca 2025 r., ulepszenia automatycznej rotacji kluczy `MachineKey`, rozbudowa zarządzania certyfikatami i diagnostyki Health Analyzera. |
| **2025-07 / 2025-08** | Version `25H1` *(Out-of-Band)* | `16.0.18526.204xx` – `205xx` | Lipiec 2025 Out-of-Band *(20.07)* + Sierpień PU | **Awaryjna poprawka bezpieczeństwa na łańcuch zero-day *ToolShell* (`CVE-2025-53770` RCE + `CVE-2025-53771` Spoofing, obejście `CVE-2025-49704` / `CVE-2025-49706`)** — blokada nieuwierzytelnionego dostępu i deserializacji w `ToolPane.aspx` oraz ochrona przed ekstrakcją `MachineKey`. |
| **2025-03** | **Feature Update `25H1`** | **`16.0.18526.20080`** | **`KB5002698`** *(Unified Uber)* | **Przełomowa aktualizacja architektoniczna `25H1`:**<br>• **Skanowanie ciał żądań HTTP przez AMSI (*Request Body Scanning* w trybach *Balanced* i *Full*)** oprócz samych nagłówków.<br>• Przejście z `System.Data.SqlClient` na **`Microsoft.Data.SqlClient`** z obsługą protokołu **TDS 8.0** i szyfrowania **TLS 1.3 do SQL Servera** oraz wprowadzenie obowiązkowego parametru **`-dbencryption` (`Optional`, `Mandatory`, `Strict`)** w `psconfig.exe` (`sp-installer` automatycznie przekazuje `-dbencryption Optional` lub wybrany tryb!).<br>• **Automatyczna rotacja kluczy `MachineKey`** zarządzana przez zadanie czasowe farmy.<br>• Nowoczesny backend indeksowania *Cloud Hybrid Search* w Microsoft 365 i wsparcie dla *Microsoft Graph Connectors*. |
| **2024-09** | **Feature Update `24H2`** | **`16.0.17928.20114`** | **`KB5002640`** *(Unified Uber)* | **Aktualizacja funkcjonalna `24H2`:** rozszerzona konfiguracja uwierzytelniania OIDC i integracji z przepływami pracy oraz załatanie krytycznych luk RCE deserializacji Web Partów (`CVE-2024-38018`, `CVE-2024-38094`). |
| **2024-03** | **Feature Update `24H1`** | **`16.0.17328.20136`** | **`KB5002564`** *(Unified Uber)* | **Aktualizacja funkcjonalna `24H1`:** możliwość **dostosowywania wertykałów wyszukiwania (*Custom Search Verticals*)** w nowoczesnym interfejsie *Modern Search* oraz pełna integracja certyfikatu *OIDC Nonce Cookie* z Centralnym Zarządzaniem Certyfikatami i regułami Health Analyzera (`CVE-2024-21426`). |
| **2023-09** | **Feature Update `23H2`** | **`16.0.16731.20180`** | **`KB5002474`** *(Unified Uber)* | **Aktualizacja funkcjonalna `23H2`:** aktualizacja nazewnictwa Azure AD → **Microsoft Entra ID**, niestandardowe znakowanie paska *Suite Bar*, czyszczenie osieroconych pakietów SPFx oraz poprawki po głośnej luce ominięcia uwierzytelniania JWT `CVE-2023-29357` (czerwiec 2023) i RCE `CVE-2023-36764`. |
| **2023-03** | **Feature Update `23H1`** | **`16.0.16130.20206`** | **`KB5002355`** *(Pierwszy Unified Uber!)* | **Kamień milowy dystrybucji CU (`23H1`):** zastąpienie dwóch osobnych instalatorów (`sts` + `wssloc`) **jednym zunifikowanym pakietem `uber-subscription-kb*-fullfile-x64-glb.exe`** aktualizującym zarówno rdzeń, jak i wszystkie zainstalowane pakiety językowe! Ponadto podniesienie wspieranego **SharePoint Framework (`SPFx`)** oraz ulepszone mapowanie oświadczeń OIDC z usługą *User Profile Service* (`CVE-2023-23395`). |
| **2022-09** | **Feature Update `22H2`** | **`16.0.15601.20052`** | **`KB5002271`** + `KB5002270` | **Pierwsza półroczna aktualizacja funkcjonalna (`22H2`):** wprowadzenie **pierścieni wydawniczych (*Early Release* vs *Standard Release* *Feature Rings*)**, natywnej **integracji z Windows AMSI** (skanowanie nagłówków i URI żądań HTTP), operacji **zbiorczego wyewidencjonowywania i zaewidencjonowywania (*Bulk Check-In / Check-Out*)** w nowoczesnych bibliotekach dokumentów oraz nowoczesnych szablonów stron (*Modern Site Page Templates*). |
| **2021-11** | **RTM (`21H2`)** | **`16.0.14326.20450`** | — | **Pierwsze wydanie SharePoint Server Subscription Edition:** natywne wsparcie **Windows Server 2022** (później rozszerzone o **Windows Server 2025**) oraz **Windows Server Core**, szyfrowanie **TLS 1.3**, natywne uwierzytelnianie **OpenID Connect (`OIDC`) 1.0** (obok SAML 1.1/WS-Fed i Windows Kerberos/NTLM), **wbudowany Distributed Cache** (całkowite wycofanie osobnego instalatora *Windows Server AppFabric 1.1*!), **Centralne Zarządzanie Certyfikatami SSL** (import PFX/CER, automatyczne wdrażanie powiązań IIS na wszystkie serwery farmy i powiadomienia o wygasaniu), domyślne wyłączenie `NTLMv1`, obsługa kont **gMSA** dla pul aplikacji i usług oraz nowy przełącznik akceptacji licencji `/IAcceptTheLicenseTerms` w `setup.exe`. |

---

## 3. Specyfika instalacji i utrzymania CU `SPSSE` w `sp-installer`

1. **Pojedynczy pakiet *Unified („Uber”) CU* (`KB5002953`)**:
   - Od wersji `23H1` administratorzy i instalator `sp-installer` wdrażają **wyłącznie jeden plik aktualizacyjny** (`uber-subscription-kb5002953-fullfile-x64-glb.exe`, `1 665,89 MB`) po zainstalowaniu obrazu bazowego ISO (`officeserverSE_*.iso`) oraz wszystkich wybranych pakietów językowych ISO (`serverlanguagepackSE_*.iso`, do 49 języków).
2. **Wymagania `SPSSE` zautomatyzowane przez `sp-installer`**:
   - **Akceptacja licencji CLI (`/IAcceptTheLicenseTerms`)**: instalator `setup.exe` w `SPSSE` zwraca błąd `30203` (`ProductLicenseNotAccepted`), jeśli oprócz wpisu `AcceptEula="yes"` w `config.xml` nie zostanie przekazany argument `/IAcceptTheLicenseTerms` — `sp-installer` dodaje go automatycznie zarówno dla rdzenia, jak i wszystkich pakietów językowych.
   - **Parametr `-dbencryption` w `PSConfig` (wymagany od `25H1`)**: po zainstalowaniu `KB5002953` (`26H2`) wywołanie `psconfig.exe -cmd configdb -create` lub `-connect` bez parametru `-dbencryption` kończy się wyjątkiem `ArgumentNullException: Parameter name: encrypt`. Kreator `Show-SPConfigWizard.ps1` oraz `SPInstaller.ConfigWizard.ps1` przekazują domyślnie `-dbencryption Optional` (z możliwością wyboru `Mandatory` lub `Strict`).
   - **Wbudowany Distributed Cache i ochrona `Add-PSSnapin`**: `sp-installer` pomija instalację przestarzałego AppFabric 1.1 na `SPSSE` oraz chroni skrypty przed podwójnym wywołaniem `Add-PSSnapin Microsoft.SharePoint.PowerShell` (`An item with the same key has already been added`).
3. **Weryfikacja wersji i pierścienia wydawniczego po aktualizacji**:
   ```powershell
   if (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue)) {
       Add-PSSnapin Microsoft.SharePoint.PowerShell
   }
   (Get-SPFarm).BuildVersion         # Oczekiwane po pełnej instalacji: 16.0.20326.20440
   (Get-SPFarmConfig).FeatureReleaseRing
   ```
