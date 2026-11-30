# SharePoint Foundation 2013 (`SPF2013`) — Historia Service Packów i Cumulative Updates (`2012` – `2023`)

*Nawigacja: [README](README.md) | [Changelog instalatora](CHANGELOG.md) | [SPF2010](CU-CHANGELOG-SPF2010.md) · [SPS2010](CU-CHANGELOG-SPS2010.md) · **SPF2013** · [SPS2013](CU-CHANGELOG-SPS2013.md) · [SPS2016](CU-CHANGELOG-SPS2016.md) · [SPS2019](CU-CHANGELOG-SPS2019.md) · [SPSSE](CU-CHANGELOG-SPSSE.md)*

> [!IMPORTANT]
> **Status cyklu życia:** Wsparcie dodatkowe (*Extended Support*) dla SharePoint Foundation 2013 zakończyło się **11 kwietnia 2023 r.** Ostatnią wydaną przez Microsoft aktualizacją zbiorczą w historii produktu jest **kwiecień 2023 CU — kompilacja `15.0.5545.1000` (`KB5002379`)**. Katalog [`config/links-sp-fundation-2013.json`](../config/links-sp-fundation-2013.json) w `sp-installer` obejmuje pełen łańcuch: **SP1 Mark 2 (`KB2880551` + LP `KB2880555`)**, poprawkę silnika instalatora dla `.NET 4.6+` (**`KB3087184` — `wsssetup.dll` `15.0.4709.1000`**), **Proofing Tools (`KB2920730`)** oraz końcowe **April 2023 CU (`KB5002379`)**.

---

## 1. Podsumowanie wydań bazowych i pakietów w `sp-installer`

| Parametr | Wartość |
|---|---|
| Linia wydawnicza / Hive | **`15.0`** (`C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\15`) |
| Wydanie RTM | Październik / Listopad 2012 — **`15.0.4420.1017`** |
| March 2013 Public Update | Marzec 2013 — **`15.0.4481.1005`** (`KB2767999` — pierwszy historyczny baseline dla CU z lat 2013–2014) |
| Service Pack 1 (SP1 Mark 1 — wycofany) | Luty 2014 — **`15.0.4569.1506`** (`KB2817439` — wycofany przez Microsoft z powodu błędu deaktywacji kolejnych CU) |
| **Service Pack 1 Mark 2 (wymagana baza)** | **Kwiecień 2014 — `15.0.4571.1502`** (**`KB2880551`** rdzeń, **`KB2880555`** pakiety językowe) |
| Poprawka instalatora dla `.NET 4.6+` | Wrzesień 2015 — **`15.0.4709.1000`** (**`KB3087184`** — zaktualizowany `wsssetup.dll`) |
| Koniec wsparcia podstawowego (*Mainstream*) | 10 kwietnia 2018 |
| **Koniec wsparcia dodatkowego (*EOL*)** | **11 kwietnia 2023** |
| **Ostatnie CU w `sp-installer`** | **Kwiecień 2023 — `15.0.5545.1000` (`KB5002379`, `ubersts2013-kb5002379-fullfile-x64-glb.exe`)** |

---

## 2. Historia kluczowych Cumulative Updates i poprawek bezpieczeństwa (od najnowszych do RTM)

Od wydania **Service Pack 1 Mark 2 (`KB2880551`, `15.0.4571.1502`)** wszystkie aktualizacje zbiorcze dla `SPF2013` dostarczane są jako pojedynczy ujednolicony pakiet wielojęzyczny (*Uber package* `ubersts2013-*`), obejmujący zarówno rdzeń Foundation, jak i zainstalowane pakiety językowe.

| Data wydania | Kompilacja (`Build`) | Artykuł KB | Typ wydania | Najważniejsze zmiany, poprawki i załatane podatności (CVE) |
|---|---|---|---|---|
| **2023-04** *(EOL)* | **`15.0.5545.1000`** | **`KB5002379`** | **Final Cumulative Update** | **Ostatnia aktualizacja w historii SPF2013** (zintegrowana w `sp-installer`). Załatano luki zdalnego wykonania kodu (RCE) i fałszowania żądań (`CVE-2023-28295`, `CVE-2023-24950`) oraz skumulowano cały 10-letni dorobek poprawek linii `15.0`. *(Uwaga: luki ujawnione po kwietniu 2023 r., jak `CVE-2023-24955`, nie otrzymały już łatek dla SP2013).* |
| **2023-03** | `15.0.5537.1000` | `KB5002359` | Cumulative Update | Poprawki autoryzacji OAuth/REST API i walidacji wywołań po stronie serwera. |
| **2023-01** | `15.0.5519.1000` | `KB5002329` | Cumulative Update | Poprawki bezpieczeństwa uwierzytelniania opartego na certyfikatach i tokenach bezpieczeństwa STS (`CVE-2023-21743`). |
| **2022-11** | `15.0.5501.1000` | `KB5002300` | Security / CU | Poprawki deserializacji, obsługa zmian stref czasowych oraz poprawki współpracujące z łatkami .NET (`CVE-2022-41064`, `CVE-2022-41060`). |
| **2022-05** | `15.0.5445.1000` | `KB5002195` | Security / CU | Załatanie luk RCE w analizie składni zapytań list/widoków (`CVE-2022-29108`) oraz poprawki wyszukiwania Foundation Search (`OSearch15`). |
| **2021-11** | `15.0.5397.1000` | `KB5002060` | Security / CU | Załatanie krytycznej podatności RCE w eksporcie/imporcie pakietów witryn (`CVE-2021-42294`) i błędów XSS w nowoczesnych przeglądarkach. |
| **2021-05** | **`15.0.5345.1000`** | **`KB5001935`** | **Krytyczne Security / CU** | Załatanie krytycznej luki **RCE `CVE-2021-28474`** (*Server-Side Control Interpretation Conflict*) pozwalającej uwierzytelnionemu użytkownikowi wykonać dowolny kod .NET na serwerze WFE. |
| **2020-09** | `15.0.5275.1000` | `KB4484516` | Security / CU | Dodatkowe utwardzenie walidacji kontrolek stron ASPX i blokada obejść z lata 2020 (`CVE-2020-16875`). |
| **2020-07** | **`15.0.5249.1000`** | **`KB4484436`** / `KB4484445` | **Krytyczne Security / CU** | Załatanie głośnej podatności **RCE `CVE-2020-1147`** (deserializacja `DataSet` / `DataTable` z XML) oraz luki **RCE w `ToolPane.aspx` (`CVE-2020-1023` / `CVE-2020-1444`)**. |
| **2020-02** | `15.0.5215.1000` | `KB4484266` | Cumulative Update | Pełna obsługa atrybutu `SameSite=None; Secure` dla ciasteczek sesyjnych i `FedAuth` po zmianie polityki w Chrome 80 / nowym Microsoft Edge. |
| **2019-02** | **`15.0.5111.1001`** | **`KB4462143`** / `KB4462155` | **Krytyczne Security / CU** | Załatanie aktywnie wykorzystywanej w atakach podatności **RCE `CVE-2019-0604`** w deserializacji encji BDC (`PickerDialog`). |
| **2018-03** | `15.0.5023.1000` | `KB4018334` | Cumulative Update | Wejście w serię kompilacji `15.0.5xxx`; poprawki wydajności indeksowania Search Host Controller (`noderunner.exe`) i połączeń z SQL Server po **TLS 1.2**. |
| **2016-09** | `15.0.4859.1000` | `KB3118292` | Milestone (**WS2016**) | Dodanie wsparcia dla uruchamiania SharePoint 2013 z SP1 na **Windows Server 2016** oraz udoskonalenia obsługi SQL Server AlwaysOn Availability Groups. |
| **2015-12** | `15.0.4779.1000` | `KB3114342` | Milestone (**TLS 1.2 + Proofing**) | Wsparcie komunikacji wyłącznie po **TLS 1.2** (z SQL Server 2012 SP2+/2014 i usługami zewnętrznymi); równolegle zestaw słowników Proofing Tools `KB2920730` (`15.0.4693.1001`). |
| **2015-09** | **`15.0.4709.1000`** | **`KB3087184`** | **Setup Engine Hotfix** | Oficjalna aktualizacja biblioteki instalatora **`wsssetup.dll`** usuwająca błąd *"This product requires Microsoft .Net Framework 4.5"* na serwerach z zainstalowanym **`.NET Framework 4.6 / 4.6.2 / 4.7 / 4.8`** (automatycznie wstrzykiwana przez `sp-installer` do `\updates` i katalogu głównego nośnika). |
| **2014-04** | **`15.0.4571.1502`** | **`KB2880551`** *(LP: `KB2880555`)* | **Service Pack 1 Mark 2** | **Obowiązkowy poziom bazowy.** Poprawione wydanie SP1 zastępujące wycofane SP1 Mark 1 (`KB2817439`): naprawia rejestracyjną usterkę MSI, która uniemożliwiała instalację późniejszych CU; dodaje oficjalne wsparcie dla **Windows Server 2012 R2**, **SQL Server 2014**, **Internet Explorer 11** oraz rozbudowuje REST/OData JSON Light. *(Uwaga: 6 pakietów LIP — `az-Latn-AZ`, `bs-Latn-BA`, `cy-GB`, `ga-IE`, `mk-MK`, `prs-AF` — Microsoft wydał wyłącznie jako zintegrowane obrazy SP1 `15.0.4569.1506` bez osobnego `KB2880555`, co `sp-installer` obsługuje natywnie).* |
| **2014-02** | `15.0.4569.1506` | `KB2817439` | Service Pack 1 *(Mark 1)* | Pierwsze wydanie SP1 (wycofane z pobierania w kwietniu 2014 r. i zastąpione przez `KB2880551`). |
| **2013-03** | `15.0.4481.1005` | `KB2767999` | March 2013 Public Update | Pierwsza obowiązkowa aktualizacja bazowa po RTM poprawiająca stabilność *AppFabric Distributed Cache*, nowego zunifikowanego silnika *Search (`OSearch15`)* oraz strategii *Minimal Download Strategy (MDS)*. |
| **2012-10** | `15.0.4420.1017` | — | **RTM** | Pierwsze wydanie SharePoint Foundation 2013 (`.NET 4.5` / CLR 4.0): architektura *Shredded Storage* w SQL (oszczędność I/O i miejsca przy edycji dokumentów), *Distributed Cache* (AppFabric 1.1), zunifikowany z edycją Server silnik wyszukiwania `OSearch15` (6 komponentów topologii zastępujących prosty `SPSearch4`), pełne *REST API (`/_api`)*, *Claims-based Auth* jako tryb domyślny, *SharePoint Add-ins (Apps)* i przeciąganie plików (*Drag & Drop*) do bibliotek. |

---

## 3. Specyfika instalacji i utrzymania CU `SPF2013` w `sp-installer`

1. **Automatyczny slipstream SP1 Mark 2 + `KB3087184` zarówno dla rdzenia, jak i każdego Language Packa (`\updates`)**:
   - **Rdzeń (`SPF2013` Core):** podczas rozpakowywania nośnika `sharepoint.exe` / `sharepoint_sp1_<lang>.exe` `sp-installer` wypakowuje **SP1 Mark 2 (`KB2880551`)** do `<Core>\updates\` oraz kopiuje zaktualizowany `wsssetup.dll` (`15.0.4709.1000`, `KB3087184`) do `<Core>\` i `<Core>\updates\`, dzięki czemu `setup.exe` instaluje rdzeń od razu ze zintegrowanym SP1 Mark 2.
   - **Pakiety językowe (`spf_lpk_sp1_x64_<lang>.img`):** ponieważ obrazy `.img` pakietów językowych Microsoftu zawierają bazę SP1 Mark 1 (`15.0.4569.1506`), `sp-installer` w kroku rozpakowywania (`Steps.OS.ps1`) **także dla każdego wybranego pakietu językowego wypakowuje `KB2880555` bezpośrednio do jego folderu `InstallersUnpacked\spf_lpk_sp1_x64_<lang>\updates\`** oraz wstrzykuje `wsssetup.dll` (`15.0.4709.1000`) do katalogu głównego LP i jego `\updates\`. Podczas instalacji LP `setup.exe` nakłada łatki SP1 Mark 2 automatycznie ze swojego folderu `\updates`, a funkcja `Ensure-SP2013SlipstreamUpdatesApplied` dodatkowo weryfikuje (i na Windows 7–11 nakłada wprost z `\updates`) każdy plik `.msp` *(z wyjątkiem 6 pakietów LIP `az/bs/cy/ga/mk/prs`, dla których Microsoft nie wydał osobnego `KB2880555`)*.
   - **Proofing Tools i końcowe CU:** dopiero po zainstalowaniu rdzenia i wszystkich wybranych LP (już na poziomie SP1 Mark 2 `15.0.4571.1502`) instalowane są łatki słownikowe **Proofing Tools (`KB2920730`)** oraz końcowy pakiet **April 2023 Uber CU (`KB5002379`, `15.0.5545.1000`)**.
2. **Kompatybilność bez modyfikacji DLL na Windows Server 2019–2025 i Windows 10/11 (`Build >= 17763`)**:
   - Na nowych jądrach Windows instalator automatycznie rejestruje w GAC otwarty shim [`SP2013.ReOpenFileShim v1.0.1.0`](../scripts/extra/Install-SP2013ReOpenFileShim.ps1) (bez jakiejkolwiek modyfikacji `Microsoft.SharePoint.dll`, która zachowuje oryginalny podpis Authenticode Microsoftu), a na `Build >= 26100` tymczasowo resetuje dostawcę `Perflib` `OSRVmanifest.man` wokół instalacji MSI/MSP.
3. **Weryfikacja wersji po aktualizacji**:
   ```powershell
   Add-PSSnapin Microsoft.SharePoint.PowerShell
   (Get-SPFarm).BuildVersion   # Oczekiwane po pełnej instalacji: 15.0.5545.1000
   # Lub w Administracji centralnej: /_admin/PatchStatus.aspx
   ```
