# SharePoint Foundation 2010 (`SPF2010`) — Historia Service Packów i Cumulative Updates (`2010` – `2021`)

*Nawigacja: [README](README.md) | [Changelog instalatora](CHANGELOG.md) | **SPF2010** · [SPS2010](CU-CHANGELOG-SPS2010.md) · [SPF2013](CU-CHANGELOG-SPF2013.md) · [SPS2013](CU-CHANGELOG-SPS2013.md) · [SPS2016](CU-CHANGELOG-SPS2016.md) · [SPS2019](CU-CHANGELOG-SPS2019.md) · [SPSSE](CU-CHANGELOG-SPSSE.md)*

> [!IMPORTANT]
> **Status cyklu życia:** Wsparcie dodatkowe (*Extended Support*) dla SharePoint Foundation 2010 zakończyło się **13 kwietnia 2021 r.** Ostatnią wydaną przez Microsoft aktualizacją w historii produktu jest kompilacja **`14.0.7268.5000` (`KB4504709`, kwiecień 2021)** — dokładnie ta paczka (wraz z wielojęzycznymi poprawkami MUI dla wszystkich 48 języków) jest zintegrowana i weryfikowana przez SHA-256 w `sp-installer` ([`config/links-sp-fundation-2010.json`](../config/links-sp-fundation-2010.json)).

---

## 1. Podsumowanie wydań bazowych i pakietów w `sp-installer`

| Parametr | Wartość |
|---|---|
| Linia wydawnicza / Hive | **`14.0`** (`C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\14`) |
| Wydanie RTM | Maj / Czerwiec 2010 — kompilacja **`14.0.4762.1000` / `14.0.4763.1000`** |
| Service Pack 1 (SP1) | Czerwiec 2011 — **`14.0.6029.1000`** (`KB2460058`, wycofany przejściowo i zaktualizowany dla PSConfig) |
| **Service Pack 2 (SP2 — wymagana baza)** | **Lipiec 2013 — `14.0.7015.1000`** (nośnik zintegrowany `KB2687464`, pakiety językowe SP2 `KB2687463`) |
| Koniec wsparcia podstawowego (*Mainstream*) | 13 października 2015 |
| **Koniec wsparcia dodatkowego (*EOL*)** | **13 kwietnia 2021** |
| **Ostatnia aktualizacja w `sp-installer`** | **Kwiecień 2021 — `14.0.7268.5000` (`KB4504709` rdzeń + `wssmui-*` dla 48 języków)** |

---

## 2. Historia kluczowych Cumulative Updates i poprawek bezpieczeństwa (od najnowszych do RTM)

Wszystkie aktualizacje zbiorcze (CU) i poprawki bezpieczeństwa wydawane po lipcu 2013 r. wymagają zainstalowanego **Service Pack 2 (`14.0.7015.1000`)** jako obowiązkowej bazy i zawierają skumulowane poprawki z wcześniejszych miesięcy.

| Data wydania | Kompilacja (`Build`) | Artykuł KB | Typ wydania | Najważniejsze zmiany, poprawki i załatane podatności (CVE) |
|---|---|---|---|---|
| **2021-04** *(EOL)* | **`14.0.7268.5000`** | **`KB4504709`** | **Final Security / CU** | **Ostatnia aktualizacja w historii SPF2010** (zintegrowana w `sp-installer` wraz z paczkami `wssmui-*.cab`). Załatano krytyczne luki zdalnego wykonania kodu (RCE) i podniesienia uprawnień w walidacji kontrolek Web Part / podglądu stron (`CVE-2021-28459`, `CVE-2021-27076`) oraz zaktualizowano strefy czasowe i zasoby wielojęzyczne. |
| **2021-03** | `14.0.7267.5000` | `KB4504709` *(seria)* / `KB4493232` | Security / CU | Poprawki bezpieczeństwa renderowania HTML/XSS w listach klasycznych oraz stabilności `OWSTIMER.EXE`. |
| **2021-02** | `14.0.7265.5000` | `KB4493223` | Cumulative Update | Utwardzenie autoryzacji żądań SOAP/ASHX i poprawki wycieków pamięci w procesach `w3wp.exe`. |
| **2021-01** | `14.0.7264.5000` | `KB4493187` | Cumulative Update | Poprawki bezpieczeństwa walidacji ścieżek plików i deserializacji właściwości Web Partów. |
| **2020-12** | `14.0.7263.5000` | `KB4493149` | Cumulative Update | Poprawki XSS (Cross-Site Scripting) i fałszowania żądań (Spoofing) na stronach `_layouts`. |
| **2020-11** | `14.0.7262.5000` | `KB4486744` | Cumulative Update | Załatanie luk XSS i ujawnienia informacji w formularzach list SharePoint. |
| **2020-10** | `14.0.7261.5000` | `KB4486708` | Security / CU | Poprawki RCE w walidacji pakietów rozwiązań wspieranych w piaskownicy (*Sandboxed Solutions*) i kontrolkach XML. |
| **2020-07** | **`14.0.7255.5000`** | **`KB4484462`** | **Krytyczne Security / CU** | Załatanie głośnej podatności **RCE `CVE-2020-1147`** (deserializacja `DataSet` / `DataTable` z niezaufanego XML w kontrolkach SharePoint i .NET) oraz luk RCE w `ToolPane.aspx` (`CVE-2020-1200`, `CVE-2020-1210`, `CVE-2020-1444`). |
| **2019-09** | `14.0.7239.5000` | `KB4475609` | Security / CU | Blokada niebezpiecznych typów w `SafeControls` i deserializacji `LosFormatter` / `__VIEWSTATE`. |
| **2019-05** | `14.0.7235.5000` | `KB4464572` | Security / CU | Poprawki uwierzytelniania Claims Kerberos/NTLM i ochrony przed przejęciem sesji (`CVE-2019-0953`, `CVE-2019-0957`). |
| **2019-02** | **`14.0.7229.5000`** | **`KB4461630`** / `KB4462184` | **Krytyczne Security / CU** | Załatanie aktywnie wykorzystywanej w atakach podatności **RCE `CVE-2019-0604`** (deserializacja XML w `PickerDialog` / `EntityInstanceIdEncoder`, wpisanej do katalogu CISA KEV). |
| **2018-04** | `14.0.7200.5000` | `KB4018367` | Cumulative Update | Wejście w serię kompilacji `14.0.72xx`; poprawki obsługi nagłówków HTTP `SameSite` dla plików cookie uwierzytelniania Claims/FedAuth oraz stabilności kopii zapasowych `Backup-SPSite`. |
| **2017-06** | `14.0.7182.5000` | `KB3203440` | Cumulative Update | Poprawki bezpieczeństwa XSS, obsługi nowoczesnych przeglądarek opartych na Chromium/Edge (tryb zgodności JS w `_layouts`) oraz harmonogramów zadań Timer Job. |
| **2016-11** | `14.0.7175.5000` | `KB3127951` | Milestone (**TLS 1.2**) | Oficjalne ogłoszenie wsparcia dla protokołów **TLS 1.1 i TLS 1.2** w SharePoint 2010 (w połączeniu z `SchUseStrongCrypto = 1` dla .NET 3.5 i łatką WinHTTP `KB3140245` na starszych OS). |
| **2016-04** | `14.0.7168.5000` | `KB3114999` | Cumulative Update | Poprawki wyszukiwania Foundation Search (`SPSearch4`), indeksowania dużych bibliotek dokumentów oraz obsługi grup domenowych AD po migracji SIDHistory. |
| **2015-02** | `14.0.7143.5000` | `KB2920810` | Cumulative Update | Poprawki blokad baz zawartości SQL podczas równoległego zapisu wersji dokumentów i wycinkowego wdrażania treści (*Content Deployment*). |
| **2014-02** | `14.0.7116.5000` | `KB2863938` | Cumulative Update | Poprawki kompatybilności z Internet Explorer 11 oraz naprawy wycieków uchwytów COM w usługach indeksowania `mssdmn.exe`. |
| **2013-12** | `14.0.7113.5000` | `KB2849990` | Cumulative Update | Pierwsza duża fala poprawek stabilizujących po wydaniu SP2 (alerty e-mail, kosz dwupoziomowy, uprawnienia dziedziczone na listach > 5 000 elementów). |
| **2013-07** | **`14.0.7015.1000`** | **`KB2687464` / `KB2687455`** | **Service Pack 2 (SP2)** | **Obowiązkowy poziom bazowy.** Oficjalne wsparcie dla **Windows Server 2012** (instalator SP2 zawiera podpisany kontroler `wsssetup.dll` `14.0.7011.1000` używający `Add-WindowsFeature` zamiast usuniętego `ServerManagerCmd.exe`), poprawa kompatybilności z przeglądarkami HTML5 (IE10, Chrome, Firefox) oraz skumulowanie wszystkich CU od RTM do maja 2013 r. (pakiety językowe SP2: **`KB2687463`**). |
| **2012-12** | `14.0.6131.5003` | `KB2596957` | Cumulative Update | Poprawki wydajności zapytań CAML i indeksowania `SPSearch4` oraz obsługi dużych list. |
| **2011-06** | `14.0.6106.5000` | `KB2536601` | Post-SP1 CU | Obowiązkowa łatka korygująca bezpośrednio po SP1 (naprawa regresji wykrytych po instalacji czystego SP1). |
| **2011-06** | **`14.0.6029.1000`** | **`KB2460058`** | **Service Pack 1 (SP1)** | Wprowadzenie **Kosza na poziomie kolekcji witryn (*Site Collection Recycle Bin*)** umożliwiającego odzyskiwanie usuniętych witryn (`SPWeb`) bez odtwarzania bazy SQL, narzędzia *Storage Management* (`storman.aspx`), wsparcia dla **SQL Server 2012** (Denali) oraz wstępnej obsługi IE9 / Chrome. |
| **2010-05** | `14.0.4762.1000` / `4763.1000` | — | **RTM** | Pierwsze wydanie produkcyjne SharePoint Foundation 2010: architektura wyłącznie 64-bitowa (`.NET 3.5` / CLR 2.0), wstążka Fluent UI, uwierzytelnianie oparte na oświadczeniach (*Claims-based Authentication* / WIF), zewnętrzne listy BDC (*Business Connectivity Services*), *Client Object Model (CSOM)* oraz *Sandboxed Solutions*. |

---

## 3. Zasady instalacji i utrzymania CU w `SPF2010`

1. **Kolejność binariów w `sp-installer`**:
   - Bazowy obraz instalacyjny w katalogu `sp-installer` (`SharePointFoundation_SP2_<lang>.exe`, `KB2687464`) ma już fabrycznie zintegrowany **Service Pack 2 (`14.0.7015.1000`)**.
   - Pakiety językowe instalowane są od razu w wersji zintegrowanej **SP2 (`KB2687463`)**, a następnie nakładana jest końcowa poprawka bezpieczeństwa **kwiecień 2021 (`KB4504709`, `14.0.7268.5000`)** wraz z dedykowanymi paczkami językowymi `wssmui-<kultura>.cab`.
2. **Wymaganie uruchomienia `PSConfig` po aktualizacji CU**:
   - Samo zainstalowanie pliku `.exe`/`.msp` aktualizuje jedynie binaria na dysku i w GAC; schemat baz danych (`SharePoint_Config`, `WSS_Content`) pozostaje niezmieniony do czasu wykonania `psconfig.exe` na każdym serwerze farmy (w `sp-installer` można to wykonać z zakładki *4. Naprawa po CU* kreatora konfiguracji lub skryptem [`Run-PSConfigUpgrade.ps1`](../scripts/extra/Run-PSConfigUpgrade.ps1)).
3. **Kompatybilność na Windows Server 2019–2025 i Windows 10/11**:
   - Na systemach z `Build >= 26100` (`WS2025`, `Win11 24H2–26H2`) `sp-installer` automatycznie przywraca biblioteki WIF CLR 2.0 (`KB974405`) w `C:\Windows\assembly\GAC_MSIL` oraz silnik PowerShell 2.0 z `WinSxS`, wymagane przez `psconfig.exe` linii `14.0` (szczegóły w [UNSUPPORTED-SHAREPOINT-EDITIONS.pl.md](UNSUPPORTED-SHAREPOINT-EDITIONS.pl.md)).
4. **Weryfikacja wersji kompilacji**:
   ```powershell
   Add-PSSnapin Microsoft.SharePoint.PowerShell
   (Get-SPFarm).BuildVersion   # Oczekiwane po pełnej instalacji: 14.0.7268.5000
   .\scripts\extra\Get-SPDatabaseStatus.ps1
   ```
