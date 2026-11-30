# SharePoint Server 2010 (`SPS2010`) — Historia Service Packów i Cumulative Updates (`2010` – `2021`)

*Nawigacja: [README](README.md) | [Changelog instalatora](CHANGELOG.md) | [SPF2010](CU-CHANGELOG-SPF2010.md) · **SPS2010** · [SPF2013](CU-CHANGELOG-SPF2013.md) · [SPS2013](CU-CHANGELOG-SPS2013.md) · [SPS2016](CU-CHANGELOG-SPS2016.md) · [SPS2019](CU-CHANGELOG-SPS2019.md) · [SPSSE](CU-CHANGELOG-SPSSE.md)*

> [!IMPORTANT]
> **Status cyklu życia:** Wsparcie dodatkowe (*Extended Support*) dla SharePoint Server 2010 zakończyło się **13 kwietnia 2021 r.** Ostatnią wydaną przez Microsoft kompilacją w historii produktu jest **`14.0.7268.5000` (kwiecień 2021)**. Katalog [`config/links-sp-server-2010.json`](../config/links-sp-server-2010.json) w `sp-installer` dostarcza i weryfikuje skrótem SHA-256 kompletny zestaw końcowy: **Service Pack 2 (`KB2687453` + LP SP2 `KB2687462`)** oraz ostatnie poprawki bezpieczeństwa z **listopada 2020 (`KB4486736` — Excel Services)** i **kwietnia 2021 (`KB4504709` — rdzeń WSS + 45× MUI, `KB4504701` — Word Automation Services / pełny pakiet CU `KB4504742`)**.

---

## 1. Podsumowanie wydań bazowych i pakietów w `sp-installer`

| Parametr | Wartość |
|---|---|
| Linia wydawnicza / Hive | **`14.0`** (`C:\Program Files\Microsoft Office Servers\14.0` + `...\Web Server Extensions\14`) |
| Wydanie RTM | Maj / Czerwiec 2010 — **`14.0.4762.1000` / `14.0.4763.1000`** (`svrsetup.dll` `14.0.4755.1000`) |
| Service Pack 1 (SP1) | Czerwiec 2011 — **`14.0.6029.1000`** (`KB2460045` Server, `KB2460059` Server LP) |
| **Service Pack 2 (SP2 — wymagana baza)** | **Lipiec 2013 — `14.0.7015.1000`** (`KB2687453` Server, `KB2687462` Server LP) |
| Koniec wsparcia podstawowego (*Mainstream*) | 13 października 2015 |
| **Koniec wsparcia dodatkowego (*EOL*)** | **13 kwietnia 2021** |
| **Ostatnie pakiety w `sp-installer`** | **`14.0.7268.5000`** (`KB4504709` + 45× `wssmui-*`, `KB4504701` Word Services, `KB4486736` Excel Services) |

---

## 2. Historia kluczowych Cumulative Updates i poprawek bezpieczeństwa (od najnowszych do RTM)

SharePoint Server 2010 jest nadzbiorczą warstwą nad SharePoint Foundation 2010 — pełne tzw. *Uber / Full Server CU* zawierają zarówno łatki rdzenia WSS, jak i wszystkich usług serwerowych (*User Profile Synchronization / FIM*, *Managed Metadata*, *Enterprise Search*, *Excel Calculation Services*, *Word Automation*, *PerformancePoint*, *Visio Graphics Service*, *Access Services*, *InfoPath Forms Services*).

| Data wydania | Kompilacja (`Build`) | Artykuł KB (Full CU / Security) | Typ wydania | Najważniejsze zmiany, poprawki usług Enterprise i załatane podatności (CVE) |
|---|---|---|---|---|
| **2021-04** *(EOL)* | **`14.0.7268.5000`** | **`KB4504742`** *(Full CU)* / **`KB4504709`** + **`KB4504701`** | **Final Security / CU** | **Ostatnia aktualizacja w historii SPS2010.** Załatano luki RCE w *Word Automation Services* (`KB4504701`, `CVE-2021-28453`) oraz w walidacji kontrolek stron i Web Partów (`KB4504709`, `CVE-2021-28459`, `CVE-2021-27076`) wraz z kompletem aktualizacji językowych MUI. |
| **2021-03** | `14.0.7267.5000` | `KB4504706` | Cumulative Update | Poprawki bezpieczeństwa w renderowaniu witryn publikowania (*Publishing*) oraz stabilności zadań indeksowania Enterprise Search. |
| **2021-02** | `14.0.7265.5000` | `KB4493220` | Cumulative Update | Utwardzenie deserializacji w usługach *Business Connectivity Services (BDC)* i formularzach *InfoPath Forms Services*. |
| **2021-01** | `14.0.7264.5000` | `KB4493184` | Cumulative Update | Poprawki walidacji uprawnień na stronach administracyjnych taksonomii (*Managed Metadata*) i wyszukiwania. |
| **2020-12** | `14.0.7263.5000` | `KB4493146` | Cumulative Update | Poprawki XSS w centrum wyszukiwania Enterprise Search i webpartach społecznościowych (*Tags & Notes*). |
| **2020-11** | `14.0.7262.5000` | `KB4486741` / **`KB4486736`** | Security / CU | Krytyczna poprawka RCE w silniku **Excel Services** (`KB4486736`, `CVE-2020-17061` / parsowanie skoroszytów `.xlsx`/`.xlsm` na serwerze, dołączona w `sp-installer`). |
| **2020-10** | `14.0.7261.5000` | `KB4486705` | Security / CU | Załatanie luk RCE przy parsowaniu pakietów rozwiązań i skoroszytów Excel Services (`CVE-2020-16951`, `CVE-2020-16952`). |
| **2020-07** | **`14.0.7255.5000`** | **`KB4484459`** | **Krytyczne Security / CU** | Załatanie głośnej luki **RCE `CVE-2020-1147`** (`DataSet` / `DataTable` XML deserialization w *PerformancePoint*, *BDC* i kontrolkach Web Part) oraz luk w `ToolPane.aspx` (`CVE-2020-1200`, `CVE-2020-1210`). |
| **2019-09** | `14.0.7239.5000` | `KB4475606` | Security / CU | Rozszerzenie czarnej listy niebezpiecznych typów deserializacji w `web.config` i ochrona *Workflows*. |
| **2019-02** | **`14.0.7229.5000`** | **`KB4462181`** | **Krytyczne Security / CU** | Załatanie aktywnie wykorzystywanej podatności **RCE `CVE-2019-0604`** w selektorze elementów BDC (`PickerDialog` / `EntityInstanceIdEncoder`). |
| **2018-04** | `14.0.7200.5000` | `KB4018368` | Cumulative Update | Aktualizacje plików cookie `SameSite` w uwierzytelnianiu Claims, poprawki synchronizacji *User Profile Service (FIM)* z kontrolerami AD na Windows Server 2016+. |
| **2017-06** | `14.0.7182.5000` | `KB3191905` | Cumulative Update | Poprawki *Managed Metadata* przy wielojęzycznych zestawach terminów (*Term Store*) i wyświetlania raportów *Excel Web App* w przeglądarkach HTML5. |
| **2016-11** | `14.0.7175.5000` | `KB3127942` | Milestone (**TLS 1.2**) | Oficjalne wsparcie dla **TLS 1.1 / TLS 1.2** w komunikacji z SQL Server, AD/LDAP, SMTP oraz zewnętrznymi usługami WCF/REST (przy włączonym `SchUseStrongCrypto` w rejestrze .NET). |
| **2016-04** | `14.0.7168.5000` | `KB3114995` | Cumulative Update | Usprawnienia wydajności indeksowania przyrostowego Enterprise Search (`OSearch14`) i stabilności *User Profile Synchronization*. |
| **2014-02** | `14.0.7116.5000` | `KB2863913` | Cumulative Update | Poprawki kompatybilności wstążki, edytora Rich Text (*Publishing HTML*) i kontrolek *People Picker* z Internet Explorer 11. |
| **2013-12** | `14.0.7113.5000` | `KB2849971` | Cumulative Update | Poprawki *User Profile Service* po instalacji SP2 oraz obsługi dużych kwerend w *Content Query Web Part (CQWP)*. |
| **2013-07** | **`14.0.7015.1000`** | **`KB2687453`** *(LP: `KB2687462`)* | **Service Pack 2 (SP2)** | **Obowiązkowy poziom bazowy dla wszystkich późniejszych CU.** Wprowadził wsparcie instalacji na **Windows Server 2012** (zaktualizowany `svrsetup.dll` `14.0.7011.1000` — w `sp-installer` wstrzykiwany automatycznie do bazowego nośnika RTM przez `Repair-SPS2010CoreSetupFiles`), poprawki dla IE10 i nowoczesnych przeglądarek oraz pełny rollup poprawek z lat 2011–2013. |
| **2012-12** | `14.0.6131.5003` | `KB2596955` | Cumulative Update | Poprawki skalowalności *Enterprise Search*, *Document Sets* i *Word Automation Services*. |
| **2011-06** | `14.0.6106.5000` | `KB2536599` | Post-SP1 CU | Zalecana aktualizacja bezpośrednio po SP1 naprawiająca błędy provisioningu *User Profile Sync (FIM)* na kontach domenowych NetBIOS różnych od nazwy FQDN. |
| **2011-06** | **`14.0.6029.1000`** | **`KB2460045`** *(LP: `KB2460059`)* | **Service Pack 1 (SP1)** | Kosz na poziomie kolekcji witryn (*Site Collection Recycle Bin*), *Storage Management*, shallow copy dla dużych bibliotek dokumentów, obsługa **SQL Server 2012** oraz ulepszenia płytkiej integracji z Office Web Apps 2010. |
| **2010-05** | `14.0.4762.1000` / `4763.1000` | — | **RTM** | Pierwsze wydanie SharePoint Server 2010: architektura aplikacji usługowych (*Service Application Framework* zastępująca SSP z MOSS 2007), *Managed Metadata & Term Store*, *User Profile Sync* oparty na FIM, *Enterprise Search* (oraz opcjonalny *FAST Search Server 2010*), *Word Automation*, *Visio Services*, *PerformancePoint* i *Social Tagging / MySites*. |

---

## 3. Specyfika instalacji nośnika i CU `SPS2010` w `sp-installer`

1. **Integracja SP2 z nośnikiem RTM (`SharePointServer.exe`)**:
   - W odróżnieniu od Foundation 2010, oficjalny wielojęzyczny nośnik `SPS2010` z Download Center wydawany był jako RTM, dlatego `sp-installer` automatycznie wypakowuje **Service Pack 2 (`KB2687453`)** do folderu `\updates` przed uruchomieniem `setup.exe` oraz podmienia `svrsetup.dll` na podpisaną przez Microsoft wersję SP2 `14.0.7011.1000` (eliminując błąd braku `ServerManagerCmd.exe` na WS2012 R2–WS2025).
2. **Ochrona `PplWfe.MSI` i `oserver.MSI` na systemach Windows 10/11 i WS2016–WS2025**:
   - Na jądrze `NT 10.0` `sp-installer` ustawia konto startowe usługi FIM (`PplWfe`) na `NT AUTHORITY\System` oraz zabezpiecza akcję `ArpWrite` przed kolizją znacznika `GetTickCount()` na szybkich procesorach (`Protect-SPOserverMsiArpTick` — szczegóły w [UNSUPPORTED-SHAREPOINT-EDITIONS.pl.md](UNSUPPORTED-SHAREPOINT-EDITIONS.pl.md)).
3. **Weryfikacja stanu farmy po CU**:
   ```powershell
   Add-PSSnapin Microsoft.SharePoint.PowerShell
   (Get-SPFarm).BuildVersion   # Oczekiwane po pełnej instalacji: 14.0.7268.5000
   .\scripts\extra\Get-SPDatabaseStatus.ps1
   ```
