# Konfiguracja sieci i Kerberos w GUI Windows Server dla SharePoint Foundation 2013 + dedykowany serwer Search

*Wersja językowa: **Polski** | [English](KERBEROS-SPF2013-SEARCH-GUI.en.md) | [Powrót do README](README.md)*

> [!IMPORTANT]
> Instrukcja opisuje kompletną, produkcyjną konfigurację sieci, Active Directory, zapory Windows, SQL Server, IIS oraz Administracji centralnej **wyłącznie z poziomu graficznych narzędzi (GUI) Windows Server** dla 2-serwerowej farmy **SharePoint Foundation 2013 (WFE + dedykowany serwer Search)** działającej w trybie **Claims Kerberos (Negotiate)**.
>
> Wszystkie kroki zostały zweryfikowane na żywo w domenie Active Directory na Windows Server 2012 R2 – Windows Server 2025. Aby zautomatyzować etap tworzenia OU, kont usługowych, szyfrowania AES, SPN i delegowania w AD, użyj dołączonego skryptu [Initialize-SPF2013KerberosAD.ps1](../scripts/extra/Initialize-SPF2013KerberosAD.ps1).

---

## 1. Architektura sieci i przepływ biletów Kerberos

W 2-serwerowej farmie SharePoint Foundation 2013 z dedykowanym serwerem wyszukiwania występują cztery role sieciowe:

```mermaid
flowchart LR
    CLIENT["Klient Windows (Edge / Chrome)\nStrefa Intranet + SSO Kerberos"]
    WFE["Serwer WFE (SPF2013)\nSP13-WFE.contoso.local\nWeb :80 (Claims Kerberos)\nCA :8080 (NTLM — brak kolizji SPN!)"]
    SRCH["Dedykowany serwer Search\nSP13-SRCH.contoso.local\nOSearch15 + 6/6 Search Active\nSPWebServiceInstance = Disabled"]
    DC["Kontroler domeny AD / KDC / DNS\nDC01.contoso.local\nOU=SP2013, AES128/256, SPN"]
    SQL["SQL Server (2012–2025)\nSQL01.contoso.local:1433\ngMSA sql_engine$ (MSSQLSvc SPN)"]

    CLIENT -->|"1. Bilet TGS: HTTP/sp13-wfe.contoso.local\nTCP 88 (KDC)"| DC
    CLIENT -->|"2. HTTP :80 / HTTPS :443\nNegotiate (Kerberos) -> sp-apppool"| WFE
    WFE -->|"3. Zapytania Search WCF\nTCP 32843-32845, 16500-16519, 808"| SRCH
    SRCH -->|"4. Indeksowanie (Full Crawl)\nHTTP :80 jako sp-crawl (Full Read)"| WFE
    WFE -->|"5. SQL KERBEROS / TCP 1433\nSPN: MSSQLSvc/sql01.contoso.local:1433"| SQL
    SRCH -->|"6. SQL KERBEROS / TCP 1433\nBazy Search"| SQL
```

### Kluczowa zasada projektowa (brak kolizji SPN)
- Aplikacja webowa dla użytkowników (`SharePoint - 80`, opcjonalnie `:443`) działa w puli konta **`CONTOSO\sp-apppool`** z uwierzytelnianiem **Claims Kerberos (`Negotiate`)** i ma przypisane SPN `HTTP/SP13-WFE` oraz `HTTP/sp13-wfe.contoso.local`.
- **Administracja centralna (`:8080`)** działa w puli konta **`CONTOSO\sp-farm`** i **celowo pozostaje na NTLM**. Ponieważ Kerberos w przeglądarce domyślnie ignoruje numer portu przy wyznaczaniu SPN (`HTTP/<host>`), przypisanie `HTTP/SP13-WFE` zarówno do `sp-apppool`, jak i `sp-farm` utworzyłoby **duplikat SPN**, łamiąc Kerberos w całej farmie (KDC odrzuca zduplikowane SPN i wymusza fallback do NTLM).

---

## 2. Konfiguracja sieci, DNS, czasu i unikalnego SID (GUI Windows Server)

### 2.1. Karty sieciowe i DNS na serwerach WFE, Search i SQL
Na każdym serwerze otwórz **Menedżer serwera (*Server Manager*) → Serwer lokalny (*Local Server*) → Ethernet** (lub `Win + R` → `ncpa.cpl`):
1. Kliknij prawym przyciskiem kartę sieciową → **Właściwości (*Properties*)**.
2. Wybierz **Protokół internetowy w wersji 4 (TCP/IPv4)** → **Właściwości**.
3. Ustaw **statyczny adres IP**, maskę podsieci i bramę domyślną.
4. W polu **Preferowany serwer DNS** wpisz **wyłącznie adres IP kontrolera domeny AD** (np. `192.168.10.10`), a w **Alternatywny serwer DNS** wyłącznie drugi kontroler domeny.
   - **Nie dodawaj publicznych serwerów DNS (`8.8.8.8`, `1.1.1.1`)** — powoduje to losowe błędy rozwiązywania nazw KDC/SPN i fallback do NTLM.
5. Kliknij **Zaawansowane (*Advanced...*) → zakładka DNS**:
   - Zaznacz **Dołącz podstawowe sufiksy DNS i sufiksy DNS właściwe dla połączeń** oraz **Zarejestruj adresy tego połączenia w DNS**.
6. Jeśli IPv6 nie jest używane w środowisku, odznacz protokół IPv6 lub upewnij się, że rekordy `AAAA` w DNS wskazują poprawny adres (rozbieżne `A` vs `AAAA` potrafią zerwać uwierzytelnianie Kerberos/WCF).

### 2.2. Rekordy DNS na kontrolerze domeny (`dnsmgmt.msc`)
Na kontrolerze domeny otwórz **Menedżer serwera → Narzędzia → DNS** (`dnsmgmt.msc`):
1. Rozwiń **Strefy wyszukiwania do przodu (*Forward Lookup Zones*) → `contoso.local`**.
2. Zweryfikuj obecność rekordów **Hosta (`A`)** dla wszystkich maszyn farmy:
   - `SP13-WFE` → IP serwera WFE
   - `SP13-SRCH` → IP dedykowanego serwera Search
   - `SQL01` → IP serwera SQL
3. Jeśli witryna SharePoint ma używać przyjaznej nazwy (np. `intranet.contoso.local`), kliknij prawym na strefę `contoso.local` → **Nowy host (`A` lub `AAAA`)** — **utwórz rekord `A`, a NIE `CNAME`**!
   - *Dlaczego:* Przeglądarki i klient Kerberos często kanonikalizują rekord `CNAME` do nazwy hosta docelowego `A`, co powoduje niezgodność żądanego biletu `HTTP/...` ze zarejestrowanym SPN. Rekord `A` + wpis `HTTP/intranet` i `HTTP/intranet.contoso.local` na `sp-apppool` gwarantuje deterministyczny Kerberos.
4. Zalecane: w **Strefy wyszukiwania wstecznego (*Reverse Lookup Zones*)** upewnij się, że istnieją poprawne rekordy **PTR** dla WFE, Search i SQL.

### 2.3. Synchronizacja czasu (tolerancja Kerberos ≤ 5 minut)
Kerberos odrzuca bilety (`KRB_AP_ERR_SKEW`), gdy zegary różnią się o więcej niż **5 minut**:
- W GUI (**Panel sterowania → Data i godzina**) upewnij się, że wszystkie serwery mają tę samą strefę czasową, a na maszynach wirtualnych (Hyper-V/KVM/VMware) nie występuje konflikt synchronizacji czasu hosta z hierarchią domeny AD (`NT5DS`).

### 2.4. Klonowanie VM na Windows Server 2025 (KB5070568 — unikalny Machine SID)
> [!WARNING]
> Od aktualizacji **Windows Server 2025 KB5070568** kontrolery i serwery domenowe odrzucają uwierzytelnianie Kerberos/NTLM między maszynami o identycznym lokalnym **Machine SID** (zdarzenie **System → `LsaSrv` Event ID `6167`**), co uniemożliwia działanie międzyserwerowego Search i Distributed Cache.
>
> Przed dołączeniem sklonowanego serwera Search do domeny uruchom na nim GUI narzędzia Sysprep (`C:\Windows\System32\Sysprep\sysprep.exe`) → wybierz **Przejdź do środowiska OOBE systemu**, zaznacz **Uogólnij (*Generalize*)**, opcja zamykania **Uruchom ponownie (*Reboot*)** → **OK**.

---

## 3. Zapora Windows Defender z zabezpieczeniami zaawansowanymi (`wf.msc` — GUI)

Otwórz na każdym serwerze **Menedżer serwera → Narzędzia → Zapora Windows Defender z zabezpieczeniami zaawansowanymi** (`wf.msc`).

### 3.1. Wymagane porty w farmie SPF2013 + dedykowany Search

| Serwer docelowy (Reguła przychodząca) | Protokół i porty | Przeznaczenie | Źródła (zalecane ograniczenie) |
|---|---|---|---|
| **DC (`DC01`)** | TCP/UDP `88`, `53`, `389`, `464`, TCP `636`, `3268`, `135`, `49152–65535`, UDP `123` | Kerberos KDC, DNS, LDAP/GC, RPC, NTP | Podsieć serwerów i klientów |
| **SQL (`SQL01`)** | **TCP `1433`** (+ opcjonalnie UDP `1434` dla instancji nazwanej) | SQL Server Database Engine (Kerberos/TCP) | `SP13-WFE`, `SP13-SRCH` |
| **WFE (`SP13-WFE`)** | **TCP `80`, `443`** | Aplikacje webowe SharePoint (użytkownicy + Crawl z SRCH) | Klienci + `SP13-SRCH` |
| **WFE (`SP13-WFE`)** | **TCP `8080`** | Centralna Administracja (NTLM) | Tylko stacje administratorów |
| **WFE + Search (`SP13-WFE`, `SP13-SRCH`)** | **TCP `32843`, `32844`, `32845`** | SharePoint Web Services / STS / WCF (komunikacja zapytań Search!) | Wzajemnie `SP13-WFE` ↔ `SP13-SRCH` |
| **Search (`SP13-SRCH`)** *(i WFE)* | **TCP `16500–16519`** | **Search NodeRunner** (6 komponentów topologii Search 2013) | Wzajemnie `SP13-WFE` ↔ `SP13-SRCH` |
| **WFE + Search** | **TCP `22233–22236`** + **ICMPv4 Echo Request** | AppFabric Distributed Cache (klaster i health-check Ping) | Wzajemnie `SP13-WFE` ↔ `SP13-SRCH` |
| **WFE + Search** | **TCP `808`** | Net.Tcp Port Sharing (usługi WCF Search) | Wzajemnie `SP13-WFE` ↔ `SP13-SRCH` |

### 3.2. Tworzenie reguł w GUI `wf.msc` (krok po kroku)
1. W lewym panelu wybierz **Reguły przychodzące (*Inbound Rules*)**.
2. W prawym panelu **Akcje** kliknij **Nowa reguła... (*New Rule...*)**.
3. **Typ reguły**: wybierz **Port** → **Dalej**.
4. **Protokół i porty**: wybierz **TCP**, zaznacz **Określone porty lokalne** i wpisz odpowiedni zestaw (np. `16500-16519` dla Search NodeRunner lub `32843, 32844, 32845` dla WCF) → **Dalej**.
5. **Akcja**: wybierz **Zezwalaj na połączenie (*Allow the connection*)** → **Dalej**.
6. **Profil**: zostaw zaznaczony wyłącznie profil **Domena (*Domain*)** → **Dalej**.
7. **Nazwa**: nadaj czytelną nazwę (np. `SharePoint-Search-NodeRunner-16500-16519`) → **Zakończ**.
8. *(Opcjonalnie — utwardzenie)* Kliknij dwukrotnie utworzoną regułę → zakładka **Zakres (*Scope*)** → **Zdalny adres IP** → dodaj wyłącznie adresy IP serwerów farmy.
9. Dla **ICMPv4 (Distributed Cache)**: w **Reguły przychodzące** odnajdź wbudowaną regułę **Udostępnianie plików i drukarek (żądanie echa — ruch przychodzący ICMPv4)** dla profilu *Domena* → kliknij prawym → **Włącz regułę (*Enable Rule*)**. Dodatkowo utwórz regułę **Program** zezwalającą na `%ProgramFiles%\AppFabric 1.1 for Windows Server\DistributedCacheService.exe` (przychodzącą i wychodzącą).

---

## 4. Konfiguracja Active Directory w GUI (`dsa.msc`)

Na kontrolerze domeny (lub stacji z RSAT) otwórz **Menedżer serwera → Narzędzia → Użytkownicy i komputery usługi Active Directory** (`dsa.msc`).

### 4.1. Włączenie Edytora atrybutów i utworzenie OU
1. W górnym menu kliknij **Widok (*View*) → Funkcje zaawansowane (*Advanced Features*)** — bez tego zakładka **Edytor atrybutów (*Attribute Editor*)** będzie ukryta!
2. Kliknij prawym przyciskiem nazwę domeny (`contoso.local`) → **Nowy → Jednostka organizacyjna (*Organizational Unit*)** → `ServiceAccounts`.
3. Wewnątrz `ServiceAccounts` utwórz podrzędne OU: `SharePoint` → `SP2013` (oraz opcjonalnie `SQL` dla kont SQL Server).

### 4.2. Wymagane konta usługowe dla SPF2013 + Search

| Konto (sAMAccountName) | Rola w farmie SPF2013 | SPN | Delegowanie / Uwagi |
|---|---|---|---|
| `sp-install` | Konto instalacyjne (uruchamia instalator i `PSConfig`) | brak | Członek lokalnych `Administrators` na WFE i SRCH; `dbcreator` + `securityadmin` na SQL |
| `sp-farm` | Konto farmy (`OWSTIMER` + pula Administracji centralnej `:8080`) | **brak** *(CA = NTLM!)* | Zarządzane w SharePoint (Managed Account), AES128/256 |
| `sp-apppool` | Pula aplikacji webowej `SharePoint - 80` (treść użytkowników) | **`HTTP/SP13-WFE`**, **`HTTP/sp13-wfe.contoso.local`** (+ aliasy host-header) | **Główne konto Kerberos IIS**, AES128/256; opcjonalnie Constrained Delegation |
| `sp-services` | Pula aplikacji usługowych (BDC, App Mgmt, Subscription Settings) | brak *(chyba że własny host WCF)* | AES128/256; opcjonalnie Constrained Delegation do SQL/zewn. źródeł |
| `sp-search` | Usługa wyszukiwania `OSearch15` i `SPSearchHostController` na `SP13-SRCH` | brak | AES128/256; lokalne uprawnienia do katalogu indeksu i `SearchTemp` |
| `sp-crawl` | Domyślne konto dostępu do zawartości (*Default Content Access Account*) | brak | `AccountNotDelegated = True`; **Full Read** na aplikacji webowej (NIE admin farmy!) |
| `sql_engine$` *(lub `sql-engine`)* | Usługa silnika SQL Server (`MSSQLSERVER`) na `SQL01` | **`MSSQLSvc/SQL01:1433`**, **`MSSQLSvc/sql01.contoso.local:1433`** | Zalecane konto **gMSA** (lub zwykłe domenowe z AES128/256) |

### 4.3. Tworzenie kont i włączanie szyfrowania AES128/AES256 w GUI
Dla każdego z 6 kont SharePoint w `OU=SP2013,OU=SharePoint,OU=ServiceAccounts`:
1. Kliknij prawym na OU `SP2013` → **Nowy → Użytkownik**.
2. Wpisz nazwę (np. `sp-apppool`) i nazwę logowania (`sp-apppool@contoso.local`) → **Dalej**.
3. Ustaw silne hasło, **odznacz** *Użytkownik musi zmienić hasło przy następnym logowaniu* oraz **zaznacz**:
   - **Użytkownik nie może zmienić hasła** (*User cannot change password*)
   - **Hasło nigdy nie wygasa** (*Password never expires*)
4. Po utworzeniu konta otwórz jego **Właściwości** → zakładka **Konto (*Account*)** → w sekcji **Opcje konta** przewiń w dół i zaznacz:
   - **To konto obsługuje 128-bitowe szyfrowanie AES dla protokołu Kerberos**
   - **To konto obsługuje 256-bitowe szyfrowanie AES dla protokołu Kerberos**
   - *(Dla `sp-crawl` zaznacz również: **Konto jest poufne i nie może być delegowane**).*

### 4.4. Rejestracja SPN w GUI (*Attribute Editor*)
1. Otwórz **Właściwości** konta **`sp-apppool`** → zakładka **Edytor atrybutów (*Attribute Editor*)**.
2. Odszukaj atrybut **`servicePrincipalName`** → kliknij **Edytuj**.
3. Dodaj kolejno następujące wpisy (przycisk **Dodaj** dla każdego):
   - `HTTP/SP13-WFE`
   - `HTTP/sp13-wfe.contoso.local`
   - *(Opcjonalnie, jeśli używasz własnej nazwy DNS)* `HTTP/intranet` oraz `HTTP/intranet.contoso.local`
4. Kliknij **OK** → **Zastosuj**.
5. Analogicznie otwórz **Właściwości** konta usługi SQL Server (`sql-engine` lub gMSA `sql_engine$` w kontenerze `Managed Service Accounts` / `OU=SQL`) → **Edytor atrybutów** → **`servicePrincipalName`** i dodaj:
   - `MSSQLSvc/SQL01:1433`
   - `MSSQLSvc/sql01.contoso.local:1433`
   - *(Dla domyślnej instancji również bez numeru portu)* `MSSQLSvc/SQL01` oraz `MSSQLSvc/sql01.contoso.local`
6. **Zastosuj** i zamknij okno.

> [!TIP]
> Dla kont gMSA (`sql_engine$`) nie tworzy się obiektów w GUI `dsa.msc` — utwórz je jednym poleceniem przy użyciu dołączonego skryptu [Initialize-SPF2013KerberosAD.ps1](../scripts/extra/Initialize-SPF2013KerberosAD.ps1) z przełącznikiem `-UseSqlGmsa` (lub [New-SqlGmsaAccount.ps1](../scripts/extra/New-SqlGmsaAccount.ps1)).

### 4.5. Ograniczone delegowanie Kerberos w GUI (*Delegation*) — kiedy jest potrzebne?
- **Podstawowa farma SPF2013 + Search + SQL**: po dodaniu SPN na `sp-apppool` i koncie SQL uwierzytelnianie **Kerberos działa bezpośrednio bez delegowania** (użytkownik uwierzytelnia się po Kerberosie do `sp-apppool`, a SharePoint łączy się z SQL jako `sp-apppool`/`sp-farm`/`sp-search` po Kerberosie).
- **Scenariusze wieloskokowe (*double-hop*, np. BDC łączące się z zewnętrznym SQL w kontekście użytkownika)**:
  1. Dopiero po zapisaniu SPN w kroku 4.4 we **Właściwościach** konta `sp-apppool` (lub `sp-services`) pojawi się zakładka **Delegowanie (*Delegation*)**.
  2. Wybierz **Ufaj temu użytkownikowi w delegowaniu tylko do określonych usług (*Trust this user for delegation to specified services only*)** — **nigdy nie wybieraj nieograniczonego delegowania (*any service*) w produkcji!**
  3. Zaznacz **Używaj tylko protokołu Kerberos** (lub *Używaj dowolnego protokołu uwierzytelniania*, jeśli wymagany jest Protocol Transition / S4U2Self).
  4. Kliknij **Dodaj...** → **Użytkownicy lub komputery...** → wskaż konto usługi SQL (`sql_engine$` / `sql-engine`) → wybierz z listy wyłącznie usługę **`MSSQLSvc`** → **OK** → **Zastosuj**.

---

## 5. Konfiguracja SQL Server (GUI: Configuration Manager + SSMS)

### 5.1. SQL Server Configuration Manager (`SQLServerManager*.msc`)
1. Rozwiń **Konfiguracja sieci programu SQL Server (*SQL Server Network Configuration*) → Protokoły dla `MSSQLSERVER`**.
2. Sprawdź, że **TCP/IP** ma stan **Włączone (*Enabled*)**.
3. Kliknij dwukrotnie **TCP/IP** → zakładka **Adresy IP (*IP Addresses*)** → przewiń na sam dół do sekcji **IPAll**:
   - **Dynamiczne porty TCP (*TCP Dynamic Ports*)**: wyczyść (zostaw puste!).
   - **Port TCP (*TCP Port*)**: wpisz **`1433`**.
4. W gałęzi **Usługi programu SQL Server (*SQL Server Services*)** upewnij się, że usługa **SQL Server (`MSSQLSERVER`)** działa na koncie z zarejestrowanym SPN (`CONTOSO\sql_engine$` lub `CONTOSO\sql-engine`), a następnie kliknij prawym → **Uruchom ponownie (*Restart*)**.

### 5.2. SQL Server Management Studio (SSMS)
1. Połącz się z `SQL01.contoso.local`.
2. **Zabezpieczenia → Identyfikatory logowania (*Security → Logins*)** → kliknij prawym → **Nowy identyfikator logowania**:
   - Dodaj `CONTOSO\sp-install` (Windows Authentication) → zakładka **Role serwera (*Server Roles*)** → zaznacz **`dbcreator`** oraz **`securityadmin`**.
3. **Właściwości serwera** (prawy klik na węzeł główny instancji → *Właściwości*):
   - Zakładka **Zaawansowane (*Advanced*)** → **Maksymalny stopień równoległości (*Max Degree of Parallelism*)** = **`1`** (wymóg Microsoftu dla SharePoint!).
4. *(Opcjonalnie, dla SQL Server 2016–2025 z SPF2013)* **Bazy danych → Systemowe bazy danych → `model` → Właściwości → Opcje → Poziom zgodności (*Compatibility level*)** = **`SQL Server 2014 (120)`**.
5. W **Nowe zapytanie (*New Query*)** potwierdź aktywny Kerberos na połączeniu TCP (połącz się z innego serwera, np. WFE, po nazwie FQDN `SQL01.contoso.local`):
   ```sql
   SELECT auth_scheme, net_transport, client_net_address
   FROM sys.dm_exec_connections
   WHERE session_id = @@SPID;
   ```
   Oczekiwany wynik: **`auth_scheme = KERBEROS`**, **`net_transport = TCP`**.

---

## 6. Konfiguracja IIS Manager i Loopback na serwerze WFE (GUI)

### 6.1. IIS Manager (`inetmgr`) — `Negotiate` i `useAppPoolCredentials`
Na serwerze **WFE (`SP13-WFE`)** otwórz **Menedżer serwera → Narzędzia → Menedżer internetowych usług informacyjnych (IIS)** (`inetmgr`):

1. Rozwiń węzeł serwera → **Witryny (*Sites*)** → wybierz **`SharePoint - 80`** *(nie ruszaj Central Administration :8080!)*.
2. W widoku środkowym (sekcja IIS) otwórz dwukrotnie **Uwierzytelnianie (*Authentication*)**:
   - **Uwierzytelnianie anonimowe** → *Wyłączone*
   - **Uwierzytelnianie ASP.NET Impersonation** → *Włączone*
   - **Uwierzytelnianie systemu Windows (*Windows Authentication*)** → *Włączone*
3. Zaznacz **Uwierzytelnianie systemu Windows** → w prawym panelu **Akcje**:
   - Kliknij **Dostawcy... (*Providers...*)**:
     - Upewnij się, że **`Negotiate`** znajduje się **na samej górze listy** (nad `NTLM`). W razie potrzeby zaznacz `Negotiate` i użyj przycisku **Przenieś w górę (*Move Up*)** → **OK**.
   - Kliknij **Ustawienia zaawansowane... (*Advanced Settings...*)**:
     - *Rozszerzona ochrona (*Extended Protection*)*: **`Wyłącz` (`Off`)**
     - *Włącz uwierzytelnianie w trybie jądra (*Enable Kernel-mode authentication*)*: zaznaczone (`True`) → **OK**.
4. **KRYTYCZNY KROK — `useAppPoolCredentials = True`** *(bez niego IIS próbuje odszyfrować bilet Kerberos hasłem konta komputera zamiast `sp-apppool`, co powoduje pętlę 401!)*:
   - Ponownie kliknij węzeł witryny **`SharePoint - 80`**.
   - W sekcji **Zarządzanie (*Management*)** otwórz dwukrotnie **Edytor konfiguracji (*Configuration Editor*)**.
   - Na górze w polu **Sekcja (*Section*)** wybierz:
     `system.webServer/security/authentication/windowsAuthentication`
   - Odszukaj wiersz **`useAppPoolCredentials`** i zmień wartość z `False` na **`True`**.
   - W prawym panelu **Akcje** kliknij **Zastosuj (*Apply*)**.
5. Zrestartuj pulę aplikacji `SharePoint - 80` (**Pule aplikacji → `SharePoint - 80` → Recykling...**).

### 6.2. Zabezpieczenie przed Loopback Check (lokalne indeksowanie i testy na WFE)
Otwórz **Edytor rejestru** (`Win + R` → `regedit`):
1. Przejdź do klucza:
   `HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Lsa\MSV1_0`
2. *(Zalecane produkcyjnie)* Utwórz wartość typu **Wartość wielociągu (`REG_MULTI_SZ`)** o nazwie **`BackConnectionHostNames`** i wpisz po jednej nazwie w wierszu:
   ```text
   sp13-wfe
   sp13-wfe.contoso.local
   intranet.contoso.local
   ```
   *(W środowiskach laboratoryjnych alternatywą jest `DWORD` `DisableLoopbackCheck = 1` w kluczu `...\Control\Lsa` — nie zalecane na produkcji).*
3. Zrestartuj usługę **IIS Admin / World Wide Web Publishing** lub cały serwer WFE.

---

## 7. Konfiguracja Centralnej Administracji SPF2013 i dedykowanego Search (GUI)

Otwórz **Administrację centralną SharePoint** (`http://sp13-wfe:8080/`) jako konto instalacyjne/administrator farmy.

### 7.1. Włączenie Claims Kerberos na aplikacji webowej `SharePoint - 80`
1. Przejdź do **Zarządzanie aplikacjami (*Application Management*) → Zarządzaj aplikacjami sieci Web (*Manage web applications*)**.
2. Zaznacz wiersz **`SharePoint - 80`** (nie klikaj Centralnej Administracji!).
3. Na wstążce kliknij **Dostawcy uwierzytelniania (*Authentication Providers*)**.
4. Kliknij strefę **Domyślna (*Default*)**.
5. W sekcji **Typy uwierzytelniania opartego na oświadczeniach (*Claims Authentication Types*)**:
   - Zaznacz **Włącz uwierzytelnianie systemu Windows** oraz **Zintegrowane uwierzytelnianie systemu Windows**.
   - Z listy rozwijanej wybierz **`Negocjuj (Kerberos)` (*Negotiate (Kerberos)*)**.
6. Przewiń w dół i kliknij **Zapisz (*Save*)**.
7. *(Weryfikacja CA)* Powtórz podgląd dla **Administracji centralnej** i upewnij się, że pozostała na **`NTLM`**.

### 7.2. Alternatywne mapowania dostępu (AAM) dla FQDN
1. Przejdź do **Ustawienia systemu (*System Settings*) → Konfiguruj alternatywne mapowania dostępu (*Configure alternate access mappings*)**.
2. W prawym górnym rogu wybierz **Kolekcja mapowań dostępu alternatywnego** → **`SharePoint - 80`**.
3. Kliknij **Dodaj wewnętrzne adresy URL (*Add Internal URLs*)**:
   - **Protokół adresu URL, host i port**: `http://sp13-wfe.contoso.local` *(lub `https://...` przy TLS)*
   - **Strefa (*Zone*)**: **`Domyślna` (*Default*)** *(ważne: NIE wybieraj nierozszerzonej strefy Intranet — w Claims Kerberos kieruje to na pustą konfigurację IIS i zwraca 401!)*
4. Kliknij **Zapisz**.

### 7.3. Dedykowany serwer Search (`SP13-SRCH`) — role, uprawnienia i indeksowanie
1. **Izolacja roli WFE na serwerze Search**:
   - **Ustawienia systemu → Zarządzaj usługami na serwerze (*Manage services on server*)**.
   - W prawym górnym rogu przełącz serwer na **`SP13-SRCH`**.
   - Przy pozycji **Microsoft SharePoint Foundation Web Application** kliknij **Zatrzymaj (*Stop*)** — serwer Search nie będzie obsługiwał ruchu HTTP użytkowników.
   - Upewnij się, że na **`SP13-SRCH`** działają (stan **Uruchomiono / Started**):
     - **SharePoint Server Search** (`OSearch15`)
     - **Search Host Controller Service** (`SPSearchHostController`)
     - **Usługa zapytań wyszukiwania i ustawień witryny** (*Search Query and Site Settings Service*)
2. **Uprawnienie `Full Read` dla konta indeksowania (`CONTOSO\sp-crawl`)**:
   - **Zarządzanie aplikacjami → Zarządzaj aplikacjami sieci Web** → zaznacz **`SharePoint - 80`**.
   - Na wstążce kliknij **Zasady użytkownika (*User Policy*)** → **Dodaj użytkowników**.
   - Strefa: **(Wszystkie strefy)** → **Dalej**.
   - Użytkownicy: wpisz **`CONTOSO\sp-crawl`**, zaznacz **Pełny odczyt (*Full Read*)** → **Zakończ** → **OK**.
3. **Konfiguracja aplikacji Search Service Application**:
   - **Zarządzanie aplikacjami → Zarządzaj aplikacjami usług** → kliknij **Search Service Application** *(w SharePoint Foundation 2013 interfejs GUI konfiguracji topologii i komponentów dostępny jest przez zarządzanie usługą wyszukiwania; po utworzeniu topologii 6/6 komponentów na `SP13-SRCH` zweryfikuj, że wszystkie 6 mają zielony znacznik **Active** i host `SP13-SRCH`)*.
   - W lewym menu aplikacji Search kliknij **Administracja wyszukiwaniem (*Search Administration*)**:
     - Sprawdź **Domyślne konto dostępu do zawartości (*Default content access account*)** = `CONTOSO\sp-crawl`.
   - Kliknij **Źródła zawartości (*Content Sources*)** → **Lokalne witryny programu SharePoint (*Local SharePoint sites*)**:
     - Upewnij się, że w polu **Adresy początkowe (*Start Addresses*)** znajduje się adres aplikacji webowej (`http://sp13-wfe/` lub `http://sp13-wfe.contoso.local/`).
     - Z menu rozwijanego przy źródle wybierz **Rozpocznij pełne przeszukiwanie (*Start Full Crawl*)** i zweryfikuj po zakończeniu stan **Bezczynny (*Idle*)** oraz **0 błędów** w **Dziennik przeszukiwania (*Crawl Log*)**.

---

## 8. Konfiguracja klienta Windows (Edge / Chrome / GPO — GUI)

Aby przeglądarki na komputerach użytkowników wysyłały bilet Kerberos (SSO bez okna logowania):

### 8.1. Strefa Lokalny Intranet (GUI `inetcpl.cpl`)
1. Otwórz **Opcje internetowe** (`Win + R` → `inetcpl.cpl`) → zakładka **Zabezpieczenia (*Security*)**.
2. Wybierz **Lokalny intranet (*Local intranet*)** → kliknij **Witryny (*Sites*)** → **Zaawansowane (*Advanced*)**.
3. Dodaj adresy:
   - `http://*.contoso.local` *(lub `https://*.contoso.local`)*
   - `http://sp13-wfe`
4. Kliknij **Zamknij** → **OK**, a następnie **Poziom niestandardowy... (*Custom level...*)** → przewiń na sam dół do **Uwierzytelnianie użytkownika → Logowanie** → wybierz **Automatyczne logowanie tylko w strefie Intranet** → **OK**.

### 8.2. Polityka GPO dla Microsoft Edge i Google Chrome (`gpmc.msc` / `gpedit.msc`)
W **Konsoli zarządzania zasadami grupy (`gpmc.msc`)** (po zaimportowaniu szablonów ADMX dla Microsoft Edge):
- Ścieżka: `Konfiguracja komputera → Zasady → Szablony administracyjne → Microsoft Edge → Uwierzytelnianie HTTP`:
  - **Lista dozwolonych serwerów uwierzytelniania (`AuthServerAllowlist`)**: `*.contoso.local,sp13-wfe`
  - **Lista dozwolonych serwerów delegowania Negocjuj (`AuthNegotiateDelegateAllowlist`)**: `*.contoso.local,sp13-wfe`

---

## 9. Weryfikacja działania Kerberos i tabela rozwiązywania problemów

### 9.1. Szybka checklista weryfikacyjna
1. **Brak duplikatów SPN** (wiersz poleceń na DC lub WFE):
   ```cmd
   setspn -X
   ```
   Oczekiwany wynik: `found 0 group of duplicate SPNs`.
2. **Bilet Kerberos na stacji klienta Windows** (po otwarciu `http://sp13-wfe.contoso.local/` w Edge):
   ```cmd
   klist
   ```
   W liście biletów musi pojawić się wpis:
   `Server: HTTP/sp13-wfe.contoso.local @ CONTOSO.LOCAL` z szyfrowaniem `AES-256-CTS-HMAC-SHA1-96`.
3. **Podgląd zdarzeń (`eventvwr.msc`) na serwerze WFE**:
   - **Dzienniki systemu Windows → Zabezpieczenia (*Security*)** → zdarzenie **Event ID `4624`** (Logon Type `3`, Pakiet uwierzytelniania: **`Kerberos`**, konto użytkownika np. `jan.kowalski`).
   - **Dzienniki systemu Windows → System** → **0** zdarzeń **`LsaSrv` Event ID `6167`** (brak kolizji Machine SID).
4. **Dedykowany Search + wyszukiwanie z klienta**:
   - Wgraj dokument testowy do biblioteki *Dokumenty* jako zwykły użytkownik z rolą *Edycja*, uruchom Full Crawl na `SP13-SRCH`, a następnie wyszukaj frazę z poziomu klienta w Edge (`/_layouts/15/osssearchresults.aspx?k=...`) — wynik musi wrócić bez monitu hasła po Kerberosie.

### 9.2. Najczęstsze problemy i ich przyczyny

| Objaw | Najczęstsza przyczyna | Rozwiązanie w GUI |
|---|---|---|
| Trzykrotny monit o hasło i błąd **HTTP 401** | Brak `useAppPoolCredentials = True` w IIS albo duplikat SPN | IIS `inetmgr` → *Configuration Editor* → `windowsAuthentication/useAppPoolCredentials = True`; usuń duplikat SPN (`setspn -X`) |
| Logowanie działa, ale w `klist` brak `HTTP/...` (fallback do NTLM) | Zły wpis DNS (`CNAME` zamiast `A`), brak SPN FQDN, lub adres spoza strefy Intranet | Zmień `CNAME` na `A`, dopisz `HTTP/<fqdn>` na `sp-apppool`, dodaj `*.domena` do Intranet / `AuthServerAllowlist` |
| Działa na `http://sp13-wfe`, ale zwraca **401** na `http://sp13-wfe.contoso.local` | Brak wpisu AAM FQDN w strefie **Default** (albo wpis w nierozszerzonej strefie Intranet) | Centralna Administracja → AAM → *Dodaj wewnętrzny URL* w strefie **Domyślna** |
| Centralna Administracja `:8080` nie otwiera się po włączeniu Kerberos | Ktoś dodał `HTTP/<WFE>` na `sp-farm` lub przełączył CA na Kerberos | Usuń SPN z `sp-farm`, zostaw CA na **NTLM**, a `HTTP/<WFE>` wyłącznie na `sp-apppool` |
| Search Crawl zwraca błędy dostępu lub 401 na WFE | Brak `Full Read` dla `sp-crawl`, aktywny Loopback Check, albo blokada `16500-16519` / `32843` | Dodaj `sp-crawl` w *User Policy* (`Full Read`), dodaj `BackConnectionHostNames`, otwórz porty w `wf.msc` |
| `LsaSrv` Event ID `6167` na Windows Server 2025 | Sklonowana VM Search bez `sysprep /generalize` (duplikat Machine SID) | Przeprowadź `sysprep /generalize` przed dołączeniem do domeny i farmy |
