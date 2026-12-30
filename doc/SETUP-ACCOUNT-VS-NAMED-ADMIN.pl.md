# Dlaczego SharePoint wymaga dedykowanego konta instalacyjnego (`sp-install`) zamiast konta imiennego

*Wersja językowa: **Polski** | [English](SETUP-ACCOUNT-VS-NAMED-ADMIN.en.md) | [Instrukcja GUI Kerberos](KERBEROS-SPF2013-SEARCH-GUI.pl.md) | [Powrót do README](README.md)*

> [!IMPORTANT]
> Dokument wyjaśnia, dlaczego we wszystkich lokalnych edycjach **Microsoft SharePoint (`2010` – `Subscription Edition`, w tym Foundation `2010`/`2013`)** instalację, konfigurację farmy (`PSConfig`), aktualizacje zbiorcze (CU) oraz dokładanie kolejnych serwerów należy wykonywać za pomocą **jednego, dedykowanego konta technicznego (`sp-install`, ang. *Setup User Account*)**, a nie za pomocą imiennego konta administratora (np. `a-jan.kowalski@contoso.local`) należącego do grupy domenowej `SP-Admins`.
>
> Konta imienne pozostają właściwym narzędziem do **codziennej administracji** w Centralnej Administracji i PowerShellu — dzięki czemu zachowujemy pełną rozliczalność w dziennikach zdarzeń.

---

## 1. Szybka odpowiedź: typowy scenariusz i pułapka

Załóżmy następujący układ w Active Directory:
- istnieje grupa domenowa **`CONTOSO\SP-Admins`**, do której należą dwa imienne konta uprzywilejowane: **`a-jan.kowalski`** oraz **`a-anna.nowak`**,
- grupa `CONTOSO\SP-Admins` została dodana do lokalnej grupy **`Administrators`** na serwerze SharePoint (a nawet otrzymała role **`dbcreator`** i **`securityadmin`** na SQL Serverze).

| Operacja | Konto wykonujące | Czy zadziała z samej grupy `SP-Admins`? | Wyjaśnienie |
|---|---|---|---|
| Instalacja wymagań wstępnych i binariów (`setup.exe`) | `a-jan.kowalski` | **Tak** | Wystarczy członkostwo w lokalnej grupie `Administrators` (z podniesieniem UAC). |
| Pierwsza konfiguracja farmy (`PSConfig` / `New-SPConfigurationDatabase`) | `a-jan.kowalski` | **Tak** *(z rolami SQL)* | Wymaga dodatkowo `dbcreator` + `securityadmin` na SQL Serverze; **utrwala jednak `a-jan.kowalski` jako właściciela baz i uprawnień instalacyjnych**. |
| Późniejsza rekonfiguracja farmy lub upgrade po CU (`PSConfig`) | `a-anna.nowak` | **Nie automatycznie** | Brak `db_owner` na istniejących bazach SharePointa oraz brak `SharePoint_Shell_Access` i `WSS_ADMIN_WPG`. |
| Codzienna administracja w Centralnej Administracji | `a-anna.nowak` | **Tak** | Grupa `CONTOSO\SP-Admins` może być bezpośrednio dodana do `Farm Administrators`. |
| Praca w SharePoint Management Shell (PowerShell) | `a-anna.nowak` | **Nie automatycznie** | Polecenie `Add-SPShellAdmin` **nie obsługuje grup AD** — każdą osobę trzeba dodać oddzielnie. |

---

## 2. Pięć powodów, dlaczego nie instaluje się SharePointa z konta imiennego

### 2.1. Własność baz danych w SQL Server (`dbcreator` ≠ `db_owner` dla cudzych baz)
Rola serwera **`dbcreator`** daje prawo tworzenia nowych baz danych, ale w SQL Serverze właścicielem (`owner` / `dbo`) nowo utworzonej bazy zostaje **konkretny użytkownik, który ją utworzył** (`CONTOSO\a-jan.kowalski`), a **nie** grupa `CONTOSO\SP-Admins`, przez którą odziedziczył rolę.

Gdy `a-anna.nowak` spróbuje później uruchomić `PSConfig` (np. po instalacji poprawki CU lub przy rekonfiguracji farmy), kreator musi modyfikować schemat oraz rekordy w `SharePoint_Config`, `SharePoint_AdminContent_*`, bazach usługowych i bazach zawartości. Bez jawnej roli **`db_owner`** na tych konkretnych bazach operacja zakończy się błędem odmowy dostępu.

### 2.2. `Add-SPShellAdmin` nie obsługuje grup Active Directory
Do uruchamiania poleceń administracyjnych w PowerShellu SharePointa (oraz części zadań `PSConfig`/upgrade'u) konto wymaga:
- roli bazodanowej **`SharePoint_Shell_Access`** na `SharePoint_Config` (oraz na docelowych bazach zawartości),
- członkostwa w lokalnej grupie **`WSS_ADMIN_WPG`** na serwerach farmy.

Wbudowane polecenie `Add-SPShellAdmin` **nie przyjmuje grup zabezpieczeń Active Directory** — próba przekazania `CONTOSO\SP-Admins` kończy się błędem. Uprawnienie trzeba nadawać **indywidualnie każdemu administratorowi** (oraz pamiętać o każdej nowo utworzonej bazie zawartości).

### 2.3. Uprawnienia zapisywane dla konkretnego konta uruchamiającego `PSConfig`
Podczas tworzenia farmy SharePoint automatycznie dopisuje konto uruchamiające kreator (oraz konto farmy `sp-farm`) do wymaganych uprawnień systemowych i lokalnej grupy `WSS_ADMIN_WPG`, a także nadaje mu `SharePoint_Shell_Access`. Pozostali członkowie `CONTOSO\SP-Admins` **nie otrzymują** tych uprawnień automatycznie.

*(W Centralnej Administracji na nowo utworzonej farmie działa początkowo pośrednio lokalna grupa `BUILTIN\Administrators` dodana do `Farm Administrators`, jednak w utwardzanych środowiskach jest ona usuwana na rzecz jawnie wskazanej grupy `CONTOSO\SP-Admins`.)*

### 2.4. Rotacja pracowników (*offboarding*) i osierocone konta
Jeżeli `a-jan.kowalski` zmieni dział lub odejdzie z organizacji, a dział bezpieczeństwa zablokuje lub usunie jego konto w AD:
- jego login/SID pozostaje zapisany jako właściciel (`sys.databases.owner_sid`) kluczowych baz SharePointa w SQL Serverze,
- konto często figuruje jeszcze jako pierwotny administrator zbioru witryn (*Site Collection Administrator*), we wpisach `SPShellAdmin`, w lokalnych ACL oraz w logach instalatora,
- przy nagłej konieczności wgrania łatki bezpieczeństwa, rekonfiguracji lub dołączenia kolejnego serwera zespół musi najpierw ręcznie odtworzyć pełny zestaw uprawnień na innym koncie i zmienić własność baz.

### 2.5. Zasada najmniejszych uprawnień i separacja farm
Połączenie ról SQL `securityadmin` + `dbcreator` oraz `db_owner` na wszystkich bazach farmy stanowi bardzo szeroki zestaw uprawnień (rola `securityadmin` w SQL Serverze jest wrażliwa pod kątem eskalacji uprawnień).
- Utrzymywanie tych ról **na jednym, ściśle nadzorowanym koncie `sp-install`** minimalizuje powierzchnię ataku w porównaniu z nadawaniem ich każdemu kontu imiennemu w zespole.
- W środowiskach z wieloma niezależnymi farmami (np. **PROD** i **TEST** lub **SP 2013** i **SP 2019**) każda odrębna farma powinna mieć **własne** konto instalacyjne (np. `sp-prod-install` i `sp-test-install`), aby nie mieszać uprawnień ani właścicieli baz między środowiskami.

---

## 3. Rozliczalność i audyt: jak pogodzić `sp-install` z zakazem kont współdzielonych

Najczęstsza obawa zespołów bezpieczeństwa brzmi: *„polityka zakazuje współdzielonych kont — musimy widzieć w logach, kto wykonał zmianę”*. Rozwiązaniem **nie** jest instalowanie SharePointa z konta imiennego, lecz **rozdzielenie ról** na trzy warstwy:

```mermaid
flowchart LR
    ADMIN["Konta imienne adminów\na-jan.kowalski, a-anna.nowak\n(grupa SP-Admins)"]
    PAM["Sejf haseł / PAM\n(okno serwisowe, Change Request)"]
    INSTALL["Konto instalacyjne\nsp-install (Setup User Account)\n1 na odrębną farmę"]
    FARM["Konto farmy\nsp-farm\n(SPTimerV4 / OWSTIMER + CA)"]
    SP["Farma SharePoint\nsetup.exe / LP / CU / PSConfig"]
    CA["Centralna Administracja\ni PowerShell (codzienna praca)"]

    ADMIN -->|"Pobranie dostępu / JIT"| PAM
    PAM -->|"Logowanie na czas zmian"| INSTALL
    INSTALL -->|"Instalacja, CU, PSConfig,\ndołączanie serwerów"| SP
    ADMIN -->|"Farm Administrators +\nAdd-SPShellAdmin per osoba"| CA
    FARM -->|"Usługi w tle i pula CA\n(bez logowania interaktywnego)"| SP
```

Aby konto `sp-install` spełniało wymogi audytu (np. ISO 27001, NIS2, SOC 2):
1. **Przechowuj hasło w systemie PAM** (lub w audytowanym sejfie haseł) z rejestrowanym pobraniem (*check-out*), powiązaniem z numerem zgłoszenia (*Change Request*) i rotacją hasła po zakończeniu okna serwisowego.
2. **Stosuj `sp-install` wyłącznie podczas prac wdrożeniowych i serwisowych** — poza oknem można dodatkowo tymczasowo wyłączyć konto lub odebrać mu na SQL role `dbcreator` i `securityadmin`.
3. **Ogranicz zakres logowania** (atrybut *Log On To* w AD lub zasady GPO) wyłącznie do serwerów SharePoint danej farmy — zablokuj logowanie na stacjach użytkowników i kontrolerach domeny.
4. **Nie używaj `sp-install` do codziennego administrowania** — zmiany w Centralnej Administracji i PowerShellu wykonuj z kont imiennych (`a-jan.kowalski`, `a-anna.nowak`), dzięki czemu w dziennikach zawsze widać konkretną osobę.
5. **Nie myl `sp-install` z kontem `sp-farm` i nie rejestruj go jako *Managed Account*** — na `sp-install` nie działa żadna usługa w tle (nie potrzebuje też SPN Kerberos).

> [!NOTE]
> **Dlaczego `sp-install` nie może być kontem gMSA?**
> Konta *Group Managed Service Accounts* (gMSA) świetnie sprawdzają się dla silnika SQL Server (od wersji SQL 2014+), lecz **nie obsługują logowania interaktywnego**, wymaganego do uruchomienia instalatora SharePoint, `PSConfig` i konfiguracji sesji. Ponadto SharePoint `2010`–`2013` w ogóle nie obsługuje gMSA dla własnych kont usługowych. Dlatego `sp-install` musi być zwykłym kontem użytkownika AD.

---

## 4. Macierz uprawnień i zalecana konfiguracja

| Atrybut / Uprawnienie | `sp-install` *(Setup)* | `sp-farm` *(Farm)* | `SP-Admins` *(grupa AD)* | `a-jan.kowalski` *(imienne)* |
|---|---|---|---|---|
| **Główne zadanie** | `setup.exe`, LP, CU, `PSConfig`, dołączanie serwerów | `SPTimerV4` (`OWSTIMER`) + pula Centralnej Administracji | Zarządzanie członkostwem w grupie adminów | Codzienna praca w CA i PowerShellu |
| **Logowanie interaktywne (RDP)** | Tylko w oknie serwisowym | **Nie** | Pośrednio (przez konta imienne) | Tak |
| **Lokalni `Administrators` (SP)** | **Tak** | **Nie** *(poza chwilowym wyjątkiem w starszym UPS)* | Tak *(dla wygody adminów)* | Przez `SP-Admins` |
| **Lokalna grupa `WSS_ADMIN_WPG`** | Tak *(nadawane przez SP)* | Tak *(nadawane przez SP)* | Nie | Nadawane przez `Add-SPShellAdmin` |
| **`Farm Administrators` (CA)** | Tak | Tak | **Tak** *(dodać ręcznie w CA)* | Przez `SP-Admins` |
| **`SharePoint_Shell_Access`** | Tak | Tak | **Nieobsługiwane** | **Tak — per osoba** |
| **Role na SQL Serverze** | `dbcreator` + `securityadmin` (+ `db_owner` na tworzonych bazach) | `db_owner` na bazach farmy *(nadawane przez SP; bez `sysadmin`)* | Nie wymagane do codziennej pracy | Nie wymagane do codziennej pracy |
| **SPN Kerberos** | Brak | Brak *(CA pozostaje na NTLM)* | Brak | Brak |
| **Hasło zarządzane przez** | Zespół / PAM *(nie wygasa, user nie zmienia)* | SharePoint *Managed Account* | Brak *(grupa)* | Polityka haseł AD |

### 4.1. Przyznanie codziennego dostępu administratorom imiennym
1. **Centralna Administracja:** *Zabezpieczenia* (*Security*) → *Zarządzaj grupą administratorów farmy* (*Manage the farm administrators group*) → *Nowy* → dodaj **`CONTOSO\SP-Admins`**. *(Po weryfikacji dostępu możesz usunąć `BUILTIN\Administrators`, jeśli wymaga tego polityka bezpieczeństwa.)*
2. **SharePoint Management Shell (PowerShell):** uruchom konsolę jako `CONTOSO\sp-install` i dodaj każdego administratora **osobno**:
   ```powershell
   Add-SPShellAdmin -UserName "CONTOSO\a-jan.kowalski"

   # Aby użytkownik mógł administrować również istniejącymi bazami zawartości:
   Get-SPContentDatabase | ForEach-Object {
       Add-SPShellAdmin -UserName "CONTOSO\a-jan.kowalski" -Database $_
   }
   ```

### 4.2. Co byłoby potrzebne, aby uruchomić `PSConfig` drugim kontem imiennym (wariant niezalecany)
Jeśli z przyczyn awaryjnych trzeba uruchomić `PSConfig` lub instalację CU z innego konta imiennego niż to, które postawiło farmę, konto to musi spełniać **wszystkie** poniższe warunki jednocześnie:
1. Członkostwo w lokalnej grupie `Administrators` na serwerze SharePoint.
2. Członkostwo w lokalnej grupie `WSS_ADMIN_WPG` na serwerze SharePoint.
3. Członkostwo w `Farm Administrators` w Centralnej Administracji.
4. Indywidualnie nadane `Add-SPShellAdmin` (na bazie konfiguracyjnej i docelowych bazach zawartości).
5. W SQL Serverze: role serwera **`dbcreator`** i **`securityadmin`** oraz rola **`db_owner`** na `SharePoint_Config`, `SharePoint_AdminContent_*` i **wszystkich** aktualizowanych bazach usługowych i zawartości.

### 4.3. Jeśli farma została już zainstalowana z konta imiennego
Możesz sprawdzić obecnych właścicieli baz SharePointa w SQL Server Management Studio (SSMS):

```sql
SELECT d.name AS DatabaseName, SUSER_SNAME(d.owner_sid) AS OwnerLogin
FROM sys.databases AS d
WHERE d.name LIKE 'SharePoint%' OR d.name LIKE 'WSS_%'
ORDER BY d.name;
```

Aby bezpiecznie przejść na dedykowane `CONTOSO\sp-install` (przed ewentualnym usunięciem starego konta imiennego), w oknie serwisowym **po wykonaniu pełnej kopii zapasowej baz**:
1. Utwórz `CONTOSO\sp-install` i dodaj je do lokalnych `Administrators` na wszystkich serwerach farmy.
2. Jako dotychczasowe konto instalacyjne uruchom `Add-SPShellAdmin -UserName "CONTOSO\sp-install"` (dla `SharePoint_Config` i baz zawartości).
3. Na SQL Serverze utwórz login `CONTOSO\sp-install`, nadaj mu role `dbcreator` i `securityadmin` oraz `db_owner` na bazach SharePointa.
4. Przenieś własność baz należących do odchodzącego konta imiennego na `CONTOSO\sp-install` (przykład dla bazy konfiguracyjnej):
   ```sql
   ALTER AUTHORIZATION ON DATABASE::[SharePoint_Config] TO [CONTOSO\sp-install];
   ```
5. Zweryfikuj, czy stare konto nie jest jedynym administratorem zbiorów witryn (*Site Collection Administrator*), a dopiero potem je zablokuj/usuń.

---

## 5. Powiązane materiały i narzędzia w `sp-installer`

- [KERBEROS-SPF2013-SEARCH-GUI.pl.md](KERBEROS-SPF2013-SEARCH-GUI.pl.md) — pełny przewodnik konfiguracji 6 kont usługowych (`sp-install`, `sp-farm`, `sp-apppool`, `sp-services`, `sp-search`, `sp-crawl`), SQL gMSA, DNS, zapory Windows i Kerberos w GUI.
- [Initialize-SPF2013KerberosAD.ps1](../scripts/extra/Initialize-SPF2013KerberosAD.ps1) — skrypt automatycznie tworzący OU i dedykowane konta usługowe SharePoint w Active Directory (w tym `sp-install`).
- [Show-SPConfigWizard.ps1](../scripts/Show-SPConfigWizard.ps1) oraz [SPInstaller.Accounts.ps1](../scripts/modules/SPInstaller.Accounts.ps1) — zintegrowany Kreator Konfiguracji Produktów SharePoint oraz silnik provisioningu kont AD, SQL gMSA i SPN wbudowany w `sp-installer`.
