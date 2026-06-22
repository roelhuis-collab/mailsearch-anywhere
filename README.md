# Mail Search

Een lokale zoekmachine voor je e-mail — voor **elke** mailbox. Werkt met:

- **Microsoft 365 / Outlook 365** (werk, school)
- **Outlook.com / Hotmail / Live.com** (persoonlijk Microsoft-account)
- **Gmail** / Google Workspace
- **iCloud Mail**
- **Fastmail**, **Yahoo**, of elke andere **IMAP**-server
- **Lokaal geïnstalleerde Outlook** op Windows — **PST**, **OST**,
  klassieke Exchange en M365 cached. Werkt op alles wat Outlook geladen
  heeft, ook offline.
- **Bestanden op je computer** — PDF, Word, Excel, plain text, HTML,
  RTF. Indexeert een folder naar keuze en doorzoekt de inhoud van de
  documenten met dezelfde Gmail-stijl operators.

Je mail blijft op je eigen computer — er wordt alleen verbinding gemaakt
met je eigen mail-provider (of helemaal niet, bij lokale Outlook of
bestanden).

---

## Snelstart

### Mac

1. Pak de zip uit (bv. naar `Documenten`).
2. **Dubbelklik op `start.command`**.
3. Eerste keer: kies je mail-soort uit het menu in het terminal-venster
   en log in. Daarna start de zoekmachine in je browser.

> **Eerste keer een waarschuwing?** macOS zegt soms _"kan niet worden
> geopend omdat de ontwikkelaar niet kan worden gecontroleerd"_. Klik
> **rechts** op `start.command` → **Open** → **Open** in het dialoog.
>
> **Geen Python?** Installeer Python 3.9+ via <https://python.org>.

### Windows

1. Pak de zip uit (bv. naar `Documenten`).
2. **Dubbelklik op `start.bat`**.
3. Eerste keer: kies je mail-soort uit het menu in het cmd-venster en
   log in. Daarna start de zoekmachine in je browser.

> **Geen Python?** Installeer via <https://python.org/downloads>. **Vink
> "Add Python to PATH" aan tijdens de installatie.**
>
> **SmartScreen-waarschuwing?** Klik op "Meer info" → "Toch uitvoeren".

---

## Eerste keer: kies je mail-soort

De wizard stelt twee vragen.

**Stap 1 — Welk mail-systeem?**

```
  1) Microsoft 365 / Outlook.com / Hotmail / Live  (werk, school, persoonlijk)
  2) Gmail / Google Workspace
  3) iCloud Mail
  4) Fastmail
  5) Yahoo Mail
  6) Andere (IMAP)
  7) Lokaal geïnstalleerde Outlook
       → Mac: Outlook Classic-cache (offline, geen login)
       → Windows: COM (PST/OST/Exchange/M365 cached)
  9) Geen mail — alleen bestanden
```

**Stap 2 — Lokale bestanden óók indexeren?** (default: ja)

Daarna kies je een folder (default `~/Documents`).

Het resultaat: mail én lokale bestanden in dezelfde zoekmachine, met
dezelfde Gmail-stijl operators.

- **Optie 1 (Microsoft)** — geen wachtwoord nodig. Je krijgt een
  device-code en een URL; daar log je veilig in met je Microsoft-account
  en geeft toestemming om je mail te lezen.
- **Optie 2-5 (Gmail, iCloud, Fastmail, Yahoo)** — Vraagt om een
  **app-wachtwoord** (niet je normale wachtwoord). Het wordt veilig
  opgeslagen in de keychain van je computer, niet in deze map. Zie
  instructies hieronder.
- **Optie 6 (Andere IMAP)** — Vraagt om server-naam, poort,
  e-mailadres en wachtwoord.
- **Optie 7 (Lokaal geïnstalleerde Outlook)** — geen wachtwoord nodig.
  Werkt offline.
  - **Mac**: leest de Outlook Classic-cache rechtstreeks uit
    `~/Library/Group Containers/UBF8T346G9.Office/Outlook/.../Message
    Sources/`. Multi-process parser; ~50k mails in 2-3 minuten. Klik
    "Open in mail-app" → de mail opent in Outlook for Mac.
  - **Windows**: praat met de Outlook-app via COM. Leest alles wat
    Outlook geladen heeft: PST-bestanden, OST-cache, klassieke
    Exchange-mailboxen en M365 cached mode. Zorg dat eventuele
    PST-bestanden al toegevoegd zijn in Outlook (Bestand →
    Account-instellingen → Gegevensbestanden).
- **Optie 9 (Geen mail)** — alleen lokale bestanden, geen mailbox.

**Lokale bestanden (standaard aan, ongeacht je mail-keuze)** — vraagt
om een folder. Standaard `~/Documents`. Indexeert recursief de inhoud
van:

| Type | Extensies |
|---|---|
| PDF | `.pdf` |
| Word (modern + 97-2003) | `.docx`, `.doc` *(Mac: via systeem-tool `textutil`)* |
| Excel (modern + 97-2003) | `.xlsx`, `.xlsm`, `.xls` |
| PowerPoint | `.pptx`, `.pptm` |
| Plain text | `.txt`, `.md`, `.csv`, `.tsv`, `.log`, `.rst`, `.json`, `.yaml`, `.yml`, `.ini`, `.toml` |
| Web/Rich text | `.html`, `.htm`, `.xhtml`, `.rtf` |

Verborgen folders en cache-mappen (`.git`, `node_modules`, `.venv`,
etc.) worden overgeslagen. "Open bestand" opent het document met de
standaard-app van je systeem. Search-velden voor files: `subject:naam`,
`from:pdf` (extensie), `body:tekst`, `after:` / `before:`
(gewijzigd-datum).

> `.doc` werkt alleen op macOS (via de built-in `textutil`-tool).
> Windows/Linux slaan `.doc` over; converteer eerst naar `.docx` als
> je ze toch wilt indexeren.

---

## Opnieuw instellen

Dubbelklik **`setup.command`** (Mac) of **`setup.bat`** (Windows) om de
wizard nogmaals te draaien. Bestaande indexering blijft behouden;
alleen de configuratie wordt overschreven. Wachtwoorden in de
keychain blijven ook staan.

## Mac: Desktop-shortcut (optioneel)

Eén-klik openen vanaf je Desktop / Dock:

```
extras/install-mac-desktop-app.command
```

Dubbelklik dat ene bestand. Het zet een **`MailSearch.app`** op je
Desktop met deze slimme logica:

- server draait al → opent direct je browser-tab
- server draait niet → opent `start.command` in Terminal (auto-sync + start)

### App-wachtwoord maken

| Provider | Waar |
|---|---|
| Gmail | <https://myaccount.google.com/apppasswords> (vereist 2FA) |
| iCloud | <https://appleid.apple.com> → Inloggen en beveiliging → App-Specific Passwords |
| Fastmail | <https://app.fastmail.com/settings/security/app-passwords> |
| Yahoo | <https://login.yahoo.com/account/security> |

Je hoeft dit maar één keer te doen.

---

## Zoeken

Open <http://127.0.0.1:8765> (de browser opent meestal vanzelf na de
sync).

Typ gewoon trefwoorden, of combineer:

| Operator | Voorbeeld | Wat het doet |
|---|---|---|
| `from:` | `from:jan@bedrijf.nl` | match afzender |
| `to:` / `cc:` | `to:hr@bedrijf.nl` | match To of Cc |
| `subject:` | `subject:factuur` | match onderwerp |
| `body:` | `body:contract` | match bericht-tekst |
| `attachment:` | `attachment:pdf` | match bijlage-naam |
| `has:attachment` | | alleen met bijlage |
| `has:no-attachment` | | alleen zonder bijlage |
| `is:sent` | | alleen verzonden mail |
| `is:received` | | alleen ontvangen mail |
| `after:` | `after:2024-01-01` | op/na datum |
| `before:` | `before:2025-06-01` | strikt voor datum |
| `year:` | `year:2024` | binnen het jaar |
| `month:` | `month:2024-03` | binnen de maand |
| `"…"` | `"final report"` | exacte zin |
| `-…` | `-concept` | uitsluiten |
| `OR` | `foo OR bar` | of/of |

Vrij combineren:
```
from:client subject:offer after:2024-01-01 -draft is:received
```

Toetsenbord: `↑` `↓` om te bladeren, `Enter` om te openen, `/` om terug
naar het zoekvak. Klik **"Open in mail-app"** om de mail in je standaard
mail-app te openen (Outlook of webmail).

---

## Updaten / opnieuw beginnen

- **Bijwerken:** dubbelklik `start.command` / `start.bat` opnieuw — als
  de zoekmachine al draait wordt de browser direct geopend; anders wordt
  eerst een incrementele sync gedaan en daarna de server gestart.
- **Stoppen:** dubbelklik `stop.command` (Mac) of `stop.bat` (Windows).
  De server draait in de **achtergrond**, dus je hoeft niet te wachten
  op een terminal-venster.

> Het terminal-/cmd-venster dat je tijdens `start` ziet, mag je sluiten
> zodra de browser is geopend. De server is dan al detached gestart en
> blijft bereikbaar op http://127.0.0.1:8765 totdat je `stop` doet of
> herstart.
- **Uitloggen (Microsoft 365):**
  ```bash
  # Mac
  .venv/bin/python auth.py signout
  # Windows
  .venv\Scripts\python auth.py signout
  ```
- **Wachtwoord wijzigen (IMAP):** verwijder `config.json` en draai het
  scriptje opnieuw — dat triggert de setup-wizard.
- **Helemaal opnieuw beginnen:**
  ```bash
  # Mac
  .venv/bin/python sync.py --reset
  # Windows
  .venv\Scripts\python sync.py --reset
  ```

---

## Waar staat je data?

De zoek-index, config en eventuele login-tokens staan **niet** in deze
app-folder maar in de OS-standaard data-locatie:

| OS | Pad |
|---|---|
| Mac | `~/Library/Application Support/MailSearch/` |
| Windows | `%LOCALAPPDATA%\MailSearch\` |
| Linux | `~/.local/share/mailsearch/` |

Zo blijft de app-folder klein (alleen code + venv) en kun je het
zip-bestand opnieuw uitpakken zonder je index kwijt te raken. Bestaande
installaties worden bij de eerste start automatisch verplaatst (één
regel "verplaatst …" in het terminal-venster).

## Privacy & techniek

- Je mail wordt **alleen lokaal** opgeslagen in `mailsearch.db` op de
  locatie hierboven. Niets gaat naar derden — verbinding alleen met je
  eigen mail-provider (Microsoft Graph of de IMAP-server) of helemaal
  geen netwerk (lokale Outlook-cache / files).
- Voor Microsoft-accounts wordt Microsoft's eigen publieke "Microsoft
  Graph PowerShell" client-ID gebruikt
  (`14d82eec-204b-4c2f-b7e8-296a70dab67e`) — geen Azure-app-registratie
  nodig.
- IMAP-wachtwoorden gaan in de keychain van het besturingssysteem
  (macOS Keychain / Windows Credential Manager). Nooit als platte tekst
  op schijf.
- Voor IMAP-providers is een **app-wachtwoord** vereist, geen normaal
  wachtwoord. Dit beperkt de toegang tot alleen deze app.

## Bestanden in deze map

| Bestand | Wat |
|---|---|
| `start.command` / `start.bat` | Dubbelklik om alles te starten |
| `setup.py` | Eénmalige wizard die config.json schrijft |
| `sync.py` | Dispatcher: roept de juiste backend aan |
| `server.py` | Web-UI + zoek-backend |
| `auth.py` | Microsoft device-code login |
| `backends/graph.py` | Microsoft Graph backend |
| `backends/imap.py` | IMAP backend |
| `backends/common.py` | Gedeeld schema + utils |
| `requirements.txt` | Python-pakketten (`msal`, `requests`, `keyring`) |
| `config.json` | Jouw keuze + IMAP-instellingen (na setup) |
| `mailsearch.db` | Lokale zoekindex (na eerste sync) |
| `.token_cache.bin` | Microsoft refresh-token (`0600`) |
| `.venv/` | Geïsoleerde Python-omgeving (na eerste start) |
