"""Interactive setup wizard.

Asks two questions:
  1. Which mail backend (or "no mail")?
  2. Should local files also be indexed? (default yes)

Then writes config.json. Re-run any time to reconfigure.
Passwords go in the OS keychain via the `keyring` library — never on disk.
"""
from __future__ import annotations

import getpass
import json
import os
import sys

from backends.common import CONFIG_PATH

PRESETS = {
    "gmail": {
        "label": "Gmail / Google Workspace",
        "host": "imap.gmail.com",
        "port": 993,
        "hint": ("Gmail vereist een 'App-wachtwoord' (geen normaal "
                 "wachtwoord).\nMaak er een aan op:\n"
                 "  https://myaccount.google.com/apppasswords\n"
                 "Vereist 2-staps-verificatie."),
    },
    "icloud": {
        "label": "iCloud Mail",
        "host": "imap.mail.me.com",
        "port": 993,
        "hint": ("iCloud vereist een 'App-Specific Password'.\n"
                 "Maak er een aan op:\n"
                 "  https://appleid.apple.com → Inloggen en beveiliging "
                 "→ App-Specific Passwords"),
    },
    "fastmail": {
        "label": "Fastmail",
        "host": "imap.fastmail.com",
        "port": 993,
        "hint": ("Fastmail vereist een 'App password'.\n"
                 "Maak er een aan op:\n"
                 "  https://app.fastmail.com/settings/security/app-passwords"),
    },
    "yahoo": {
        "label": "Yahoo Mail",
        "host": "imap.mail.yahoo.com",
        "port": 993,
        "hint": ("Yahoo vereist een 'App password'.\n"
                 "Beheer er een op: https://login.yahoo.com/account/security"),
    },
}


def _load_existing() -> dict:
    if CONFIG_PATH.exists():
        try:
            with open(CONFIG_PATH) as fh:
                return json.load(fh)
        except Exception:
            return {}
    return {}


def _ask(prompt: str, default: str | None = None) -> str:
    suffix = f" [{default}]" if default else ""
    while True:
        v = input(f"{prompt}{suffix}: ").strip()
        if v:
            return v
        if default is not None:
            return default


def _ask_yn(prompt: str, default: bool = True) -> bool:
    suffix = " [J/n]" if default else " [j/N]"
    v = input(f"{prompt}{suffix}: ").strip().lower()
    if not v:
        return default
    return v in ("j", "ja", "y", "yes")


def _menu_mail() -> str:
    is_win = sys.platform == "win32"
    is_mac = sys.platform == "darwin"
    print()
    print("--- Stap 1: Welk mail-systeem? ---")
    print("  1) Microsoft 365 / Outlook.com / Hotmail / Live "
          "(werk, school, persoonlijk)")
    print("  2) Gmail / Google Workspace")
    print("  3) iCloud Mail")
    print("  4) Fastmail")
    print("  5) Yahoo Mail")
    print("  6) Andere (IMAP)")
    if is_win:
        print("  7) Lokaal geïnstalleerde Outlook "
              "(PST/OST/Exchange/M365 cached)")
    elif is_mac:
        print("  7) Lokale Outlook Classic-cache "
              "(geen login nodig, werkt offline)")
    print("  9) Geen mail — alleen bestanden indexeren")
    print()
    valid = {"1", "2", "3", "4", "5", "6", "9"} | (
        {"7"} if (is_win or is_mac) else set()
    )
    while True:
        c = input(f"Keuze [{'-'.join(sorted(valid))}]: ").strip()
        if c in valid:
            return c


def _setup_imap(preset_key: str | None) -> dict:
    print()
    if preset_key and preset_key in PRESETS:
        p = PRESETS[preset_key]
        print(f"{p['label']} geselecteerd.")
        print()
        print(p["hint"])
        host = p["host"]
        port = p["port"]
    else:
        print("Generieke IMAP geselecteerd.")
        host = _ask("IMAP server (bv. imap.example.com)")
        port = int(_ask("Poort", "993"))

    print()
    user = _ask("E-mailadres")
    print()
    print("Wachtwoord wordt veilig opgeslagen in de keychain van je computer,")
    print("niet als platte tekst in deze map.")
    password = getpass.getpass("Wachtwoord (typen verbergt invoer): ")
    if not password:
        print("Geen wachtwoord opgegeven. Afbreken.")
        sys.exit(1)

    import keyring
    keyring.set_password("mailsearch-anywhere", user, password)
    print(f"OK — wachtwoord opgeslagen voor {user}.")

    return {"host": host, "port": port, "user": user}


def _normalize_pasted_path(p: str) -> str:
    """Clean a path that may have been dragged from Finder/Explorer."""
    p = p.strip()
    # Remove surrounding quotes
    for q in ('"', "'"):
        if p.startswith(q) and p.endswith(q):
            p = p[1:-1]
    # Un-escape spaces (Terminal escapes them with backslashes on drag-and-drop)
    p = p.replace("\\ ", " ")
    # Drop trailing slash for consistency
    p = p.rstrip("/")
    return p


def _pick_folder_mac(prompt: str) -> str | None:
    import subprocess
    try:
        out = subprocess.run(
            ["osascript", "-e",
             f'POSIX path of (choose folder with prompt "{prompt}")'],
            capture_output=True, text=True, timeout=600,
        )
        if out.returncode == 0 and out.stdout.strip():
            return out.stdout.strip().rstrip("/")
    except Exception as e:
        print(f"Kon Finder folder-picker niet openen: {e}")
    return None


def _pick_folder_win(prompt: str) -> str | None:
    import subprocess
    ps = (
        "Add-Type -AssemblyName System.Windows.Forms;"
        "$f=New-Object System.Windows.Forms.FolderBrowserDialog;"
        f"$f.Description='{prompt}';"
        "if($f.ShowDialog() -eq 'OK'){Write-Output $f.SelectedPath}"
    )
    try:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps],
            capture_output=True, text=True, timeout=600,
        )
        if out.returncode == 0 and out.stdout.strip():
            return out.stdout.strip().rstrip("\\")
    except Exception as e:
        print(f"Kon folder-picker niet openen: {e}")
    return None


def _setup_files(existing: dict) -> dict:
    default_root = (existing.get("files", {}) or {}).get("root") or (
        os.path.expanduser("~/Documents")
        if sys.platform != "win32"
        else os.path.join(os.environ.get("USERPROFILE", ""), "Documents")
    )
    print()
    print("--- Stap 2: Lokale bestanden ---")
    enabled = _ask_yn(
        "Lokale bestanden óók indexeren (PDF/Word/Excel/tekst/...)?",
        default=True,
    )
    if not enabled:
        return {"enabled": False}

    print()
    print("Welke folder?")
    print("  • Enter voor default")
    if sys.platform == "darwin":
        print("  • Sleep een folder vanuit Finder in dit venster en druk Enter")
        print("  • Of typ 'kies' om een Finder folder-picker te openen")
    elif sys.platform == "win32":
        print("  • Plak een pad uit Explorer")
        print("  • Of typ 'kies' om een Verkenner folder-picker te openen")
    else:
        print("  • Typ het volledige pad")

    while True:
        raw = _ask("Folder", default_root)
        if raw.lower() in ("kies", "pick", "browse"):
            picked = None
            if sys.platform == "darwin":
                picked = _pick_folder_mac(
                    "Kies de folder die je wilt doorzoeken"
                )
            elif sys.platform == "win32":
                picked = _pick_folder_win(
                    "Kies de folder die je wilt doorzoeken"
                )
            if not picked:
                print("Geen folder gekozen, probeer opnieuw.")
                continue
            root = picked
        else:
            root = _normalize_pasted_path(raw)
        root = os.path.expanduser(root)
        if os.path.isdir(root):
            break
        print(f"  Pad bestaat niet: {root}")
        print("  Probeer opnieuw (of Ctrl-C om te stoppen).")

    print(f"OK — folder: {root}")
    print()
    print("Ondersteund: PDF, Word (.docx), Excel (.xlsx),")
    print("            tekst (.txt .md .csv .log .json .yaml ...),")
    print("            HTML, RTF.")
    return {"enabled": True, "root": root}


def main() -> None:
    print("===============================")
    print("  Mail Search — setup")
    print("===============================")
    print()
    print("Lokale bestanden worden standaard óók geïndexeerd, ongeacht je")
    print("mail-keuze. Zo doorzoek je alles in één UI.")

    existing = _load_existing()
    choice = _menu_mail()

    cfg: dict = {}

    if choice == "1":
        cfg["mail"] = {"backend": "graph"}
        print()
        print("Microsoft 365 / Outlook.com geselecteerd.")
        print("Bij de eerste sync log je in via microsoft.com/devicelogin.")
    elif choice == "2":
        cfg["mail"] = {"backend": "imap"}
        cfg["imap"] = _setup_imap("gmail")
    elif choice == "3":
        cfg["mail"] = {"backend": "imap"}
        cfg["imap"] = _setup_imap("icloud")
    elif choice == "4":
        cfg["mail"] = {"backend": "imap"}
        cfg["imap"] = _setup_imap("fastmail")
    elif choice == "5":
        cfg["mail"] = {"backend": "imap"}
        cfg["imap"] = _setup_imap("yahoo")
    elif choice == "6":
        cfg["mail"] = {"backend": "imap"}
        cfg["imap"] = _setup_imap(None)
    elif choice == "7":
        cfg["mail"] = {"backend": "outlook_local"}
        print()
        if sys.platform == "darwin":
            print("Lokale Outlook Classic-cache (Mac) geselecteerd.")
            print("Geen login nodig — er wordt rechtstreeks gelezen uit:")
            print("  ~/Library/Group Containers/UBF8T346G9.Office/Outlook/…/")
            print("  Message Sources/*.olk15MsgSource")
            print()
            print("Optioneel: je eigen e-mailadres invoeren zodat we")
            print("'verzonden' van 'ontvangen' kunnen onderscheiden")
            print("(Enter overslaan).")
            user_email = input("Jouw eigen e-mailadres (optioneel): ").strip()
            if user_email:
                cfg["mail"]["user_email"] = user_email
        else:
            print("Lokaal geïnstalleerde Outlook geselecteerd.")
            print("Werkt op alle data files die Outlook geladen heeft —")
            print("PST, OST, klassieke Exchange en M365 cached.")
            print()
            print("Voorwaarden:")
            print("  • Microsoft Outlook is geïnstalleerd en kan opstarten")
            print("  • Eventuele PST-bestanden zijn al toegevoegd in Outlook")
            print("    (Bestand → Account-instellingen → Gegevensbestanden)")
    elif choice == "9":
        # No mail backend
        pass

    cfg["files"] = _setup_files(existing)

    with open(CONFIG_PATH, "w") as fh:
        json.dump(cfg, fh, indent=2)
    os.chmod(CONFIG_PATH, 0o600)

    print()
    print("===============================")
    print("Setup voltooid — config opgeslagen in config.json")
    print()
    print("Tip: deze setup opnieuw draaien? Dubbelklik 'setup.command'")
    print("     (Mac) of 'setup.bat' (Windows), of verwijder config.json.")


if __name__ == "__main__":
    main()
