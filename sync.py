"""Sync dispatcher — runs each configured source in turn.

config.json structure (current):
    {
      "mail": { "backend": "graph" | "imap" | "outlook_local" },
      "imap": { "host": ..., "port": ..., "user": ... },   # if mail=imap
      "files": { "enabled": true, "root": "/path/to/folder" }
    }

Old format ({"backend": "...", ...}) is auto-migrated on read.
"""
from __future__ import annotations

import argparse
import json
import os
import sys

from backends.common import CONFIG_PATH


def _normalize(cfg: dict) -> dict:
    """Migrate old single-backend config to the new multi-source layout."""
    if "backend" not in cfg:
        return cfg  # already in new format
    old_backend = cfg["backend"]
    new: dict = {}
    if old_backend == "files":
        old_files = cfg.get("files", {}) or {}
        new["files"] = {"enabled": True, "root": old_files.get("root", "")}
    elif old_backend in ("graph", "imap", "outlook_local"):
        new["mail"] = {"backend": old_backend}
        if "imap" in cfg:
            new["imap"] = cfg["imap"]
        new["files"] = {"enabled": False}
    return new


def load_config() -> dict:
    if not CONFIG_PATH.exists():
        print("Geen config.json — start eerst setup.py")
        sys.exit(1)
    with open(CONFIG_PATH) as fh:
        raw = json.load(fh)
    return _normalize(raw)


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--limit", type=int, default=None)
    ap.add_argument("--reset", action="store_true")
    ap.add_argument("--only", choices=["mail", "files"], default=None,
                    help="alleen mail of alleen bestanden synchroniseren")
    args = ap.parse_args()

    if args.reset:
        from backends.common import DB_PATH
        for ext in ("", "-wal", "-shm"):
            p = DB_PATH + ext
            if os.path.exists(p):
                os.remove(p)
        print(f"Wiped {DB_PATH}")

    cfg = load_config()
    mail_cfg = (cfg.get("mail") or {})
    mail_backend = mail_cfg.get("backend")
    files_cfg = (cfg.get("files") or {})
    files_enabled = bool(files_cfg.get("enabled"))

    if not mail_backend and not files_enabled:
        print("Niets om te synchroniseren — draai setup.py opnieuw.")
        sys.exit(1)

    # Mail sync
    if mail_backend and args.only != "files":
        print()
        print(f"=== Mail-sync ({mail_backend}) ===")
        if mail_backend == "graph":
            from backends import graph
            graph.sync(cfg, limit=args.limit)
        elif mail_backend == "imap":
            from backends import imap as imap_backend
            imap_backend.sync(cfg, limit=args.limit)
        elif mail_backend == "outlook_local":
            if sys.platform == "darwin":
                from backends import outlook_mac
                outlook_mac.sync(cfg, limit=args.limit)
            elif sys.platform == "win32":
                from backends import outlook_local
                outlook_local.sync(cfg, limit=args.limit)
            else:
                print("Lokale Outlook werkt alleen op Mac of Windows.")
        else:
            print(f"Onbekende mail-backend: {mail_backend}")

    # Files sync
    if files_enabled and args.only != "mail":
        print()
        print(f"=== Bestanden-sync ({files_cfg.get('root', '?')}) ===")
        from backends import files
        files.sync(cfg, limit=args.limit)


if __name__ == "__main__":
    main()
