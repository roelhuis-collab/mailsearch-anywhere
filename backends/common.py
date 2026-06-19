"""Shared schema, HTML stripping, and upsert helpers for all backends."""
from __future__ import annotations

import os
import re
import sqlite3
import sys
from html.parser import HTMLParser
from pathlib import Path

_APP_DIR = Path(__file__).resolve().parent.parent
_LEGACY_NAMES = (
    "mailsearch.db", "mailsearch.db-shm", "mailsearch.db-wal",
    "config.json", ".token_cache.bin",
)


def _platform_data_dir() -> Path:
    """OS-standard per-user data directory."""
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Application Support" / "MailSearch"
    if sys.platform == "win32":
        base = os.environ.get("LOCALAPPDATA") or str(
            Path.home() / "AppData" / "Local")
        return Path(base) / "MailSearch"
    base = os.environ.get("XDG_DATA_HOME") or str(
        Path.home() / ".local" / "share")
    return Path(base) / "mailsearch"


def data_dir() -> Path:
    """Return the per-user data dir, creating it and auto-migrating any
    legacy files that were previously stored inside the app folder."""
    d = _platform_data_dir()
    d.mkdir(parents=True, exist_ok=True)
    for name in _LEGACY_NAMES:
        legacy = _APP_DIR / name
        new = d / name
        if legacy.exists() and not new.exists():
            try:
                legacy.rename(new)
                print(f"  → verplaatst {name} → {d}", flush=True)
            except OSError as e:
                print(f"  ! kon {name} niet verplaatsen: {e}", flush=True)
    return d


DATA_DIR = data_dir()
DB_PATH = str(DATA_DIR / "mailsearch.db")
CONFIG_PATH = DATA_DIR / "config.json"
TOKEN_CACHE_PATH = str(DATA_DIR / ".token_cache.bin")

SCHEMA = """
CREATE TABLE IF NOT EXISTS messages (
    id INTEGER PRIMARY KEY,
    source_id TEXT UNIQUE NOT NULL,        -- backend's unique key
    internet_message_id TEXT,
    subject TEXT,
    from_name TEXT,
    from_addr TEXT,
    to_display TEXT,
    to_emails TEXT,
    cc_display TEXT,
    cc_emails TEXT,
    sent_ts INTEGER,
    sent_str TEXT,
    received_ts INTEGER,
    last_modified_ts INTEGER,
    attachment_names TEXT,
    has_attachments INTEGER,
    body_preview TEXT,
    body_html TEXT,
    body_kind TEXT,
    web_link TEXT,                          -- Graph backend only
    raw_eml BLOB,                           -- IMAP backend only
    folder TEXT,
    is_sent INTEGER
);

CREATE INDEX IF NOT EXISTS idx_msg_sent_ts ON messages(sent_ts DESC);
CREATE INDEX IF NOT EXISTS idx_msg_from ON messages(from_addr);
CREATE INDEX IF NOT EXISTS idx_msg_sent ON messages(is_sent);

CREATE VIRTUAL TABLE IF NOT EXISTS messages_fts USING fts5(
    subject, from_, to_, body, attachments,
    content='',
    tokenize='unicode61 remove_diacritics 2'
);

CREATE TABLE IF NOT EXISTS sync_state (
    key TEXT PRIMARY KEY,
    value TEXT
);
"""


def open_db() -> sqlite3.Connection:
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA synchronous=NORMAL")
    conn.execute("PRAGMA temp_store=MEMORY")
    conn.executescript(SCHEMA)
    return conn


def get_state(conn: sqlite3.Connection, key: str) -> str | None:
    row = conn.execute(
        "SELECT value FROM sync_state WHERE key=?", (key,)
    ).fetchone()
    return row[0] if row else None


def set_state(conn: sqlite3.Connection, key: str, value: str) -> None:
    conn.execute(
        "INSERT INTO sync_state (key, value) VALUES (?, ?) "
        "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
        (key, value),
    )


class _HTMLStripper(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style", "head"):
            self._skip += 1

    def handle_endtag(self, tag):
        if tag in ("script", "style", "head") and self._skip:
            self._skip -= 1
        elif tag in ("p", "br", "div", "tr", "li", "h1", "h2", "h3", "h4"):
            self.parts.append("\n")

    def handle_data(self, data):
        if not self._skip:
            self.parts.append(data)

    def text(self) -> str:
        return "".join(self.parts)


def strip_html(s: str) -> str:
    p = _HTMLStripper()
    try:
        p.feed(s)
        p.close()
    except Exception:
        return re.sub(r"<[^>]+>", " ", s)
    return re.sub(r"[ \t]+", " ",
                  re.sub(r"\n{3,}", "\n\n", p.text())).strip()


COLS = (
    "source_id", "internet_message_id", "subject",
    "from_name", "from_addr", "to_display", "to_emails",
    "cc_display", "cc_emails", "sent_ts", "sent_str",
    "received_ts", "last_modified_ts",
    "attachment_names", "has_attachments",
    "body_preview", "body_html", "body_kind",
    "web_link", "raw_eml", "folder", "is_sent",
)


def upsert(conn: sqlite3.Connection, row: dict, body_text: str) -> str:
    """Insert-or-update by source_id, mirror text into FTS5."""
    existing = conn.execute(
        "SELECT id FROM messages WHERE source_id=?", (row["source_id"],)
    ).fetchone()
    values = tuple(row.get(c) for c in COLS)

    if existing:
        rid = existing[0]
        assignments = ", ".join(f"{c}=?" for c in COLS)
        conn.execute(
            f"UPDATE messages SET {assignments} WHERE id=?",
            values + (rid,),
        )
        conn.execute("DELETE FROM messages_fts WHERE rowid=?", (rid,))
        action = "update"
    else:
        placeholders = ", ".join("?" * len(COLS))
        cur = conn.execute(
            f"INSERT INTO messages ({', '.join(COLS)}) VALUES ({placeholders})",
            values,
        )
        rid = cur.lastrowid
        action = "insert"

    conn.execute(
        "INSERT INTO messages_fts(rowid, subject, from_, to_, body, attachments) "
        "VALUES (?,?,?,?,?,?)",
        (
            rid,
            row.get("subject") or "",
            f'{row.get("from_name","")} {row.get("from_addr","")}',
            f'{row.get("to_display","")} {row.get("to_emails","")} '
            f'{row.get("cc_display","")} {row.get("cc_emails","")}',
            body_text,
            row.get("attachment_names") or "",
        ),
    )
    return action
