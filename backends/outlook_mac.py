"""Outlook Classic for Mac local-cache backend.

Reads the .olk15MsgSource files under:
    ~/Library/Group Containers/UBF8T346G9.Office/Outlook/
      Outlook 15 Profiles/Main Profile/Data/Message Sources

Each file is a raw RFC822 message prefixed with a small binary header
that starts with the magic bytes "crSM". We strip the header to get a
real .eml.

Indexing is parallel (multiprocessing). Re-running is incremental: only
files with a changed mtime are re-parsed.

"Open in Outlook" exports the stripped .eml to a temp location and hands
it to Outlook for Mac via `open -a "Microsoft Outlook"`.
"""
from __future__ import annotations

import email
import multiprocessing as mp
import os
import re
import signal
import subprocess
import sys
import tempfile
import time
from email import policy
from email.utils import getaddresses, parseaddr, parsedate_to_datetime

from backends.common import (open_db, get_state, set_state, strip_html, upsert)

MAIL_ROOT = os.path.expanduser(
    "~/Library/Group Containers/UBF8T346G9.Office/Outlook/"
    "Outlook 15 Profiles/Main Profile/Data/Message Sources"
)


def _check_mac() -> None:
    if sys.platform != "darwin":
        raise RuntimeError(
            "De Mac Outlook-cache backend werkt alleen op macOS. "
            "Op Windows: gebruik optie 7 (Outlook via COM)."
        )


def _read_eml_bytes(path: str) -> bytes | None:
    """Strip Outlook's binary header and return raw RFC822 bytes."""
    with open(path, "rb") as fh:
        data = fh.read()
    idx = data.find(b"crSM")
    if idx < 0 or idx > 256:
        return None
    eml = data[idx + 8:]
    if b"\r\n" not in eml[:400] and b"\n" not in eml[:400]:
        eml = eml.replace(b"\r", b"\r\n")
    return eml


def _addr_list(field: str) -> tuple[str, str]:
    if not field:
        return "", ""
    try:
        pairs = getaddresses([field])
    except Exception:
        return field[:500], ""
    emails = ", ".join(a for _, a in pairs if a)
    names = ", ".join(n for n, _ in pairs if n) or emails
    return names[:500], emails[:500]


def _extract(msg) -> tuple[str, str, str, list[str]]:
    plain_parts, html_parts, attachments = [], [], []
    for part in msg.walk():
        disp = (part.get("Content-Disposition") or "").lower()
        ctype = part.get_content_type()
        fn = part.get_filename()
        if fn and ("attachment" in disp or
                   part.get_content_maintype() not in ("text", "multipart")):
            attachments.append(fn)
            continue
        if "attachment" in disp:
            continue
        if ctype == "text/plain":
            try:
                plain_parts.append(part.get_content())
            except Exception:
                payload = part.get_payload(decode=True)
                if payload:
                    plain_parts.append(payload.decode("utf-8", "replace"))
        elif ctype == "text/html":
            try:
                html_parts.append(part.get_content())
            except Exception:
                payload = part.get_payload(decode=True)
                if payload:
                    html_parts.append(payload.decode("utf-8", "replace"))
    body_html = "\n".join(html_parts) if html_parts else ""
    if body_html:
        body_kind = "html"
        body_text = (strip_html(body_html)
                     or "\n".join(plain_parts).strip())
    else:
        body_kind = "text"
        body_text = "\n".join(plain_parts).strip()
        body_html = body_text
    return body_html, body_kind, body_text, attachments


def _parse_one(path: str) -> dict | None:
    """Worker function: parse a single .olk15MsgSource into a row dict.

    Returns None on failure so the pool dispatcher can skip it.
    """
    try:
        eml = _read_eml_bytes(path)
        if eml is None:
            return None
        msg = email.message_from_bytes(eml, policy=policy.default)

        subject = (msg.get("Subject") or "").strip()
        from_name, from_addr = parseaddr(msg.get("From") or "")
        to_d, to_e = _addr_list(msg.get("To") or "")
        cc_d, cc_e = _addr_list(msg.get("Cc") or "")

        sent_str = msg.get("Date") or ""
        sent_ts = 0
        if sent_str:
            try:
                dt = parsedate_to_datetime(sent_str)
                if dt:
                    sent_ts = int(dt.timestamp())
            except Exception:
                pass

        body_html, body_kind, body_text, attachments = _extract(msg)
        from_addr_l = (from_addr or "").lower()

        try:
            mtime = int(os.path.getmtime(path))
        except OSError:
            mtime = sent_ts

        return {
            "path": path,
            "row": {
                "source_id": f"outlook_mac:{path}",
                "internet_message_id": (msg.get("Message-ID") or "")[:500],
                "subject": subject[:500],
                "from_name": (from_name or from_addr)[:200],
                "from_addr": from_addr_l[:200],
                "to_display": to_d,
                "to_emails": to_e,
                "cc_display": cc_d,
                "cc_emails": cc_e,
                "sent_ts": sent_ts,
                "sent_str": sent_str[:60],
                "received_ts": sent_ts,
                "last_modified_ts": mtime,
                "attachment_names": " | ".join(attachments)[:2000],
                "has_attachments": 1 if attachments else 0,
                "body_preview": re.sub(r"\s+", " ", body_text)[:400],
                "body_html": body_html[:1_000_000],
                "body_kind": body_kind,
                "web_link": "",
                "raw_eml": None,
                "folder": "",
                "is_sent": 0,  # set below if user_email matches sender
            },
            "body_text": body_text[:200_000],
            "from_addr": from_addr_l,
        }
    except Exception:
        return None


def _worker_init() -> None:
    signal.signal(signal.SIGINT, signal.SIG_IGN)


def _collect_paths() -> list[str]:
    out = []
    for dirpath, _, files in os.walk(MAIL_ROOT):
        for fn in files:
            if fn.endswith(".olk15MsgSource"):
                out.append(os.path.join(dirpath, fn))
    return out


def sync(config: dict, limit: int | None = None) -> None:
    _check_mac()
    if not os.path.isdir(MAIL_ROOT):
        raise RuntimeError(
            f"Outlook-cache niet gevonden op:\n  {MAIL_ROOT}\n"
            "Is Outlook Classic for Mac geïnstalleerd en al eens geopend?"
        )

    user_email = ((config.get("mail") or {}).get("user_email") or "").lower()

    conn = open_db()
    set_state(conn, "backend", "outlook_mac")
    if user_email:
        set_state(conn, "user_email", user_email)

    print(f"Scannen van {MAIL_ROOT}")
    all_paths = _collect_paths()
    print(f"Gevonden: {len(all_paths):,} .olk15MsgSource-bestanden")

    # Incremental: skip if source_id already in DB with same mtime
    print("Vergelijken met bestaande index …")
    already: dict[str, int] = {}
    for sid, lm in conn.execute(
        "SELECT source_id, last_modified_ts FROM messages "
        "WHERE source_id LIKE 'outlook_mac:%'"
    ):
        already[sid] = lm or 0

    todo: list[str] = []
    for p in all_paths:
        sid = f"outlook_mac:{p}"
        try:
            mtime = int(os.path.getmtime(p))
        except OSError:
            continue
        if already.get(sid, 0) >= mtime:
            continue
        todo.append(p)

    print(f"Te (her)verwerken: {len(todo):,}")
    if limit:
        todo = todo[:limit]
        print(f"Limiet actief: {limit}")

    if not todo:
        conn.close()
        print("Niets te doen — index is up-to-date.")
        return

    workers = max(2, mp.cpu_count() - 1)
    inserted = updated = failed = 0
    started = time.time()
    last_report = started

    try:
        with mp.Pool(workers, initializer=_worker_init) as pool:
            for i, result in enumerate(
                pool.imap_unordered(_parse_one, todo, chunksize=20), start=1
            ):
                if result is None:
                    failed += 1
                else:
                    row = result["row"]
                    if user_email and result["from_addr"] == user_email:
                        row["is_sent"] = 1
                    with conn:
                        act = upsert(conn, row, result["body_text"])
                    if act == "insert":
                        inserted += 1
                    else:
                        updated += 1

                now = time.time()
                if i % 500 == 0 or (now - last_report) >= 2:
                    elapsed = now - started
                    rate = i / max(elapsed, 0.001)
                    eta = (len(todo) - i) / max(rate, 1)
                    print(f"  {i:,}/{len(todo):,} · "
                          f"ins={inserted:,} upd={updated:,} fail={failed:,} · "
                          f"{rate:.0f}/s · eta {eta/60:.1f}min",
                          flush=True)
                    last_report = now
    except KeyboardInterrupt:
        print("\nInterrupted — voortgang opgeslagen.")

    conn.execute("PRAGMA optimize")
    conn.execute("INSERT INTO messages_fts(messages_fts) VALUES('optimize')")
    conn.close()

    dur = (time.time() - started) / 60
    print(f"\nDone — inserted={inserted:,} updated={updated:,} "
          f"failed={failed:,} in {dur:.1f}min")


def open_item(source_id: str) -> dict:
    """Strip the Outlook header, write a temp .eml, open with Outlook."""
    _check_mac()
    if not source_id.startswith("outlook_mac:"):
        return {"ok": False, "error": "bad source_id"}
    path = source_id[len("outlook_mac:"):]
    if not os.path.exists(path):
        return {"ok": False, "error": "bron-bestand niet meer aanwezig"}

    eml_bytes = _read_eml_bytes(path)
    if eml_bytes is None:
        return {"ok": False, "error": "kon Outlook-header niet strippen"}

    cache = os.path.join(tempfile.gettempdir(), "mailsearch_anywhere_eml")
    os.makedirs(cache, exist_ok=True)
    base = os.path.basename(path).replace(".olk15MsgSource", "")
    out = os.path.join(cache, (base or "message") + ".eml")
    with open(out, "wb") as fh:
        fh.write(eml_bytes)

    if os.path.isdir("/Applications/Microsoft Outlook.app"):
        subprocess.Popen(["open", "-a", "Microsoft Outlook", out])
    else:
        subprocess.Popen(["open", out])
    return {"ok": True, "kind": "eml", "target": out}
