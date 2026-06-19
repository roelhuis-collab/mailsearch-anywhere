"""IMAP backend (Gmail, iCloud, Fastmail, generic IMAP servers).

Password is read from the OS keychain via the `keyring` library, so it is
not stored anywhere in this folder. On first run, setup.py prompts for it
and saves it to the keychain under the service name "mailsearch-anywhere".

This backend stores the full RFC822 bytes per message so the viewer can
re-render and "Open in Outlook" can hand a real .eml to the OS.
"""
from __future__ import annotations

import email
import imaplib
import json
import re
import time
from email import policy
from email.utils import getaddresses, parseaddr, parsedate_to_datetime

import keyring

from backends.common import (open_db, get_state, set_state, strip_html, upsert)

KEYRING_SERVICE = "mailsearch-anywhere"

# Folders we skip even when present
SKIP_FOLDERS = {"Drafts", "Concepten", "Spam", "Junk", "Junk E-Mail",
                "Ongewenste e-mail", "Notes", "Outbox", "Postvak UIT"}
# Folder name patterns that indicate sent mail (used for is_sent flag)
SENT_FOLDER_PATTERNS = re.compile(
    r"^(?:.*/)?(sent|verzonden|gesendet|enviado|envoyé|"
    r"[\[\]]?gmail[\[\]]?/sent\s*mail)$",
    re.IGNORECASE,
)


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
    """Return (body_html, body_kind, body_text, attachment_names)."""
    plain_parts: list[str] = []
    html_parts: list[str] = []
    attachments: list[str] = []
    for part in msg.walk():
        disp = (part.get("Content-Disposition") or "").lower()
        ctype = part.get_content_type()
        fn = part.get_filename()
        if fn and ("attachment" in disp
                   or part.get_content_maintype() not in ("text", "multipart")):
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
        body_text = strip_html(body_html)
        if plain_parts:
            body_text = body_text or "\n".join(plain_parts).strip()
    else:
        body_kind = "text"
        body_text = "\n".join(plain_parts).strip()
        body_html = body_text  # viewer wraps in <pre>; same data
    return body_html, body_kind, body_text, attachments


def _decode_folder(b: bytes) -> str:
    """Decode an IMAP modified-UTF-7 folder name to plain str."""
    try:
        return imaplib.IMAP4._decode_utf7(b.decode("latin-1")) if hasattr(
            imaplib.IMAP4, "_decode_utf7"
        ) else b.decode("utf-7", "replace")
    except Exception:
        return b.decode("latin-1", "replace")


def _parse_list_line(raw: bytes) -> str | None:
    """Extract the folder name from a LIST response line."""
    # e.g. b'(\\HasNoChildren) "/" "INBOX"'
    s = raw.decode("latin-1", errors="replace")
    m = re.match(r'\([^)]*\)\s+"[^"]*"\s+(.+)$', s)
    if not m:
        return None
    name = m.group(1).strip()
    if name.startswith('"') and name.endswith('"'):
        name = name[1:-1]
    return name


def _list_folders(M: imaplib.IMAP4_SSL) -> list[str]:
    typ, data = M.list()
    if typ != "OK":
        return []
    folders = []
    for raw in data:
        if not raw:
            continue
        name = _parse_list_line(raw if isinstance(raw, bytes) else raw[0])
        if not name:
            continue
        if name in SKIP_FOLDERS:
            continue
        if any(name.lower().startswith(p.lower() + "/") or
               name.lower().endswith("/" + p.lower())
               for p in ("[Gmail]/All Mail",)):
            # avoid Gmail All-Mail double-counting; we'll index source folders
            continue
        folders.append(name)
    return folders


def _safe_select(M: imaplib.IMAP4_SSL, folder: str):
    typ, _ = M.select(f'"{folder}"', readonly=True)
    if typ != "OK":
        return False
    return True


def _fetch_msgs(M: imaplib.IMAP4_SSL, uids: list[str]) -> dict[str, bytes]:
    """Fetch RFC822 for a list of UIDs, return {uid: bytes}."""
    result: dict[str, bytes] = {}
    if not uids:
        return result
    typ, data = M.uid("FETCH", ",".join(uids), "(RFC822)")
    if typ != "OK" or not data:
        return result
    cur_uid: str | None = None
    for item in data:
        if isinstance(item, tuple) and len(item) >= 2:
            header = item[0].decode("latin-1", "replace")
            m = re.search(r"UID (\d+)", header)
            cur_uid = m.group(1) if m else None
            if cur_uid:
                result[cur_uid] = item[1]
    return result


def _build_row(uid: str, raw: bytes, folder: str, is_sent_folder: bool,
               user_email: str) -> tuple[dict, str]:
    msg = email.message_from_bytes(raw, policy=policy.default)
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
    is_sent = 1 if (is_sent_folder or (
        user_email and from_addr_l == user_email.lower()
    )) else 0

    row = {
        "source_id": f"imap:{folder}:{uid}",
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
        "last_modified_ts": sent_ts,
        "attachment_names": " | ".join(attachments)[:2000],
        "has_attachments": 1 if attachments else 0,
        "body_preview": re.sub(r"\s+", " ", body_text)[:400],
        "body_html": body_html[:1_000_000],
        "body_kind": body_kind,
        "web_link": "",
        "raw_eml": raw,
        "folder": folder[:200],
        "is_sent": is_sent,
    }
    return row, body_text[:200_000]


def sync(config: dict, limit: int | None = None) -> None:
    imap_cfg = config.get("imap", {})
    host = imap_cfg.get("host")
    port = int(imap_cfg.get("port", 993))
    user = imap_cfg.get("user")
    if not (host and user):
        raise RuntimeError(
            "IMAP-config ontbreekt. Verwijder config.json en draai setup."
        )
    password = keyring.get_password(KEYRING_SERVICE, user)
    if not password:
        raise RuntimeError(
            f"Wachtwoord voor {user} niet in keychain. "
            f"Draai 'python3 setup.py' opnieuw."
        )

    print(f"Verbinden met {host}:{port} als {user}…")
    M = imaplib.IMAP4_SSL(host, port)
    M.login(user, password)

    conn = open_db()
    set_state(conn, "backend", "imap")
    set_state(conn, "user_email", user)

    state_raw = get_state(conn, "imap_uidnext") or "{}"
    try:
        per_folder_last = json.loads(state_raw)
    except Exception:
        per_folder_last = {}

    folders = _list_folders(M)
    print(f"Folders gevonden: {len(folders)}")

    inserted = updated = 0
    started = time.time()

    try:
        for folder in folders:
            if not _safe_select(M, folder):
                print(f"  kan {folder} niet openen, sla over")
                continue
            is_sent_folder = bool(SENT_FOLDER_PATTERNS.match(folder))
            last_uid = int(per_folder_last.get(folder, 0))
            # UID SEARCH for UIDs greater than last_uid
            crit = f"UID {last_uid+1}:*" if last_uid else "ALL"
            typ, data = M.uid("SEARCH", None, crit)
            if typ != "OK" or not data or not data[0]:
                continue
            uids = [u.decode() for u in data[0].split()]
            # The "last_uid+1:*" form may return last_uid even when nothing new;
            # imap quirk — filter strictly greater
            uids = [u for u in uids if int(u) > last_uid]
            if not uids:
                continue
            print(f"  {folder}: {len(uids)} nieuw")

            BATCH = 50
            for i in range(0, len(uids), BATCH):
                chunk = uids[i:i + BATCH]
                fetched = _fetch_msgs(M, chunk)
                with conn:
                    for uid, raw in fetched.items():
                        try:
                            row, body_text = _build_row(
                                uid, raw, folder, is_sent_folder, user
                            )
                        except Exception as e:
                            print(f"  skip {folder}/{uid}: {e}")
                            continue
                        act = upsert(conn, row, body_text)
                        if act == "insert":
                            inserted += 1
                        else:
                            updated += 1
                        max_for_folder = max(
                            int(per_folder_last.get(folder, 0)), int(uid)
                        )
                        per_folder_last[folder] = max_for_folder
                set_state(conn, "imap_uidnext", json.dumps(per_folder_last))
                elapsed = time.time() - started
                rate = (inserted + updated) / max(elapsed, 0.001)
                done = i + len(chunk)
                print(f"    {folder}: {done}/{len(uids)} · "
                      f"totaal ins={inserted} upd={updated} "
                      f"rate={rate:.0f}/s")
                if limit and (inserted + updated) >= limit:
                    raise StopIteration
    except StopIteration:
        print("Limit reached.")
    except KeyboardInterrupt:
        print("\nInterrupted — progress saved.")
    finally:
        try:
            M.logout()
        except Exception:
            pass

    conn.execute("PRAGMA optimize")
    conn.execute("INSERT INTO messages_fts(messages_fts) VALUES('optimize')")
    conn.close()
    dur = (time.time() - started) / 60
    print(f"\nDone — inserted={inserted}, updated={updated}, in {dur:.1f}min")
