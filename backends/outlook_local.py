"""Local Outlook backend (Windows).

Uses pywin32 to drive the installed Outlook app via COM, so it works on
**any** data file that Outlook has loaded: PST, OST, classic Exchange,
or Microsoft 365 cached. The user just needs Outlook installed.

No credentials are needed: Outlook is already logged in.

"Open in Outlook" calls Outlook's own GetItemFromID().Display() which is
the cleanest possible round-trip.
"""
from __future__ import annotations

import re
import sys
import time

from backends.common import (open_db, get_state, set_state, strip_html, upsert)

# Outlook item-class constant for MailItem
OL_MAIL_CLASS = 43

# Folder names that indicate sent mail across common locales
SENT_RX = re.compile(
    r"^(sent|verzonden|gesendet|enviado|envoy(é|e)|inviata|выходящие|"
    r"posta in uscita|enviados|sent items)$",
    re.IGNORECASE,
)


def _check_win() -> None:
    if sys.platform != "win32":
        raise RuntimeError(
            "De Outlook-backend werkt alleen op Windows. "
            "Op Mac: gebruik de Microsoft 365- of IMAP-optie."
        )


def _open_outlook():
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    try:
        app = win32com.client.Dispatch("Outlook.Application")
        ns = app.GetNamespace("MAPI")
        return app, ns
    except Exception as e:
        raise RuntimeError(
            "Kon Outlook niet starten via COM. Is Outlook geïnstalleerd "
            "en open je een gewone Windows-gebruiker (geen UAC-mismatch)? "
            f"Detail: {e}"
        )


def _get_user_email(ns) -> str:
    try:
        return ns.CurrentUser.AddressEntry.GetExchangeUser().PrimarySmtpAddress
    except Exception:
        try:
            return ns.CurrentUser.Address
        except Exception:
            return ""


def _mail_to_row(item, store_id: str, folder_path: str,
                 is_sent_folder: bool, user_email: str) -> tuple[dict, str]:
    subject = (getattr(item, "Subject", "") or "").strip()
    sender_name = getattr(item, "SenderName", "") or ""
    try:
        sender_addr = (item.SenderEmailAddress or "").lower()
    except Exception:
        sender_addr = ""

    # Recipients: To = type 1, CC = type 2, BCC = type 3
    to_names, to_addrs = [], []
    cc_names, cc_addrs = [], []
    try:
        for k in range(1, item.Recipients.Count + 1):
            r = item.Recipients.Item(k)
            try:
                addr = (r.Address or "").lower()
            except Exception:
                addr = ""
            name = r.Name or ""
            if r.Type == 1:
                if name:
                    to_names.append(name)
                if addr:
                    to_addrs.append(addr)
            elif r.Type == 2:
                if name:
                    cc_names.append(name)
                if addr:
                    cc_addrs.append(addr)
    except Exception:
        pass

    # Body — prefer HTMLBody, fallback to Body
    html_body = ""
    plain_body = ""
    try:
        html_body = item.HTMLBody or ""
    except Exception:
        pass
    try:
        plain_body = item.Body or ""
    except Exception:
        pass
    if html_body:
        body_kind = "html"
        body_text = strip_html(html_body) or plain_body
    else:
        body_kind = "text"
        body_text = plain_body
        html_body = plain_body  # let viewer wrap

    # Attachments
    att_names = []
    try:
        for k in range(1, item.Attachments.Count + 1):
            try:
                fn = item.Attachments.Item(k).FileName
                if fn:
                    att_names.append(fn)
            except Exception:
                pass
    except Exception:
        pass

    # Dates
    sent_ts = 0
    sent_str = ""
    try:
        sd = item.SentOn
        if sd:
            sent_ts = int(sd.timestamp())
            sent_str = sd.strftime("%a, %d %b %Y %H:%M:%S")
    except Exception:
        pass
    if not sent_ts:
        try:
            rd = item.ReceivedTime
            if rd:
                sent_ts = int(rd.timestamp())
                sent_str = rd.strftime("%a, %d %b %Y %H:%M:%S")
        except Exception:
            pass

    last_mod_ts = sent_ts
    try:
        lm = item.LastModificationTime
        if lm:
            last_mod_ts = int(lm.timestamp())
    except Exception:
        pass

    try:
        entry_id = item.EntryID
    except Exception:
        return None, ""

    is_sent = 1 if (is_sent_folder or (
        sender_addr and sender_addr == (user_email or "").lower()
    )) else 0

    row = {
        "source_id": f"outlook:{store_id}:{entry_id}",
        "internet_message_id": (
            getattr(item, "InternetMessageId", "") or ""
        )[:500],
        "subject": subject[:500],
        "from_name": (sender_name or sender_addr)[:200],
        "from_addr": sender_addr[:200],
        "to_display": ", ".join(to_names)[:500],
        "to_emails": ", ".join(to_addrs)[:500],
        "cc_display": ", ".join(cc_names)[:500],
        "cc_emails": ", ".join(cc_addrs)[:500],
        "sent_ts": sent_ts,
        "sent_str": sent_str[:60],
        "received_ts": sent_ts,
        "last_modified_ts": last_mod_ts,
        "attachment_names": " | ".join(att_names)[:2000],
        "has_attachments": 1 if att_names else 0,
        "body_preview": re.sub(r"\s+", " ", body_text)[:400],
        "body_html": html_body[:1_000_000],
        "body_kind": body_kind,
        "web_link": "",
        "raw_eml": None,
        "folder": folder_path[:200],
        "is_sent": is_sent,
    }
    return row, body_text[:200_000]


def _walk_folder(conn, folder, store_id: str, parent_path: str,
                 watermark: int, user_email: str, counters: dict,
                 limit: int | None):
    name = getattr(folder, "Name", "") or ""
    full = f"{parent_path}/{name}" if parent_path else name
    is_sent_folder = bool(SENT_RX.match(name))

    # Skip well-known folders we don't want to index
    if name.lower() in ("drafts", "concepten", "outbox", "postvak uit",
                        "junk e-mail", "spam", "ongewenste e-mail",
                        "deleted items", "verwijderde items"):
        # still descend in case of nested structure
        pass
    else:
        try:
            items = folder.Items
            try:
                items.Sort("[LastModificationTime]", True)  # descending
            except Exception:
                pass
            cnt = items.Count
            if cnt:
                print(f"  {full}: {cnt} items")
            for j in range(1, cnt + 1):
                try:
                    it = items.Item(j)
                except Exception:
                    continue
                try:
                    if it.Class != OL_MAIL_CLASS:
                        continue
                except Exception:
                    continue
                # Early stop when descending into older-than-watermark items
                if watermark:
                    try:
                        lm = it.LastModificationTime
                        if lm and int(lm.timestamp()) <= watermark:
                            break
                    except Exception:
                        pass
                try:
                    row, body_text = _mail_to_row(
                        it, store_id, full, is_sent_folder, user_email
                    )
                except Exception as e:
                    counters["fail"] += 1
                    continue
                if row is None:
                    counters["fail"] += 1
                    continue
                with conn:
                    act = upsert(conn, row, body_text)
                if act == "insert":
                    counters["ins"] += 1
                else:
                    counters["upd"] += 1
                if row["last_modified_ts"] > counters["max_mod"]:
                    counters["max_mod"] = row["last_modified_ts"]
                if limit and (counters["ins"] + counters["upd"]) >= limit:
                    raise StopIteration
        except StopIteration:
            raise
        except Exception as e:
            print(f"  fout in {full}: {e}")

    # Recurse into subfolders
    try:
        for k in range(1, folder.Folders.Count + 1):
            try:
                sub = folder.Folders.Item(k)
            except Exception:
                continue
            _walk_folder(conn, sub, store_id, full, watermark, user_email,
                         counters, limit)
    except Exception:
        pass


def sync(config: dict, limit: int | None = None) -> None:
    _check_win()
    import pythoncom

    app, ns = _open_outlook()
    conn = open_db()
    set_state(conn, "backend", "outlook_local")
    user_email = _get_user_email(ns)
    if user_email:
        set_state(conn, "user_email", user_email)
        print(f"Outlook gebruiker: {user_email}")

    watermark = int(get_state(conn, "last_modified_ts") or "0")
    if watermark:
        from datetime import datetime
        print(f"Incrementele sync sinds "
              f"{datetime.fromtimestamp(watermark).isoformat()}")
    else:
        print("Eerste volledige sync. Bij veel mail kan dit lang duren.")

    counters = {"ins": 0, "upd": 0, "fail": 0, "max_mod": watermark}
    started = time.time()

    try:
        for i in range(1, ns.Stores.Count + 1):
            try:
                store = ns.Stores.Item(i)
            except Exception:
                continue
            try:
                store_id = store.StoreID
                display = store.DisplayName
                fp = getattr(store, "FilePath", "") or "(geen pad)"
            except Exception:
                continue
            print()
            print(f"=== Store: {display}")
            print(f"    Pad : {fp}")
            try:
                root = store.GetRootFolder()
            except Exception as e:
                print(f"    kan root niet openen: {e}")
                continue
            try:
                _walk_folder(conn, root, store_id, "", watermark,
                             user_email, counters, limit)
            except StopIteration:
                print("Limit reached.")
                break
            # Save watermark after each store
            if counters["max_mod"]:
                set_state(conn, "last_modified_ts", str(counters["max_mod"]))
    except KeyboardInterrupt:
        print("\nInterrupted — progress saved.")
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

    conn.execute("PRAGMA optimize")
    conn.execute("INSERT INTO messages_fts(messages_fts) VALUES('optimize')")
    conn.close()
    dur = (time.time() - started) / 60
    print(f"\nDone — inserted={counters['ins']}, updated={counters['upd']}, "
          f"failed={counters['fail']}, in {dur:.1f}min")


def open_item(source_id: str) -> dict:
    """Display the message in Outlook. Called from server.py /api/open."""
    _check_win()
    try:
        _, store_id, entry_id = source_id.split(":", 2)
    except ValueError:
        return {"ok": False, "error": "bad source_id"}
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    try:
        app = win32com.client.Dispatch("Outlook.Application")
        ns = app.GetNamespace("MAPI")
        try:
            item = ns.GetItemFromID(entry_id, store_id)
            item.Display()
            return {"ok": True, "kind": "outlook"}
        except Exception as e:
            return {"ok": False, "error": str(e)}
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
