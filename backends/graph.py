"""Microsoft Graph (Outlook 365 / Outlook.com / work-or-school) backend."""
from __future__ import annotations

import time
from datetime import datetime, timezone

import requests

import auth
from backends.common import (open_db, get_state, set_state, strip_html, upsert)

GRAPH = "https://graph.microsoft.com/v1.0"

SELECT_FIELDS = ",".join([
    "id", "subject", "from", "toRecipients", "ccRecipients",
    "sentDateTime", "receivedDateTime", "lastModifiedDateTime",
    "hasAttachments", "bodyPreview", "body",
    "internetMessageId", "webLink",
])


def _parse_dt(s: str | None) -> int:
    if not s:
        return 0
    try:
        return int(datetime.fromisoformat(
            s.replace("Z", "+00:00")).timestamp())
    except Exception:
        return 0


def _fmt_dt(ts: int) -> str:
    return datetime.fromtimestamp(ts, tz=timezone.utc).strftime(
        "%Y-%m-%dT%H:%M:%SZ")


def _fetch(token: str, url: str, params: dict | None = None) -> dict:
    cur_token = token
    backoff = 1
    for _ in range(8):
        r = requests.get(
            url, headers={"Authorization": f"Bearer {cur_token}"},
            params=params, timeout=120,
        )
        if r.status_code == 401:
            cur_token = auth.get_access_token()
            continue
        if r.status_code == 429 or r.status_code >= 500:
            wait = int(r.headers.get("Retry-After", str(backoff)))
            print(f"  HTTP {r.status_code}, sleep {wait}s")
            time.sleep(wait)
            backoff = min(backoff * 2, 60)
            continue
        r.raise_for_status()
        return r.json()
    raise RuntimeError(f"giving up on {url}")


def _addrs(recips):
    names, emails = [], []
    for r in recips or []:
        ea = r.get("emailAddress") or {}
        n = ea.get("name", "") or ""
        a = (ea.get("address") or "").lower()
        if n:
            names.append(n)
        if a:
            emails.append(a)
    return ", ".join(names)[:500], ", ".join(emails)[:500]


def _msg_to_row(msg: dict, user_email: str) -> tuple[dict, str]:
    frm = (msg.get("from") or {}).get("emailAddress") or {}
    from_name = frm.get("name") or ""
    from_addr = (frm.get("address") or "").lower()
    to_d, to_e = _addrs(msg.get("toRecipients"))
    cc_d, cc_e = _addrs(msg.get("ccRecipients"))
    body = msg.get("body") or {}
    body_html = body.get("content", "") or ""
    body_kind = body.get("contentType", "text") or "text"
    body_text = strip_html(body_html) if body_kind == "html" else body_html
    sent_ts = _parse_dt(msg.get("sentDateTime"))
    recv_ts = _parse_dt(msg.get("receivedDateTime"))
    mod_ts = _parse_dt(msg.get("lastModifiedDateTime"))
    user_l = (user_email or "").lower()

    row = {
        "source_id": "graph:" + msg["id"],
        "internet_message_id": (msg.get("internetMessageId") or "")[:500],
        "subject": (msg.get("subject") or "")[:500],
        "from_name": (from_name or from_addr)[:200],
        "from_addr": from_addr[:200],
        "to_display": to_d,
        "to_emails": to_e,
        "cc_display": cc_d,
        "cc_emails": cc_e,
        "sent_ts": sent_ts or recv_ts,
        "sent_str": (msg.get("sentDateTime") or "")[:40],
        "received_ts": recv_ts,
        "last_modified_ts": mod_ts,
        "attachment_names": "",
        "has_attachments": 1 if msg.get("hasAttachments") else 0,
        "body_preview": (msg.get("bodyPreview") or "")[:400],
        "body_html": body_html,
        "body_kind": body_kind,
        "web_link": msg.get("webLink") or "",
        "raw_eml": None,
        "folder": "",
        "is_sent": 1 if from_addr and from_addr == user_l else 0,
    }
    return row, body_text[:200_000]


def sync(config: dict, limit: int | None = None) -> None:
    conn = open_db()
    set_state(conn, "backend", "graph")
    token = auth.get_access_token()
    me = _fetch(token, f"{GRAPH}/me")
    user_email = me.get("mail") or me.get("userPrincipalName") or ""
    print(f"Signed in as {user_email}")
    set_state(conn, "user_email", user_email)

    watermark = get_state(conn, "last_modified_ts")
    params = {"$select": SELECT_FIELDS, "$top": "50",
              "$orderby": "lastModifiedDateTime asc"}
    if watermark:
        params["$filter"] = (
            f"lastModifiedDateTime gt {_fmt_dt(int(watermark))}"
        )
        print(f"Incremental sync since {_fmt_dt(int(watermark))}")
    else:
        print("Full initial sync (15-30 min for 50k mails)")

    url = f"{GRAPH}/me/messages"
    inserted = updated = 0
    max_mod_ts = int(watermark) if watermark else 0
    started = time.time()
    page = 0

    try:
        while url:
            data = _fetch(token, url, params=params)
            params = None
            msgs = data.get("value", [])
            page += 1
            with conn:
                for m in msgs:
                    try:
                        row, body_text = _msg_to_row(m, user_email)
                    except Exception as e:
                        print(f"  skip {m.get('id','?')}: {e}")
                        continue
                    act = upsert(conn, row, body_text)
                    if act == "insert":
                        inserted += 1
                    else:
                        updated += 1
                    if row["last_modified_ts"] > max_mod_ts:
                        max_mod_ts = row["last_modified_ts"]
                if max_mod_ts:
                    set_state(conn, "last_modified_ts", str(max_mod_ts))
            elapsed = time.time() - started
            rate = (inserted + updated) / max(elapsed, 0.001)
            print(f"  page {page}: ins={inserted} upd={updated} "
                  f"rate={rate:.0f}/s elapsed={elapsed/60:.1f}min")
            if limit and (inserted + updated) >= limit:
                break
            url = data.get("@odata.nextLink")
    except KeyboardInterrupt:
        print("\nInterrupted — progress saved.")

    conn.execute("PRAGMA optimize")
    conn.execute("INSERT INTO messages_fts(messages_fts) VALUES('optimize')")
    conn.close()
    print(f"\nDone — inserted={inserted}, updated={updated}, "
          f"in {(time.time()-started)/60:.1f}min")
