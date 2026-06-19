"""Local search UI for any indexed mailbox (Microsoft Graph or IMAP).

Serves on http://localhost:8765 — Gmail-style query syntax + backend-aware
"Open in Outlook":
    - Graph messages open their webLink (routes to Outlook desktop or web)
    - IMAP messages export the stored .eml and open with the OS's default
      mail handler (Outlook if installed, else Mail.app on Mac, etc.)
"""
from __future__ import annotations

import argparse
import html
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import urllib.parse
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from backends.common import DB_PATH  # noqa: E402

EML_CACHE = os.path.join(tempfile.gettempdir(), "mailsearch_anywhere_eml")


INDEX_HTML = r"""<!doctype html>
<html lang="nl">
<head>
<meta charset="utf-8">
<title>Mail Search</title>
<style>
:root { color-scheme: light dark; }
* { box-sizing: border-box; }
body { font: 14px -apple-system, system-ui, sans-serif; margin: 0;
       background: #f6f6f7; color: #1a1a1a; }
@media (prefers-color-scheme: dark) {
  body { background: #1c1c1e; color: #e5e5e7; }
  header, .toolbar, .helpbox { background: #2c2c2e; }
  input, select { background: #1c1c1e; color: #e5e5e7; border-color: #444; }
  .hit:hover { background: #3a3a3c; }
  .meta { color: #98989d; }
  .pill { background: #3a3a3c; color: #e5e5e7; }
  iframe { background: #2c2c2e; }
  .from-name { color: #e5e5e7; }
  mark { background: #5b3a00; color: #ffd479; }
  kbd { background: #3a3a3c; color: #e5e5e7; border-color: #555; }
  .parsed { color: #98989d; }
}
header { position: sticky; top: 0; background: #fff;
         padding: 12px 20px 8px; border-bottom: 1px solid #d1d1d6;
         z-index: 10; }
.toprow { display: flex; gap: 12px; align-items: center; }
header h1 { font-size: 15px; margin: 0; font-weight: 600; opacity: 0.7;
            white-space: nowrap; }
input[type=search] { flex: 1; padding: 10px 14px; font-size: 15px;
       border: 1px solid #c7c7cc; border-radius: 8px; outline: none;
       background: #fff; color: #1a1a1a;
       font-family: ui-monospace, SFMono-Regular, Menlo, monospace; }
input[type=search]:focus { border-color: #0a84ff; }
select { padding: 8px 10px; font-size: 13px; border-radius: 6px;
         border: 1px solid #c7c7cc; background: #fff; color: #1a1a1a; }
.stats { font-size: 12px; opacity: 0.65; white-space: nowrap; }
.toolbar { display: flex; gap: 8px; align-items: center; margin-top: 6px;
           font-size: 12px; flex-wrap: wrap; }
.parsed { opacity: 0.7; font-family: ui-monospace, monospace; }
.helpbtn { background: none; border: 0; color: #0a84ff; cursor: pointer;
           font-size: 12px; padding: 2px 4px; }
.helpbox { display: none; margin-top: 8px; padding: 10px 14px;
           background: #fff; border: 1px solid #d1d1d6; border-radius: 8px;
           font-size: 12.5px; line-height: 1.6; }
.helpbox.show { display: block; }
.helpbox code { background: rgba(127,127,127,0.12); padding: 1px 5px;
                border-radius: 3px;
                font-family: ui-monospace, monospace; }
.helpbox b { display: inline-block; min-width: 130px; }
main { display: grid; grid-template-columns: minmax(360px, 1fr) 2fr;
       height: calc(100vh - 95px); }
.results { overflow-y: auto; border-right: 1px solid #d1d1d6; }
.viewer { overflow: hidden; display: flex; flex-direction: column; }
.hit { padding: 12px 16px; border-bottom: 1px solid #e5e5ea; cursor: pointer; }
.hit:hover { background: #f0f0f3; }
.hit.active { background: #d9eaff; }
@media (prefers-color-scheme: dark) { .hit.active { background: #003a7a; } }
.from-name { font-weight: 600; display: flex; justify-content: space-between;
             gap: 8px; align-items: center; }
.facet { font-size: 10px; opacity: 0.55; cursor: pointer;
         padding: 1px 6px; border-radius: 4px;
         background: rgba(127,127,127,0.12); }
.facet:hover { opacity: 1; background: #0a84ff; color: #fff; }
.subject { font-weight: 500; margin-top: 2px;
           overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.snippet { font-size: 12px; opacity: 0.75; margin-top: 3px;
           overflow: hidden; display: -webkit-box;
           -webkit-line-clamp: 2; -webkit-box-orient: vertical; }
.meta { font-size: 11px; color: #6c6c70; display: flex;
        justify-content: space-between; margin-top: 4px; }
.pill { background: #e5e5ea; padding: 1px 6px; border-radius: 4px;
        font-size: 10px; }
.pill.sent { background: #34c759; color: #fff; }
mark { background: #ffe066; padding: 0 2px; border-radius: 2px; }
.empty { padding: 40px 20px; text-align: center; opacity: 0.6; }
.viewer-head { padding: 14px 20px; border-bottom: 1px solid #d1d1d6;
               background: #fff; }
@media (prefers-color-scheme: dark) { .viewer-head { background: #2c2c2e; } }
.viewer-head .subj { font-weight: 600; font-size: 16px; }
.viewer-head .hdrs { font-size: 12px; opacity: 0.75; margin-top: 6px;
                     line-height: 1.5; }
.viewer-head .hdrs .addr { color: #0a84ff; cursor: pointer; }
.viewer-head .hdrs .addr:hover { text-decoration: underline; }
.viewer-actions { margin-top: 10px; display: flex; gap: 8px; }
button.act { padding: 5px 12px; border-radius: 6px; border: 1px solid #c7c7cc;
         background: #fff; cursor: pointer; font-size: 12px; }
button.act:hover { background: #f0f0f3; }
iframe { flex: 1; width: 100%; border: 0; background: #fff; }
pre.plain { flex: 1; overflow: auto; margin: 0; padding: 20px;
            white-space: pre-wrap; font: 13px ui-monospace, monospace; }
kbd { font-family: ui-monospace, monospace; font-size: 11px;
      padding: 1px 5px; border: 1px solid #c7c7cc; border-bottom-width: 2px;
      border-radius: 3px; background: #f6f6f7; }
</style>
</head>
<body>
<header>
  <div class="toprow">
    <h1 id="title">Mail Search</h1>
    <input type="search" id="q" placeholder='Bv. from:client subject:invoice after:2024-01-01' autofocus spellcheck="false">
    <select id="sort" title="Sortering">
      <option value="date">Nieuwste eerst</option>
      <option value="date_asc">Oudste eerst</option>
      <option value="rank">Relevantie</option>
    </select>
    <span class="stats" id="stats"></span>
  </div>
  <div class="toolbar">
    <button class="helpbtn" id="helpToggle">Query-syntax ▾</button>
    <span class="parsed" id="parsed"></span>
  </div>
  <div class="helpbox" id="helpbox">
    <div><b><code>from:roel</code></b> zoek in afzender (naam + adres)</div>
    <div><b><code>to:client@x.com</code></b> zoek in geadresseerden (To + Cc)</div>
    <div><b><code>subject:invoice</code></b> zoek alleen in onderwerp</div>
    <div><b><code>body:contract</code></b> zoek alleen in bericht-tekst</div>
    <div><b><code>attachment:pdf</code></b> zoek in bestandsnamen van bijlagen</div>
    <div><b><code>has:attachment</code></b> alleen mails met bijlage (of <code>has:no-attachment</code>)</div>
    <div><b><code>is:sent</code></b> alleen verzonden &nbsp; <b><code>is:received</code></b> alleen ontvangen</div>
    <div><b><code>after:2024-01-01</code></b> &nbsp; <b><code>before:2025-06-01</code></b> &nbsp; <b><code>year:2024</code></b> &nbsp; <b><code>month:2024-03</code></b></div>
    <div><b><code>"exact zin"</code></b> &nbsp; <b><code>-spam</code></b> uitsluiten &nbsp; <b><code>foo OR bar</code></b></div>
    <div style="margin-top:6px;opacity:0.7"><kbd>↑</kbd> <kbd>↓</kbd> navigeer · <kbd>Enter</kbd> open · <kbd>/</kbd> focus zoekvak</div>
  </div>
</header>
<main>
  <div class="results" id="results"><div class="empty">Typ iets om te zoeken</div></div>
  <div class="viewer" id="viewer"><div class="empty">Selecteer een resultaat</div></div>
</main>
<script>
const q = document.getElementById('q');
const sortSel = document.getElementById('sort');
const results = document.getElementById('results');
const viewer = document.getElementById('viewer');
const stats = document.getElementById('stats');
const parsed = document.getElementById('parsed');
const helpToggle = document.getElementById('helpToggle');
const helpbox = document.getElementById('helpbox');
const titleEl = document.getElementById('title');
let activeId = null;
let timer = null;
let lastHits = [];
let cursor = -1;

fetch('/api/stats').then(r => r.json()).then(d => {
  if (d.backend) titleEl.textContent = 'Mail Search · ' + d.backend;
});

helpToggle.addEventListener('click', () => helpbox.classList.toggle('show'));
q.addEventListener('input', () => { clearTimeout(timer); timer = setTimeout(search, 180); });
sortSel.addEventListener('change', search);

document.addEventListener('keydown', e => {
  if (e.key === '/' && document.activeElement !== q) {
    e.preventDefault(); q.focus(); q.select();
  } else if (document.activeElement === q && (e.key === 'ArrowDown' || e.key === 'ArrowUp')) {
    if (!lastHits.length) return;
    e.preventDefault();
    cursor = Math.max(0, Math.min(lastHits.length - 1,
                                  cursor + (e.key === 'ArrowDown' ? 1 : -1)));
    const el = results.children[cursor];
    if (el) { openMail(el.dataset.id, el); el.scrollIntoView({block:'nearest'}); }
  } else if (document.activeElement === q && e.key === 'Enter') {
    if (cursor < 0 && lastHits.length) {
      cursor = 0;
      const el = results.children[0];
      if (el) openMail(el.dataset.id, el);
    }
  }
});

const params = new URLSearchParams(location.search);
if (params.get('q')) { q.value = params.get('q'); search(); }

async function search() {
  const term = q.value.trim();
  cursor = -1;
  if (!term) {
    results.innerHTML = '<div class="empty">Typ iets om te zoeken</div>';
    stats.textContent = ''; parsed.textContent = ''; lastHits = []; return;
  }
  stats.textContent = 'zoeken …';
  const t0 = performance.now();
  const url = '/api/search?q=' + encodeURIComponent(term)
            + '&sort=' + encodeURIComponent(sortSel.value);
  const r = await fetch(url);
  const data = await r.json();
  const ms = Math.round(performance.now() - t0);
  if (data.error) {
    results.innerHTML = '<div class="empty">⚠ ' + esc(data.error) + '</div>';
    stats.textContent = ''; parsed.textContent = ''; lastHits = []; return;
  }
  lastHits = data.hits;
  stats.textContent = `${data.total.toLocaleString('nl')} treffers · ${ms}ms`;
  parsed.textContent = data.parsed ? 'Parsed: ' + data.parsed : '';
  if (data.hits.length === 0) {
    results.innerHTML = '<div class="empty">Geen resultaten</div>'; return;
  }
  results.innerHTML = data.hits.map(h => {
    const sender = h.from_name || h.from_addr || '(onbekend)';
    const senderQ = h.from_addr || h.from_name || '';
    return `
    <div class="hit" data-id="${h.id}">
      <div class="from-name">
        <span>${esc(sender)}</span>
        ${senderQ ? `<span class="facet" data-add='from:"${esc(senderQ)}"'>+from</span>` : ''}
      </div>
      <div class="subject">${esc(h.subject || '(geen onderwerp)')}</div>
      <div class="snippet">${h.snippet}</div>
      <div class="meta">
        <span>${esc(h.date)}</span>
        <span>
          ${h.is_sent ? '<span class="pill sent">verzonden</span> ' : ''}
          ${h.has_attachments ? '<span class="pill">📎</span>' : ''}
        </span>
      </div>
    </div>`;
  }).join('');
  results.querySelectorAll('.hit').forEach((el, i) => {
    el.addEventListener('click', ev => {
      if (ev.target.classList.contains('facet')) return;
      cursor = i; openMail(el.dataset.id, el);
    });
  });
  results.querySelectorAll('.facet').forEach(el => {
    el.addEventListener('click', ev => {
      ev.stopPropagation();
      q.value = (q.value + ' ' + el.dataset.add).trim();
      search();
    });
  });
}

async function openMail(id, el) {
  document.querySelectorAll('.hit.active').forEach(e => e.classList.remove('active'));
  el.classList.add('active');
  activeId = id;
  viewer.innerHTML = '<div class="empty">Laden …</div>';
  const r = await fetch('/api/view?id=' + id);
  const data = await r.json();
  const hdrs = data.headers.map(([k,v]) => {
    const fld = headerToField(k);
    const vEsc = esc(v);
    const clickable = fld
      ? vEsc.replace(/([\w.+\-]+@[\w.\-]+)/g,
                    `<span class="addr" data-field="${fld}" data-val="$1">$1</span>`)
      : vEsc;
    return `<div><b>${esc(k)}:</b> ${clickable}</div>`;
  }).join('');
  const bodyEl = data.is_html
    ? `<iframe sandbox srcdoc="${esc(data.body)}"></iframe>`
    : `<pre class="plain">${esc(data.body)}</pre>`;
  viewer.innerHTML = `
    <div class="viewer-head">
      <div class="subj">${esc(data.subject)}</div>
      <div class="hdrs">${hdrs}</div>
      <div class="viewer-actions">
        <button class="act" onclick="openInOutlook(${id})">${esc(data.open_label || 'Open')}</button>
      </div>
    </div>
    ${bodyEl}
  `;
  viewer.querySelectorAll('.addr').forEach(el => {
    el.addEventListener('click', () => {
      q.value = (q.value + ' ' + el.dataset.field + ':' + el.dataset.val).trim();
      search();
    });
  });
}

function headerToField(name) {
  const n = name.toLowerCase();
  if (n === 'from') return 'from';
  if (n === 'to' || n === 'cc') return 'to';
  return null;
}

function openInOutlook(id) { fetch('/api/open?id=' + id); }

function esc(s) {
  return String(s ?? '').replace(/[&<>"']/g, c =>
    ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}
</script>
</body>
</html>
"""


# ---------------------------------------------------------------------------
# Query parsing
# ---------------------------------------------------------------------------

FTS_FIELDS = {
    "from": "from_", "sender": "from_",
    "to": "to_", "cc": "to_", "recipient": "to_",
    "subject": "subject", "subj": "subject", "title": "subject",
    "body": "body", "text": "body",
    "attachment": "attachments", "attach": "attachments",
    "file": "attachments", "filename": "attachments",
}
FTS_RESERVED = {"AND", "OR", "NOT", "NEAR"}


def _tokenize(raw: str):
    i = 0
    n = len(raw)
    while i < n:
        if raw[i].isspace():
            i += 1
            continue
        neg = False
        if raw[i] == "-":
            neg = True
            i += 1
            if i >= n or raw[i].isspace():
                continue
        if (raw[i:i + 2].upper() == "OR"
                and (i + 2 == n or raw[i + 2].isspace())):
            yield (False, None, "OR", False)
            i += 2
            continue
        m = re.match(r"([A-Za-z_]+):", raw[i:])
        field = None
        if m:
            field = m.group(1).lower()
            i += m.end()
            if i >= n or raw[i].isspace():
                continue
        if raw[i] == '"':
            j = raw.find('"', i + 1)
            if j == -1:
                j = n
            value = raw[i + 1:j]
            i = j + 1
            quoted = True
        else:
            j = i
            while j < n and not raw[j].isspace():
                j += 1
            value = raw[i:j]
            i = j
            quoted = False
        if value:
            yield (neg, field, value, quoted)


def _date_to_ts(s: str, end_of_day: bool = False) -> int | None:
    for fmt, has_d, has_m in (("%Y-%m-%d", True, True),
                              ("%Y-%m", False, True),
                              ("%Y", False, False)):
        try:
            dt = datetime.strptime(s, fmt)
            break
        except ValueError:
            continue
    else:
        return None
    if end_of_day:
        if not has_m:
            dt = dt.replace(month=12, day=31, hour=23, minute=59, second=59)
        elif not has_d:
            if dt.month == 12:
                nxt = dt.replace(year=dt.year + 1, month=1)
            else:
                nxt = dt.replace(month=dt.month + 1)
            from datetime import timedelta
            dt = nxt - timedelta(seconds=1)
        else:
            dt = dt.replace(hour=23, minute=59, second=59)
    return int(dt.timestamp())


def _fts_escape_word(w: str) -> str:
    return re.sub(r'[^\w@.\-]', '', w)


def parse_query(raw: str):
    fts_parts: list[str] = []
    sql_clauses: list[str] = []
    sql_params: list = []
    summary: list[str] = []
    negatives: list[str] = []
    pending_or = False

    def add_fts(expr: str):
        nonlocal pending_or
        if not expr:
            return
        if fts_parts:
            fts_parts.append("OR" if pending_or else "AND")
        fts_parts.append(expr)
        pending_or = False

    for neg, field, value, quoted in _tokenize(raw):
        if field is None and value == "OR":
            pending_or = True
            summary.append("OR")
            continue

        if field == "has":
            v = value.lower()
            if v in ("attachment", "attach", "att", "file", "files"):
                sql_clauses.append("m.has_attachments = 1")
                summary.append("has:attachment")
            elif v in ("no-attachment", "noattachment", "no-attach", "none"):
                sql_clauses.append("m.has_attachments = 0")
                summary.append("has:no-attachment")
            continue

        if field == "is":
            v = value.lower()
            if v in ("sent", "outgoing", "outbox"):
                sql_clauses.append("m.is_sent = 1")
                summary.append("is:sent")
            elif v in ("received", "incoming", "inbox"):
                sql_clauses.append("m.is_sent = 0")
                summary.append("is:received")
            continue

        if field in ("after", "since"):
            ts = _date_to_ts(value, end_of_day=False)
            if ts is not None:
                sql_clauses.append("m.sent_ts >= ?")
                sql_params.append(ts)
                summary.append(f"after:{value}")
            continue

        if field in ("before", "until"):
            ts = _date_to_ts(value, end_of_day=False)
            if ts is not None:
                sql_clauses.append("m.sent_ts < ?")
                sql_params.append(ts)
                summary.append(f"before:{value}")
            continue

        if field in ("on", "date", "year", "month"):
            ts_lo = _date_to_ts(value, end_of_day=False)
            ts_hi = _date_to_ts(value, end_of_day=True)
            if ts_lo is not None and ts_hi is not None:
                sql_clauses.append("m.sent_ts BETWEEN ? AND ?")
                sql_params.extend([ts_lo, ts_hi])
                summary.append(f"{field}:{value}")
            continue

        col = FTS_FIELDS.get(field) if field else None
        if quoted:
            val_expr = '"' + value.replace('"', "") + '"'
        else:
            cleaned = _fts_escape_word(value)
            if not cleaned:
                continue
            if cleaned.upper() in FTS_RESERVED:
                val_expr = f'"{cleaned}"'
            else:
                val_expr = f'"{cleaned}"*'

        if col:
            piece = f'{col}:{val_expr}'
            summary.append(f"{field}:{value}")
        else:
            piece = val_expr
            summary.append(value)

        if neg:
            piece = f'NOT {piece}'
            summary[-1] = "-" + summary[-1]

        if neg:
            if not fts_parts:
                negatives.append(piece[4:])
                continue
            pending_or = False
            fts_parts.append(piece)
        else:
            add_fts(piece)

    excluded_fts = ""
    if negatives:
        if fts_parts:
            for ng in negatives:
                fts_parts.append("NOT")
                fts_parts.append(ng)
        else:
            excluded_fts = " OR ".join(negatives)

    return (" ".join(fts_parts).strip(), sql_clauses, sql_params,
            excluded_fts, " ".join(summary), None)


# ---------------------------------------------------------------------------
# Search execution
# ---------------------------------------------------------------------------

def search(conn: sqlite3.Connection, raw_q: str, sort: str = "date",
           limit: int = 80):
    (fts_match, sql_clauses, sql_params, excluded_fts,
     parsed_summary, err) = parse_query(raw_q)
    if err:
        return {"total": 0, "hits": [], "error": err, "parsed": parsed_summary}
    if not fts_match and not sql_clauses:
        return {"total": 0, "hits": [], "parsed": ""}

    select_cols = (
        "m.id, m.subject, m.from_name, m.from_addr, m.sent_str, m.sent_ts, "
        "m.has_attachments, m.is_sent, m.body_preview"
    )
    if fts_match:
        snip = "snippet(messages_fts, -1, '<mark>', '</mark>', '…', 14) AS snip"
        base = ("FROM messages_fts f JOIN messages m ON m.id=f.rowid "
                "WHERE messages_fts MATCH ?")
        params = [fts_match]
    else:
        snip = "substr(m.body_preview, 1, 200) AS snip"
        base = "FROM messages m WHERE 1=1"
        params = []

    if sql_clauses:
        base += " AND " + " AND ".join(sql_clauses)
        params.extend(sql_params)
    if excluded_fts and not fts_match:
        base += (" AND m.id NOT IN "
                 "(SELECT rowid FROM messages_fts WHERE messages_fts MATCH ?)")
        params.append(excluded_fts)

    try:
        total = conn.execute(f"SELECT count(*) {base}", params).fetchone()[0]
    except sqlite3.OperationalError as e:
        return {"total": 0, "hits": [],
                "error": f"FTS-fout: {e}", "parsed": parsed_summary}

    if sort == "rank" and fts_match:
        order = "ORDER BY bm25(messages_fts) ASC, m.sent_ts DESC"
    elif sort == "date_asc":
        order = "ORDER BY m.sent_ts ASC"
    else:
        order = "ORDER BY m.sent_ts DESC"

    rows = conn.execute(
        f"SELECT {select_cols}, {snip} {base} {order} LIMIT ?",
        params + [limit],
    ).fetchall()

    hits = []
    for r in rows:
        snippet_text = (r[9] if r[9] is not None
                        else html.escape(r[8] or "")[:200])
        date_str = r[4] or (
            datetime.fromtimestamp(r[5]).strftime("%Y-%m-%d %H:%M")
            if r[5] else "")
        hits.append({
            "id": r[0],
            "subject": r[1],
            "from_name": r[2],
            "from_addr": r[3],
            "date": date_str,
            "has_attachments": bool(r[6]),
            "is_sent": bool(r[7]),
            "snippet": snippet_text,
        })
    return {"total": total, "hits": hits, "parsed": parsed_summary}


def get_message(conn: sqlite3.Connection, mid: int):
    return conn.execute(
        "SELECT source_id, subject, from_name, from_addr, "
        "to_display, to_emails, cc_display, cc_emails, "
        "sent_str, body_html, body_kind, web_link, raw_eml "
        "FROM messages WHERE id=?",
        (mid,),
    ).fetchone()


# ---------------------------------------------------------------------------
# Open-in-app
# ---------------------------------------------------------------------------

def _detect_outlook_mac() -> bool:
    return os.path.isdir("/Applications/Microsoft Outlook.app")


def open_message(m) -> dict:
    source_id = m[0] or ""
    web_link = m[11]
    raw_eml = m[12]

    if source_id.startswith("outlook:"):
        try:
            from backends import outlook_local
            return outlook_local.open_item(source_id)
        except Exception as e:
            return {"ok": False, "error": str(e)}

    if source_id.startswith("outlook_mac:"):
        try:
            from backends import outlook_mac
            return outlook_mac.open_item(source_id)
        except Exception as e:
            return {"ok": False, "error": str(e)}

    if source_id.startswith("file:"):
        file_path = source_id[len("file:"):]
        if not os.path.exists(file_path):
            return {"ok": False, "error": "bestand niet meer aanwezig"}
        if sys.platform == "darwin":
            subprocess.Popen(["open", file_path])
        elif sys.platform == "win32":
            os.startfile(file_path)  # noqa: SIM115
        else:
            subprocess.Popen(["xdg-open", file_path])
        return {"ok": True, "kind": "file", "target": file_path}

    if web_link:
        if sys.platform == "darwin":
            subprocess.Popen(["open", web_link])
        elif sys.platform == "win32":
            os.startfile(web_link)  # noqa: SIM115
        else:
            subprocess.Popen(["xdg-open", web_link])
        return {"ok": True, "kind": "url", "target": web_link}

    if raw_eml:
        os.makedirs(EML_CACHE, exist_ok=True)
        source_id_safe = re.sub(r"[^\w-]", "_", m[0])[:80] or "message"
        out = os.path.join(EML_CACHE, source_id_safe + ".eml")
        with open(out, "wb") as fh:
            fh.write(raw_eml if isinstance(raw_eml, (bytes, bytearray))
                     else raw_eml.encode("utf-8", "replace"))
        if sys.platform == "darwin":
            if _detect_outlook_mac():
                subprocess.Popen(["open", "-a", "Microsoft Outlook", out])
            else:
                subprocess.Popen(["open", out])
        elif sys.platform == "win32":
            os.startfile(out)  # noqa: SIM115
        else:
            subprocess.Popen(["xdg-open", out])
        return {"ok": True, "kind": "eml", "target": out}

    return {"ok": False, "error": "no opener data"}


# ---------------------------------------------------------------------------
# HTTP handler
# ---------------------------------------------------------------------------

class Handler(BaseHTTPRequestHandler):
    server_version = "MailSearchAnywhere/1.0"

    def log_message(self, fmt, *args):
        return

    def _send_json(self, data, status=200):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_html(self, body: str, status=200):
        data = body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):  # noqa: N802
        url = urllib.parse.urlparse(self.path)
        qs = urllib.parse.parse_qs(url.query)
        conn = sqlite3.connect(DB_PATH)
        try:
            if url.path == "/":
                self._send_html(INDEX_HTML)
            elif url.path == "/api/search":
                term = (qs.get("q") or [""])[0]
                sort = (qs.get("sort") or ["date"])[0]
                self._send_json(search(conn, term, sort=sort))
            elif url.path == "/api/view":
                mid = int((qs.get("id") or ["0"])[0])
                m = get_message(conn, mid)
                if not m:
                    self._send_json({"error": "not found"}, status=404)
                    return
                source_id = m[0] or ""
                is_file = source_id.startswith("file:")
                if is_file:
                    file_path = source_id[len("file:"):]
                    headers = [
                        ("Bestand", m[1] or ""),
                        ("Folder", m[4] or m[2] or ""),
                        ("Type", m[3] or ""),
                        ("Pad", file_path),
                        ("Gewijzigd", m[8] or ""),
                    ]
                    open_label = "Open bestand"
                else:
                    headers = []
                    for label, val in (
                        ("From", f"{m[2]} <{m[3]}>" if m[3] else m[2]),
                        ("To", m[4]),
                        ("Cc", m[6]),
                        ("Date", m[8]),
                        ("Subject", m[1]),
                    ):
                        if val:
                            headers.append((label, val))
                    open_label = "Open in mail-app"
                self._send_json({
                    "subject": m[1] or "(geen onderwerp)",
                    "headers": [h for h in headers if h[1]],
                    "body": m[9] or "",
                    "is_html": (m[10] == "html"),
                    "open_label": open_label,
                })
            elif url.path == "/api/open":
                mid = int((qs.get("id") or ["0"])[0])
                m = get_message(conn, mid)
                if not m:
                    self._send_json({"ok": False}, status=404)
                else:
                    self._send_json(open_message(m))
            elif url.path == "/api/stats":
                count = conn.execute("SELECT COUNT(*) FROM messages").fetchone()[0]
                backend = conn.execute(
                    "SELECT value FROM sync_state WHERE key='backend'"
                ).fetchone()
                user = conn.execute(
                    "SELECT value FROM sync_state WHERE key='user_email'"
                ).fetchone()
                self._send_json({
                    "count": count,
                    "backend": (backend[0] if backend else None),
                    "user": (user[0] if user else None),
                })
            else:
                self.send_response(404)
                self.end_headers()
        finally:
            conn.close()


PID_FILE = os.path.join(os.path.dirname(DB_PATH), "server.pid")


def _write_pid_file() -> None:
    try:
        with open(PID_FILE, "w") as fh:
            fh.write(str(os.getpid()))
    except OSError as e:
        print(f"Kon PID-bestand niet schrijven: {e}")


def _cleanup_pid_file() -> None:
    try:
        os.remove(PID_FILE)
    except OSError:
        pass


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--host", default="127.0.0.1")
    args = ap.parse_args()
    if not os.path.exists(DB_PATH):
        print(f"DB not found at {DB_PATH}. Run: python3 sync.py")
        return
    srv = ThreadingHTTPServer((args.host, args.port), Handler)
    print(f"Mail Search running at http://{args.host}:{args.port}")
    print("Stop with Ctrl-C")

    _write_pid_file()

    import signal as _sig

    def _stop(*_a):
        _cleanup_pid_file()
        try:
            srv.shutdown()
        except Exception:
            pass
        sys.exit(0)

    try:
        _sig.signal(_sig.SIGTERM, _stop)
    except (ValueError, AttributeError):
        pass

    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nBye")
    finally:
        _cleanup_pid_file()


if __name__ == "__main__":
    main()
