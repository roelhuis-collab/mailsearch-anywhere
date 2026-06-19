"""File-system backend: index text content of documents in a folder tree.

Supports: PDF, Word (.docx), Excel (.xlsx/.xlsm), plain text (.txt, .md,
.csv, .log, .rst, .tsv), HTML (.html, .htm, .xhtml), and RTF (.rtf).

Schema mapping (so the same UI works):
    subject      → file name (e.g. "rapport_2024.pdf")
    from_name    → folder path relative to the index root
    from_addr    → file extension without dot (e.g. "pdf")
    sent_ts      → file mtime
    body_html    → extracted text (plain)
    web_link     → empty (the open-handler uses the file path)

So `subject:rapport`, `from:pdf`, `path:projects/clientx`, `body:contract`,
`after:2024-01-01`, `year:2024` all work as expected.
"""
from __future__ import annotations

import contextlib
import io
import json
import logging
import os
import time
import warnings
from datetime import datetime
from pathlib import Path

from backends.common import (open_db, get_state, set_state, strip_html, upsert)

# Silence pypdf's noisy per-page logs about malformed PDF objects.
# These are not errors — pypdf recovers and continues — but they spam stdout.
logging.getLogger("pypdf").setLevel(logging.ERROR)
logging.getLogger("pypdf._reader").setLevel(logging.ERROR)
logging.getLogger("pypdf.generic").setLevel(logging.ERROR)
warnings.filterwarnings("ignore", module="pypdf")

TEXT_EXTS = {".txt", ".md", ".markdown", ".csv", ".tsv", ".log",
             ".rst", ".ini", ".toml", ".yaml", ".yml", ".json"}
HTML_EXTS = {".html", ".htm", ".xhtml"}
PDF_EXTS = {".pdf"}
DOCX_EXTS = {".docx"}
DOC_EXTS = {".doc"}            # macOS only via `textutil`
XLSX_EXTS = {".xlsx", ".xlsm"}
XLS_EXTS = {".xls"}
PPTX_EXTS = {".pptx", ".pptm"}
RTF_EXTS = {".rtf"}
SUPPORTED_EXTS = (TEXT_EXTS | HTML_EXTS | PDF_EXTS
                  | DOCX_EXTS | DOC_EXTS
                  | XLSX_EXTS | XLS_EXTS
                  | PPTX_EXTS | RTF_EXTS)

SKIP_DIRS = {
    ".git", ".svn", ".hg", ".venv", "venv", "env",
    "node_modules", "__pycache__", ".cache", ".npm", ".gradle",
    ".Trash", ".idea", ".vscode", ".tox",
    "build", "dist", "target", ".next", ".turbo",
}

MAX_FILE_SIZE = 50 * 1024 * 1024
MAX_TEXT_LEN = 200_000


def _read_text(path: Path) -> str:
    try:
        with open(path, "r", encoding="utf-8", errors="replace") as fh:
            return fh.read(MAX_TEXT_LEN + 1)
    except Exception:
        return ""


def _read_html(path: Path) -> str:
    return strip_html(_read_text(path))


def _read_pdf(path: Path) -> str:
    try:
        from pypdf import PdfReader
    except ImportError:
        return ""
    # Eat any stray stdout/stderr writes pypdf may emit on malformed PDFs.
    sink = io.StringIO()
    try:
        with contextlib.redirect_stderr(sink), contextlib.redirect_stdout(sink):
            reader = PdfReader(str(path), strict=False)
            parts: list[str] = []
            total = 0
            for page in reader.pages:
                try:
                    t = page.extract_text() or ""
                except Exception:
                    t = ""
                parts.append(t)
                total += len(t)
                if total > MAX_TEXT_LEN:
                    break
        return "\n".join(parts)
    except Exception:
        return ""


def _read_docx(path: Path) -> str:
    try:
        from docx import Document
    except ImportError:
        return ""
    try:
        doc = Document(str(path))
        return "\n".join(p.text for p in doc.paragraphs)
    except Exception:
        return ""


def _read_xlsx(path: Path) -> str:
    try:
        from openpyxl import load_workbook
    except ImportError:
        return ""
    try:
        wb = load_workbook(str(path), read_only=True, data_only=True)
        parts: list[str] = []
        total = 0
        for ws in wb.worksheets:
            parts.append(f"\n[Sheet: {ws.title}]")
            for row in ws.iter_rows(values_only=True):
                cells = " | ".join(str(c) for c in row if c is not None)
                if cells:
                    parts.append(cells)
                    total += len(cells)
                    if total > MAX_TEXT_LEN:
                        return "\n".join(parts)
        return "\n".join(parts)
    except Exception:
        return ""


def _read_rtf(path: Path) -> str:
    try:
        from striprtf.striprtf import rtf_to_text
    except ImportError:
        return ""
    try:
        with open(path, "r", encoding="utf-8", errors="replace") as fh:
            return rtf_to_text(fh.read())
    except Exception:
        return ""


def _read_pptx(path: Path) -> str:
    try:
        from pptx import Presentation
    except ImportError:
        return ""
    try:
        prs = Presentation(str(path))
        parts: list[str] = []
        total = 0
        for slide in prs.slides:
            for shape in slide.shapes:
                if not getattr(shape, "has_text_frame", False):
                    continue
                for para in shape.text_frame.paragraphs:
                    line = "".join(run.text for run in para.runs)
                    if line:
                        parts.append(line)
                        total += len(line)
                        if total > MAX_TEXT_LEN:
                            return "\n".join(parts)
        return "\n".join(parts)
    except Exception:
        return ""


def _read_xls(path: Path) -> str:
    try:
        import xlrd
    except ImportError:
        return ""
    try:
        wb = xlrd.open_workbook(str(path), on_demand=True)
        parts: list[str] = []
        total = 0
        for name in wb.sheet_names():
            sh = wb.sheet_by_name(name)
            parts.append(f"\n[Sheet: {name}]")
            for r in range(sh.nrows):
                row = sh.row_values(r)
                cells = " | ".join(str(c) for c in row
                                   if c not in (None, ""))
                if cells:
                    parts.append(cells)
                    total += len(cells)
                    if total > MAX_TEXT_LEN:
                        return "\n".join(parts)
            wb.unload_sheet(name)
        return "\n".join(parts)
    except Exception:
        return ""


def _read_doc(path: Path) -> str:
    """Old Word .doc — macOS uses the built-in `textutil`. Other OSes skip."""
    import subprocess
    import sys as _sys
    if _sys.platform == "darwin":
        try:
            out = subprocess.run(
                ["textutil", "-convert", "txt", "-stdout", str(path)],
                capture_output=True, timeout=60,
            )
            if out.returncode == 0:
                return out.stdout.decode("utf-8", "replace")[:MAX_TEXT_LEN]
        except Exception:
            pass
    return ""


def extract_text(path: Path) -> str:
    ext = path.suffix.lower()
    if ext in TEXT_EXTS:
        return _read_text(path)
    if ext in HTML_EXTS:
        return _read_html(path)
    if ext in PDF_EXTS:
        return _read_pdf(path)
    if ext in DOCX_EXTS:
        return _read_docx(path)
    if ext in DOC_EXTS:
        return _read_doc(path)
    if ext in XLSX_EXTS:
        return _read_xlsx(path)
    if ext in XLS_EXTS:
        return _read_xls(path)
    if ext in PPTX_EXTS:
        return _read_pptx(path)
    if ext in RTF_EXTS:
        return _read_rtf(path)
    return ""


def _file_row(path: Path, root: Path, text: str) -> tuple[dict, str]:
    st = path.stat()
    try:
        rel_dir = str(path.parent.relative_to(root))
    except ValueError:
        rel_dir = str(path.parent)
    ext = path.suffix.lower().lstrip(".") or "(geen)"
    mtime = int(st.st_mtime)
    row = {
        "source_id": "file:" + str(path),
        "internet_message_id": "",
        "subject": path.name[:500],
        "from_name": rel_dir[:200],
        "from_addr": ext[:200],
        "to_display": "",
        "to_emails": "",
        "cc_display": "",
        "cc_emails": "",
        "sent_ts": mtime,
        "sent_str": datetime.fromtimestamp(mtime).strftime(
            "%Y-%m-%d %H:%M"),
        "received_ts": mtime,
        "last_modified_ts": mtime,
        "attachment_names": ext,
        "has_attachments": 0,
        "body_preview": (text or "")[:400],
        "body_html": (text or "")[:MAX_TEXT_LEN],
        "body_kind": "text",
        "web_link": "",
        "raw_eml": None,
        "folder": rel_dir[:200],
        "is_sent": 0,
    }
    return row, (text or "")[:MAX_TEXT_LEN]


def sync(config: dict, limit: int | None = None) -> None:
    cfg = config.get("files", {}) or {}
    root_str = cfg.get("root")
    if not root_str:
        raise RuntimeError(
            "Geen folder geconfigureerd. Verwijder config.json en draai setup."
        )
    root = Path(root_str).expanduser().resolve()
    if not root.is_dir():
        raise RuntimeError(f"Folder bestaat niet: {root}")

    conn = open_db()
    set_state(conn, "backend", "files")
    set_state(conn, "files_root", str(root))

    try:
        last_mtime: dict[str, int] = json.loads(
            get_state(conn, "files_mtime") or "{}"
        )
    except Exception:
        last_mtime = {}

    inserted = updated = unchanged = 0
    started = time.time()
    last_report = started
    print(f"Indexeren van {root} …", flush=True)

    try:
        for dirpath, dirnames, filenames in os.walk(root):
            dirnames[:] = [
                d for d in dirnames
                if not d.startswith(".") and d not in SKIP_DIRS
            ]
            for fn in filenames:
                if fn.startswith("."):
                    continue
                p = Path(dirpath) / fn
                ext = p.suffix.lower()
                if ext not in SUPPORTED_EXTS:
                    continue
                try:
                    st = p.stat()
                except OSError:
                    continue
                if st.st_size > MAX_FILE_SIZE:
                    continue
                mtime = int(st.st_mtime)
                key = str(p)
                if last_mtime.get(key) == mtime:
                    unchanged += 1
                    continue
                text = extract_text(p)
                row, body_text = _file_row(p, root, text)
                with conn:
                    act = upsert(conn, row, body_text)
                if act == "insert":
                    inserted += 1
                else:
                    updated += 1
                last_mtime[key] = mtime
                done = inserted + updated
                # Report at least every 2 seconds OR every 50 files,
                # whichever comes first — keeps the UI feeling alive.
                now = time.time()
                if done % 50 == 0 or (now - last_report) >= 2:
                    elapsed = now - started
                    rate = done / max(elapsed, 0.001)
                    try:
                        rel = str(p.parent.relative_to(root))
                    except ValueError:
                        rel = str(p.parent)
                    print(f"  {done} verwerkt · ongewijzigd={unchanged} · "
                          f"{rate:.0f}/s · {rel}/{p.name}",
                          flush=True)
                    set_state(conn, "files_mtime", json.dumps(last_mtime))
                    last_report = now
                if limit and done >= limit:
                    raise StopIteration
    except StopIteration:
        print("Limit reached.")
    except KeyboardInterrupt:
        print("\nInterrupted — progress saved.")

    set_state(conn, "files_mtime", json.dumps(last_mtime))
    conn.execute("PRAGMA optimize")
    conn.execute("INSERT INTO messages_fts(messages_fts) VALUES('optimize')")
    conn.close()
    dur = (time.time() - started) / 60
    print(f"\nDone — inserted={inserted}, updated={updated}, "
          f"unchanged={unchanged}, in {dur:.1f}min")
