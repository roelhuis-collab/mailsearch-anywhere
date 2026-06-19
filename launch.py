"""Cross-platform launcher.

What it does:
  1. If the search server is already running, just open the browser and exit.
  2. Otherwise: run setup.py (first time only), sync.py, then spawn server.py
     **detached** so the cmd/terminal window can be closed without killing
     the server.
  3. Wait for the server to come up, open the browser, print a clear "you
     may close this window" banner.

Stop the background server with stop.command / stop.bat.
"""
from __future__ import annotations

import os
import subprocess
import sys
import time
import urllib.request
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

from backends.common import CONFIG_PATH, DATA_DIR  # noqa: E402

PORT = 8765
URL = f"http://127.0.0.1:{PORT}/"
PID_FILE = DATA_DIR / "server.pid"
LOG_FILE = DATA_DIR / "server.log"


def is_server_running() -> bool:
    try:
        with urllib.request.urlopen(URL, timeout=1.5) as r:
            return r.status == 200
    except Exception:
        return False


def cleanup_stale_pid() -> None:
    if PID_FILE.exists() and not is_server_running():
        try:
            PID_FILE.unlink()
        except OSError:
            pass


def open_browser() -> None:
    try:
        if sys.platform == "darwin":
            subprocess.Popen(["open", URL])
        elif sys.platform == "win32":
            os.startfile(URL)  # noqa: SIM115
        else:
            subprocess.Popen(["xdg-open", URL])
    except Exception as e:
        print(f"Kon browser niet automatisch openen: {e}")
        print(f"Open zelf: {URL}")


def _self_call(mode_flag: str, script_name: str) -> list[str]:
    """Build a subprocess argv: PyInstaller bundle uses the exe with a flag,
    dev mode runs `python <script>`."""
    if getattr(sys, "frozen", False):
        return [sys.executable, mode_flag]
    return [sys.executable, str(HERE / script_name)]


def launch_server_detached() -> None:
    log_fh = open(LOG_FILE, "ab")
    cmd = _self_call("--server", "server.py")

    if sys.platform == "win32":
        # Prefer pythonw.exe when running in dev mode (no console).
        # In bundled mode, sys.executable is already the windowed exe.
        if not getattr(sys, "frozen", False):
            pyw = Path(cmd[0]).with_name("pythonw.exe")
            if pyw.exists():
                cmd[0] = str(pyw)
        DETACHED_PROCESS = 0x00000008
        CREATE_NEW_PROCESS_GROUP = 0x00000200
        CREATE_NO_WINDOW = 0x08000000
        subprocess.Popen(
            cmd,
            cwd=str(HERE),
            stdout=log_fh,
            stderr=log_fh,
            stdin=subprocess.DEVNULL,
            creationflags=(DETACHED_PROCESS
                           | CREATE_NEW_PROCESS_GROUP
                           | CREATE_NO_WINDOW),
            close_fds=False,
        )
    else:
        subprocess.Popen(
            cmd,
            cwd=str(HERE),
            stdout=log_fh,
            stderr=log_fh,
            stdin=subprocess.DEVNULL,
            start_new_session=True,
            close_fds=True,
        )
    log_fh.close()


def main() -> None:
    os.chdir(HERE)

    # Already running? Just open the URL.
    if is_server_running():
        print("Zoekmachine draait al — browser openen …")
        open_browser()
        return

    cleanup_stale_pid()

    # First-time setup
    if not CONFIG_PATH.exists():
        print()
        subprocess.check_call(_self_call("--setup", "setup.py"))

    # Sync
    print()
    print("=" * 60)
    print("  LAAT DIT VENSTER OPEN tijdens de eerste sync")
    print("  (eerste keer 15-30 min, daarna seconden)")
    print("=" * 60)
    print()
    rc = subprocess.call(_self_call("--sync", "sync.py"))
    if rc != 0:
        print()
        print(f"Sync eindigde met code {rc} — server wordt toch gestart.")

    # Launch server detached
    print()
    print("Zoekmachine starten in de achtergrond …")
    launch_server_detached()

    # Wait for it to come up
    for _ in range(20):
        time.sleep(0.5)
        if is_server_running():
            break

    if not is_server_running():
        print()
        print("⚠ Server reageert niet binnen 10s. Check de log:")
        print(f"   {LOG_FILE}")
        print("Probeer opnieuw door dit venster te sluiten en start opnieuw te draaien.")
        if sys.platform == "win32":
            time.sleep(10)
        return

    open_browser()
    print()
    print("=" * 60)
    print(f"  Zoekmachine draait op {URL}")
    print("=" * 60)
    print()
    print("  ✓ De server draait nu in de ACHTERGROND.")
    print("  ✓ Veilig om dit venster te sluiten.")
    print()
    print("  Stoppen: dubbelklik 'stop.command' (Mac) of 'stop.bat' (Windows).")
    print("  Updaten: dubbelklik 'start' nogmaals — incrementele sync.")
    print()

    if sys.platform == "win32":
        # Auto-close cmd window after a short pause so the user reads above.
        print("Dit venster sluit over 10 seconden …")
        time.sleep(10)


if __name__ == "__main__":
    main()
