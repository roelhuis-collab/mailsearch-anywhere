"""Stop the background search server."""
from __future__ import annotations

import os
import signal
import subprocess
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from backends.common import DATA_DIR  # noqa: E402

PID_FILE = DATA_DIR / "server.pid"


def main() -> None:
    if not PID_FILE.exists():
        print("Geen actieve server gevonden.")
        if sys.platform == "win32":
            time.sleep(2)
        return
    try:
        pid = int(PID_FILE.read_text().strip())
    except (ValueError, OSError):
        print("PID-bestand corrupt — verwijderen.")
        try:
            PID_FILE.unlink()
        except OSError:
            pass
        return
    try:
        if os.name == "nt":
            subprocess.run(
                ["taskkill", "/PID", str(pid), "/F", "/T"],
                capture_output=True,
            )
        else:
            os.kill(pid, signal.SIGTERM)
        print(f"Zoekmachine gestopt (PID {pid}).")
    except (OSError, ProcessLookupError):
        print(f"PID {pid} draaide al niet meer.")
    try:
        PID_FILE.unlink()
    except OSError:
        pass
    if sys.platform == "win32":
        time.sleep(2)


if __name__ == "__main__":
    main()
