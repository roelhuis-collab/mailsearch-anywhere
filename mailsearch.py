"""Single entry point for the Mail Search bundled executable.

Modes (selected by first argv after the program name):
    (no args)   launch flow — setup if needed, sync, start server detached
    --server    run the HTTP server in the current process
    --stop      stop the running server
    --setup     re-run the setup wizard only
    --sync      run a sync only

When the launcher needs to spawn another mode (e.g. the detached server),
it uses sys.executable + the appropriate flag, so it works equally well
for the dev-mode (`python mailsearch.py …`) and the PyInstaller-bundled
single-file executable.
"""
from __future__ import annotations

import sys
from pathlib import Path

# Allow running both as plain script and as PyInstaller bundle.
HERE = Path(__file__).resolve().parent if "__file__" in globals() else Path.cwd()
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))


def main() -> None:
    args = sys.argv[1:]
    mode = args[0] if args else "launch"

    if mode in ("--server", "server"):
        import server
        server.main()
    elif mode in ("--stop", "stop"):
        import stop
        stop.main()
    elif mode in ("--setup", "setup"):
        import setup
        setup.main()
    elif mode in ("--sync", "sync"):
        import sync
        sync.main()
    else:
        import launch
        launch.main()


if __name__ == "__main__":
    main()
