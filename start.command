#!/usr/bin/env bash
# Double-click on Mac.
# First-time: sets up Python venv + dependencies, runs the setup wizard,
# syncs, and starts the search engine. After the initial sync the server
# runs in the BACKGROUND — closing this window does not stop it.
set -e
cd "$(dirname "$0")"

echo "==============================="
echo "  Mail Search"
echo "==============================="

if ! command -v python3 >/dev/null 2>&1; then
  osascript -e 'display alert "Python ontbreekt" message "Installeer Python 3.9+ via https://python.org en probeer opnieuw."' || true
  echo "Python 3 niet gevonden. Installeer via https://python.org"
  read -rp "Druk Enter om af te sluiten…"
  exit 1
fi

if [ ! -d ".venv" ]; then
  echo
  echo "Eenmalige setup van Python-omgeving (~30s)…"
  python3 -m venv .venv
fi
PY=".venv/bin/python"
"$PY" -m pip install --quiet --disable-pip-version-check -r requirements.txt

exec "$PY" launch.py
