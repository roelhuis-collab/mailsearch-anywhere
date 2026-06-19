#!/usr/bin/env bash
# Double-click on Mac to (re)configure mail and/or files indexing.
set -e
cd "$(dirname "$0")"

if [ ! -d ".venv" ]; then
  if ! command -v python3 >/dev/null 2>&1; then
    osascript -e 'display alert "Python ontbreekt" message "Installeer Python 3.9+ via https://python.org."' || true
    read -rp "Druk Enter om af te sluiten…"
    exit 1
  fi
  echo "Eerste setup van Python-omgeving (~30s)…"
  python3 -m venv .venv
fi
PY=".venv/bin/python"
"$PY" -m pip install --quiet --disable-pip-version-check -r requirements.txt
"$PY" setup.py
echo
echo "Klaar. Dubbelklik 'start.command' om te beginnen met indexeren."
read -rp "Druk Enter om dit venster te sluiten…"
