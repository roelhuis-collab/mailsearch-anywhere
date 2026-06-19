#!/usr/bin/env bash
# Double-click to stop the background search server.
cd "$(dirname "$0")"
if [ ! -x ".venv/bin/python" ]; then
  echo "Geen venv gevonden — start eerst 'start.command'."
  read -rp "Druk Enter om af te sluiten…"
  exit 1
fi
.venv/bin/python stop.py
