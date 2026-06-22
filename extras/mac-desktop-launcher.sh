#!/bin/bash
# Smart Desktop-shortcut for Mail Search.
#  • If the local server is already running, open the browser tab.
#  • Otherwise launch mailsearch-anywhere/start.command in Terminal
#    (it sets up the venv, syncs, and starts the server detached).
#
# install-mac-desktop-app.command rewrites the placeholder below at
# install time. If you copy this file by hand, set INSTALL_PATH to your
# own mailsearch-anywhere folder.
set -u

PORT=8765
URL="http://127.0.0.1:${PORT}"
INSTALL_PATH="__INSTALL_PATH__"
NEW="$INSTALL_PATH/start.command"

# Server up? Just open the browser.
if curl -sf -o /dev/null --max-time 1.5 "$URL"; then
    open "$URL"
    exit 0
fi

# Otherwise kick off the new launcher in Terminal.
if [ -x "$NEW" ]; then
    open "$NEW"
    exit 0
fi

osascript -e "display alert \"Mail Search\" message \"Niet gevonden: $NEW. Pak de mailsearch-anywhere zip uit naar je thuisfolder.\""
exit 1
