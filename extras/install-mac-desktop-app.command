#!/bin/bash
# Install a smart Desktop shortcut "MailSearch.app" for Mac users.
#
# What you get on your Desktop:
#   • MailSearch.app — double-click to open the search in your browser.
#       - If the server is already running, opens the browser tab.
#       - If not, opens start.command in Terminal so it can set up and run.
#
# Re-run this script after moving the mailsearch-anywhere folder.
set -e

HERE="$(cd "$(dirname "$0")/.." && pwd)"
LAUNCHER_SRC="$HERE/extras/mac-desktop-launcher.sh"
APP="$HOME/Desktop/MailSearch.app"

if [ ! -f "$LAUNCHER_SRC" ]; then
    echo "Niet gevonden: $LAUNCHER_SRC"
    exit 1
fi

echo "Installeren van $APP …"
rm -rf "$APP"
mkdir -p "$APP/Contents/MacOS" "$APP/Contents/Resources"

# Info.plist — minimal bundle metadata
cat > "$APP/Contents/Info.plist" <<PLIST
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleName</key><string>Mail Search</string>
    <key>CFBundleDisplayName</key><string>Mail Search</string>
    <key>CFBundleIdentifier</key><string>nl.huisintveld.mailsearch.desktop</string>
    <key>CFBundleVersion</key><string>1.0</string>
    <key>CFBundleShortVersionString</key><string>1.0</string>
    <key>CFBundlePackageType</key><string>APPL</string>
    <key>CFBundleExecutable</key><string>launcher</string>
    <key>LSUIElement</key><false/>
</dict>
</plist>
PLIST

# Tailor the launcher script to point at this exact install location.
sed "s|__INSTALL_PATH__|$HERE|g" "$LAUNCHER_SRC" \
    > "$APP/Contents/MacOS/launcher"
chmod +x "$APP/Contents/MacOS/launcher"

echo "✓ $APP geïnstalleerd"
echo
echo "Dubbelklik 'MailSearch.app' op je Desktop:"
echo "  • server up   → opent browser direct"
echo "  • server down → opent start.command in Terminal"
echo
read -rp "Druk Enter om dit venster te sluiten…"
