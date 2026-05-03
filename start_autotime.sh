#!/usr/bin/env bash
set -euo pipefail

INTERVAL_MINUTES="${1:-30}"
if ! [[ "$INTERVAL_MINUTES" =~ ^[0-9]+$ ]]; then
  echo "Usage: ./start_autotime.sh [interval_minutes]"
  exit 1
fi

PROJECT_DIR="$(cd "$(dirname "$0")" && pwd)"
PYTHON="$PROJECT_DIR/.venv/bin/python"
PLIST="$HOME/Library/LaunchAgents/com.gunjan.autotime.sapclone.plist"
LABEL="com.gunjan.autotime.sapclone"
SECONDS=$((INTERVAL_MINUTES * 60))

if [ ! -x "$PYTHON" ]; then
  echo "Missing .venv Python. Run these first:"
  echo "  uv sync"
  exit 1
fi

mkdir -p "$HOME/Library/LaunchAgents"

cat > "$PLIST" <<EOF_PLIST
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN"
 "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
  <dict>
    <key>Label</key>
    <string>$LABEL</string>

    <key>ProgramArguments</key>
    <array>
      <string>$PYTHON</string>
      <string>$PROJECT_DIR/mac_prompt_logger.py</string>
      <string>--interval-minutes</string>
      <string>$INTERVAL_MINUTES</string>
    </array>

    <key>StartInterval</key>
    <integer>$SECONDS</integer>

    <key>RunAtLoad</key>
    <true/>

    <key>StandardOutPath</key>
    <string>$HOME/Library/Logs/autotime-sapclone.out.log</string>
    <key>StandardErrorPath</key>
    <string>$HOME/Library/Logs/autotime-sapclone.err.log</string>
  </dict>
</plist>
EOF_PLIST

plutil -lint "$PLIST"
launchctl bootout "gui/$(id -u)" "$PLIST" 2>/dev/null || launchctl unload "$PLIST" 2>/dev/null || true
launchctl bootstrap "gui/$(id -u)" "$PLIST" 2>/dev/null || launchctl load "$PLIST"
launchctl kickstart -k "gui/$(id -u)/$LABEL" 2>/dev/null || true

echo "Started AutoTime SAP clone. Popup interval: $INTERVAL_MINUTES minutes."
echo "Log file: $HOME/Documents/autotime_sap/autotime_log.csv"
echo "Check status: launchctl list | grep autotime"
