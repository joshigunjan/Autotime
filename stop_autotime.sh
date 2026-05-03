#!/usr/bin/env bash
set -euo pipefail
PLIST="$HOME/Library/LaunchAgents/com.gunjan.autotime.sapclone.plist"
LABEL="com.gunjan.autotime.sapclone"
launchctl bootout "gui/$(id -u)" "$PLIST" 2>/dev/null || launchctl unload "$PLIST" 2>/dev/null || true
rm -f "$PLIST"
echo "Stopped $LABEL and removed its LaunchAgent."
echo "Your log remains at: $HOME/Documents/autotime_sap/autotime_log.csv"
