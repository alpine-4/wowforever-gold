#!/bin/bash
# One-time setup on the Mac mini. Run from the repo root:  bash mac-mini/install.sh
# Prereqs: repo cloned to ~/wowforever-gold, config.json github_owner set,
#          GitHub CLI signed in (`brew install gh && gh auth login && gh auth setup-git`).
set -euo pipefail
REPO_DIR="$HOME/wowforever-gold"
PLIST_SRC="$REPO_DIR/mac-mini/com.wowforever.gold-logger.plist"
PLIST_DST="$HOME/Library/LaunchAgents/com.wowforever.gold-logger.plist"

[ -d "$REPO_DIR" ] || { echo "Clone the repo to $REPO_DIR first"; exit 1; }
/usr/bin/python3 -c "import zoneinfo" || { echo "Need python3 3.9+ (run: xcode-select --install)"; exit 1; }
mkdir -p "$HOME/Library/LaunchAgents" "$HOME/Library/Logs" "$HOME/wowforever-gold-data"
chmod +x "$REPO_DIR/mac-mini/run_logger.sh"

sed "s#__HOME__#$HOME#g" "$PLIST_SRC" > "$PLIST_DST"
launchctl bootout "gui/$(id -u)/com.wowforever.gold-logger" 2>/dev/null || true
launchctl bootstrap "gui/$(id -u)" "$PLIST_DST"
launchctl enable "gui/$(id -u)/com.wowforever.gold-logger"
echo "Installed. First run starts now; watch it with:"
echo "  tail -f ~/Library/Logs/wowforever-gold-logger.log"
