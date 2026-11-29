#!/bin/bash
# Runs one logger cycle on the Mac mini: fetch -> update history -> publish to GitHub.
# Called every 10 minutes by launchd (see com.wowforever.gold-logger.plist).
#
# Layout (defaults; override with env vars in the plist):
#   REPO_DIR  ~/wowforever-gold        this repo (code, config.json, watchlist.csv)
#   DATA_DIR  ~/wowforever-gold-data   local data store = master copy of history
#
# Publishing: DATA_DIR is its own git repo whose single commit is force-pushed to
# the `data` branch, so GitHub only ever holds the current files (no history bloat).
# The local DATA_DIR stays the source of truth; GitHub is a mirror for Excel/Claude.
set -euo pipefail

REPO_DIR="${REPO_DIR:-$HOME/wowforever-gold}"
DATA_DIR="${DATA_DIR:-$HOME/wowforever-gold-data}"
PY="${PYTHON:-/usr/bin/python3}"
export PATH="/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:$PATH"

cd "$REPO_DIR"
git pull --ff-only --quiet origin main 2>/dev/null || true   # pick up watchlist/config edits

OUT="$("$PY" logger/tsm_logger.py fetch --data-dir "$DATA_DIR" 2>&1)" || STATUS=$? || true
echo "$(date '+%Y-%m-%d %H:%M:%S') ${OUT//$'\n'/ | }"

case "$OUT" in
  *changed=1*) ;;
  *) exit "${STATUS:-0}" ;;
esac

OWNER="$("$PY" -c "import json;print(json.load(open('config.json'))['github_owner'])")"
NAME="$("$PY" -c "import json;print(json.load(open('config.json'))['github_repo'])")"
BRANCH="$("$PY" -c "import json;print(json.load(open('config.json')).get('data_branch','data'))")"
if [ "$OWNER" = "YOUR-GITHUB-USERNAME" ]; then
  echo "config.json github_owner not set; skipping publish"; exit 0
fi

cd "$DATA_DIR"
if [ ! -d .git ]; then
  git init --quiet -b "$BRANCH"
  printf '*.tmp\n' > .gitignore
fi
git add -A
MSG="Snapshots as of $(date -u +%Y-%m-%dT%H:%MZ)"
if git rev-parse --verify --quiet HEAD >/dev/null; then
  git -c user.name="gold logger" -c user.email="logger@localhost" commit --quiet --amend -m "$MSG"
else
  git -c user.name="gold logger" -c user.email="logger@localhost" commit --quiet -m "$MSG"
fi
git push --quiet --force "https://github.com/$OWNER/$NAME.git" "HEAD:$BRANCH"
echo "published to $OWNER/$NAME@$BRANCH"
