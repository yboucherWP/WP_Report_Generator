#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
REMOTE="${REMOTE:-origin}"
BRANCH="${BRANCH:-$(git -C "$SCRIPT_DIR" branch --show-current 2>/dev/null || echo main)}"
FORCE="${FORCE:-0}"

if [[ "$FORCE" == "1" ]]; then
  git -C "$SCRIPT_DIR" fetch "$REMOTE"
  git -C "$SCRIPT_DIR" reset --hard "$REMOTE/$BRANCH"
  git -C "$SCRIPT_DIR" clean -fd
elif [[ -n "$(git -C "$SCRIPT_DIR" status --porcelain)" ]]; then
  echo "Refusing to update because local changes exist in $SCRIPT_DIR." >&2
  echo "Use FORCE=1 ./update.sh to discard local tracked/untracked changes." >&2
  exit 1
fi

cd "$SCRIPT_DIR"
git fetch "$REMOTE"
git checkout "$BRANCH"
git pull --ff-only "$REMOTE" "$BRANCH"

python3 -m venv .venv
. .venv/bin/activate
python -m pip install --upgrade pip setuptools wheel
pip install -r requirements.txt
python -m compileall src

cat <<EOF
Update complete.

Repository: $SCRIPT_DIR
Branch:     $BRANCH
Remote:     $REMOTE

If you changed the systemd templates, rerun:
  ENABLE_SYSTEMD=1 REPORT_TIME=09:00:00 ./install.sh
EOF
