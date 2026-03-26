#!/usr/bin/env bash
set -euo pipefail

REPO_URL="${REPO_URL:-https://github.com/yboucher97/Report_Generator.git}"
BRANCH="${BRANCH:-main}"
INSTALL_DIR="${INSTALL_DIR:-}"
ENABLE_SYSTEMD="${ENABLE_SYSTEMD:-1}"
INSTALL_SYSTEM_PACKAGES="${INSTALL_SYSTEM_PACKAGES:-1}"
RUN_USER="${RUN_USER:-${SUDO_USER:-$USER}}"
REPORT_TIME="${REPORT_TIME:-09:00:00}"
FORCE="${FORCE:-0}"

if [[ -z "$INSTALL_DIR" ]]; then
  if [[ "$(id -u)" -eq 0 ]]; then
    INSTALL_DIR="/opt/report-generator"
  else
    INSTALL_DIR="$HOME/report-generator"
  fi
fi

if [[ "$(id -u)" -eq 0 ]]; then
  SUDO=""
else
  if command -v sudo >/dev/null 2>&1; then
    SUDO="sudo"
  else
    SUDO=""
  fi
fi

install_packages() {
  if [[ "$INSTALL_SYSTEM_PACKAGES" != "1" ]]; then
    return
  fi
  if ! command -v apt-get >/dev/null 2>&1; then
    return
  fi
  if [[ "$(id -u)" -ne 0 && -z "$SUDO" ]]; then
    echo "Skipping apt package install because root/sudo is unavailable."
    return
  fi
  $SUDO apt-get update
  $SUDO apt-get install -y \
    git \
    python3 \
    python3-venv \
    python3-pip \
    python3-dev \
    build-essential \
    gdal-bin \
    libgdal-dev \
    libproj-dev \
    libgeos-dev
}

render_systemd_units() {
  if [[ "$ENABLE_SYSTEMD" != "1" ]]; then
    return
  fi
  if ! command -v systemctl >/dev/null 2>&1; then
    return
  fi
  if [[ -z "$SUDO" && "$(id -u)" -ne 0 ]]; then
    echo "Skipping systemd install because sudo is unavailable."
    return
  fi

  local service_tpl="$INSTALL_DIR/deploy/linux/report-generator.service.template"
  local timer_tpl="$INSTALL_DIR/deploy/linux/report-generator.timer.template"
  local service_out="/etc/systemd/system/report-generator.service"
  local timer_out="/etc/systemd/system/report-generator.timer"

  sed \
    -e "s|__INSTALL_DIR__|$INSTALL_DIR|g" \
    -e "s|__RUN_USER__|$RUN_USER|g" \
    "$service_tpl" | $SUDO tee "$service_out" >/dev/null
  sed \
    -e "s|__REPORT_TIME__|$REPORT_TIME|g" \
    "$timer_tpl" | $SUDO tee "$timer_out" >/dev/null

  $SUDO systemctl daemon-reload
  $SUDO systemctl enable --now report-generator.timer
}

install_packages

if [[ ! -d "$INSTALL_DIR/.git" ]]; then
  $SUDO mkdir -p "$(dirname "$INSTALL_DIR")"
  if [[ -d "$INSTALL_DIR" && -n "$(ls -A "$INSTALL_DIR" 2>/dev/null || true)" ]]; then
    echo "Install directory is not empty: $INSTALL_DIR" >&2
    exit 1
  fi
  git clone --branch "$BRANCH" "$REPO_URL" "$INSTALL_DIR"
else
  git -C "$INSTALL_DIR" fetch origin
  if [[ "$FORCE" == "1" ]]; then
    git -C "$INSTALL_DIR" reset --hard origin/"$BRANCH"
    git -C "$INSTALL_DIR" clean -fd
  fi
  git -C "$INSTALL_DIR" checkout "$BRANCH"
  git -C "$INSTALL_DIR" pull --ff-only origin "$BRANCH"
fi

cd "$INSTALL_DIR"
python3 -m venv .venv
. .venv/bin/activate
python -m pip install --upgrade pip setuptools wheel
pip install -r requirements.txt
mkdir -p output

if [[ ! -f ".env" ]]; then
  cp .env.example .env
  echo "Created $INSTALL_DIR/.env from .env.example"
fi

python -m compileall src
render_systemd_units

cat <<EOF
Install complete.

Repository: $INSTALL_DIR
Virtualenv: $INSTALL_DIR/.venv
Config:     $INSTALL_DIR/.env
Output:     $INSTALL_DIR/output

Next steps:
1. Edit $INSTALL_DIR/.env and fill the Zoho / Google / WorkDrive values.
2. Test a run:
   cd $INSTALL_DIR
   PYTHONPATH=src ./.venv/bin/python -m report_generator.scheduled_run --output-dir $INSTALL_DIR/output --upload-workdrive
3. Updates later:
   cd $INSTALL_DIR
   ./update.sh
EOF
