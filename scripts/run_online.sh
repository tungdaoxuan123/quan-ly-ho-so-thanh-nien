#!/usr/bin/env bash
set -euo pipefail

APP_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$APP_DIR"
FLASK_RUN_PORT="${FLASK_RUN_PORT:-3000}"

if ! command -v cloudflared >/dev/null 2>&1; then
  echo "Chua cai cloudflared." >&2
  echo "  Windows: winget install Cloudflare.cloudflared" >&2
  echo "  Linux/macOS: https://developers.cloudflare.com/cloudflare-one/connections/connect-networks/downloads/" >&2
  exit 1
fi

if [ -x "$APP_DIR/dist/QuanLyHoSoThanhNien/QuanLyHoSoThanhNien.exe" ]; then
  APP_CMD=("$APP_DIR/dist/QuanLyHoSoThanhNien/QuanLyHoSoThanhNien.exe")
elif [ -x "$APP_DIR/.venv/bin/python" ]; then
  APP_CMD=("$APP_DIR/.venv/bin/python" "$APP_DIR/run.py")
elif [ -x "$APP_DIR/.venv/Scripts/python.exe" ]; then
  APP_CMD=("$APP_DIR/.venv/Scripts/python.exe" "$APP_DIR/run.py")
elif command -v python3 >/dev/null 2>&1; then
  APP_CMD=(python3 "$APP_DIR/run.py")
elif command -v python >/dev/null 2>&1; then
  APP_CMD=(python "$APP_DIR/run.py")
else
  echo "Khong tim thay ung dung. Hay tao .venv hoac chay scripts/build_windows.sh truoc." >&2
  exit 1
fi

# Asks for a new admin password in this terminal when the admin still uses the default one.
"${APP_CMD[@]}" --setup

# Only the tunnel on this computer may reach the app: it listens on 127.0.0.1, not on the LAN.
export QLHS_ONLINE=1
export QLHS_HOST="127.0.0.1"
export OPEN_BROWSER=0
export FLASK_RUN_PORT

"${APP_CMD[@]}" &
APP_PID=$!
cleanup() {
  kill "$APP_PID" >/dev/null 2>&1 || true
}
trap cleanup EXIT INT TERM

sleep 3

echo ""
echo "Dang mo duong ham. Tim dong \"https://....trycloudflare.com\" ben duoi va gui cho moi nguoi."
echo "Khach tra cuu vao them /tra-cuu o cuoi dia chi."
echo ""

cloudflared tunnel --url "http://127.0.0.1:${FLASK_RUN_PORT}"
