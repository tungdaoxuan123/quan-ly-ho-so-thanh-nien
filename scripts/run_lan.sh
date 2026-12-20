#!/usr/bin/env bash
set -euo pipefail

APP_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$APP_DIR"

echo "Mo ung dung cho cac may khac trong cung mang noi bo (LAN)."
echo "Moi nguoi phai dang nhap bang tai khoan do quan tri vien tao."
echo "Quan tri vien phai doi mat khau mac dinh (admin123) truoc khi mo cho LAN."
echo ""
echo "Cua so ung dung se hien dia chi cho may khac (dang https://192.168.x.x:3000)."
echo "Neu can mo cong tuong lua 3000, chay scripts/open_firewall.sh."
echo ""

export QLHS_HOST="0.0.0.0"

if [ -x "$APP_DIR/dist/QuanLyHoSoThanhNien/QuanLyHoSoThanhNien.exe" ]; then
  exec "$APP_DIR/dist/QuanLyHoSoThanhNien/QuanLyHoSoThanhNien.exe" "$@"
elif [ -x "$APP_DIR/.venv/bin/python" ]; then
  exec "$APP_DIR/.venv/bin/python" "$APP_DIR/run.py" "$@"
elif [ -x "$APP_DIR/.venv/Scripts/python.exe" ]; then
  exec "$APP_DIR/.venv/Scripts/python.exe" "$APP_DIR/run.py" "$@"
elif command -v python3 >/dev/null 2>&1; then
  exec python3 "$APP_DIR/run.py" "$@"
elif command -v python >/dev/null 2>&1; then
  exec python "$APP_DIR/run.py" "$@"
fi

echo "Khong tim thay ung dung. Hay tao .venv hoac chay scripts/build_windows.sh." >&2
exit 1
