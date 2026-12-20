#!/usr/bin/env bash
set -euo pipefail

APP_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$APP_DIR"

if [ -x "$APP_DIR/.venv/bin/python" ]; then
  exec "$APP_DIR/.venv/bin/python" "$APP_DIR/run.py" "$@"
elif [ -x "$APP_DIR/.venv/Scripts/python.exe" ]; then
  exec "$APP_DIR/.venv/Scripts/python.exe" "$APP_DIR/run.py" "$@"
elif [ -x "$APP_DIR/dist/QuanLyHoSoThanhNien/QuanLyHoSoThanhNien.exe" ]; then
  exec "$APP_DIR/dist/QuanLyHoSoThanhNien/QuanLyHoSoThanhNien.exe" "$@"
elif command -v python3 >/dev/null 2>&1; then
  exec python3 "$APP_DIR/run.py" "$@"
elif command -v python >/dev/null 2>&1; then
  exec python "$APP_DIR/run.py" "$@"
fi

echo "Khong tim thay moi truong Python (.venv) hoac ban dong goi QuanLyHoSoThanhNien.exe." >&2
echo "Hay tao .venv va cai requirements.txt, hoac chay scripts/build_windows.sh." >&2
exit 1
