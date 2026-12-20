#!/usr/bin/env bash
set -euo pipefail

APP_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$APP_DIR"

if [ -x "$APP_DIR/.venv/Scripts/python.exe" ]; then
  PYTHON="$APP_DIR/.venv/Scripts/python.exe"
  SEP=";"
elif [ -x "$APP_DIR/.venv/bin/python" ]; then
  PYTHON="$APP_DIR/.venv/bin/python"
  SEP=":"
else
  if command -v py >/dev/null 2>&1; then
    py -3 -m venv .venv
  elif command -v python3 >/dev/null 2>&1; then
    python3 -m venv .venv
  else
    python -m venv .venv
  fi
  if [ -x "$APP_DIR/.venv/Scripts/python.exe" ]; then
    PYTHON="$APP_DIR/.venv/Scripts/python.exe"
    SEP=";"
  else
    PYTHON="$APP_DIR/.venv/bin/python"
    SEP=":"
  fi
fi

"$PYTHON" -m pip install -r requirements.txt
"$PYTHON" -m pip install pyinstaller

"$PYTHON" packaging/generate_version_info.py build/version_info.txt

"$PYTHON" -m PyInstaller \
  --noconfirm \
  --clean \
  --onedir \
  --console \
  --contents-directory . \
  --name QuanLyHoSoThanhNien \
  --icon "src/quan_ly_ho_so/static/img/favicon.ico" \
  --version-file "build/version_info.txt" \
  --paths src \
  --add-data "resources${SEP}resources" \
  --add-data "src/quan_ly_ho_so/templates${SEP}quan_ly_ho_so/templates" \
  --add-data "src/quan_ly_ho_so/static${SEP}quan_ly_ho_so/static" \
  run.py

echo "Built dist/QuanLyHoSoThanhNien/"
