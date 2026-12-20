#!/usr/bin/env bash
set -euo pipefail

PORT="${FLASK_RUN_PORT:-3000}"
echo "Mo cong ${PORT} tren tuong lua de dien thoai trong mang noi bo vao duoc ung dung."

case "$(uname -s)" in
  MINGW*|MSYS*|CYGWIN*)
    netsh.exe advfirewall firewall delete rule name="Quan Ly Ho So" >/dev/null 2>&1 || true
    if netsh.exe advfirewall firewall add rule name="Quan Ly Ho So" dir=in action=allow protocol=TCP localport="${PORT}" profile=any; then
      echo "Da mo cong ${PORT} tren Windows Firewall."
    else
      echo "KHONG THANH CONG: hay chay terminal voi quyen Administrator." >&2
      exit 1
    fi
    ;;
  Linux*)
    if command -v ufw >/dev/null 2>&1; then
      sudo ufw allow "${PORT}/tcp" comment "Quan Ly Ho So"
    elif command -v firewall-cmd >/dev/null 2>&1; then
      sudo firewall-cmd --permanent --add-port="${PORT}/tcp"
      sudo firewall-cmd --reload
    else
      echo "Khong tim thay ufw hoac firewall-cmd. Hay mo cong TCP ${PORT} thu cong." >&2
      exit 1
    fi
    echo "Da mo cong ${PORT}."
    ;;
  *)
    echo "He dieu hanh $(uname -s): hay mo cong TCP ${PORT} trong cai dat tuong lua he thong."
    ;;
esac
