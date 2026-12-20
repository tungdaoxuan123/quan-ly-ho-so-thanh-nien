#!/usr/bin/env python3
"""Application instance, CLI server runner, and compatibility exports."""

from __future__ import annotations

import getpass
import logging
import os
import socket
import sys
import threading
import webbrowser

from werkzeug.security import check_password_hash

from quan_ly_ho_so import create_app
from quan_ly_ho_so.auth import (
    DEFAULT_ADMIN_PASSWORD,
    DEFAULT_ADMIN_USERNAME,
    auth_database_connection,
    get_user_by_username,
    update_user,
)
from quan_ly_ho_so.config import (
    DEFAULT_OUTPUT_NAME,
    FORM_GROUPS,
    HTTPS_DIR,
    LIST_TEMPLATE,
    TEMPLATE,
)
from quan_ly_ho_so.errors import StaleWorkbookError, WorkbookError
from quan_ly_ho_so.services.security import client_ip, online_mode
from quan_ly_ho_so.services.throttle import (
    TOO_MANY_ATTEMPTS,
    guest_lookups,
    guest_saves,
    login_failures,
)
from quan_ly_ho_so.services.tls import lan_certificate, lan_ssl_context
from quan_ly_ho_so.state import state
from quan_ly_ho_so.utils.text import fold
from quan_ly_ho_so.workbook.cache import (
    database_record_count,
    find_record,
    query_filter_options,
    query_records,
    set_record_type,
    signature_token,
)
from quan_ly_ho_so.workbook.manager import load_saved_workbook, refresh_state, set_workbook
from quan_ly_ho_so.workbook.writer import save_person

app = create_app()


def lan_address():
    """This computer's address on the local network, as other computers would reach it."""
    probe = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        probe.connect(("10.255.255.255", 1))  # UDP: nothing is sent, the OS just picks the outgoing interface
        return probe.getsockname()[0]
    except OSError as error:
        logging.warning("Could not work out the LAN address: %s", error)
        return "<địa chỉ IP của máy này>"
    finally:
        probe.close()


def lan_hostname():
    """This computer's mDNS name (name.local). Unlike the LAN address it stays the same after reconnecting to the Wi-Fi."""
    return f"{socket.gethostname().split('.')[0]}.local"


def ensure_admin_password():
    """Opened to the LAN or the internet, the admin must not keep the default password: ask for a new one here."""
    admin = get_user_by_username(DEFAULT_ADMIN_USERNAME)
    if not admin or not check_password_hash(admin["password_hash"], DEFAULT_ADMIN_PASSWORD):
        return
    if not sys.stdin.isatty():
        raise SystemExit(
            "Tài khoản quản trị vẫn dùng mật khẩu mặc định nên chưa thể mở cho người khác. "
            "Hãy chạy lại trong cửa sổ dòng lệnh để đặt mật khẩu mới."
        )
    print(f"Tài khoản quản trị '{DEFAULT_ADMIN_USERNAME}' đang dùng mật khẩu mặc định. Hãy đặt mật khẩu mới (ít nhất 8 ký tự).")
    while True:
        new_password = getpass.getpass("Mật khẩu mới: ")
        if len(new_password) < 8:
            print("Mật khẩu phải có ít nhất 8 ký tự.")
        elif new_password == DEFAULT_ADMIN_PASSWORD:
            print("Không được dùng lại mật khẩu mặc định.")
        elif new_password != getpass.getpass("Nhập lại mật khẩu: "):
            print("Hai lần nhập không khớp.")
        else:
            break
    update_user(admin["id"], password=new_password, must_change_password=False)
    print("Đã đổi mật khẩu quản trị.")


def main():
    if not TEMPLATE.is_file():
        raise SystemExit("resources/Mau_Ho_So_Thanh_Nien.docx phải nằm trong thư mục ứng dụng.")
    auth_database_connection().close()
    if "--setup" in sys.argv[1:]:
        ensure_admin_password()
        return
    # The Windows build serves the LAN by default. Source and tunnel launches default to loopback.
    windows_build = sys.platform == "win32" and getattr(sys, "frozen", False)
    default_host = "0.0.0.0" if windows_build and not online_mode() else "127.0.0.1"
    host = os.environ.get("QLHS_HOST") or os.environ.get("FLASK_RUN_HOST") or default_host
    port = int(os.environ.get("FLASK_RUN_PORT", "3000"))
    debug = os.environ.get("FLASK_DEBUG", "0").lower() in ("1", "true", "yes")
    open_browser = os.environ.get("OPEN_BROWSER", "1").lower() in ("1", "true", "yes")
    shared = host not in ("127.0.0.1", "localhost", "::1")
    if shared or online_mode():
        ensure_admin_password()
    load_saved_workbook()
    # LAN mode serves https (Chrome on phones insists on it); online mode stays http because the tunnel adds https.
    ssl_context = None
    scheme = "http"
    if shared and not online_mode():
        address, hostname = lan_address(), lan_hostname()
        ssl_context = lan_ssl_context(*lan_certificate(HTTPS_DIR, address, hostname))
        scheme = "https"
        app.config.update(SESSION_COOKIE_SECURE=True)
        logging.info("Máy khác trong mạng nội bộ vào bằng: https://%s:%d (cần tài khoản đăng nhập)", hostname, port)
        logging.info("Địa chỉ trên không đổi khi bật lại wifi. Nếu thiết bị không mở được thì dùng: https://%s:%d", address, port)
        logging.info("Lần đầu trình duyệt báo 'không riêng tư': bấm Nâng cao -> Tiếp tục. Muốn hết cảnh báo, cài chứng chỉ tại https://%s:%d/chung-chi", hostname, port)
    if open_browser:
        local_host = "127.0.0.1" if shared else host
        threading.Timer(0.7, lambda: webbrowser.open(f"{scheme}://{local_host}:{port}")).start()
    app.run(host=host, port=port, debug=debug, ssl_context=ssl_context)


if __name__ == "__main__":
    main()
