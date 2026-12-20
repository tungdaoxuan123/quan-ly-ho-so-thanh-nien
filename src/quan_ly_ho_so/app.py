#!/usr/bin/env python3
"""Application instance, CLI server runner, and compatibility exports."""

from __future__ import annotations

import getpass
import logging
import os
from pathlib import Path
import socket
import sys
import threading
import webbrowser

from waitress import serve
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
    BASE_DIR,
    DATA_DIR,
    DEFAULT_OUTPUT_NAME,
    FLASK_DEBUG,
    FLASK_RUN_HOST,
    FLASK_RUN_PORT,
    FORM_GROUPS,
    LIST_TEMPLATE,
    STORAGE_DIR,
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
from quan_ly_ho_so.state import state
from quan_ly_ho_so.utils.console_log import (
    BOLD,
    BRIGHT_GREEN,
    BRIGHT_YELLOW,
    RESET,
    print_startup_banner,
    setup_logging,
    supports_color,
)
from quan_ly_ho_so.utils.process import (
    acquire_instance_lock,
    serve_with_graceful_shutdown,
    write_pid_file,
)
from quan_ly_ho_so.utils.text import fold
from quan_ly_ho_so.word.export import cleanup_expired_docx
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
    use_color = supports_color(sys.stdout)
    warn = lambda msg: f"{BOLD}{BRIGHT_YELLOW}{msg}{RESET}" if use_color else msg
    ok = lambda msg: f"{BOLD}{BRIGHT_GREEN}{msg}{RESET}" if use_color else msg
    print(warn(f"Tài khoản quản trị '{DEFAULT_ADMIN_USERNAME}' đang dùng mật khẩu mặc định. Hãy đặt mật khẩu mới (ít nhất 8 ký tự)."))
    while True:
        new_password = getpass.getpass("Mật khẩu mới: ")
        if len(new_password) < 8:
            print(warn("Mật khẩu phải có ít nhất 8 ký tự."))
        elif new_password == DEFAULT_ADMIN_PASSWORD:
            print(warn("Không được dùng lại mật khẩu mặc định."))
        elif new_password != getpass.getpass("Nhập lại mật khẩu: "):
            print(warn("Hai lần nhập không khớp."))
        else:
            break
    update_user(admin["id"], password=new_password, must_change_password=False)
    print(ok("Đã đổi mật khẩu quản trị."))


def main():
    if not TEMPLATE.is_file():
        raise SystemExit("resources/Mau_Ho_So_Thanh_Nien.docx phải nằm trong thư mục ứng dụng.")
    auth_database_connection().close()
    if "--setup" in sys.argv[1:]:
        ensure_admin_password()
        return
    if not acquire_instance_lock():
        raise SystemExit(
            "Ứng dụng Quản lý hồ sơ thanh niên đang chạy. "
            "Hãy đóng cửa sổ ứng dụng hiện có trước khi mở lại."
        )
    default_host = "127.0.0.1" if online_mode() else FLASK_RUN_HOST
    host = os.environ.get("QLHS_HOST") or default_host
    port = int(os.environ.get("QLHS_PORT") or os.environ.get("FLASK_RUN_PORT") or FLASK_RUN_PORT)
    debug = FLASK_DEBUG
    setup_logging(level=logging.DEBUG if debug and not os.environ.get("QLHS_LOG_LEVEL") else None)
    write_pid_file(DATA_DIR)
    open_browser = os.environ.get("OPEN_BROWSER", "1").lower() in ("1", "true", "yes")
    shared = host not in ("127.0.0.1", "localhost", "::1")
    cleanup_expired_docx(STORAGE_DIR / DEFAULT_OUTPUT_NAME)
    load_saved_workbook()
    address = None
    if shared and not online_mode():
        address = lan_address()
    mode = "ONLINE" if online_mode() else ("LAN" if shared else "LOCAL")
    workbook_path = state.get("workbook")
    workbook_name = Path(workbook_path).name if workbook_path else None
    record_count = state.get("record_count") if workbook_name else None
    print_startup_banner(
        host=host,
        port=port,
        mode=mode,
        engine="Flask Dev" if debug else "Waitress",
        debug=debug,
        lan_ip=address,
        workbook_name=workbook_name,
        record_count=record_count,
    )
    logging.info("Thư mục dữ liệu: %s", STORAGE_DIR)
    if shared and not online_mode():
        logging.info("Máy khác trong mạng nội bộ cần tài khoản đăng nhập để truy cập.")
    if open_browser:
        if shared:
            browser_host = address if address and not address.startswith("<") else "127.0.0.1"
        else:
            browser_host = host
        threading.Timer(0.7, lambda: webbrowser.open(f"http://{browser_host}:{port}")).start()
    if debug:
        app.run(host=host, port=port, debug=True)
    else:
        serve_with_graceful_shutdown(app, host=host, port=port)


if __name__ == "__main__":
    main()
