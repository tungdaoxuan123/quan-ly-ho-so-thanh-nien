"""Flask application factory for Quản lý hồ sơ thanh niên."""

from __future__ import annotations

import logging
import sys
import time
from datetime import timedelta
from pathlib import Path
from typing import Any, Mapping, Optional

from flask import Flask, abort, g, jsonify, redirect, request, send_file, send_from_directory, url_for

from quan_ly_ho_so.auth import (
    PERMANENT_SESSION_LIFETIME_DAYS,
    current_user,
    get_persistent_secret_key,
)
from quan_ly_ho_so.auth.decorators import _is_api_request
from quan_ly_ho_so.blueprints import register_blueprints
from quan_ly_ho_so.config import STORAGE_DIR
from quan_ly_ho_so.services.security import is_local_network, online_mode
from quan_ly_ho_so.utils.console_log import setup_logging


def _package_asset_dir(name: str) -> Path:
    if getattr(sys, "frozen", False):
        base = Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
        frozen_path = base / "quan_ly_ho_so" / name
        if frozen_path.is_dir():
            return frozen_path
    return Path(__file__).resolve().parent / name


def create_app(test_config: Optional[Mapping[str, Any]] = None) -> Flask:
    """Create and configure the Flask application instance."""
    app = Flask(
        __name__,
        template_folder=str(_package_asset_dir("templates")),
        static_folder=str(_package_asset_dir("static")),
    )
    app.secret_key = get_persistent_secret_key()
    app.permanent_session_lifetime = timedelta(days=PERMANENT_SESSION_LIFETIME_DAYS)
    app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024
    setup_logging()
    logging.getLogger("werkzeug").setLevel(logging.WARNING)

    if online_mode():
        # Published through an https tunnel: keep the session cookie off plain http.
        app.config.update(SESSION_COOKIE_SECURE=True, SESSION_COOKIE_SAMESITE="Lax")

    if test_config is not None:
        app.config.update(test_config)

    @app.before_request
    def start_request_timer():
        g._request_started_at = time.perf_counter()

    @app.before_request
    def guard_network():
        """Keep the app on the local network: refuse anything that is not this computer or a private address.
        Online mode publishes the app on purpose, so login, throttling and https cookies protect it instead."""
        if not online_mode() and not is_local_network(request.remote_addr):
            abort(403)

    @app.context_processor
    def inject_user():
        user = current_user()
        pending_count = 0
        if user and (user.get("is_admin") or user.get("can_update")):
            try:
                from quan_ly_ho_so.services.approvals import count_pending_requests

                pending_count = count_pending_requests()
            except Exception:
                pending_count = 0
        return {"current_user": user, "pending_request_count": pending_count}

    @app.before_request
    def require_authentication():
        exempt_endpoints = {
            "auth.login",
            "auth.login_post",
            "auth.logout",
            "static",
            "favicon",
            "https_ca_certificate",
            "guest.guest_lookup",
            "guest.guest_lookup_post",
            "guest.guest_start_create",
            "guest.guest_save",
            "guest.guest_update_request",
        }
        if request.endpoint in exempt_endpoints or request.endpoint is None:
            return None
        user = current_user()
        if not user:
            if _is_api_request():
                return jsonify({"error": "Unauthorized", "message": "Vui lòng đăng nhập để tiếp tục."}), 401
            # The bare address (http://<máy>:3000) is what guests type: send them to the CCCD lookup, not the login form.
            if request.endpoint == "main.index" and request.method == "GET" and not request.query_string:
                return redirect(url_for("guest.guest_lookup"))
            if request.method == "GET":
                next_url = request.full_path if request.query_string else request.path
                return redirect(url_for("auth.login", next=next_url))
            return redirect(url_for("auth.login"))

        force_endpoints = {
            "auth.force_change_password",
            "auth.force_change_password_post",
            "auth.logout",
        }
        if user.get("must_change_password") and request.endpoint not in force_endpoints:
            if _is_api_request():
                return jsonify({"error": "Forbidden", "message": "Yêu cầu đổi mật khẩu mới trước khi tiếp tục."}), 403
            return redirect(url_for("auth.force_change_password"))

    @app.after_request
    def log_http_request(response):
        if app.config.get("TESTING"):
            return response
        started_at = getattr(g, "_request_started_at", None)
        duration_ms = (time.perf_counter() - started_at) * 1000.0 if started_at is not None else 0.0
        is_static = request.path.startswith("/static/") or request.path == "/favicon.ico"
        status = response.status_code
        if is_static and status < 400:
            log_level = logging.DEBUG
        elif status >= 500:
            log_level = logging.ERROR
        elif status >= 400:
            log_level = logging.WARNING
        else:
            log_level = logging.INFO

        http_logger = logging.getLogger("quan_ly_ho_so.http")
        if http_logger.isEnabledFor(log_level):
            try:
                user = current_user()
                username = user.get("username", "guest") if user else "guest"
            except Exception:
                username = "guest"
            path = request.full_path.rstrip("?") if request.query_string else request.path
            http_logger.log(
                log_level,
                "%s %s %s (%.0fms)",
                request.method,
                status,
                path,
                duration_ms,
                extra={
                    "http_log": {
                        "method": request.method,
                        "status": status,
                        "duration_ms": duration_ms,
                        "user": username,
                        "path": path,
                    }
                },
            )
        return response

    @app.get("/favicon.ico")
    def favicon():
        return send_from_directory(
            Path(app.static_folder) / "img",
            "favicon.ico",
            mimetype="image/x-icon",
        )

    @app.get("/chung-chi")
    def https_ca_certificate():
        ca_path = STORAGE_DIR / "HTTPS" / "ca.pem"
        if not app.config.get("LAN_HTTPS") or not ca_path.is_file():
            abort(404)
        return send_file(
            ca_path, mimetype="application/x-x509-ca-cert", as_attachment=True, download_name="QuanLyHoSo-CA.crt",
        )

    @app.errorhandler(413)
    def request_too_large(error):
        return redirect(url_for("main.index"))

    register_blueprints(app)
    return app
