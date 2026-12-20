"""Flask application factory for Quản lý hồ sơ thanh niên."""

from __future__ import annotations

import logging
import sys
from datetime import timedelta
from pathlib import Path
from typing import Any, Mapping, Optional

from flask import Flask, abort, jsonify, redirect, request, url_for

from quan_ly_ho_so.auth import (
    DEFAULT_SESSION_LIFETIME_DAYS,
    current_user,
    get_persistent_secret_key,
)
from quan_ly_ho_so.auth.decorators import _is_api_request
from quan_ly_ho_so.blueprints import register_blueprints
from quan_ly_ho_so.services.security import is_local_network, online_mode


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
    app.permanent_session_lifetime = timedelta(days=DEFAULT_SESSION_LIFETIME_DAYS)
    app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")

    if online_mode():
        # Published through an https tunnel: keep the session cookie off plain http.
        app.config.update(SESSION_COOKIE_SECURE=True, SESSION_COOKIE_SAMESITE="Lax")

    if test_config is not None:
        app.config.update(test_config)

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
            "guest.guest_lookup",
            "guest.guest_lookup_post",
            "guest.guest_start_create",
            "guest.guest_save",
            "guest.guest_update_request",
            "main.https_ca_certificate",
        }
        if request.endpoint in exempt_endpoints or request.endpoint is None:
            return None
        user = current_user()
        if not user:
            if _is_api_request():
                return jsonify({"error": "Unauthorized", "message": "Vui lòng đăng nhập để tiếp tục."}), 401
            # The bare address (https://<máy>:3000) is what guests type: send them to the CCCD lookup, not the login form.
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

    @app.errorhandler(413)
    def request_too_large(error):
        return redirect(url_for("main.index"))

    register_blueprints(app)
    return app
