"""Flask Blueprint registration."""

from __future__ import annotations

from flask import Flask


def register_blueprints(app: Flask) -> None:
    """Register all application blueprints on `app`."""
    from quan_ly_ho_so.blueprints.admin import bp as admin_bp
    from quan_ly_ho_so.blueprints.auth import bp as auth_bp
    from quan_ly_ho_so.blueprints.exports import bp as exports_bp
    from quan_ly_ho_so.blueprints.guest import bp as guest_bp
    from quan_ly_ho_so.blueprints.main import bp as main_bp
    from quan_ly_ho_so.blueprints.records import bp as records_bp

    app.register_blueprint(main_bp)
    app.register_blueprint(auth_bp)
    app.register_blueprint(admin_bp)
    app.register_blueprint(records_bp)
    app.register_blueprint(exports_bp)
    app.register_blueprint(guest_bp)
