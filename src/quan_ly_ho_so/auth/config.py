"""Authentication and authorization configuration, secrets, and DB path resolution."""

from __future__ import annotations

import json
import re
import secrets
from pathlib import Path
from typing import Optional, Union

from quan_ly_ho_so.state import settings_path

USERNAME_REGEX = re.compile(r"^[a-zA-Z0-9_\-\.]{3,30}$")
AUTH_DB_PATH = "data/users.db"
DEFAULT_ADMIN_USERNAME = "admin"
DEFAULT_ADMIN_PASSWORD = "admin123"
DEFAULT_USER_PASSWORD = "123456"
PERMANENT_SESSION_LIFETIME_DAYS = 7
DEFAULT_SESSION_LIFETIME_DAYS = PERMANENT_SESSION_LIFETIME_DAYS

# Test/runtime override for isolated testing
_auth_database_override: Optional[Path] = None


def set_auth_database_path(path: Optional[Union[Path, str]]) -> None:
    """Explicitly set an override path for the auth database (used in unit tests)."""
    global _auth_database_override
    _auth_database_override = Path(path).resolve() if path is not None else None


def auth_database_path() -> Path:
    """Return the SQLite database path for user authentication.

    Hardcoded to `data/users.db` inside the application's writable runtime data
    folder (falling back alongside `settings.json` when `data/` is read-only).
    """
    if _auth_database_override is not None:
        return _auth_database_override

    return settings_path().with_name(Path(AUTH_DB_PATH).name).resolve()


def get_persistent_secret_key() -> str:
    """Return a stable secret key for Flask sessions.

    Reads `flask_secret_key` from `settings.json` when already initialized;
    otherwise auto-generates a new random key on first run and persists it.
    """
    path = settings_path()
    try:
        if path.is_file():
            data = json.loads(path.read_text(encoding="utf-8"))
            if "flask_secret_key" in data and data["flask_secret_key"]:
                return data["flask_secret_key"]
    except Exception:
        pass

    new_secret = secrets.token_hex(32)
    try:
        data = {}
        if path.is_file():
            data = json.loads(path.read_text(encoding="utf-8"))
        data["flask_secret_key"] = new_secret
        path.write_text(json.dumps(data, indent=2), encoding="utf-8")
    except Exception:
        pass
    return new_secret
