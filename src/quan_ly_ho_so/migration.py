"""Copy portable application data and snapshot installed data before an upgrade."""

from __future__ import annotations

import argparse
from contextlib import closing
from dataclasses import dataclass
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import shutil
import sqlite3
import stat
import sys
import tempfile
import time


SETTINGS = "settings.json"
DATABASES = ("users.db", "cache.sqlite3", "audit.sqlite3")
STATE_FILES = (SETTINGS, *DATABASES[1:])
DATA_FOLDERS = ("uploads", "Tài liệu liên quan", "HTTPS")
PORTABLE_EXE = "QuanLyHoSoThanhNien.exe"
LEGACY_LOCAL_DIR = "Quan_Ly_Ho_So_Thanh_Nien"
LEGACY_SECRET_KEYS = ("SECRET_KEY", "QUAN_LY_HO_SO_SECRET", "FLASK_SECRET_KEY")


class MigrationError(Exception):
    """A safely reportable reason an upgrade could not copy data."""


@dataclass
class RuntimeData:
    settings: dict | None
    databases: dict[str, Path]
    folders: dict[str, Path]

    @property
    def exists(self):
        return self.settings is not None or self.databases or self.folders


def _regular_path(path: Path, *, directory: bool) -> bool:
    """Check existing path and ancestors without traversing Windows junctions or symlinks."""
    for part in reversed((path, *path.parents)):
        try:
            metadata = part.lstat()
        except FileNotFoundError:
            return False
        if stat.S_ISLNK(metadata.st_mode) or (
            getattr(metadata, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
        ):
            raise MigrationError("Dữ liệu nằm qua liên kết thư mục hoặc tệp. Hãy chọn đường dẫn trực tiếp.")
        expected_directory = part != path or directory
        if not (stat.S_ISDIR(metadata.st_mode) if expected_directory else stat.S_ISREG(metadata.st_mode)):
            raise MigrationError("Đường dẫn dữ liệu chứa tệp hoặc thư mục sai loại.")
        if not expected_directory and metadata.st_nlink > 1:
            raise MigrationError("Một tệp dữ liệu có nhiều liên kết. Hãy sao chép tệp riêng trước khi chuyển.")
    return True


def _safe_folders(root: Path) -> dict[str, Path]:
    return {name: root / name for name in DATA_FOLDERS if _regular_path(root / name, directory=True)}


def _guard_tree(path: Path) -> None:
    for directory, subdirs, files in os.walk(path):
        for name in subdirs:
            _regular_path(Path(directory) / name, directory=True)
        for name in files:
            _regular_path(Path(directory) / name, directory=False)


def _old_config(source: Path) -> dict[str, str]:
    """Read only legacy settings needed for migration, without loading a dotenv into the process."""
    path = source / ".env"
    if not _regular_path(path, directory=False):
        return {}
    config = {}
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        key, equals, value = line.strip().removeprefix("export ").partition("=")
        key = key.strip()
        if not equals or key not in ("AUTH_DB_PATH", *LEGACY_SECRET_KEYS):
            continue
        value = value.strip()
        if value.startswith(("'", '"')):
            unquoted, closing_quote, remainder = value[1:].partition(value[0])
            if not closing_quote or (remainder.strip() and not remainder.lstrip().startswith("#")):
                raise MigrationError("Không đọc được cấu hình ứng dụng cũ. Hãy kiểm tra tệp .env.")
            value = unquoted
        else:
            value = value.partition(" #")[0].strip()
        if "${" in value:
            raise MigrationError("Cấu hình cũ dùng biến trong đường dẫn hoặc khóa. Cần xác định giá trị trước khi chuyển.")
        config[key] = value
    return config


def _read_settings(path: Path) -> dict | None:
    if not _regular_path(path, directory=False):
        return None
    try:
        settings = json.loads(path.read_text(encoding="utf-8-sig"))
    except (UnicodeError, ValueError):
        raise MigrationError("Tệp settings.json cũ không hợp lệ. Hãy khôi phục từ bản sao lưu.") from None
    if not isinstance(settings, dict):
        raise MigrationError("Tệp settings.json cũ không chứa cấu hình ứng dụng.")
    return settings


def _database_files(folder: Path, names=DATABASES) -> dict[str, Path]:
    return {name: folder / name for name in names if _regular_path(folder / name, directory=False)}


def _legacy_data(source: Path) -> RuntimeData:
    old_config = _old_config(source)
    layouts = (source / "data", source, source / ".quan_ly_ho_so_data")
    state_roots = [folder for folder in layouts if _database_files(folder, STATE_FILES)]
    local = os.environ.get("LOCALAPPDATA")
    if local and (source == _absolute(Path(local) / LEGACY_LOCAL_DIR)):
        local = None
    if not state_roots and local and _regular_path(source / PORTABLE_EXE, directory=False):
        fallback = _absolute(Path(local) / LEGACY_LOCAL_DIR)
        if _database_files(fallback, STATE_FILES):
            state_roots.append(fallback)
    if len(state_roots) > 1:
        raise MigrationError("Tìm thấy nhiều bộ cấu hình hoặc cache cũ. Hãy chọn thư mục chứa bộ dữ liệu cần chuyển.")
    state_root = state_roots[0] if state_roots else source
    settings = _read_settings(state_root / SETTINGS)
    databases = _database_files(state_root, DATABASES[1:])
    custom_auth = old_config.get("AUTH_DB_PATH")
    if custom_auth:
        auth_path = _absolute(source / custom_auth)
        if not _regular_path(auth_path, directory=False):
            raise MigrationError("Không tìm thấy cơ sở dữ liệu tài khoản được chỉ định trong cấu hình cũ.")
    else:
        auth_copies = [folder / "users.db" for folder in layouts if _regular_path(folder / "users.db", directory=False)]
        if state_root not in layouts and _regular_path(state_root / "users.db", directory=False):
            auth_copies.append(state_root / "users.db")
        if len(auth_copies) != 1:
            raise MigrationError("Cần đúng một cơ sở dữ liệu tài khoản cũ để tránh tạo tài khoản mặc định ngoài ý muốn.")
        auth_path, = auth_copies
    databases["users.db"] = auth_path
    for name in LEGACY_SECRET_KEYS:
        if old_config.get(name):
            settings = settings or {}
            settings["flask_secret_key"] = old_config[name]
            break
    return RuntimeData(settings, databases, _safe_folders(source))


def _absolute(path: Path) -> Path:
    return Path(os.path.abspath(path))


def _sqlite_snapshot(source: Path, target: Path, *, users: bool) -> None:
    # A committed WAL may still contain rows that are invisible in a direct copy of the database file.
    for suffix in ("-wal", "-shm", "-journal"):
        _regular_path(source.with_name(source.name + suffix), directory=False)

    last_progress = time.monotonic()
    previous_pages = None

    def progress(_status, remaining, total):
        nonlocal last_progress, previous_pages
        if previous_pages != (remaining, total):
            previous_pages = (remaining, total)
            last_progress = time.monotonic()
        elif time.monotonic() - last_progress > 10:
            raise MigrationError("Cơ sở dữ liệu đang được dùng. Hãy đóng phiên bản cũ rồi thử lại.")

    try:
        with closing(sqlite3.connect(source.as_uri() + "?mode=ro", uri=True)) as original:
            with closing(sqlite3.connect(target)) as snapshot:
                original.backup(snapshot, pages=1024, progress=progress)
                if snapshot.execute("PRAGMA quick_check").fetchone() != ("ok",):
                    raise MigrationError("Một cơ sở dữ liệu sao lưu không vượt qua kiểm tra tính toàn vẹn.")
                if users and snapshot.execute("SELECT 1 FROM users WHERE role = 'admin' LIMIT 1").fetchone() is None:
                    raise MigrationError("Cơ sở dữ liệu tài khoản cũ không có quản trị viên.")
    except sqlite3.Error:
        raise MigrationError("Không sao lưu được cơ sở dữ liệu SQLite. Hãy đóng phiên bản cũ và kiểm tra tệp dữ liệu.") from None


def _write_snapshot(data: RuntimeData, stage: Path) -> None:
    data_dir = stage / "data"
    data_dir.mkdir()
    if data.settings is not None:
        (data_dir / SETTINGS).write_text(json.dumps(data.settings, ensure_ascii=False, indent=2), encoding="utf-8")
    for name, path in data.databases.items():
        _sqlite_snapshot(path, data_dir / name, users=name == "users.db")
    for name, path in data.folders.items():
        _guard_tree(path)
        shutil.copytree(path, stage / name)


def _match_windows_permissions(reference: Path, stage: Path) -> None:
    if os.name != "nt":
        return
    import win32security

    dacl_flag = win32security.DACL_SECURITY_INFORMATION
    object_type = win32security.SE_FILE_OBJECT
    try:
        descriptor = win32security.GetNamedSecurityInfo(str(reference), object_type, dacl_flag)
        inherited = win32security.GetNamedSecurityInfo(str(stage), object_type, dacl_flag)
        stringify = win32security.ConvertSecurityDescriptorToStringSecurityDescriptor
        revision = win32security.SDDL_REVISION_1
        if stringify(descriptor, revision, dacl_flag) == stringify(inherited, revision, dacl_flag):
            return
        win32security.SetNamedSecurityInfo(
            str(stage), object_type, dacl_flag | win32security.PROTECTED_DACL_SECURITY_INFORMATION,
            None, None, descriptor.GetSecurityDescriptorDacl(), None,
        )
    except win32security.error:
        raise MigrationError("Không thể cấp quyền an toàn cho thư mục chứa dữ liệu đang chuyển.") from None


def _relocate_active_upload(data: RuntimeData, source: Path, destination: Path, stage: Path) -> None:
    """Retarget only the copied active upload, keeping exact workbook identities in SQLite."""
    value = data.settings.get("workbook") if data.settings is not None else None
    if not isinstance(value, str):
        return
    old_uploads = source / "uploads"
    workbook = Path(value)
    if not workbook.is_absolute() or not workbook.is_relative_to(old_uploads):
        return
    relative = workbook.relative_to(old_uploads)
    if _absolute(workbook) != workbook or not _regular_path(workbook, directory=False):
        raise MigrationError("Không tìm thấy bản Excel đã tải lên ở đường dẫn an toàn trong bộ dữ liệu cũ.")
    if not _regular_path(stage / "uploads" / relative, directory=False):
        raise MigrationError("Bản Excel đang dùng chưa được sao chép sang thư mục mới.")
    new_path = str(destination / "uploads" / relative)
    old_paths = {value, str(workbook), str(workbook.resolve(strict=True))}
    databases = {
        "cache.sqlite3": ("record_types", "record_meta", "record_files"),
        "audit.sqlite3": ("profile_edit_requests",),
    }
    for name, tables in databases.items():
        path = stage / "data" / name
        if not path.is_file():
            continue
        with closing(sqlite3.connect(path)) as connection, connection:
            existing_tables = {row[0] for row in connection.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            for table in tables:
                if table in existing_tables:
                    columns = {row[1] for row in connection.execute(f"PRAGMA table_info({table})")}
                    if "workbook" in columns:
                        connection.executemany(
                            f"UPDATE {table} SET workbook = ? WHERE workbook = ?", ((new_path, old) for old in old_paths),
                        )
            if name == "cache.sqlite3" and "cache_metadata" in existing_tables:
                connection.executemany(
                    "UPDATE cache_metadata SET value = ? WHERE key = 'workbook' AND value = ?",
                    ((new_path, old) for old in old_paths),
                )
                connection.execute("DELETE FROM cache_metadata WHERE key = 'signature'")
    data.settings["workbook"] = new_path
    (stage / "data" / SETTINGS).write_text(json.dumps(data.settings, ensure_ascii=False, indent=2), encoding="utf-8")


def migrate_legacy(source: Path, destination: Path) -> None:
    source, destination = _absolute(source), _absolute(destination)
    if source == destination or source in destination.parents or destination in source.parents:
        raise MigrationError("Thư mục dữ liệu mới phải tách riêng khỏi thư mục nguồn.")
    if not _regular_path(source, directory=True):
        raise MigrationError("Không tìm thấy thư mục bản portable cũ.")
    existed = _regular_path(destination, directory=True)
    if existed and any(destination.iterdir()):
        raise MigrationError("Thư mục đích đã có dữ liệu. Giữ nguyên cả hai bộ dữ liệu, không ghi đè.")
    data = _legacy_data(source)
    destination.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".qlhs-migration-", dir=destination.parent) as temporary:
        stage = Path(temporary)
        if existed:
            _match_windows_permissions(destination, stage)
        _write_snapshot(data, stage)
        _relocate_active_upload(data, source, destination, stage)
        if existed:
            destination.rmdir()
        stage.rename(destination)


def backup_installed(root: Path) -> Path | None:
    root = _absolute(root)
    if not _regular_path(root, directory=True):
        return None
    data_dir = root / "data"
    data = RuntimeData(_read_settings(data_dir / SETTINGS), _database_files(data_dir), _safe_folders(root))
    if not data.exists:
        return None
    backups = root / "backups"
    _regular_path(backups, directory=True)
    backups.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".qlhs-backup-", dir=backups) as temporary:
        stage = Path(temporary)
        _write_snapshot(data, stage)
        stamp = datetime.now(timezone.utc).strftime("%Y%m%d-%H%M%S-%f")
        snapshot = backups / stamp
        stage.rename(snapshot)
    return snapshot


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    action = parser.add_mutually_exclusive_group(required=True)
    action.add_argument("--migrate-legacy", type=Path, metavar="SOURCE")
    action.add_argument("--backup-data", action="store_true")
    parser.add_argument("--data-root", required=True, type=Path, metavar="DEST")
    args = parser.parse_args(argv)
    try:
        if args.migrate_legacy:
            migrate_legacy(args.migrate_legacy, args.data_root)
            print("Đã chuyển dữ liệu từ bản cũ.")
        elif backup_installed(args.data_root) is None:
            print("Chưa có dữ liệu cần sao lưu.")
        else:
            print("Đã sao lưu dữ liệu trước khi cập nhật.")
    except MigrationError as error:
        print(str(error), file=sys.stderr)
        return 1
    except (OSError, UnicodeError, RuntimeError, sqlite3.Error):
        # File errors can contain paths with identifiable names. Keep installer output generic.
        print("Không thể hoàn tất thao tác dữ liệu. Hãy kiểm tra quyền truy cập và dung lượng đĩa.", file=sys.stderr)
        return 1
    return 0
