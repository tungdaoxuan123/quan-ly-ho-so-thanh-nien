"""Exercise the NSIS test build with isolated registry keys, files, and loopback.

Usage: python tests/check_installer.py <...-test.exe> <new temp directory>
The directory must match the -TestRoot used to compile that installer.
"""

import argparse
import contextlib
import hashlib
import json
import os
import re
import secrets
import socket
import sqlite3
import subprocess
import sys
import tempfile
import time
import winreg
from pathlib import Path


REGISTRY_KEY = None
APP = "QuanLyHoSoThanhNien.exe"
UNINSTALL = "Uninstall-QuanLyHoSoThanhNien.exe"
PASSWORD = "Synthetic-install-test-123!"


def registry():
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, REGISTRY_KEY, 0, winreg.KEY_READ | winreg.KEY_WOW64_64KEY)
    except FileNotFoundError:
        return None
    with key:
        return {
            name: winreg.QueryValueEx(key, name)[0]
            for name in ("InstallLocation", "ProgramDir", "PreviousProgramDir", "DisplayVersion")
        }


def wait_for(predicate, seconds, error):
    stop = time.monotonic() + seconds
    while time.monotonic() < stop:
        value = predicate()
        if value:
            return value
        time.sleep(0.1)
    raise AssertionError(error)


def run_setup(installer, root, legacy=None, expected=0):
    # NSIS FileFunc.GetOptions accepts quotes around each value, not around the whole option.
    arguments = f'"{installer}" /S /REQUIRETEST="{root}"'
    if legacy:
        arguments += f' /LEGACY="{legacy}"'
    result = subprocess.run(arguments, cwd=root, timeout=150, creationflags=subprocess.CREATE_NO_WINDOW)
    if expected == 0:
        error_log = root / "setup-error.log"
        details = error_log.read_bytes()[-1000:] if error_log.exists() else b""
        assert result.returncode == 0, f"Setup exited {result.returncode}: {details}"
        info = registry()
        assert info and (Path(info["ProgramDir"]) / APP).is_file(), "The registry did not select a complete program"
        return Path(info["ProgramDir"])
    assert result.returncode != 0, "Setup accepted an incompatible migration"


def uninstall(root):
    uninstaller = root / "program" / UNINSTALL
    assert uninstaller.is_file(), "The installed uninstaller is missing"
    result = subprocess.run([str(uninstaller), "/S"], cwd=root, timeout=90, creationflags=subprocess.CREATE_NO_WINDOW)
    assert result.returncode == 0, f"Uninstaller exited {result.returncode}"
    wait_for(lambda: registry() is None, 40, "Uninstall did not remove the test registration")
    wait_for(lambda: not uninstaller.exists(), 40, "Uninstall did not remove its generated executable")


def mock_registered_flat_install(root):
    location = root / "program"
    location.mkdir(exist_ok=True)
    (location / APP).write_bytes(b"old program, fixture only")
    (location / "Uninstall.exe").write_bytes(b"old uninstaller, fixture only")
    # Use a native process so Microsoft Store Python cannot virtualize these writes.
    env = os.environ | {
        "QLHS_TEST_REGISTRY": f"HKCU:\\{REGISTRY_KEY}",
        "QLHS_TEST_INSTALL": str(location),
        "QLHS_TEST_UNINSTALL": f'"{location / "Uninstall.exe"}"',
    }
    powershell = Path(os.environ["SystemRoot"]) / "System32/WindowsPowerShell/v1.0/powershell.exe"
    subprocess.run(
        [str(powershell), "-NoProfile", "-NonInteractive", "-Command",
         "$ErrorActionPreference='Stop'; "
         "New-Item -Path $env:QLHS_TEST_REGISTRY -Force | Out-Null; "
         "Set-ItemProperty -Path $env:QLHS_TEST_REGISTRY -Name InstallLocation -Value $env:QLHS_TEST_INSTALL; "
         "Set-ItemProperty -Path $env:QLHS_TEST_REGISTRY -Name DisplayVersion -Value '1.0.0'; "
         "Set-ItemProperty -Path $env:QLHS_TEST_REGISTRY -Name UninstallString -Value $env:QLHS_TEST_UNINSTALL"],
        check=True, env=env, creationflags=subprocess.CREATE_NO_WINDOW,
    )


def workbook_fixture(root):
    from tests.test_quan_ly_ho_so import create_test_workbook
    from quan_ly_ho_so.auth.config import set_auth_database_path
    from quan_ly_ho_so.auth.db import auth_database_connection
    from quan_ly_ho_so.services.audit import log_action
    from quan_ly_ho_so.state import state
    from quan_ly_ho_so.workbook.cache import set_record_attribute
    from quan_ly_ho_so.workbook.manager import set_workbook
    from werkzeug.security import generate_password_hash

    legacy = root / "legacy portable folder"
    legacy.mkdir()
    workbook = legacy / "test records.xlsx"
    create_test_workbook(workbook)
    settings = {"workbook": str(workbook), "flask_secret_key": secrets.token_hex(32)}
    (legacy / "settings.json").write_text(json.dumps(settings), encoding="utf-8")
    set_auth_database_path(legacy / "users.db")
    state["database"] = legacy / "cache.sqlite3"
    try:
        with contextlib.closing(auth_database_connection()) as db, db:
            db.execute(
                "UPDATE users SET password_hash=?, must_change_password=0 WHERE username='admin'",
                (generate_password_hash(PASSWORD),),
            )
        set_workbook(workbook, persist=False)
        with contextlib.closing(sqlite3.connect(state["database"])) as connection:
            person = connection.execute("SELECT citizen_id FROM records WHERE stt='1'").fetchone()[0]
        set_record_attribute(workbook, person, "quarter", "Khu phố 7")
        log_action("admin", "update", "1", "Installer fixture")
    finally:
        set_auth_database_path(None)
        state["database"] = None
    document = Path("Tài liệu liên quan") / person / "test-document.pdf"
    (legacy / document).parent.mkdir(parents=True)
    (legacy / document).write_bytes(b"%PDF-1.0 synthetic file fixture")
    return legacy, workbook, settings, document


def verify_data(storage, settings, document):
    actual = json.loads((storage / "data" / "settings.json").read_text(encoding="utf-8"))
    assert actual["workbook"] == settings["workbook"], "Excel path was changed"
    assert actual["flask_secret_key"] == settings["flask_secret_key"], "Existing sessions were invalidated"
    with contextlib.closing(sqlite3.connect(storage / "data" / "cache.sqlite3")) as db:
        assert db.execute("SELECT COUNT(*) FROM record_types WHERE quarter=?", ("Khu phố 7",)).fetchone()[0] == 1
    with contextlib.closing(sqlite3.connect(storage / "data" / "audit.sqlite3")) as db:
        assert db.execute("SELECT COUNT(*) FROM audit_log WHERE record_name='Installer fixture'").fetchone()[0] == 1
    assert (storage / document).read_bytes() == b"%PDF-1.0 synthetic file fixture"


@contextlib.contextmanager
def running_application(program, storage, root):
    from tests.check_live_features import Client

    with socket.socket() as listener:
        listener.bind(("127.0.0.1", 0))
        port = listener.getsockname()[1]
    log = root / f"app-{program.name}.log"
    environment = {
        **os.environ, "QLHS_DATA_DIR": str(storage), "QLHS_HOST": "127.0.0.1", "QLHS_PORT": str(port),
        "QLHS_ALLOW_MULTIPLE_INSTANCES": "1", "QLHS_ONLINE": "0", "OPEN_BROWSER": "0",
    }
    with log.open("wb") as output:
        process = subprocess.Popen(
            [str(program / APP)], cwd=program, env=environment,
            stdout=output, stderr=subprocess.STDOUT, creationflags=subprocess.CREATE_NO_WINDOW,
        )
        client = Client(f"http://127.0.0.1:{port}")

        def ready():
            if process.poll() is not None:
                raise AssertionError(log.read_text(encoding="utf-8", errors="replace"))
            try:
                return client.request("/login")[0] == 200
            except OSError:
                return False

        try:
            wait_for(ready, 30, "Installed application did not start")
            yield process, client
        finally:
            if process.poll() is None:
                process.terminate()  # Only this isolated test child, if the installer did not stop it.
                process.wait(timeout=10)


def main():
    global REGISTRY_KEY
    parser = argparse.ArgumentParser()
    parser.add_argument("installer", type=Path)
    parser.add_argument("test_root", type=Path)
    inputs = parser.parse_args()
    installer = inputs.installer.resolve(strict=True)
    root = inputs.test_root.resolve()
    REGISTRY_KEY = rf"Software\QuanLyHoSoThanhNien\InstallerTest-{root.name}"
    temporary = Path(tempfile.gettempdir()).resolve()
    if (
        not re.fullmatch(r"QuanLyHoSoThanhNien-Setup-\d+(?:\.\d+){2,3}-test\.exe", installer.name)
        or temporary not in root.parents
        or not re.fullmatch(r"[a-zA-Z0-9-]+", root.name)
        or (root.exists() and any(root.iterdir()))
        or registry() is not None
    ):
        raise ValueError("Use a freshly compiled test installer and an empty, unused test root below TEMP.")
    root.mkdir(parents=True, exist_ok=True)
    os.environ["QLHS_DATA_DIR"] = str(root / "fixture-application-state")
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

    # The fresh path has no workbook or accounts until the application first starts.
    program = run_setup(installer, root)
    assert not (root / "storage" / "data" / "users.db").exists()
    uninstall(root)
    assert not (program / APP).exists()
    print("Fresh installation and uninstallation passed.")

    legacy, workbook, settings, document = workbook_fixture(root)
    workbook_hash = hashlib.sha256(workbook.read_bytes()).hexdigest()
    storage = root / "storage"
    program = run_setup(installer, root, legacy)
    verify_data(storage, settings, document)
    assert (legacy / document).is_file(), "Legacy documents were moved or deleted"
    assert json.loads((legacy / "settings.json").read_text(encoding="utf-8")) == settings
    print("Portable migration preserved credentials, workbook selection, quarter, audit and documents.")

    unknown = root / "program" / "legacy files.txt"
    unknown.write_text("preserve me", encoding="utf-8")
    with running_application(program, storage, root) as (process, client):
        assert "Nguyễn Văn An" in client.login(password=PASSWORD), "The migrated administrator could not open Excel"
        new_program = run_setup(installer, root)
        assert process.wait(timeout=10) == 0, "Setup did not request a graceful exit"
    assert new_program != program and (program / APP).is_file(), "The previous generation was not retained"
    assert any((storage / "backups").iterdir()), "Upgrade did not back up the runtime data"
    verify_data(storage, settings, document)
    assert unknown.read_text(encoding="utf-8") == "preserve me"
    print("Running upgrade completed, backed up runtime data, and retained the previous program.")

    run_setup(installer, root, legacy, expected=1)
    assert Path(registry()["ProgramDir"]) == new_program, "A conflicting migration replaced the active program"
    verify_data(storage, settings, document)
    uninstall(root)
    assert not (program / APP).exists() and not (new_program / APP).exists()
    assert unknown.is_file()
    verify_data(storage, settings, document)
    reinstalled = run_setup(installer, root)
    with running_application(reinstalled, storage, root) as (_, client):
        assert "Nguyễn Văn An" in client.login(password=PASSWORD)
    uninstall(root)
    verify_data(storage, settings, document)
    assert hashlib.sha256(workbook.read_bytes()).hexdigest() == workbook_hash
    print("Conflicting migration, uninstall, reinstall and imported workbook integrity passed.")

    mock_registered_flat_install(root)
    run_setup(installer, root)
    assert not (root / "program" / APP).exists()
    assert not (root / "program" / "Uninstall.exe").exists()
    archive = root / "program" / "legacy-disabled"
    assert (archive / (APP + ".disabled")).read_bytes() == b"old program, fixture only"
    assert (archive / "Uninstall.exe.disabled").read_bytes() == b"old uninstaller, fixture only"
    assert unknown.is_file()
    uninstall(root)
    verify_data(storage, settings, document)
    print("Canonical 1.0.0 upgrade disabled only the two old entry points and preserved data.")


if __name__ == "__main__":
    main()
