# Repository Guidelines

## Project Structure

`run.py` starts the Flask app built by `create_app()` in `src/quan_ly_ho_so/__init__.py` (served via Waitress by default in `src/quan_ly_ho_so/app.py`). Add routes as Blueprints in `blueprints/` (`main`, `auth`, `admin`, `records`, `exports`, `guest`), domain services (`approvals`, `attachments`, `audit`, `documents`, `security`, `throttle`) in `services/`, Excel import, export, and SQLite cache logic in `workbook/`, form definitions in `forms/`, Word generation in `word/`, and shared helpers (`console_log`, `text`) in `utils/`. Authentication lives in `auth/`, Jinja2 HTML templates live in `templates/`, and CSS/JS/favicon assets live in `static/`. Find the blank Excel/Word templates and Diện export templates under `resources/` and launcher/build shell scripts under `scripts/`. Tests live in `tests/`.

## Build, Test, and Development Commands

Run these from PowerShell at the repository root. Create a virtual environment with `py -3 -m venv .venv`.

- `.\.venv\Scripts\python.exe -m pip install -r requirements.txt` installs app dependencies.
- `.\.venv\Scripts\python.exe run.py` launches the local app on `http://0.0.0.0:3000` (Waitress) and opens the browser at the detected LAN IP (`http://<LAN-IP>:3000`) by default.
- `.\.venv\Scripts\python.exe -m unittest discover -s tests -t . -v` runs the automated suite.
- `bash scripts/build_windows.sh` builds the PyInstaller executable under `dist/QuanLyHoSoThanhNien`.
- Follow `README.md` to archive the fresh EXE build and verify the Windows offline ZIP with `tests/check_offline_package.py`.

## Coding Style and Naming

Use four spaces for Python indentation, `snake_case` for modules and functions, `PascalCase` for classes, and `UPPER_CASE` for constants. Preserve Vietnamese accents in UI text and workbook headers. Run `git diff --check` before submitting.

## Testing Guidelines

Use `unittest.TestCase` with `test_*.py` files and `test_*` methods. Generate workbooks and databases in temporary directories and isolate auth DB paths with `set_auth_database_path()`. Cover successful workflows and relevant edge cases. For Windows packaging changes, run `tests/check_offline_package.py` against the built offline ZIP archive.

## Commits and Pull Requests

Use short, specific commit subjects that describe the change, following examples such as `Prevent approval updates from overwriting unrelated profile data`. In PRs, summarize user-visible changes, link related issues when available, and list the checks you ran. Include screenshots for UI changes using synthetic data.

## Configuration and Local Data

The app does not use `.env` files. Core settings (`FLASK_RUN_HOST`, `FLASK_RUN_PORT`, `FLASK_DEBUG` in `src/quan_ly_ho_so/config.py`; `AUTH_DB_PATH`, `DEFAULT_ADMIN_USERNAME`, `DEFAULT_ADMIN_PASSWORD`, `DEFAULT_USER_PASSWORD`, `PERMANENT_SESSION_LIFETIME_DAYS` in `src/quan_ly_ho_so/auth/config.py`) are hardcoded. On first run, `data/settings.json` auto-generates and persists `flask_secret_key`, and `data/users.db` auto-generates with the default `admin` account flagged to change its password on first login. Keep real workbooks, `data/` runtime databases/settings, `uploads/`, `Tài liệu liên quan/`, and generated Word records out of Git.
