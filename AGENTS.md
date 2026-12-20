# Repository Guidelines

## Project Structure

`run.py` starts the Flask app built by `create_app()` in `src/quan_ly_ho_so/__init__.py`. Add routes as Blueprints in `blueprints/`, domain services (`approvals`, `attachments`, `audit`, `documents`, `security`, `throttle`) in `services/`, Excel import, export, and SQLite cache logic in `workbook/`, form definitions in `forms/`, and Word generation in `word/`. Authentication lives in `auth/`, Jinja2 HTML templates live in `templates/`, and CSS/static assets live in `static/`. Find the blank Excel/Word templates and Diện export templates under `resources/` and launcher/build shell scripts under `scripts/`. Tests live in `tests/`.

## Build, Test, and Development Commands

Run these from PowerShell at the repository root. Create a virtual environment with `py -3 -m venv .venv`.

- `.\.venv\Scripts\python.exe -m pip install -r requirements.txt` installs app dependencies.
- `.\.venv\Scripts\python.exe run.py` launches the local app on `http://0.0.0.0:3000` and opens the browser at the detected LAN IP (`http://<LAN-IP>:3000`) by default.
- `.\.venv\Scripts\python.exe -m unittest discover -s tests -t . -v` runs the automated suite.
- `bash scripts/build_windows.sh` builds the PyInstaller executable under `dist/QuanLyHoSoThanhNien`.
- Follow `README.md` to archive the fresh EXE build and verify the Windows offline ZIP.

## Coding Style and Naming

Use four spaces for Python indentation, `snake_case` for modules and functions, `PascalCase` for classes, and `UPPER_CASE` for constants. Preserve Vietnamese accents in UI text and workbook headers. Run `git diff --check` before submitting.

## Testing Guidelines

Use `unittest.TestCase` with `test_*.py` files and `test_*` methods. Generate workbooks and databases in temporary directories. Cover successful workflows and relevant edge cases using `TEST_PLAN.md`. For Windows packaging changes, follow `TEST_REPORT.md` to check the built executable and release archive.

## Commits and Pull Requests

Use short, specific commit subjects that describe the change, following examples such as `Prevent approval updates from overwriting unrelated profile data`. In PRs, summarize user-visible changes, link related issues when available, and list the checks you ran. Include screenshots for UI changes using synthetic data.

## Local Data

Use `.env.example` for configuration reference. Keep real workbooks, credentials, SQLite databases, uploads, and generated records out of Git.
