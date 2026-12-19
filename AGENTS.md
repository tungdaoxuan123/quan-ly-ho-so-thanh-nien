# Repository Guidelines

## Project Structure

`run.py` starts the Flask app in `src/quan_ly_ho_so/`. Add routes in `app.py`, Excel import, export, and SQLite cache logic in `workbook/`, form definitions in `forms/`, and Word generation in `word/`. Authentication lives in `auth/` and UI templates live in `web/`. Find the blank Excel and Word templates under `Mau_*` at the root and the Diện export templates under `template/`. Tests live in `tests/`.

## Build, Test, and Development Commands

Run these from PowerShell at the repository root. Create a virtual environment with `py -3 -m venv .venv`.

- `.\.venv\Scripts\python.exe -m pip install -r requirements.txt` installs app dependencies.
- `.\.venv\Scripts\python.exe run.py` launches the local app at `http://127.0.0.1:3000` by default.
- `.\.venv\Scripts\python.exe -m unittest discover -s tests -t . -v` runs the automated suite.
- `.\build_windows.bat` builds the PyInstaller executable under `dist\QuanLyHoSoThanhNien` on Windows.
- Follow `README.md` to archive the fresh EXE build and verify the Windows offline ZIP.

## Coding Style and Naming

Use four spaces for Python indentation, `snake_case` for modules and functions, `PascalCase` for classes, and `UPPER_CASE` for constants. Preserve Vietnamese accents in UI text and workbook headers. Run `git diff --check` before submitting.

## Testing Guidelines

Use `unittest.TestCase` with `test_*.py` files and `test_*` methods. Generate workbooks and databases in temporary directories. Cover successful workflows and relevant edge cases using `TEST_PLAN.md`. For Windows packaging changes, follow `TEST_REPORT.md` to check the built executable and release archive.

## Commits and Pull Requests

Use short, specific commit subjects that describe the change, following examples such as `Prevent approval updates from overwriting unrelated profile data`. In PRs, summarize user-visible changes, link related issues when available, and list the checks you ran. Include screenshots for UI changes using synthetic data.

## Local Data

Use `.env.example` for configuration reference. Keep real workbooks, credentials, SQLite databases, uploads, and generated records out of Git.
