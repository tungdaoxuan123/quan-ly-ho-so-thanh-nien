"""Generate a PyInstaller Windows version-info file from quan_ly_ho_so.version."""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from quan_ly_ho_so.version import APP_DISPLAY_NAME, APP_NAME, APP_PUBLISHER, APP_VERSION


def _version_tuple(version: str) -> tuple[int, int, int, int]:
    parts = [int(p) for p in version.split(".") if p.isdigit()]
    while len(parts) < 4:
        parts.append(0)
    return tuple(parts[:4])


def main() -> None:
    out_path = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "build" / "version_info.txt"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    v_tuple = _version_tuple(APP_VERSION)
    content = f"""# UTF-8
VSVersionInfo(
  ffi=FixedFileInfo(
    filevers={v_tuple},
    prodvers={v_tuple},
    mask=0x3F,
    flags=0x0,
    OS=0x40004,
    fileType=0x1,
    subtype=0x0,
    date=(0, 0)
  ),
  kids=[
    StringFileInfo(
      [
        StringTable(
          '040904B0',
          [
            StringStruct('CompanyName', {APP_PUBLISHER!r}),
            StringStruct('FileDescription', {APP_DISPLAY_NAME!r}),
            StringStruct('FileVersion', {APP_VERSION!r}),
            StringStruct('InternalName', {APP_NAME!r}),
            StringStruct('OriginalFilename', {APP_NAME + '.exe'!r}),
            StringStruct('ProductName', {APP_DISPLAY_NAME!r}),
            StringStruct('ProductVersion', {APP_VERSION!r}),
          ]
        )
      ]
    ),
    VarFileInfo([VarStruct('Translation', [1033, 1200])])
  ]
)
"""
    out_path.write_text(content, encoding="utf-8")
    print(f"Generated {out_path} (version {APP_VERSION})")


if __name__ == "__main__":
    main()
