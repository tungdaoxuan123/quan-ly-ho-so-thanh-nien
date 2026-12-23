"""Stage and retire only installer-owned Windows application files."""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import stat
import subprocess
import sys
import tempfile
import uuid
from pathlib import Path, PurePosixPath

APP_EXE = "QuanLyHoSoThanhNien.exe"
MANIFEST = ".qlhs-program-files.json"
LEGACY_ENTRYPOINTS = (APP_EXE, "Uninstall.exe")
LEGACY_DIRECTORY = "legacy-disabled"
UNINSTALL_EXE = "Uninstall-QuanLyHoSoThanhNien.exe"
GENERATION = re.compile(r"program-\d+(?:\.\d+){2,3}-[0-9a-f]{12}")
VERSION = re.compile(r"\d+(?:\.\d+){2,3}")
SHA256 = re.compile(r"[0-9a-f]{64}")
REPARSE_POINT = 0x400


def inspect_path(path: Path):
    """Reject aliases before accessing an elevated install or remove target."""
    if not path.is_absolute():
        raise ValueError("An absolute path is required.")
    result = None
    for part in (*reversed(path.parents), path):
        try:
            result = part.lstat()
        except FileNotFoundError:
            return None
        if stat.S_ISLNK(result.st_mode) or getattr(result, "st_file_attributes", 0) & REPARSE_POINT:
            raise ValueError(f"Links and junctions are not supported: {part}")
    return result


def local_path(value: str | Path) -> Path:
    path = Path(os.path.abspath(value))
    if os.name == "nt" and str(path).startswith("\\\\"):
        raise ValueError("Use a local drive for the Windows installer.")
    inspect_path(path)
    return path


def digest(path: Path) -> str:
    value = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            value.update(block)
    return value.hexdigest()


def owned_relative_path(value: str) -> PurePosixPath:
    path = PurePosixPath(value)
    if (
        not path.parts
        or path.is_absolute()
        or path.as_posix() != value
        or any(part in {".", ".."} or any(ch in part for ch in "\\:*?\"<>|") for part in path.parts)
        or any(part.endswith((".", " ")) for part in path.parts)
        or path.name.casefold() == MANIFEST.casefold()
    ):
        raise ValueError("Invalid path in program payload.")
    return path


def file_inventory(root: Path) -> dict[str, str]:
    inventory = {}

    def fail(error):
        raise error

    for directory, folders, files in os.walk(root, onerror=fail):
        for name in folders:
            inspect_path(Path(directory) / name)
        for name in files:
            file = Path(directory) / name
            if not stat.S_ISREG(inspect_path(file).st_mode):
                raise ValueError(f"Expected a regular program file: {name}")
            relative = owned_relative_path(file.relative_to(root).as_posix())
            inventory[relative.as_posix()] = digest(file)
    if APP_EXE not in inventory:
        raise ValueError("The staged program executable is missing.")
    return inventory


def publish_program(payload: Path, install_root: Path, version: str) -> Path:
    payload = local_path(payload)
    install_root = local_path(install_root)
    if not VERSION.fullmatch(version):
        raise ValueError("Invalid version.")
    if not payload.is_dir() or payload == install_root or payload in install_root.parents:
        raise ValueError("Use a separate installer staging directory.")
    inventory = file_inventory(payload)
    install_root.mkdir(parents=True, exist_ok=True)
    stage = Path(tempfile.mkdtemp(prefix=".stage-", dir=install_root))
    target = install_root / f"program-{version}-{uuid.uuid4().hex[:12]}"
    try:
        for name, checksum in inventory.items():
            source = payload.joinpath(*PurePosixPath(name).parts)
            destination = stage.joinpath(*PurePosixPath(name).parts)
            destination.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(source, destination)
            if digest(destination) != checksum:
                raise OSError("The program payload changed while it was being copied.")
        (stage / MANIFEST).write_text(json.dumps(inventory, ensure_ascii=True), encoding="utf-8")
        stage.rename(target)
    finally:
        if stage.exists():
            inspect_path(stage)
            shutil.rmtree(stage)
    return target


def remove_empty_folders(root: Path, paths: list[Path]) -> None:
    directories = {path for file in paths for path in file.parents if path == root or root in path.parents}
    for path in sorted(directories, key=lambda directory: -len(directory.parts)):
        try:
            path.rmdir()
        except OSError:
            pass


def managed_program(install_root: Path, program: Path) -> tuple[Path, Path]:
    root = local_path(install_root)
    program = local_path(program)
    if program.parent != root or not GENERATION.fullmatch(program.name):
        raise ValueError("This is not an installer-owned program directory.")
    return root, program


def publish_uninstaller(source: Path, install_root: Path, *, replace_registered=False) -> None:
    source = local_path(source)
    root = local_path(install_root)
    if not source.is_file():
        raise ValueError("The staged uninstaller is missing.")
    target = root / UNINSTALL_EXE
    if inspect_path(target):
        if target.is_file() and digest(source) == digest(target):
            return
        if not replace_registered:
            raise ValueError("An unrelated uninstaller already exists in the application directory.")
    with tempfile.NamedTemporaryFile(dir=root, prefix=".uninstall-", suffix=".exe", delete=False) as handle:
        staged = Path(handle.name)
    try:
        shutil.copyfile(source, staged)
        staged.replace(target)
    finally:
        staged.unlink(missing_ok=True)


def retire_program(install_root: Path, program: Path) -> bool:
    root, program = managed_program(install_root, program)
    if not program.exists():
        return True
    manifest = program / MANIFEST
    inspect_path(manifest)
    inventory = json.loads(manifest.read_text(encoding="utf-8"))
    if not isinstance(inventory, dict) or APP_EXE not in inventory:
        raise ValueError("The installed program manifest is invalid.")
    eligible = []
    seen = set()
    for name, checksum in inventory.items():
        relative = owned_relative_path(name)
        if name.casefold() in seen or not isinstance(checksum, str) or not SHA256.fullmatch(checksum):
            raise ValueError("The installed program manifest is invalid.")
        seen.add(name.casefold())
        file = program.joinpath(*relative.parts)
        info = inspect_path(file)
        if info and stat.S_ISREG(info.st_mode) and digest(file) == checksum:
            eligible.append(file)
    retired = Path(tempfile.mkdtemp(prefix=".retired-", dir=root))
    moves = []
    try:
        for source in [*eligible, manifest]:
            destination = retired / source.relative_to(program)
            destination.parent.mkdir(parents=True, exist_ok=True)
            source.rename(destination)
            moves.append((source, destination))
    except OSError:
        for source, destination in reversed(moves):
            destination.rename(source)
        remove_empty_folders(retired, [destination for _, destination in moves])
        try:
            retired.rmdir()
        except OSError:
            pass
        raise
    for _, destination in moves:
        destination.unlink()
    remove_empty_folders(retired, [destination for _, destination in moves])
    remove_empty_folders(program, [*eligible, manifest])
    return not program.exists()


def archive_flat_entrypoints(install_root: Path) -> None:
    root = local_path(install_root)
    archive = root / LEGACY_DIRECTORY
    marker = archive / "entrypoints.json"
    if inspect_path(archive):
        if not inspect_path(marker):
            raise ValueError("An unrelated legacy recovery directory already exists.")
        names = json.loads(marker.read_text(encoding="utf-8"))
        if not isinstance(names, list) or any(name not in LEGACY_ENTRYPOINTS for name in names):
            raise ValueError("Invalid legacy recovery marker.")
        for name in names:
            if inspect_path(root / name) or not inspect_path(archive / (name + ".disabled")):
                raise ValueError("Legacy recovery files do not match the previous install.")
        return
    names = []
    for name in LEGACY_ENTRYPOINTS:
        info = inspect_path(root / name)
        if info:
            if not stat.S_ISREG(info.st_mode):
                raise ValueError("A legacy program entry point is not a regular file.")
            names.append(name)
    archive.mkdir()
    moved = []
    try:
        for name in names:
            (root / name).rename(archive / (name + ".disabled"))
            moved.append(name)
        marker.write_text(json.dumps(names), encoding="ascii")
    except OSError:
        for name in reversed(moved):
            (archive / (name + ".disabled")).rename(root / name)
        marker.unlink(missing_ok=True)
        archive.rmdir()
        raise


def restore_flat_entrypoints(install_root: Path) -> None:
    root = local_path(install_root)
    archive = root / LEGACY_DIRECTORY
    marker = archive / "entrypoints.json"
    if not inspect_path(marker):
        return
    names = json.loads(marker.read_text(encoding="utf-8"))
    if not isinstance(names, list) or any(name not in LEGACY_ENTRYPOINTS for name in names):
        raise ValueError("Invalid legacy recovery marker.")
    for name in names:
        if inspect_path(root / name) or not inspect_path(archive / (name + ".disabled")):
            raise ValueError("Legacy recovery would overwrite an existing file.")
    restored = []
    try:
        for name in names:
            (archive / (name + ".disabled")).rename(root / name)
            restored.append(name)
    except OSError:
        for name in reversed(restored):
            (root / name).rename(archive / (name + ".disabled"))
        raise
    marker.unlink()
    remove_empty_folders(archive, [marker])


def powershell(script: str, **values: str) -> None:
    engine = Path(os.environ["SystemRoot"]) / "System32/WindowsPowerShell/v1.0/powershell.exe"
    encoding = "[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false); "
    environment = {key: value for key, value in os.environ.items() if key.upper() != "PSMODULEPATH"}
    # Use the system modules for this Windows PowerShell process, regardless of the calling shell.
    environment["PSModulePath"] = str(engine.parent / "Modules")
    environment.update(values)
    result = subprocess.run(
        [str(engine), "-NoLogo", "-NoProfile", "-NonInteractive", "-Command", encoding + script],
        env=environment,
        capture_output=True,
        encoding="utf-8",
        errors="replace",
        creationflags=subprocess.CREATE_NO_WINDOW,
    )
    if result.returncode:
        raise OSError(result.stderr.strip() or f"Windows process check failed ({result.returncode}).")


def check_stopped(executable: Path) -> None:
    executable = local_path(executable)
    if not executable.is_file():
        return
    powershell(
        r"""$ErrorActionPreference = 'Stop'
        foreach ($item in Get-Process -Name 'QuanLyHoSoThanhNien' -ErrorAction SilentlyContinue) {
            if ([string]::IsNullOrWhiteSpace($item.Path) -or $item.Path -ieq $env:QLHS_INSTALL_PROBE) {
                throw 'Close the running application before continuing.'
            }
        }
        exit 0""",
        QLHS_INSTALL_PROBE=str(executable),
    )


def grant_storage_account(data_root: Path, requested_sid: str) -> None:
    root = local_path(data_root)
    if requested_sid and not re.fullmatch(r"S-1-\d+(?:-\d+)+", requested_sid, re.ASCII):
        raise ValueError("Invalid Windows account SID.")
    root.mkdir(parents=True, exist_ok=True)
    powershell(
        r"""$ErrorActionPreference = 'Stop'
        $sid = $env:QLHS_INSTALL_SID
        if (-not $sid) {
            $session = (Get-Process -Id $PID).SessionId
            $shells = Get-CimInstance Win32_Process -Filter "Name = 'explorer.exe' AND SessionId = $session"
            $owners = @($shells | ForEach-Object {
                (Invoke-CimMethod -InputObject $_ -MethodName GetOwnerSid).Sid
            } | Where-Object { $_ } | Select-Object -Unique)
            if ($owners.Count -gt 1) { throw 'Specify the Windows application account SID.' }
            if ($owners.Count -eq 1) {
                $sid = $owners[0]
            } else {
                $sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
            }
        }
        $storage = $env:QLHS_INSTALL_DATA
        $folders = [Collections.Generic.Stack[string]]::new()
        $folders.Push($storage)
        $changes = [Collections.Generic.List[psobject]]::new()
        $broad = @('S-1-5-32-545', 'S-1-5-11', 'S-1-1-0')
        $sidType = [System.Security.Principal.SecurityIdentifier]
        while ($folders.Count) {
            $folder = $folders.Pop()
            foreach ($item in Get-ChildItem -LiteralPath $folder -Force) {
                if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) {
                    throw 'The data directory contains a link. The installer left its permissions unchanged.'
                }
                if ($item.PSIsContainer) { $folders.Push($item.FullName) }
                $acl = Get-Acl -LiteralPath $item.FullName
                $legacyRules = @($acl.GetAccessRules($true, $false, $sidType) | Where-Object {
                    $_.IdentityReference.Value -in $broad -and $_.AccessControlType -eq 'Allow'
                })
                if ($legacyRules.Count) {
                    $before = $acl.Sddl
                    foreach ($rule in $legacyRules) { $acl.RemoveAccessRuleSpecific($rule) }
                    $changes.Add([pscustomobject]@{ Path = $item.FullName; Before = $before; After = $acl })
                }
            }
        }
        $acl = Get-Acl -LiteralPath $storage
        $acl.SetAccessRuleProtection($true, $false)
        foreach ($broadGroup in $broad) {
            $acl.PurgeAccessRules([System.Security.Principal.SecurityIdentifier]::new($broadGroup))
        }
        foreach ($entry in @(@('S-1-5-32-544', 'FullControl'), @('S-1-5-18', 'FullControl'), @($sid, 'Modify'))) {
            if ($entry[0] -in 'S-1-5-32-544', 'S-1-5-18' -and $entry[1] -eq 'Modify') { continue }
            $identity = [System.Security.Principal.SecurityIdentifier]::new($entry[0])
            $inheritance = [System.Security.AccessControl.InheritanceFlags]'ContainerInherit,ObjectInherit'
            $rule = [System.Security.AccessControl.FileSystemAccessRule]::new(
                $identity, $entry[1], $inheritance, 'None', 'Allow'
            )
            $acl.SetAccessRule($rule)
        }
        $applied = [Collections.Generic.Stack[psobject]]::new()
        try {
            foreach ($change in $changes) {
                Set-Acl -LiteralPath $change.Path -AclObject $change.After
                $applied.Push($change)
            }
            Set-Acl -LiteralPath $storage -AclObject $acl
        } catch {
            while ($applied.Count) {
                $change = $applied.Pop()
                $previous = Get-Acl -LiteralPath $change.Path
                $previous.SetSecurityDescriptorSddlForm($change.Before)
                Set-Acl -LiteralPath $change.Path -AclObject $previous
            }
            throw
        }
        """,
        QLHS_INSTALL_DATA=str(root),
        QLHS_INSTALL_SID=requested_sid,
    )


def main(argv=None) -> int:
    parser = argparse.ArgumentParser()
    subcommands = parser.add_subparsers(dest="operation", required=True)
    publish = subcommands.add_parser("publish")
    publish.add_argument("payload", type=Path)
    publish.add_argument("install_root", type=Path)
    publish.add_argument("version")
    publish.add_argument("report", type=Path)
    retire = subcommands.add_parser("retire")
    retire.add_argument("install_root", type=Path)
    retire.add_argument("program", type=Path)
    verify = subcommands.add_parser("verify")
    verify.add_argument("install_root", type=Path)
    verify.add_argument("program", type=Path)
    archive = subcommands.add_parser("archive-flat")
    archive.add_argument("install_root", type=Path)
    restore = subcommands.add_parser("restore-flat")
    restore.add_argument("install_root", type=Path)
    uninstaller = subcommands.add_parser("publish-uninstaller")
    uninstaller.add_argument("source", type=Path)
    uninstaller.add_argument("install_root", type=Path)
    uninstaller.add_argument("--replace-registered", action="store_true")
    running = subcommands.add_parser("check-stopped")
    running.add_argument("executable", type=Path)
    access = subcommands.add_parser("grant-storage")
    access.add_argument("data_root", type=Path)
    access.add_argument("account_sid", nargs="?", default="")
    options = parser.parse_args(argv)
    try:
        if options.operation == "publish":
            report = local_path(options.report)
            # The generated path is ASCII relative to install_root, independent of the current code page.
            target = publish_program(options.payload, options.install_root, options.version)
            report.write_text(target.name, encoding="ascii")
        elif options.operation == "retire":
            if not retire_program(options.install_root, options.program):
                print("Files not owned by the installer were left in place.")
        elif options.operation == "verify":
            _, program = managed_program(options.install_root, options.program)
            inspect_path(program / APP_EXE)
        elif options.operation == "archive-flat":
            archive_flat_entrypoints(options.install_root)
        elif options.operation == "restore-flat":
            restore_flat_entrypoints(options.install_root)
        elif options.operation == "publish-uninstaller":
            publish_uninstaller(options.source, options.install_root, replace_registered=options.replace_registered)
        elif options.operation == "check-stopped":
            check_stopped(options.executable)
        elif options.operation == "grant-storage":
            grant_storage_account(options.data_root, options.account_sid)
    except (OSError, ValueError, subprocess.SubprocessError) as error:
        print(f"Windows installer: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
