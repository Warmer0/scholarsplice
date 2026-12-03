"""Local workbook selection, concurrent write protection and recoverable replacement."""
from contextlib import contextmanager
from datetime import datetime
import hashlib
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile


class WorkbookConflict(ValueError):
    pass


def choose_workbook(initial):
    if os.name == "nt":
        script = r"""
Add-Type -AssemblyName System.Windows.Forms
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$dialog = New-Object Windows.Forms.OpenFileDialog
$dialog.Filter = 'Excel workbooks (*.xlsx)|*.xlsx'
$dialog.InitialDirectory = $env:LITERATURE_PICKER_DIR
$owner = New-Object Windows.Forms.Form
$owner.TopMost = $true
try {
  if ($dialog.ShowDialog($owner) -eq 'OK') { [Console]::Write($dialog.FileName) }
} finally { $dialog.Dispose(); $owner.Dispose() }
"""
        command = ["powershell.exe", "-NoProfile", "-STA", "-Command", script]
    else:
        script = ("import tkinter as tk; from tkinter import filedialog; import os; "
                  "root=tk.Tk(); root.withdraw(); print(filedialog.askopenfilename("
                  "initialdir=os.environ['LITERATURE_PICKER_DIR'],filetypes=[('Excel','*.xlsx')]))")
        command = [sys.executable, "-c", script]
    directory = Path(initial).expanduser().parent if initial else Path.home()
    try:
        run = subprocess.run(command, capture_output=True, check=True, encoding="utf-8",
                             env={**os.environ, "LITERATURE_PICKER_DIR": str(directory),
                                  "PYTHONIOENCODING": "utf-8"},
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except (OSError, subprocess.SubprocessError) as exc:
        raise ValueError("无法打开系统选框，请使用“输入文件路径”。") from exc
    return run.stdout.strip()


def workbook_path(raw):
    path = Path(raw.strip().strip('"')).expanduser()
    if not path.is_absolute() or path.suffix.lower() != ".xlsx" or path.name.startswith("~$"):
        raise ValueError("请选择已有 .xlsx 文献表格的完整路径。")
    if not path.is_file():
        raise ValueError("找不到选中的工作簿，文件可能已移动。")
    return path.resolve()


def read_source(path):
    with path.open("rb") as source:
        data = source.read(100 * 1024**2 + 1)
    if len(data) > 100 * 1024**2:
        raise ValueError("本地工作簿超过 100 MB。")
    return data


def revision(data):
    return hashlib.sha256(data).hexdigest()


@contextmanager
def exclusive_writer(path):
    # Separate local instances use the same OS-owned lock. It is released on exit/crash.
    directory = Path(tempfile.gettempdir()) / "literature-workbook-locks"
    directory.mkdir(exist_ok=True)
    key = revision(os.fsencode(os.path.normcase(str(path))))
    with (directory / key).open("a+b") as handle:
        try:
            if os.name == "nt":
                import msvcrt
                handle.seek(0)
                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as exc:
            raise WorkbookConflict("另一项写入正在进行，请稍后重试。") from exc
        yield


def check_editor(path):
    for name in ("~$" + path.name, ".~lock." + path.name + "#"):
        if path.with_name(name).exists():
            raise PermissionError("工作簿已打开")


def commit_workbook(path, before, output):
    with exclusive_writer(path):
        check_editor(path)
        if before != read_source(path):
            raise WorkbookConflict("工作簿已被修改。请重新读取工作簿并核对后再保存。")
        with tempfile.NamedTemporaryFile(dir=path.parent, prefix=".literature-", suffix=".tmp",
                                         delete=False) as candidate:
            temporary = Path(candidate.name)
        try:
            temporary.write_bytes(output)
            shutil.copymode(path, temporary)
            backups = path.parent / "文献库备份"
            backups.mkdir(exist_ok=True)
            prefix = f"{path.stem}_{datetime.now():%Y%m%d-%H%M%S}_"
            with tempfile.NamedTemporaryFile(dir=backups, prefix=prefix, suffix=".xlsx",
                                             delete=False) as backup:
                backup_path = Path(backup.name)
                try:
                    backup.write(before)
                    backup.flush()
                    os.fsync(backup.fileno())
                except OSError:
                    backup.close()
                    backup_path.unlink(missing_ok=True)
                    raise
            check_editor(path)
            if read_source(path) != before:
                raise WorkbookConflict("保存期间工作簿已被修改，请重新读取并核对。")
            os.replace(temporary, path)
        finally:
            temporary.unlink(missing_ok=True)
    return backup_path

