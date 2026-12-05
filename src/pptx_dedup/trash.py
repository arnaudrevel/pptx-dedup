"""Reversible file deletion via the Windows Recycle Bin."""

from __future__ import annotations

import ctypes
import ctypes.wintypes
import os
import subprocess
from pathlib import Path
from typing import Callable

_FO_DELETE = 3
_FOF_SILENT = 0x0004
_FOF_NOCONFIRMATION = 0x0010
_FOF_ALLOWUNDO = 0x0040
_FOF_NOERRORUI = 0x0400


class _SHFILEOPSTRUCTW(ctypes.Structure):
    _fields_ = [
        ("hwnd", ctypes.wintypes.HWND),
        ("wFunc", ctypes.wintypes.UINT),
        ("pFrom", ctypes.wintypes.LPCWSTR),
        ("pTo", ctypes.wintypes.LPCWSTR),
        ("fFlags", ctypes.wintypes.WORD),
        ("fAnyOperationsAborted", ctypes.wintypes.BOOL),
        ("hNameMappings", ctypes.c_void_p),
        ("lpszProgressTitle", ctypes.wintypes.LPCWSTR),
    ]


def send_to_recycle_bin(path: Path) -> None:
    """Move a file to the Windows Recycle Bin; never permanently unlinks."""
    if os.name != "nt":
        raise RuntimeError("Recycle Bin deletion is only supported on Windows.")

    resolved = path.resolve()
    if not resolved.exists():
        raise FileNotFoundError(f"File not found: {resolved}")

    # SHFileOperationW expects a double-null-terminated string list.
    from_buf = ctypes.create_unicode_buffer(f"{resolved}\0")
    op = _SHFILEOPSTRUCTW(
        hwnd=None,
        wFunc=_FO_DELETE,
        pFrom=ctypes.cast(from_buf, ctypes.wintypes.LPCWSTR),
        pTo=None,
        fFlags=_FOF_ALLOWUNDO | _FOF_NOCONFIRMATION | _FOF_SILENT | _FOF_NOERRORUI,
        fAnyOperationsAborted=False,
        hNameMappings=None,
        lpszProgressTitle=None,
    )
    rc = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
    if rc != 0 or op.fAnyOperationsAborted:
        raise OSError(f"Failed to move {resolved} to Recycle Bin (code={rc}).")


def create_windows_shortcut(shortcut_path: Path, target_path: Path) -> None:
    """Create a Windows .lnk shortcut pointing to target_path via WScript.Shell."""
    if os.name != "nt":
        raise RuntimeError("Windows shortcut creation is only supported on Windows.")

    shortcut_resolved = shortcut_path.resolve()
    target_resolved = target_path.resolve()
    escaped_shortcut = str(shortcut_resolved).replace("'", "''")
    escaped_target = str(target_resolved).replace("'", "''")
    escaped_workdir = str(target_resolved.parent).replace("'", "''")

    ps_cmd = (
        "$ErrorActionPreference = 'Stop'; "
        "$ws = New-Object -ComObject WScript.Shell; "
        f"$sc = $ws.CreateShortcut('{escaped_shortcut}'); "
        f"$sc.TargetPath = '{escaped_target}'; "
        f"$sc.WorkingDirectory = '{escaped_workdir}'; "
        "$sc.Save()"
    )
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_cmd],
        capture_output=True,
        text=True,
        check=False,
    )
    if proc.returncode != 0 or not shortcut_resolved.is_file():
        detail = proc.stderr.strip() or proc.stdout.strip() or f"exit code {proc.returncode}"
        raise OSError(f"Failed to create shortcut {shortcut_resolved}: {detail}")


def replace_with_shortcut(
    duplicate_path: Path,
    original_path: Path,
    *,
    trash_fn: Callable[[Path], None] = send_to_recycle_bin,
    shortcut_fn: Callable[[Path, Path], None] | None = None,
) -> Path:
    """Create <duplicate>.pptx.lnk pointing to original_path, then trash duplicate_path."""
    dup_resolved = duplicate_path.resolve()
    orig_resolved = original_path.resolve()
    if not dup_resolved.exists():
        raise FileNotFoundError(f"Duplicate file not found: {dup_resolved}")
    if not orig_resolved.exists():
        raise FileNotFoundError(f"Original file not found: {orig_resolved}")

    shortcut_path = dup_resolved.parent / f"{dup_resolved.name}.lnk"
    create_fn = shortcut_fn or create_windows_shortcut
    create_fn(shortcut_path, orig_resolved)
    trash_fn(dup_resolved)
    return shortcut_path
