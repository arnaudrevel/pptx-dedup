"""Unit tests for pptx_dedup.trash."""

from __future__ import annotations

from pathlib import Path

import pytest

import pptx_dedup.trash as trash_mod
from pptx_dedup.trash import send_to_recycle_bin


def test_send_to_recycle_bin_missing_file_raises(tmp_path: Path) -> None:
    with pytest.raises(FileNotFoundError):
        send_to_recycle_bin(tmp_path / "missing.pptx")


def test_send_to_recycle_bin_invokes_shfileoperation_with_allowundo(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    target = tmp_path / "dup.pptx"
    target.write_bytes(b"data")
    captured: dict[str, int] = {}

    def fake_sh_file_op(op_ptr) -> int:
        op = op_ptr._obj
        captured["wFunc"] = op.wFunc
        captured["fFlags"] = op.fFlags
        return 0

    monkeypatch.setattr(trash_mod.ctypes.windll.shell32, "SHFileOperationW", fake_sh_file_op)
    send_to_recycle_bin(target)

    assert captured["wFunc"] == 3
    assert captured["fFlags"] & 0x0040  # FOF_ALLOWUNDO


def test_send_to_recycle_bin_nonzero_rc_raises_oserror(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    target = tmp_path / "dup.pptx"
    target.write_bytes(b"data")

    monkeypatch.setattr(
        trash_mod.ctypes.windll.shell32, "SHFileOperationW", lambda _ptr: 2
    )
    with pytest.raises(OSError):
        send_to_recycle_bin(target)
