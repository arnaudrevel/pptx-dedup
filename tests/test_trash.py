"""Unit tests for pptx_dedup.trash."""

from __future__ import annotations

from pathlib import Path

import pytest

import pptx_dedup.trash as trash_mod
from pptx_dedup.trash import replace_with_shortcut, send_to_recycle_bin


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


def test_replace_with_shortcut_creates_lnk_before_trashing(tmp_path: Path) -> None:
    dup = tmp_path / "dup.pptx"
    orig = tmp_path / "orig.pptx"
    dup.write_bytes(b"dup")
    orig.write_bytes(b"orig")
    events: list[str] = []

    def fake_shortcut(shortcut_path: Path, target_path: Path) -> None:
        events.append(f"shortcut:{shortcut_path.name}->{target_path.name}")
        shortcut_path.write_bytes(b"lnk")

    def fake_trash(path: Path) -> None:
        events.append(f"trash:{path.name}")
        path.unlink()

    result = replace_with_shortcut(dup, orig, trash_fn=fake_trash, shortcut_fn=fake_shortcut)

    assert result == (tmp_path / "dup.pptx.lnk").resolve()
    assert result.is_file()
    assert not dup.exists()
    assert orig.exists()
    assert events == ["shortcut:dup.pptx.lnk->orig.pptx", "trash:dup.pptx"]


def test_replace_with_shortcut_preserves_duplicate_on_shortcut_error(tmp_path: Path) -> None:
    dup = tmp_path / "dup.pptx"
    orig = tmp_path / "orig.pptx"
    dup.write_bytes(b"dup")
    orig.write_bytes(b"orig")
    trashed: list[Path] = []

    def failing_shortcut(_shortcut: Path, _target: Path) -> None:
        raise OSError("COM error")

    with pytest.raises(OSError, match="COM error"):
        replace_with_shortcut(
            dup, orig, trash_fn=trashed.append, shortcut_fn=failing_shortcut
        )

    assert dup.exists()
    assert not (tmp_path / "dup.pptx.lnk").exists()
    assert trashed == []
