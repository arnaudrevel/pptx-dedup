"""Unit tests for pptx_dedup.scanner."""

from __future__ import annotations

from pathlib import Path

import pytest

from pptx_dedup.scanner import build_scan_plan, discover_pptx_files, validate_directories


def _touch(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(b"placeholder")
    return path


def test_discover_ignores_lock_and_non_pptx_files(tmp_path: Path) -> None:
    _touch(tmp_path / "deck1.pptx")
    _touch(tmp_path / "sub" / "deck2.PPTX")
    _touch(tmp_path / "~$deck1.pptx")
    _touch(tmp_path / "notes.txt")
    _touch(tmp_path / "legacy.ppt")

    found = discover_pptx_files(tmp_path)
    assert [p.name for p in found] == ["deck1.pptx", "deck2.PPTX"]


def test_single_directory_pairs_all_internal_files(tmp_path: Path) -> None:
    a = _touch(tmp_path / "a.pptx").resolve()
    b = _touch(tmp_path / "b.pptx").resolve()
    c = _touch(tmp_path / "c.pptx").resolve()

    plan = build_scan_plan([tmp_path])
    assert set(plan.pairs) == {(a, b), (a, c), (b, c)}


def test_multi_directory_target_vs_reference_default_and_include_internal(tmp_path: Path) -> None:
    target_dir = tmp_path / "target"
    ref1_dir = tmp_path / "ref1"
    ref2_dir = tmp_path / "ref2"

    t1 = _touch(target_dir / "t1.pptx").resolve()
    t2 = _touch(target_dir / "t2.pptx").resolve()
    r1 = _touch(ref1_dir / "r1.pptx").resolve()
    r2 = _touch(ref2_dir / "r2.pptx").resolve()

    default_plan = build_scan_plan([target_dir, ref1_dir, ref2_dir], include_internal=False)
    assert set(default_plan.pairs) == {(t1, r1), (t1, r2), (t2, r1), (t2, r2)}

    internal_plan = build_scan_plan([target_dir, ref1_dir, ref2_dir], include_internal=True)
    assert set(internal_plan.pairs) == {(t1, r1), (t1, r2), (t2, r1), (t2, r2), (t1, t2)}


def test_validate_directories_rejects_missing_or_file(tmp_path: Path) -> None:
    missing = tmp_path / "does_not_exist"
    with pytest.raises(FileNotFoundError):
        validate_directories([missing])

    regular_file = _touch(tmp_path / "file.pptx")
    with pytest.raises(NotADirectoryError):
        validate_directories([regular_file])


def test_build_scan_plan_reports_visited_directories(tmp_path: Path) -> None:
    sub = tmp_path / "sub"
    _touch(tmp_path / "root.pptx")
    _touch(sub / "nested.pptx")

    visited: list[Path] = []
    plan = build_scan_plan([tmp_path], on_dir=visited.append)

    assert len(plan.all_files) == 2
    assert tmp_path.resolve() in visited
    assert sub.resolve() in visited
