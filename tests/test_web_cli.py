"""Tests for pptx_dedup.web_cli."""

from __future__ import annotations

from pathlib import Path

from rich.console import Console

from pptx_dedup.web_cli import main
from tests.test_parser import make_pptx


def test_web_cli_writes_report_and_respects_no_open(tmp_path: Path) -> None:
    d = tmp_path / "decks"
    d.mkdir()
    make_pptx(d / "a.pptx", [["Intro"], ["Budget 2026"], ["End"]])
    make_pptx(d / "b.pptx", [["Intro"], ["Budget 2025"], ["End"]])
    out_file = tmp_path / "out" / "report.html"
    opened: list[str] = []

    console = Console(record=True, width=120)
    code = main(
        [str(d), "--threshold", "0.70", "--output", str(out_file), "--no-open", "--no-previews"],
        console=console,
        cache_path=tmp_path / "cache.db",
        opener=lambda uri: opened.append(uri) or True,
    )
    assert code == 0
    assert opened == []
    assert out_file.exists()
    content = out_file.read_text(encoding="utf-8")
    assert "Budget " in content
    assert "2026" in content
    assert "2025" in content


def test_web_cli_exports_previews_by_default_and_no_previews_skips(tmp_path: Path) -> None:
    d = tmp_path / "decks"
    d.mkdir()
    make_pptx(d / "a.pptx", [["Intro"], ["Budget 2026"]])
    make_pptx(d / "b.pptx", [["Intro"], ["Budget 2025"]])
    out_with = tmp_path / "with.html"
    out_without = tmp_path / "without.html"
    calls: list[Path] = []

    def fake_runner(pptx_path: Path, out_dir: Path, indices: list[int]) -> None:
        calls.append(pptx_path)
        for idx in indices:
            (out_dir / f"slide_{idx}.png").write_bytes(b"png-bytes")

    c1 = Console(record=True, width=120)
    assert (
        main(
            [str(d), "--threshold", "0.40", "--output", str(out_with), "--no-open"],
            console=c1,
            cache_path=tmp_path / "cache.db",
            preview_cache_dir=tmp_path / "previews",
            preview_runner=fake_runner,
        )
        == 0
    )
    assert len(calls) == 2
    html_with = out_with.read_text(encoding="utf-8")
    assert "slide_1.png" in html_with
    assert "data:image/png;base64," not in html_with

    c2 = Console(record=True, width=120)
    assert (
        main(
            [str(d), "--threshold", "0.40", "--output", str(out_without), "--no-open", "--no-previews"],
            console=c2,
            cache_path=tmp_path / "cache.db",
            preview_cache_dir=tmp_path / "previews2",
            preview_runner=fake_runner,
        )
        == 0
    )
    assert len(calls) == 2
    assert "slide_1.png" not in out_without.read_text(encoding="utf-8")


def test_web_cli_sets_is_multi_dir_for_target_vs_reference(tmp_path: Path) -> None:
    t_dir = tmp_path / "target"
    r_dir = tmp_path / "ref"
    t_dir.mkdir()
    r_dir.mkdir()
    make_pptx(t_dir / "a.pptx", [["Slide 1"]])
    make_pptx(r_dir / "b.pptx", [["Slide 1"]])
    out_file = tmp_path / "multi.html"

    console = Console(record=True, width=120)
    assert (
        main(
            [str(t_dir), str(r_dir), "--output", str(out_file), "--no-open", "--no-previews"],
            console=console,
            cache_path=tmp_path / "cache.db",
        )
        == 0
    )
    assert '"isMultiDir": true' in out_file.read_text(encoding="utf-8")


def test_web_cli_opens_browser_by_default(tmp_path: Path) -> None:
    d = tmp_path / "decks"
    d.mkdir()
    make_pptx(d / "a.pptx", [["Slide 1"]])
    out_file = tmp_path / "report.html"
    opened: list[str] = []

    console = Console(record=True, width=120)
    code = main(
        [str(d), "--output", str(out_file)],
        console=console,
        cache_path=tmp_path / "cache.db",
        opener=lambda uri: opened.append(uri) or True,
    )
    assert code == 0
    assert len(opened) == 1
    assert opened[0] == out_file.resolve().as_uri()
