"""Unit tests for pptx_dedup.ui using Rich recording console."""

from __future__ import annotations

from pathlib import Path

from rich.console import Console

from pptx_dedup.comparator import compare_decks
from pptx_dedup.parser import index_pptx
from pptx_dedup.ui import render_side_by_side_diff, render_summary
from tests.test_parser import make_pptx


def test_render_summary_empty_and_non_empty(tmp_path: Path) -> None:
    empty_console = Console(record=True, width=120)
    render_summary(empty_console, [], threshold=0.85)
    assert "Aucun doublon" in empty_console.export_text()

    a = make_pptx(tmp_path / "a.pptx", [["Intro"], ["Slide 2"]])
    b = make_pptx(tmp_path / "b.pptx", [["Intro"], ["Slide 2"]])
    res = compare_decks(index_pptx(a), index_pptx(b), threshold=0.85)
    assert res is not None

    console = Console(record=True, width=120)
    render_summary(console, [res], threshold=0.85)
    out = console.export_text()
    assert "100.0%" in out
    assert "Clone exact" in out
    assert "a.pptx" in out
    assert "b.pptx" in out


def test_render_side_by_side_diff_shows_added_removed_and_modified(tmp_path: Path) -> None:
    target = make_pptx(
        tmp_path / "target.pptx",
        [["Intro"], ["Brand New Appendix"], ["Updated 2026"]],
    )
    ref = make_pptx(
        tmp_path / "ref.pptx",
        [["Intro"], ["Updated 2025"], ["Legacy Budget Table"]],
    )

    res = compare_decks(index_pptx(target), index_pptx(ref), threshold=0.40)
    assert res is not None

    console = Console(record=True, width=120)
    render_side_by_side_diff(console, res, pair_index=1)
    out = console.export_text()

    assert "Paire #1" in out
    assert "[+] Slide 2" in out
    assert "[-] Slide 3" in out
    assert "2026" in out
    assert "2025" in out


def test_file_paths_render_with_file_hyperlinks(tmp_path: Path) -> None:
    a = make_pptx(tmp_path / "my target.pptx", [["Intro"], ["Slide 2"]])
    b = make_pptx(tmp_path / "my ref.pptx", [["Intro"], ["Slide 2"]])
    res = compare_decks(index_pptx(a), index_pptx(b), threshold=0.85)
    assert res is not None

    console = Console(record=True, width=160)
    render_summary(console, [res], threshold=0.85)
    render_side_by_side_diff(console, res, pair_index=1)
    html = console.export_html()

    assert a.resolve().as_uri() in html
    assert b.resolve().as_uri() in html


def test_render_side_by_side_diff_hides_equal_by_default_and_shows_when_enabled(
    tmp_path: Path,
) -> None:
    target = make_pptx(
        tmp_path / "target.pptx",
        [["Intro Identique"], ["Budget 2026"]],
    )
    ref = make_pptx(
        tmp_path / "ref.pptx",
        [["Intro Identique"], ["Budget 2025"]],
    )
    res = compare_decks(index_pptx(target), index_pptx(ref), threshold=0.40)
    assert res is not None

    c_compact = Console(record=True, width=120)
    render_side_by_side_diff(c_compact, res, pair_index=1, show_equal=False)
    compact_out = c_compact.export_text()
    assert "Intro Identique" not in compact_out
    assert "1 slide(s) identique(s) masquée(s)" in compact_out
    assert "2026" in compact_out

    c_full = Console(record=True, width=120)
    render_side_by_side_diff(c_full, res, pair_index=1, show_equal=True)
    full_out = c_full.export_text()
    assert "Intro Identique" in full_out
    assert "2026" in full_out


def test_render_side_by_side_diff_explains_media_only_difference(tmp_path: Path) -> None:
    a = make_pptx(
        tmp_path / "a.pptx",
        [["Intro"], ["Same Text"]],
        media={"img.png": b"version-1"},
        slide_media_refs={2: ["img.png"]},
    )
    b = make_pptx(
        tmp_path / "b.pptx",
        [["Intro"], ["Same Text"]],
        media={"img.png": b"version-2"},
        slide_media_refs={2: ["img.png"]},
    )
    res = compare_decks(index_pptx(a), index_pptx(b), threshold=0.50)
    assert res is not None

    console = Console(record=True, width=120)
    render_side_by_side_diff(console, res, pair_index=1)
    assert "Texte identique — médias/images différents" in console.export_text()
