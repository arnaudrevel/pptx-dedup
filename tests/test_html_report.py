"""Unit tests for pptx_dedup.html_report."""

from __future__ import annotations

from pathlib import Path

from pptx_dedup.comparator import compare_decks
from pptx_dedup.html_report import build_report_payload, render_html_report
from pptx_dedup.parser import index_pptx
from tests.test_parser import make_pptx


def test_build_report_payload_serializes_diffs(tmp_path: Path) -> None:
    target = make_pptx(
        tmp_path / "target.pptx",
        [["Intro"], ["Budget 2026"], ["New Appendix"]],
    )
    ref = make_pptx(
        tmp_path / "ref.pptx",
        [["Intro"], ["Budget 2025"]],
    )

    res = compare_decks(index_pptx(target), index_pptx(ref), threshold=0.40)
    assert res is not None

    payload = build_report_payload([res], threshold=0.40, total_files=2)
    assert payload["totalFiles"] == 2
    assert len(payload["pairs"]) == 1
    pair = payload["pairs"][0]
    assert pair["matchKind"] == "near_duplicate"
    assert pair["addedCount"] == 1
    assert pair["modifiedCount"] == 1
    assert pair["target"]["uri"].startswith("file:///")


def test_render_html_report_escapes_script_end_tag_and_handles_empty(tmp_path: Path) -> None:
    empty_html = render_html_report([], threshold=0.85, total_files=0)
    assert "<!DOCTYPE html>" in empty_html
    assert '"pairs": []' in empty_html

    a = make_pptx(tmp_path / "a.pptx", [["Hello &lt;/script&gt;&lt;script&gt;alert(1)&lt;/script&gt;"]])
    b = make_pptx(tmp_path / "b.pptx", [["Hello &lt;/script&gt; world"]])
    res = compare_decks(index_pptx(a), index_pptx(b), threshold=0.30)
    assert res is not None

    html = render_html_report([res], threshold=0.30, total_files=2)
    assert "</script><script>alert(1)</script>" not in html
    assert "<\\/script>" in html


def test_render_html_report_embeds_previews_and_zoom_modal(tmp_path: Path) -> None:
    t_path = make_pptx(tmp_path / "t.pptx", [["Intro"], ["Budget 2026"]])
    r_path = make_pptx(tmp_path / "r.pptx", [["Intro"], ["Budget 2025"]])
    t_deck = index_pptx(t_path)
    r_deck = index_pptx(r_path)
    res = compare_decks(t_deck, r_deck, threshold=0.40)
    assert res is not None

    previews = {
        t_deck.content_hash: {2: "data:image/png;base64,AAAA"},
        r_deck.content_hash: {2: "data:image/png;base64,BBBB"},
    }
    html = render_html_report(
        [res],
        threshold=0.40,
        total_files=2,
        previews_by_hash=previews,
    )
    assert "data:image/png;base64,AAAA" in html
    assert "data:image/png;base64,BBBB" in html
    assert 'id="zoom-modal"' in html
    assert "Afficher les aperçus PNG" in html


def test_render_html_report_includes_cleanup_export_and_multi_dir_flag(tmp_path: Path) -> None:
    t_path = make_pptx(tmp_path / "t.pptx", [["Slide 1"]])
    r_path = make_pptx(tmp_path / "r.pptx", [["Slide 1"]])
    res = compare_decks(index_pptx(t_path), index_pptx(r_path), threshold=0.85)
    assert res is not None

    html = render_html_report([res], threshold=0.85, total_files=2, is_multi_dir=True)
    assert '"isMultiDir": true' in html
    assert "cleanup-pptx.ps1" in html
    assert "SendToRecycleBin" in html


def test_render_html_report_includes_link_to_original_actions_and_script(tmp_path: Path) -> None:
    t_path = make_pptx(tmp_path / "t.pptx", [["Slide 1"]])
    r_path = make_pptx(tmp_path / "r.pptx", [["Slide 1"]])
    res = compare_decks(index_pptx(t_path), index_pptx(r_path), threshold=0.85)
    assert res is not None

    html = render_html_report([res], threshold=0.85, total_files=2, is_multi_dir=False)
    assert "Remplacer par un lien (.lnk)" in html
    assert "Lié vers " in html
    assert "markedActions" in html
    assert "isLinkTarget" in html
    assert "WScript.Shell" in html
    assert "$lnkPath = $entry.Dup + '.lnk'" in html
    assert "CreateShortcut($lnkPath)" in html
    assert "SendToRecycleBin" in html
