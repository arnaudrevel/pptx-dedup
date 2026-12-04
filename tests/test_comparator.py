"""Unit tests for pptx_dedup.comparator."""

from __future__ import annotations

import zipfile
from pathlib import Path

from pptx_dedup.comparator import compare_decks, diff_inline_tokens
from pptx_dedup.parser import index_pptx
from tests.test_parser import make_pptx


def test_exact_content_clone_detected_despite_different_raw_hash(tmp_path: Path) -> None:
    a = make_pptx(
        tmp_path / "a.pptx",
        [["Slide 1", "Body"], ["Slide 2"]],
        core_xml="<cp:coreProperties>v1</cp:coreProperties>",
        compress_type=zipfile.ZIP_STORED,
    )
    b = make_pptx(
        tmp_path / "b.pptx",
        [["Slide 1", "Body"], ["Slide 2"]],
        core_xml="<cp:coreProperties>v2</cp:coreProperties>",
        compress_type=zipfile.ZIP_DEFLATED,
    )

    res = compare_decks(index_pptx(a), index_pptx(b), threshold=0.85)
    assert res is not None
    assert res.match_kind == "exact_content"
    assert res.similarity == 1.0
    assert res.added_count == 0
    assert res.removed_count == 0
    assert res.modified_count == 0


def test_inserted_slide_does_not_shift_subsequent_identical_slides(tmp_path: Path) -> None:
    target = make_pptx(
        tmp_path / "target.pptx",
        [["Intro"], ["Context"], ["Inserted Slide"], ["Architecture"], ["Conclusion"]],
    )
    ref = make_pptx(
        tmp_path / "ref.pptx",
        [["Intro"], ["Context"], ["Architecture"], ["Conclusion"]],
    )

    res = compare_decks(index_pptx(target), index_pptx(ref), threshold=0.75)
    assert res is not None
    assert res.match_kind == "near_duplicate"
    assert res.added_count == 1
    assert res.removed_count == 0
    assert res.modified_count == 0
    assert res.equal_count == 4


def test_modified_slide_text_is_aligned_and_diffed(tmp_path: Path) -> None:
    target = make_pptx(
        tmp_path / "target.pptx",
        [["Intro"], ["Project Roadmap 2026", "Release Q4"], ["Summary"]],
    )
    ref = make_pptx(
        tmp_path / "ref.pptx",
        [["Intro"], ["Project Roadmap 2025", "Release Q3"], ["Summary"]],
    )

    res = compare_decks(index_pptx(target), index_pptx(ref), threshold=0.80)
    assert res is not None
    assert res.match_kind == "near_duplicate"
    assert res.modified_count == 1
    assert res.equal_count == 2

    t_seg, r_seg = diff_inline_tokens("Release Q4", "Release Q3")
    assert ("delete", "Q4") in t_seg
    assert ("insert", "Q3") in r_seg


def test_below_threshold_returns_none(tmp_path: Path) -> None:
    a = make_pptx(tmp_path / "a.pptx", [["Completely different deck alpha"]])
    b = make_pptx(tmp_path / "b.pptx", [["Unrelated presentation beta"], ["Extra"]])

    assert compare_decks(index_pptx(a), index_pptx(b), threshold=0.85) is None


def test_unrelated_equal_slide_count_decks_skip_align_slides(
    tmp_path: Path, monkeypatch
) -> None:
    import pptx_dedup.comparator as comp_mod

    a = make_pptx(
        tmp_path / "a.pptx",
        [
            ["Alpha topic one", "Details about apples bananas cherries"],
            ["Alpha topic two", "More metrics finance revenue quarter"],
            ["Alpha topic three", "Summary roadmap deliverables milestone"],
        ],
    )
    b = make_pptx(
        tmp_path / "b.pptx",
        [
            ["Zebra subject x", "Quantum mechanics wave function spin"],
            ["Zebra subject y", "Thermodynamics entropy enthalpy gas"],
            ["Zebra subject z", "Astrophysics nebula galaxy pulsar"],
        ],
    )

    def fail_if_called(*_args, **_kwargs):
        raise AssertionError("align_slides should not be called for unrelated decks")

    monkeypatch.setattr(comp_mod, "align_slides", fail_if_called)
    assert compare_decks(index_pptx(a), index_pptx(b), threshold=0.85) is None


def test_identical_slide_signatures_with_different_xml_classify_as_exact_content(
    tmp_path: Path,
) -> None:
    import zipfile

    a = make_pptx(tmp_path / "a.pptx", [["Slide 1"], ["Slide 2"]])
    b = make_pptx(tmp_path / "b.pptx", [["Slide 1"], ["Slide 2"]])
    # Add a speaker note XML only in b so content_hash differs while slide_hashes match
    with zipfile.ZipFile(b, "a") as zf:
        zf.writestr("ppt/notesSlides/notesSlide1.xml", "<p:notes/>")

    res = compare_decks(index_pptx(a), index_pptx(b), threshold=0.85)
    assert res is not None
    assert res.match_kind == "exact_content"
    assert res.similarity == 1.0
