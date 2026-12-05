"""Unit tests for pptx_dedup.previewer."""

from __future__ import annotations

from pathlib import Path

from pptx_dedup.comparator import compare_decks
from pptx_dedup.parser import index_pptx
from pptx_dedup.previewer import collect_needed_slides, render_previews_for_results
from tests.test_parser import make_pptx


def test_previewer_exports_only_diverging_slides_and_uses_cache(tmp_path: Path) -> None:
    t_path = make_pptx(
        tmp_path / "target.pptx",
        [["Intro"], ["Budget 2026"], ["New Appendix"]],
    )
    r_path = make_pptx(
        tmp_path / "ref.pptx",
        [["Intro"], ["Budget 2025"]],
    )

    t_deck = index_pptx(t_path)
    r_deck = index_pptx(r_path)
    res = compare_decks(t_deck, r_deck, threshold=0.40)
    assert res is not None

    needed = collect_needed_slides([res])
    # All slides of matched pairs are collected (1, 2, 3 in target; 1, 2 in ref)
    assert needed[t_deck.content_hash][1] == {1, 2, 3}
    assert needed[r_deck.content_hash][1] == {1, 2}

    calls: list[tuple[Path, list[int]]] = []

    def fake_runner(pptx_path: Path, out_dir: Path, indices: list[int]) -> None:
        calls.append((pptx_path, indices))
        for idx in indices:
            (out_dir / f"slide_{idx}.png").write_bytes(b"fake-png-data")

    cache_dir = tmp_path / "previews"
    previews_1, warnings_1 = render_previews_for_results(
        [res], cache_dir=cache_dir, runner=fake_runner
    )
    assert warnings_1 == []
    assert len(calls) == 2
    assert previews_1[t_deck.content_hash][2].startswith("file:///")
    assert previews_1[t_deck.content_hash][2].endswith("/slide_2.png")
    assert previews_1[t_deck.content_hash][3].startswith("file:///")
    assert previews_1[t_deck.content_hash][3].endswith("/slide_3.png")
    assert previews_1[r_deck.content_hash][2].startswith("file:///")
    assert previews_1[r_deck.content_hash][2].endswith("/slide_2.png")

    # Second run hits cache without invoking fake_runner
    previews_2, warnings_2 = render_previews_for_results(
        [res], cache_dir=cache_dir, runner=fake_runner
    )
    assert warnings_2 == []
    assert len(calls) == 2
    assert previews_2 == previews_1


def test_previewer_falls_back_gracefully_on_com_error(tmp_path: Path) -> None:
    t_path = make_pptx(tmp_path / "t.pptx", [["Intro"], ["Edited 2026"]])
    r_path = make_pptx(tmp_path / "r.pptx", [["Intro"], ["Edited 2025"]])
    res = compare_decks(index_pptx(t_path), index_pptx(r_path), threshold=0.40)
    assert res is not None

    def failing_runner(_pptx: Path, _out: Path, _indices: list[int]) -> None:
        raise RuntimeError("PowerPoint COM unavailable")

    previews, warnings = render_previews_for_results(
        [res], cache_dir=tmp_path / "previews", runner=failing_runner
    )
    assert previews == {}
    assert len(warnings) == 2
    assert "PowerPoint COM unavailable" in warnings[0]


def test_previewer_batches_all_missing_decks_into_single_com_session(tmp_path: Path) -> None:
    t_path = make_pptx(tmp_path / "t.pptx", [["Intro"], ["Budget 2026"]])
    r_path = make_pptx(tmp_path / "r.pptx", [["Intro"], ["Budget 2025"]])
    res = compare_decks(index_pptx(t_path), index_pptx(r_path), threshold=0.40)
    assert res is not None

    batch_calls: list[list[tuple[Path, Path, list[int]]]] = []

    def fake_batch_runner(jobs: list[tuple[Path, Path, list[int]]]) -> dict[Path, str]:
        batch_calls.append(jobs)
        for _pptx, out_dir, indices in jobs:
            for idx in indices:
                (out_dir / f"slide_{idx}.png").write_bytes(b"png")
        return {}

    previews, warnings = render_previews_for_results(
        [res], cache_dir=tmp_path / "previews", batch_runner=fake_batch_runner
    )
    assert warnings == []
    assert len(batch_calls) == 1
    assert len(batch_calls[0]) == 2
    assert len(previews) == 2
