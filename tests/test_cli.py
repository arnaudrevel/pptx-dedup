"""End-to-end CLI tests for pptx_dedup.cli."""

from __future__ import annotations

import zipfile
from pathlib import Path

from rich.console import Console

from pptx_dedup.cli import main
from tests.test_parser import make_pptx


def test_cli_nonexistent_directory_returns_error(tmp_path: Path) -> None:
    console = Console(record=True, width=120)
    code = main([str(tmp_path / "missing")], console=console)
    assert code == 2
    assert "Erreur" in console.export_text()


def test_cli_diff_all_target_vs_reference(tmp_path: Path) -> None:
    target_dir = tmp_path / "target"
    ref_dir = tmp_path / "ref"
    target_dir.mkdir()
    ref_dir.mkdir()

    make_pptx(
        target_dir / "clone.pptx",
        [["Slide 1"], ["Slide 2"]],
        core_xml="<cp:coreProperties>v1</cp:coreProperties>",
        compress_type=zipfile.ZIP_STORED,
    )
    make_pptx(
        ref_dir / "clone_ref.pptx",
        [["Slide 1"], ["Slide 2"]],
        core_xml="<cp:coreProperties>v2</cp:coreProperties>",
        compress_type=zipfile.ZIP_DEFLATED,
    )
    make_pptx(
        target_dir / "edited.pptx",
        [["Intro"], ["Budget 2026"], ["Appendix Added"], ["Outro"]],
    )
    make_pptx(
        ref_dir / "edited_ref.pptx",
        [["Intro"], ["Budget 2025"], ["Outro"]],
    )

    console = Console(record=True, width=120)
    code = main(
        [str(target_dir), str(ref_dir), "--threshold", "0.70", "--diff-all"],
        console=console,
    )
    assert code == 0
    out = console.export_text()
    assert "Clone exact" in out
    assert "Quasi-doublon" in out
    assert "Comparaison côte à côte" in out
    assert "2026" in out
    assert "2025" in out


def test_cli_interactive_inspection_loop(tmp_path: Path) -> None:
    d = tmp_path / "deck_dir"
    d.mkdir()
    make_pptx(d / "a.pptx", [["Intro"], ["Release Q4"], ["End"]])
    make_pptx(d / "b.pptx", [["Intro"], ["Release Q3"], ["End"]])

    responses = iter(["1", "q"])
    console = Console(record=True, width=120)
    code = main(
        [str(d), "--threshold", "0.70"],
        console=console,
        input_fn=lambda _prompt: next(responses),
    )
    assert code == 0
    out = console.export_text()
    assert "Paire #1" in out
    assert "Release Q4" in out
    assert "Release Q3" in out


def test_cli_uses_cache_and_no_cache_bypasses(tmp_path: Path, monkeypatch) -> None:
    import pptx_dedup.cli as cli_mod
    import pptx_dedup.comparator as comp_mod

    d = tmp_path / "decks"
    d.mkdir()
    cache_db = tmp_path / "cache.db"
    make_pptx(d / "a.pptx", [["Intro"], ["Budget 2026"], ["End"]])
    make_pptx(d / "b.pptx", [["Intro"], ["Budget 2025"], ["End"]])

    parse_calls = 0
    align_calls = 0
    orig_index = cli_mod.index_pptx
    orig_align = comp_mod.align_slides

    def tracked_index(path: Path):
        nonlocal parse_calls
        parse_calls += 1
        return orig_index(path)

    def tracked_align(t_slides, r_slides):
        nonlocal align_calls
        align_calls += 1
        return orig_align(t_slides, r_slides)

    monkeypatch.setattr(cli_mod, "index_pptx", tracked_index)
    monkeypatch.setattr(comp_mod, "align_slides", tracked_align)

    # First run populates both deck_cache and pair_cache
    c1 = Console(record=True, width=120)
    assert main([str(d), "--threshold", "0.70", "--diff-all"], console=c1, cache_path=cache_db) == 0
    assert parse_calls == 2
    assert align_calls == 1

    # Second run with different threshold still hits both caches
    c2 = Console(record=True, width=120)
    assert main([str(d), "--threshold", "0.60", "--diff-all"], console=c2, cache_path=cache_db) == 0
    assert parse_calls == 2
    assert align_calls == 1
    assert "Budget 2026" in c2.export_text()

    # --no-cache forces fresh parsing and alignment
    c3 = Console(record=True, width=120)
    assert (
        main(
            [str(d), "--threshold", "0.70", "--diff-all", "--no-cache"],
            console=c3,
            cache_path=cache_db,
        )
        == 0
    )
    assert parse_calls == 4
    assert align_calls == 2


def test_cli_interactive_delete_target_only_and_prunes_pairs(tmp_path: Path) -> None:
    target_dir = tmp_path / "target"
    ref_dir = tmp_path / "ref"
    target_dir.mkdir()
    ref_dir.mkdir()

    t1 = make_pptx(target_dir / "dup.pptx", [["Slide 1"], ["Slide 2"]])
    make_pptx(ref_dir / "ref1.pptx", [["Slide 1"], ["Slide 2"]])
    make_pptx(ref_dir / "ref2.pptx", [["Slide 1"], ["Slide 2"]])

    trashed: list[Path] = []
    responses = iter(["d 1", "o"])
    console = Console(record=True, width=120)
    code = main(
        [str(target_dir), str(ref_dir)],
        console=console,
        input_fn=lambda _p: next(responses),
        cache_path=tmp_path / "cache.db",
        trash_fn=lambda p: trashed.append(p),
    )
    assert code == 0
    assert trashed == [t1.resolve()]
    out = console.export_text()
    assert "Envoyé à la Corbeille" in out
    assert "Plus aucune paire restante" in out


def test_cli_show_equal_and_interactive_toggle(tmp_path: Path) -> None:
    d = tmp_path / "decks"
    d.mkdir()
    make_pptx(d / "a.pptx", [["Intro Identique"], ["Budget 2026"]])
    make_pptx(d / "b.pptx", [["Intro Identique"], ["Budget 2025"]])

    c_default = Console(record=True, width=120)
    assert main([str(d), "--threshold", "0.40", "--diff-all"], console=c_default, cache_path=tmp_path / "c.db") == 0
    assert "Intro Identique" not in c_default.export_text()

    c_show = Console(record=True, width=120)
    assert main([str(d), "--threshold", "0.40", "--diff-all", "--show-equal"], console=c_show, cache_path=tmp_path / "c.db") == 0
    assert "Intro Identique" in c_show.export_text()

    # Interactive toggle with 'e'
    responses = iter(["e", "1", "q"])
    c_inter = Console(record=True, width=120)
    assert main(
        [str(d), "--threshold", "0.40"],
        console=c_inter,
        input_fn=lambda _p: next(responses),
        cache_path=tmp_path / "c.db",
    ) == 0
    inter_out = c_inter.export_text()
    assert "Slides identiques : affichées" in inter_out
    assert "Intro Identique" in inter_out


def test_cli_interactive_link_multi_dir_and_prunes_pairs(tmp_path: Path) -> None:
    target_dir = tmp_path / "target"
    ref_dir = tmp_path / "ref"
    target_dir.mkdir()
    ref_dir.mkdir()

    t1 = make_pptx(target_dir / "dup.pptx", [["Slide 1"], ["Slide 2"]])
    r1 = make_pptx(ref_dir / "ref1.pptx", [["Slide 1"], ["Slide 2"]])
    make_pptx(ref_dir / "ref2.pptx", [["Slide 1"], ["Slide 2"]])

    linked: list[tuple[Path, Path]] = []

    def fake_link(dup: Path, orig: Path) -> Path:
        linked.append((dup, orig))
        return dup.parent / f"{dup.name}.lnk"

    responses = iter(["l 1", "o"])
    console = Console(record=True, width=120)
    code = main(
        [str(target_dir), str(ref_dir)],
        console=console,
        input_fn=lambda _p: next(responses),
        cache_path=tmp_path / "cache.db",
        link_fn=fake_link,
    )
    assert code == 0
    assert len(linked) == 1
    assert linked[0][0] == t1.resolve()
    assert linked[0][1] in {r1.resolve(), (ref_dir / "ref2.pptx").resolve()}
    out = console.export_text()
    assert "Lien créé" in out
    assert "Plus aucune paire restante" in out


def test_cli_interactive_link_single_dir_choose_side(tmp_path: Path) -> None:
    d = tmp_path / "decks"
    d.mkdir()
    f1 = make_pptx(d / "a.pptx", [["Slide 1"], ["Slide 2"]])
    f2 = make_pptx(d / "b.pptx", [["Slide 1"], ["Slide 2"]])

    linked: list[tuple[Path, Path]] = []

    def fake_link(dup: Path, orig: Path) -> Path:
        linked.append((dup, orig))
        return dup.parent / f"{dup.name}.lnk"

    responses = iter(["l 1", "2", "o"])
    console = Console(record=True, width=120)
    code = main(
        [str(d)],
        console=console,
        input_fn=lambda _p: next(responses),
        cache_path=tmp_path / "cache.db",
        link_fn=fake_link,
    )
    assert code == 0
    assert linked == [(f2.resolve(), f1.resolve())]
