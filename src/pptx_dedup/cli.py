"""CLI entry point for pptx-dedup."""

from __future__ import annotations

import argparse
import sys
from contextlib import nullcontext
from pathlib import Path
from typing import Callable, Sequence

from rich.console import Console
from rich.panel import Panel

from pptx_dedup.cache import IndexCache
from pptx_dedup.comparator import compare_pairs
from pptx_dedup.models import ComparisonResult, DeckIndex
from pptx_dedup.parser import index_pptx
from pptx_dedup.scanner import build_scan_plan
from pptx_dedup.ui import (
    create_progress,
    render_side_by_side_diff,
    render_summary,
    render_warnings,
)


def build_parser() -> argparse.ArgumentParser:
    """Create the CLI argument parser."""
    parser = argparse.ArgumentParser(
        prog="pptx-dedup",
        description=(
            "Détecte les doublons et quasi-doublons PowerPoint (.pptx) en lecture seule "
            "avec comparaison côte à côte."
        ),
    )
    parser.add_argument(
        "directories",
        nargs="+",
        type=Path,
        help=(
            "Un ou plusieurs répertoires. Avec 1 répertoire : doublons internes. "
            "Avec N répertoires : le 1er est la cible, les suivants sont les références."
        ),
    )
    parser.add_argument(
        "-t",
        "--threshold",
        type=float,
        default=0.85,
        help="Seuil de similarité entre 0.0 et 1.0 pour les quasi-doublons (défaut : 0.85).",
    )
    parser.add_argument(
        "--include-internal",
        action="store_true",
        help="En mode multi-répertoires, détecter aussi les doublons internes à la cible.",
    )
    parser.add_argument(
        "--diff-all",
        action="store_true",
        help="Afficher toutes les comparaisons côte à côte sans mode interactif.",
    )
    parser.add_argument(
        "--no-cache",
        action="store_true",
        help="Ignorer le cache local et réindexer/recalculer toutes les présentations.",
    )
    return parser


def _interactive_loop(
    console: Console,
    results: list[ComparisonResult],
    input_fn: Callable[[str], str],
) -> None:
    """Prompt the user to inspect side-by-side diffs for near-duplicate pairs."""
    while True:
        try:
            choice = input_fn(
                "\nEntrez le numéro (#) d'une paire à inspecter côte à côte (ou 'q' pour quitter) : "
            ).strip()
        except (EOFError, KeyboardInterrupt):
            break

        if not choice or choice.lower() in {"q", "quit", "exit"}:
            break

        if not choice.isdigit():
            console.print("[red]Entrée invalide : indiquez un numéro de paire ou 'q'.[/red]")
            continue

        idx = int(choice)
        if idx < 1 or idx > len(results):
            console.print(f"[red]Numéro hors plage (1..{len(results)}).[/red]")
            continue

        selected = results[idx - 1]
        if selected.match_kind != "near_duplicate":
            console.print(
                f"[green]La paire #{idx} est un clone exact (100% identique, aucune divergence).[/green]"
            )
            continue

        render_side_by_side_diff(console, selected, pair_index=idx)


def _index_with_cache(path: Path, cache: IndexCache | None) -> DeckIndex:
    if cache is None:
        return index_pptx(path)
    try:
        stat = path.stat()
    except OSError:
        return index_pptx(path)
    cached = cache.get_deck(path, stat.st_size, stat.st_mtime_ns)
    if cached is not None:
        return cached
    deck = index_pptx(path)
    cache.put_deck(deck, stat.st_size, stat.st_mtime_ns)
    return deck


def main(
    argv: Sequence[str] | None = None,
    *,
    console: Console | None = None,
    input_fn: Callable[[str], str] | None = None,
    cache_path: Path | None = None,
) -> int:
    """Run the pptx-dedup CLI and return an exit status code."""
    active_console = console or Console()
    parser = build_parser()
    args = parser.parse_args(list(argv) if argv is not None else None)

    if not (0.0 <= args.threshold <= 1.0):
        active_console.print(
            "[bold red]Erreur :[/bold red] --threshold doit être compris entre 0.0 et 1.0."
        )
        return 2

    try:
        plan = build_scan_plan(
            args.directories,
            include_internal=args.include_internal,
        )
    except (FileNotFoundError, NotADirectoryError, ValueError) as exc:
        active_console.print(f"[bold red]Erreur :[/bold red] {exc}")
        return 2

    if not plan.all_files:
        active_console.print(
            Panel("Aucun fichier .pptx trouvé dans les répertoires spécifiés.", border_style="yellow")
        )
        return 0

    decks_by_path: dict[Path, DeckIndex] = {}
    cache_ctx = nullcontext(None) if args.no_cache else IndexCache(cache_path)
    with cache_ctx as cache:
        with create_progress(active_console) as progress:
            index_task = progress.add_task(
                "Indexation des fichiers .pptx...", total=len(plan.all_files)
            )
            for path in plan.all_files:
                decks_by_path[path] = _index_with_cache(path, cache)
                progress.advance(index_task)

            compare_task = progress.add_task(
                "Comparaison des présentations...", total=max(len(plan.pairs), 1)
            )
            if plan.pairs:
                results = compare_pairs(
                    plan.pairs,
                    decks_by_path,
                    threshold=args.threshold,
                    cache=cache,
                    on_progress=lambda: progress.advance(compare_task),
                )
            else:
                results = []
                progress.advance(compare_task)

    invalid_decks = [deck for deck in decks_by_path.values() if not deck.is_valid]
    render_warnings(active_console, invalid_decks)
    render_summary(active_console, results, threshold=args.threshold)

    near_duplicates = [
        (idx, res)
        for idx, res in enumerate(results, start=1)
        if res.match_kind == "near_duplicate"
    ]

    if args.diff_all:
        for idx, res in near_duplicates:
            render_side_by_side_diff(active_console, res, pair_index=idx)
    elif near_duplicates and (input_fn is not None or sys.stdin.isatty()):
        reader = input_fn or active_console.input
        _interactive_loop(active_console, results, reader)

    return 0


if __name__ == "__main__":
    sys.exit(main())
