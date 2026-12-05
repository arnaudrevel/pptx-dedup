"""CLI entry point for pptx-dedup."""

from __future__ import annotations

import argparse
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from contextlib import nullcontext
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Sequence

from rich.console import Console
from rich.panel import Panel

from pptx_dedup.cache import IndexCache
from pptx_dedup.comparator import compare_pairs
from pptx_dedup.models import ComparisonResult, DeckIndex
from pptx_dedup.parser import index_pptx
from pptx_dedup.scanner import ScanPlan, build_scan_plan
from pptx_dedup.trash import replace_with_shortcut, send_to_recycle_bin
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
    parser.add_argument(
        "--show-equal",
        action="store_true",
        help="Afficher aussi les slides identiques dans la vue côte à côte.",
    )
    return parser


def _choose_pair_sides(
    console: Console,
    pair: ComparisonResult,
    *,
    is_multi_dir: bool,
    input_fn: Callable[[str], str],
    prompt_label: str,
) -> tuple[Path, Path] | None:
    """Return (duplicate_path, original_path), or None if cancelled."""
    if is_multi_dir:
        return pair.target.path, pair.reference.path

    console.print(
        f"[1] Cible : {pair.target.path}\n"
        f"[2] Référence : {pair.reference.path}\n"
        "[a] Annuler"
    )
    pick = input_fn(f"{prompt_label} [1/2/a] : ").strip().lower()
    if pick == "1":
        return pair.target.path, pair.reference.path
    if pick == "2":
        return pair.reference.path, pair.target.path
    return None


def _interactive_loop(
    console: Console,
    results: list[ComparisonResult],
    input_fn: Callable[[str], str],
    *,
    is_multi_dir: bool = False,
    threshold: float = 0.85,
    show_equal: bool = False,
    trash_fn: Callable[[Path], None] = send_to_recycle_bin,
    link_fn: Callable[[Path, Path], Path] | None = None,
) -> None:
    """Prompt the user to inspect side-by-side diffs, delete, or link duplicates."""
    active_results = list(results)
    show_equal_state = show_equal
    effective_link_fn = link_fn or (
        lambda dup, orig: replace_with_shortcut(dup, orig, trash_fn=trash_fn)
    )
    while active_results:
        try:
            choice = input_fn(
                "\nEntrez '#' pour inspecter, 'd #' pour Corbeille, 'l #' pour lien (.lnk), 'e' pour slides identiques, ou 'q' pour quitter : "
            ).strip()
        except (EOFError, KeyboardInterrupt):
            break

        if not choice or choice.lower() in {"q", "quit", "exit"}:
            break

        lowered = choice.lower()
        if lowered == "e":
            show_equal_state = not show_equal_state
            state_label = "affichées" if show_equal_state else "masquées"
            console.print(f"[cyan]Slides identiques : {state_label}.[/cyan]")
            continue
        if lowered.startswith(("d", "l")):
            cmd = lowered[0]
            num_part = lowered[1:].strip()
            if not num_part.isdigit():
                console.print(f"[red]Usage : {cmd} <numéro> (ex: {cmd} 1).[/red]")
                continue
            idx = int(num_part)
            if idx < 1 or idx > len(active_results):
                console.print(f"[red]Numéro hors plage (1..{len(active_results)}).[/red]")
                continue

            pair = active_results[idx - 1]
            is_link = cmd == "l"
            prompt_label = (
                "Quel fichier remplacer par un lien (.lnk) ?"
                if is_link
                else "Quel fichier envoyer à la Corbeille ?"
            )
            try:
                sides = _choose_pair_sides(
                    console,
                    pair,
                    is_multi_dir=is_multi_dir,
                    input_fn=input_fn,
                    prompt_label=prompt_label,
                )
            except (EOFError, KeyboardInterrupt):
                break
            if sides is None:
                console.print("[dim]Action annulée.[/dim]")
                continue
            dup_path, orig_path = sides

            confirm_msg = (
                f"Remplacer '{dup_path}' par un lien (.lnk) vers '{orig_path}' ? [o/N] : "
                if is_link
                else f"Envoyer '{dup_path}' à la Corbeille ? [o/N] : "
            )
            try:
                confirm = input_fn(confirm_msg).strip().lower()
            except (EOFError, KeyboardInterrupt):
                break
            if confirm not in {"o", "oui", "y", "yes"}:
                console.print("[dim]Action annulée.[/dim]")
                continue

            try:
                if is_link:
                    shortcut_path = effective_link_fn(dup_path, orig_path)
                    console.print(
                        f"[green]Lien créé :[/green] {shortcut_path} -> {orig_path} "
                        f"(doublon envoyé à la Corbeille)"
                    )
                else:
                    trash_fn(dup_path)
                    console.print(f"[green]Envoyé à la Corbeille :[/green] {dup_path}")
            except (OSError, RuntimeError) as exc:
                label = "la création du lien" if is_link else "la suppression"
                console.print(f"[bold red]Erreur lors de {label} :[/bold red] {exc}")
                continue

            active_results = [
                r
                for r in active_results
                if r.target.path != dup_path and r.reference.path != dup_path
            ]
            if not active_results:
                console.print("[green]Plus aucune paire restante.[/green]")
                break
            render_summary(console, active_results, threshold=threshold)
            continue

        if not choice.isdigit():
            console.print("[red]Entrée invalide : indiquez '#', 'd #', 'l #' ou 'q'.[/red]")
            continue

        idx = int(choice)
        if idx < 1 or idx > len(active_results):
            console.print(f"[red]Numéro hors plage (1..{len(active_results)}).[/red]")
            continue

        selected = active_results[idx - 1]
        if selected.match_kind != "near_duplicate":
            console.print(
                f"[green]La paire #{idx} est un clone exact (100% identique, aucune divergence).[/green]"
            )
            continue

        render_side_by_side_diff(
            console, selected, pair_index=idx, show_equal=show_equal_state
        )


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


@dataclass(frozen=True)
class ScanOutcome:
    """Result of scanning, indexing, and comparing PPTX directories."""

    plan: ScanPlan
    results: list[ComparisonResult]
    invalid_decks: list[DeckIndex]


def run_scan(
    directories: list[Path],
    *,
    threshold: float = 0.85,
    include_internal: bool = False,
    no_cache: bool = False,
    console: Console | None = None,
    cache_path: Path | None = None,
) -> ScanOutcome:
    """Discover, index (with optional cache), and compare PPTX presentations."""
    if not (0.0 <= threshold <= 1.0):
        raise ValueError("--threshold doit être compris entre 0.0 et 1.0.")

    active_console = console or Console()
    decks_by_path: dict[Path, DeckIndex] = {}
    cache_ctx = nullcontext(None) if no_cache else IndexCache(cache_path)
    with create_progress(active_console) as progress:
        scan_task = progress.add_task("Recherche des fichiers .pptx...", total=None)
        plan = build_scan_plan(
            directories,
            include_internal=include_internal,
            on_dir=lambda d: progress.update(
                scan_task, description=f"Recherche : {(d.name or str(d))[:40]}"
            ),
        )
        progress.update(
            scan_task,
            total=1,
            completed=1,
            description=f"Recherche terminée ({len(plan.all_files)} fichier(s))",
        )
        if not plan.all_files:
            return ScanOutcome(plan=plan, results=[], invalid_decks=[])

        with cache_ctx as cache:
            index_task = progress.add_task(
                "Indexation des fichiers .pptx...", total=len(plan.all_files)
            )
            to_index: list[tuple[Path, int | None, int | None]] = []
            for path in plan.all_files:
                if cache is not None:
                    try:
                        stat = path.stat()
                        cached = cache.get_deck(path, stat.st_size, stat.st_mtime_ns)
                        if cached is not None:
                            decks_by_path[path] = cached
                            progress.advance(index_task)
                            continue
                        to_index.append((path, stat.st_size, stat.st_mtime_ns))
                    except OSError:
                        to_index.append((path, None, None))
                else:
                    to_index.append((path, None, None))

            if to_index:
                max_workers = min(6, len(to_index))
                with ThreadPoolExecutor(max_workers=max_workers) as pool:
                    futures = {
                        pool.submit(index_pptx, path): (path, size, mtime_ns)
                        for path, size, mtime_ns in to_index
                    }
                    for future in as_completed(futures):
                        path, size, mtime_ns = futures[future]
                        deck = future.result()
                        decks_by_path[path] = deck
                        if cache is not None and size is not None and mtime_ns is not None:
                            cache.put_deck(deck, size, mtime_ns)
                        progress.update(index_task, description=f"Indexation : {path.name[:40]}")
                        progress.advance(index_task)

            compare_task = progress.add_task(
                "Comparaison des présentations...", total=max(len(plan.pairs), 1)
            )
            if plan.pairs:
                results = compare_pairs(
                    plan.pairs,
                    decks_by_path,
                    threshold=threshold,
                    cache=cache,
                    on_progress=lambda: progress.advance(compare_task),
                )
            else:
                results = []
                progress.advance(compare_task)

    invalid_decks = [deck for deck in decks_by_path.values() if not deck.is_valid]
    return ScanOutcome(plan=plan, results=results, invalid_decks=invalid_decks)


def main(
    argv: Sequence[str] | None = None,
    *,
    console: Console | None = None,
    input_fn: Callable[[str], str] | None = None,
    cache_path: Path | None = None,
    trash_fn: Callable[[Path], None] = send_to_recycle_bin,
    link_fn: Callable[[Path, Path], Path] | None = None,
) -> int:
    """Run the pptx-dedup CLI and return an exit status code."""
    active_console = console or Console()
    parser = build_parser()
    args = parser.parse_args(list(argv) if argv is not None else None)

    try:
        outcome = run_scan(
            args.directories,
            threshold=args.threshold,
            include_internal=args.include_internal,
            no_cache=args.no_cache,
            console=active_console,
            cache_path=cache_path,
        )
    except (FileNotFoundError, NotADirectoryError, ValueError) as exc:
        active_console.print(f"[bold red]Erreur :[/bold red] {exc}")
        return 2

    if not outcome.plan.all_files:
        active_console.print(
            Panel("Aucun fichier .pptx trouvé dans les répertoires spécifiés.", border_style="yellow")
        )
        return 0

    results = outcome.results
    render_warnings(active_console, outcome.invalid_decks)
    render_summary(active_console, results, threshold=args.threshold)

    near_duplicates = [
        (idx, res)
        for idx, res in enumerate(results, start=1)
        if res.match_kind == "near_duplicate"
    ]

    if args.diff_all:
        for idx, res in near_duplicates:
            render_side_by_side_diff(
                active_console, res, pair_index=idx, show_equal=args.show_equal
            )
    elif results and (input_fn is not None or sys.stdin.isatty()):
        reader = input_fn or active_console.input
        _interactive_loop(
            active_console,
            results,
            reader,
            is_multi_dir=bool(outcome.plan.reference_files),
            threshold=args.threshold,
            show_equal=args.show_equal,
            trash_fn=trash_fn,
            link_fn=link_fn,
        )

    return 0


if __name__ == "__main__":
    sys.exit(main())
