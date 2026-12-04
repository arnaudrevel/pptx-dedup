"""CLI entry point for generating and opening the HTML comparison report."""

from __future__ import annotations

import argparse
import sys
import tempfile
import webbrowser
from datetime import datetime
from pathlib import Path
from typing import Callable, Sequence

from rich.console import Console

from pptx_dedup.cli import run_scan
from pptx_dedup.html_report import render_html_report
from pptx_dedup.previewer import (
    PreviewRunner,
    collect_needed_slides,
    render_previews_for_results,
)
from pptx_dedup.ui import create_progress


def build_parser() -> argparse.ArgumentParser:
    """Create the pptx-dedup-web argument parser."""
    parser = argparse.ArgumentParser(
        prog="pptx-dedup-web",
        description=(
            "Génère un rapport HTML interactif côte à côte des doublons et "
            "quasi-doublons PowerPoint (.pptx) et l'ouvre dans le navigateur."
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
        "--no-cache",
        action="store_true",
        help="Ignorer le cache local et réindexer/recalculer toutes les présentations.",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Chemin du fichier HTML à générer (défaut : fichier temporaire).",
    )
    parser.add_argument(
        "--no-open",
        action="store_true",
        help="Ne pas ouvrir automatiquement le rapport dans le navigateur.",
    )
    parser.add_argument(
        "--no-previews",
        action="store_true",
        help="Ne pas exporter les aperçus PNG des slides via PowerPoint.",
    )
    return parser


def main(
    argv: Sequence[str] | None = None,
    *,
    console: Console | None = None,
    cache_path: Path | None = None,
    preview_cache_dir: Path | None = None,
    preview_runner: PreviewRunner | None = None,
    opener: Callable[[str], bool] | None = None,
) -> int:
    """Run scan, write self-contained HTML report, and optionally open it."""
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

    previews_by_hash: dict[str, dict[int, str]] = {}
    preview_warnings: list[str] = []
    if not args.no_previews:
        needed = collect_needed_slides(outcome.results)
        if needed:
            with create_progress(active_console) as progress:
                preview_task = progress.add_task(
                    "Export des aperçus PowerPoint...", total=len(needed)
                )
                previews_by_hash, preview_warnings = render_previews_for_results(
                    outcome.results,
                    cache_dir=preview_cache_dir,
                    runner=preview_runner,
                    on_progress=lambda: progress.advance(preview_task),
                )
            for warn in preview_warnings:
                active_console.print(f"[yellow]Avertissement aperçu :[/yellow] {warn}")

    html = render_html_report(
        outcome.results,
        threshold=args.threshold,
        total_files=len(outcome.plan.all_files),
        is_multi_dir=bool(outcome.plan.reference_files),
        invalid_decks=outcome.invalid_decks,
        previews_by_hash=previews_by_hash,
        preview_warnings=preview_warnings,
    )

    if args.output is not None:
        output_path = args.output
    else:
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        output_path = Path(tempfile.gettempdir()) / f"pptx-dedup-report-{stamp}.html"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(html, encoding="utf-8")

    active_console.print(
        f"[green]Rapport HTML généré :[/green] {output_path.resolve()} "
        f"({len(outcome.results)} paire(s) détectée(s))"
    )

    if not args.no_open:
        open_fn = opener or webbrowser.open
        open_fn(output_path.resolve().as_uri())

    return 0


if __name__ == "__main__":
    sys.exit(main())
