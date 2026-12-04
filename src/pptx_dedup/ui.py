"""Rich terminal UI for scan progress, summary tables, and side-by-side diffs."""

from __future__ import annotations

from pathlib import Path

from rich import box
from rich.console import Console
from rich.panel import Panel
from rich.progress import BarColumn, Progress, SpinnerColumn, TaskProgressColumn, TextColumn
from rich.table import Table
from rich.text import Text

from pptx_dedup.comparator import diff_inline_tokens
from pptx_dedup.models import ComparisonResult, DeckIndex, SlideDiffItem


def create_progress(console: Console) -> Progress:
    """Create a Rich Progress bar bound to the given console."""
    return Progress(
        SpinnerColumn(),
        TextColumn("[bold blue]{task.description}"),
        BarColumn(),
        TaskProgressColumn(),
        console=console,
        transient=True,
    )


def _path_link(path: Path) -> Text:
    """Return a Rich Text object with a clickable file:// OSC-8 hyperlink."""
    try:
        uri = path.resolve().as_uri()
        return Text(str(path), style=f"link {uri}")
    except ValueError:
        return Text(str(path))


def render_warnings(console: Console, invalid_decks: list[DeckIndex]) -> None:
    """Display non-fatal warnings for corrupt or unreadable .pptx files."""
    if not invalid_decks:
        return
    body = Text()
    for idx, deck in enumerate(invalid_decks):
        if idx > 0:
            body.append("\n")
        body.append("- ")
        body.append_text(_path_link(deck.path))
        body.append(f": {deck.error}")
    console.print(
        Panel(
            body,
            title=f"Avertissements ({len(invalid_decks)} fichier(s) ignoré(s))",
            border_style="yellow",
        )
    )


def _match_label(result: ComparisonResult) -> Text:
    if result.match_kind == "exact_raw":
        return Text("Clone exact (fichier)", style="bold green")
    if result.match_kind == "exact_content":
        return Text("Clone exact (contenu)", style="green")
    return Text("Quasi-doublon", style="bold yellow")


def _delta_summary(result: ComparisonResult) -> str:
    if result.match_kind != "near_duplicate":
        return f"Identique ({len(result.target.slides)} slides)"
    parts = [
        f"+{result.added_count}",
        f"-{result.removed_count}",
        f"~{result.modified_count}",
    ]
    return " / ".join(parts)


def render_summary(
    console: Console,
    results: list[ComparisonResult],
    *,
    threshold: float,
) -> None:
    """Render the numbered summary table or an empty-result status panel."""
    if not results:
        console.print(
            Panel(
                f"Aucun doublon ou quasi-doublon détecté (seuil : {threshold:.0%}).",
                title="Résultat",
                border_style="green",
            )
        )
        return

    table = Table(
        title=f"Doublons et quasi-doublons détectés ({len(results)})",
        box=box.ROUNDED,
        show_lines=True,
    )
    table.add_column("#", justify="right", style="bold cyan", no_wrap=True)
    table.add_column("Type", no_wrap=True)
    table.add_column("Sim.", justify="right", no_wrap=True)
    table.add_column("Écarts slides", no_wrap=True)
    table.add_column("Cible", overflow="fold")
    table.add_column("Référence", overflow="fold")

    for idx, res in enumerate(results, start=1):
        table.add_row(
            str(idx),
            _match_label(res),
            f"{res.similarity:.1%}",
            _delta_summary(res),
            _path_link(res.target.path),
            _path_link(res.reference.path),
        )

    console.print(table)


def _build_styled_text(segments: list[tuple[str, str]]) -> Text:
    text = Text()
    for kind, chunk in segments:
        if kind == "delete":
            text.append(chunk, style="bold red")
        elif kind == "insert":
            text.append(chunk, style="bold green")
        else:
            text.append(chunk)
    return text


def _format_slide_row(item: SlideDiffItem) -> tuple[Text, Text, Text]:
    if item.kind == "equal":
        assert item.target_slide is not None and item.ref_slide is not None
        label = Text(f"{item.target_slide.index} == {item.ref_slide.index}", style="dim")
        left = Text(f"Slide {item.target_slide.index}: {item.target_slide.title}", style="dim")
        right = Text(f"Slide {item.ref_slide.index}: {item.ref_slide.title}", style="dim")
        return label, left, right

    if item.kind == "added":
        assert item.target_slide is not None
        label = Text(f"+ {item.target_slide.index}", style="bold green")
        body = "\n".join(item.target_slide.lines) or "(Pas de texte)"
        left = Text(f"[+] Slide {item.target_slide.index}\n{body}", style="green")
        right = Text("(absent dans la référence)", style="dim italic")
        return label, left, right

    if item.kind == "removed":
        assert item.ref_slide is not None
        label = Text(f"- {item.ref_slide.index}", style="bold red")
        body = "\n".join(item.ref_slide.lines) or "(Pas de texte)"
        left = Text("(absent dans la cible)", style="dim italic")
        right = Text(f"[-] Slide {item.ref_slide.index}\n{body}", style="red")
        return label, left, right

    # modified
    assert item.target_slide is not None and item.ref_slide is not None
    label = Text(
        f"{item.target_slide.index} ~~ {item.ref_slide.index}\n({item.similarity:.0%})",
        style="bold yellow",
    )
    t_body = "\n".join(item.target_slide.lines) or "(Pas de texte)"
    r_body = "\n".join(item.ref_slide.lines) or "(Pas de texte)"
    if t_body.lower() == r_body.lower():
        note = Text("Texte identique — médias/images différents\n", style="italic cyan")
        left = Text(f"[~] Slide {item.target_slide.index}\n", style="bold yellow")
        left.append_text(note)
        left.append(t_body)
        right = Text(f"[~] Slide {item.ref_slide.index}\n", style="bold yellow")
        right.append_text(note)
        right.append(r_body)
        return label, left, right

    t_seg, r_seg = diff_inline_tokens(t_body, r_body)

    left = Text(f"[~] Slide {item.target_slide.index}\n", style="bold yellow")
    left.append_text(_build_styled_text(t_seg))
    right = Text(f"[~] Slide {item.ref_slide.index}\n", style="bold yellow")
    right.append_text(_build_styled_text(r_seg))
    return label, left, right


def render_side_by_side_diff(
    console: Console,
    result: ComparisonResult,
    *,
    pair_index: int | None = None,
    show_equal: bool = False,
) -> None:
    """Render a two-column side-by-side slide and text divergence view."""
    prefix = f"Paire #{pair_index} — " if pair_index is not None else ""
    header = Text()
    header.append("Cible : ", style="bold")
    header.append_text(_path_link(result.target.path))
    header.append("\nRéférence : ", style="bold")
    header.append_text(_path_link(result.reference.path))
    header.append("\nSimilarité : ", style="bold")
    header.append(f"{result.similarity:.1%} ({_delta_summary(result)})")
    if not show_equal and result.equal_count > 0:
        header.append(
            f"\n{result.equal_count} slide(s) identique(s) masquée(s) (--show-equal ou 'e' pour afficher)",
            style="dim",
        )
    console.print(Panel(header, title=f"{prefix}Comparaison côte à côte", border_style="cyan"))

    visible_diffs = (
        result.slide_diffs
        if show_equal
        else tuple(item for item in result.slide_diffs if item.kind != "equal")
    )
    if not visible_diffs:
        console.print("[dim]Toutes les slides sont identiques.[/dim]")
        return

    table = Table(box=box.SQUARE, expand=True, show_lines=True)
    table.add_column("Slide", justify="center", no_wrap=True, width=12)
    table.add_column("Cible (gauche)", ratio=1, overflow="fold")
    table.add_column("Référence (droite)", ratio=1, overflow="fold")

    for item in visible_diffs:
        label, left, right = _format_slide_row(item)
        table.add_row(label, left, right)

    console.print(table)
