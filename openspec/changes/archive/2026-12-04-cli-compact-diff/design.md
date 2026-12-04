# Design

## Context

`ui.render_side_by_side_diff` currently prints every `SlideDiffItem` in `result.slide_diffs`, which clutters the terminal on large decks when only a few slides differ. The web report (`html_report.py`) hides `equal` slides by default behind a toggle. See [proposal.md](./proposal.md).

## Goals / Non-Goals

**Goals:**
- Match the web text mode's signal-to-noise ratio in `rich` by hiding `equal` slides by default.
- Preserve access to identical slides via `--show-equal` (CLI), `-ShowEqual` (PowerShell), and `e` (interactive toggle).

**Non-Goals:**
- Changing comparison scoring or slide alignment logic.

## Decisions

### 1. `show_equal: bool = False` in `render_side_by_side_diff`
- Filter `visible_diffs = result.slide_diffs if show_equal else [d for d in result.slide_diffs if d.kind != "equal"]`.
- Display a muted note in the header or below the table when `not show_equal and result.equal_count > 0`: e.g. `"{result.equal_count} slide(s) identique(s) masquée(s) (--show-equal ou 'e' pour afficher)"`.

### 2. CLI & PowerShell flags + interactive `e`
- Add `--show-equal` (`action="store_true"`) to `cli.py` and `[switch]$ShowEqual` to `pptx-dedup.ps1`.
- In `_interactive_loop`, track `show_equal` initialized from `args.show_equal`; entering `e` flips `show_equal` and prints its new state (`activé` / `désactivé`).

## Risks / Trade-offs

- **Existing test `test_render_side_by_side_diff_shows_added_removed_and_modified`** → Only asserted `[+] Slide 2`, `[-] Slide 3`, `2026`, `2025` (all diverging slides), so it continues to pass; add explicit tests for hidden vs shown `equal` slides.
