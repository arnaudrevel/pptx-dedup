# Proposal

## Why

Inspecting multiple near-duplicate `.pptx` pairs and long slide-by-slide text diffs inside a terminal can feel cramped when switching between pairs or scanning large decks. Generating a self-contained, interactive HTML report on the fly and opening it in the user's browser provides a spacious master-detail side-by-side comparison UI with zero background server to manage.

## What Changes

- Add a dedicated entry point `pptx-dedup-web` (`src/pptx_dedup/web_cli.py`) and PowerShell wrapper (`pptx-dedup-web.ps1`) accepting the same directory, `--threshold`, `--include-internal`, and `--no-cache` arguments as `pptx-dedup`, plus `--output` and `--no-open`.
- Add an HTML report generator (`src/pptx_dedup/html_report.py`) that serializes scan results and word-level diffs into a self-contained HTML+CSS+JS page (no external CDN dependencies).
- Render a master-detail browser interface featuring pair filtering/search, clickable `file:///` links with copy-path buttons, a toggle for unchanged slides, and two-column side-by-side slide and inline text divergence highlighting.
- Reuse existing `scanner`, `parser`, `cache`, and `comparator` modules with no duplication of comparison logic.

## Capabilities

### New Capabilities

- `web-diff-report`: Self-contained interactive HTML report generation and dedicated `pptx-dedup-web` CLI/PowerShell entry point for browser-based side-by-side slide diff inspection.

### Modified Capabilities

<!-- None -->

## Impact

- New modules `src/pptx_dedup/html_report.py` and `src/pptx_dedup/web_cli.py`.
- New PowerShell wrapper `pptx-dedup-web.ps1`.
- Updated `pyproject.toml` (`[project.scripts]` entry `pptx-dedup-web`).
- New tests `tests/test_html_report.py` and `tests/test_web_cli.py`.
