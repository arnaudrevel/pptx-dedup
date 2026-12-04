# Design

## Context

`pptx-dedup` already has a modular core (`scanner`, `parser`, `cache`, `comparator`). The user wants a separate script (`pptx-dedup-web`) that generates a dynamic HTML page on the fly and opens it in the browser for easier side-by-side inspection without running a persistent local server. See [proposal.md](./proposal.md) for motivation.

## Goals / Non-Goals

**Goals:**
- Reuse the exact scan/index/cache/compare pipeline without duplicating business logic.
- Produce a single, offline-ready HTML file (inline CSS + JS + JSON payload) that renders fast and cleanly.
- Precompute inline word/token diff segments (`diff_inline_tokens`) in Python so the browser JS stays simple and 100% consistent with the Rich terminal diff.

**Non-Goals:**
- Running an HTTP server or supporting destructive file actions from the browser.
- Exporting slide thumbnails as PNGs.

## Decisions

### 1. Shared scan/compare helper vs duplicating `cli.py` logic
- **Decision**: Extract a small reusable `run_scan(...)` helper (or share it between `cli.py` and `web_cli.py`) so `directories`, `--threshold`, `--include-internal`, and `--no-cache` behave identically in both commands.
- **Rationale**: Prevents drift between the terminal CLI and the web report CLI.

### 2. JSON payload embedded safely in HTML
- **Decision**: Serialize `ComparisonResult` list into JSON inside `<script id="report-data" type="application/json">...</script>`, escaping `</` as `<\/` to prevent premature script tag termination if slide text contains `</script>`.
- **Rationale**: Standard, XSS-safe pattern for self-contained HTML reports; all dynamic DOM rendering uses `textContent` / `createElement` (never `innerHTML` with raw slide text).

### 3. Output path & browser launch
- If `--output` is omitted, write to `Path(tempfile.gettempdir()) / f"pptx-dedup-report-{timestamp}.html"`.
- Open with `webbrowser.open(output_path.resolve().as_uri())` unless `--no-open` is passed.
- Include `pptx-dedup-web.ps1` with the same trailing-backslash PowerShell 5.1 fix as `pptx-dedup.ps1`.

## Risks / Trade-offs

- **Browser `file:///` restrictions** → Include both a clickable `file:///` link and a one-click "Copier le chemin" button using `navigator.clipboard.writeText` (with fallback) so opening the file in PowerPoint or Explorer is always easy.
- **Large reports with many identical slides** → Collapse/hide `equal` slides by default behind an "Afficher les slides identiques" checkbox so modified/added/removed slides stand out immediately.
