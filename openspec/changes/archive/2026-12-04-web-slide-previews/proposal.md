# Proposal

## Why

Text diffs alone do not show layout, chart, or image changes on `.pptx` slides. Since Microsoft PowerPoint is installed on Windows, exporting diverging slides to PNG via PowerPoint COM and embedding them in the HTML report lets the user visually compare slides side by side right inside the browser.

## What Changes

- Add `src/pptx_dedup/previewer.py` to export specific slide indices of matched `.pptx` decks to PNG via PowerPoint COM (through PowerShell, zero new Python dependencies) and cache rendered PNGs by `content_hash` under `%LOCALAPPDATA%\pptx-dedup\previews\`.
- Update `src/pptx_dedup/html_report.py` to embed cached slide PNGs (base64 data URIs) in the side-by-side slide rows with a click-to-zoom lightbox modal.
- Enable slide preview rendering by default in `pptx-dedup-web` (`src/pptx_dedup/web_cli.py` and `pptx-dedup-web.ps1`), with `--no-previews` / `-NoPreviews` to skip rendering when a fast text-only report is desired.
- Degrade gracefully if PowerPoint COM is unavailable or fails on a file, falling back to text-only diffs without failing report generation.

## Capabilities

### New Capabilities

- `slide-preview-rendering`: PowerPoint COM slide-to-PNG export, local `content_hash` preview caching, and visual side-by-side + click-to-zoom rendering in the HTML report.

### Modified Capabilities

<!-- None -->

## Impact

- New module `src/pptx_dedup/previewer.py` and unit tests `tests/test_previewer.py`.
- Updates to `src/pptx_dedup/html_report.py`, `src/pptx_dedup/web_cli.py`, `pptx-dedup-web.ps1`, `tests/test_html_report.py`, and `tests/test_web_cli.py`.
