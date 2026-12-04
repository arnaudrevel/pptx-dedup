# Design

## Context

`pptx-dedup-web` currently renders text diffs in a self-contained HTML report. The user wants visual slide previews side by side in the browser using PowerPoint COM by default, with local caching. See [proposal.md](./proposal.md) for motivation.

## Goals / Non-Goals

**Goals:**
- Render pixel-accurate slide PNGs using Microsoft PowerPoint COM via PowerShell (`subprocess.run`), requiring zero new Python packages.
- Cache exported PNGs by `(content_hash, slide_index)` so repeated runs and `--no-cache` on text index still reuse unchanged visual renders unless cleared.
- Embed previews as `data:image/png;base64,...` so the generated HTML remains 100% self-contained and immune to browser `file:///` image blocking.

**Non-Goals:**
- Exporting slides for files that do not appear in any matched pair.
- LibreOffice fallback in this iteration (PowerPoint COM only, with graceful text-only fallback on failure).

## Decisions

### 1. PowerShell COM invocation
- Run `powershell -NoProfile -NonInteractive -Command ...` passing the `.pptx` path, output directory, and requested 1-based slide indices.
- Check if `PowerPoint.Application` is already running before creating one; open presentation read-only (`WithWindow = 0`), export each requested slide with `Slide.Export(out_path, "PNG", 960, 540)`, close presentation, and quit PowerPoint only if we spawned it.
- Wrap in `try ... finally` in PowerShell and `timeout=60` in `subprocess.run` so a hung COM call never blocks indefinitely.

### 2. Which slides to export
- For `near_duplicate` pairs: export all slides in `target` and `reference` that appear in `slide_diffs` where `kind != "equal"` (or all slides if small? Exporting `kind != "equal"` first keeps export fast — e.g. 2–5 slides instead of 50! And if a user toggles "Afficher les slides identiques", text titles are shown; for `exact` clones, no diff exists so no export is needed).
- Group requested slide indices per unique `(deck.content_hash, deck.path)` so each presentation is opened by PowerPoint **at most once** per run even if it appears in multiple pairs.

### 3. HTML integration & zoom
- `build_report_payload(..., previews_by_hash=...)` attaches optional `"previewUri": "data:image/png;base64,..."` to serialized slide diff items.
- Clicking any `<img class="slide-thumb">` opens a `<dialog>` / modal overlay with the enlarged image, closable via click or `Escape`.

## Risks / Trade-offs

- **PowerPoint COM slowness on large decks** → Only export non-identical slides of matched near-duplicate pairs, open each deck once, and cache PNGs by `content_hash`.
- **Tests running without PowerPoint / headless CI** → Unit tests mock the PowerShell/COM runner function and test cache hits, base64 embedding, HTML rendering, and graceful fallback without spawning PowerPoint.
