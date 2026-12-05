# Proposal

## Why

When `pptx-dedup-web` scans a large collection of presentations with many duplicate or near-duplicate pairs, the generated HTML report causes the browser tab to freeze or time out. This happens for two reasons: PNG slide previews are Base64-encoded and duplicated inside every pair's `slideDiffs` JSON payload (bloating the HTML to tens or hundreds of megabytes), and `renderList()` synchronously destroys and rebuilds every `.pair-card` DOM node on load, search input, filter change, and even on every pair click.

## What Changes

- Reference cached slide PNG files directly via `file:///` URIs from the local preview cache (`%LOCALAPPDATA%\pptx-dedup\previews\<content_hash>\`) instead of Base64-encoding and duplicating images inside the HTML payload, without introducing any local HTTP server.
- Deduplicate preview URI lookups per `content_hash` in the report payload and load thumbnails lazily (`loading="lazy"`).
- Paginate / progressively render the pair list in the browser UI (e.g., initial batch + "Load more" / incremental rendering) rather than creating all DOM nodes upfront.
- Update pair selection to toggle the `.active` class in place instead of rebuilding the entire pair list on click, and debounce search input.

## Capabilities

### New Capabilities
- None

### Modified Capabilities
- `web-diff-report`: Allow referencing locally cached preview PNGs via `file:///` URIs instead of embedding Base64 image data, and require progressive/paginated pair list rendering with in-place selection updates so large reports do not time out the browser.
- `slide-preview-rendering`: Return `file:///` URIs to cached PNG files on disk instead of Base64 `data:` URIs, and render thumbnails with lazy loading in the HTML report.

## Impact

- `src/pptx_dedup/previewer.py`: `_load_cached_uris` / `export_deck_previews` return `file:///` URIs instead of Base64 data URIs.
- `src/pptx_dedup/html_report.py`: `build_report_payload` deduplicates preview URIs per `content_hash`, and the client-side JS implements paginated list rendering, in-place active-pair toggling, debounced search, and `loading="lazy"` images.
- `tests/test_previewer.py` and `tests/test_html_report.py`: Update/add tests for `file:///` preview URIs, deduplicated payload, and pagination markup/behavior.
