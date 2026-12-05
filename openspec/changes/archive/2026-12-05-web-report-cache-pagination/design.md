# Design

## Context

See `proposal.md` for motivation. Currently `previewer.py` Base64-encodes every cached PNG from `%LOCALAPPDATA%\pptx-dedup\previews\<content_hash>\slide_<idx>.png` into `data:image/png;base64,...`, and `html_report.py` duplicates those strings across every pair's `slideDiffs` array while rebuilding the entire pair list DOM on every render, filter, search keystroke, and pair click.

## Goals / Non-Goals

**Goals:**
- Eliminate Base64 image bloat and per-pair image duplication in the HTML report.
- Keep the report working directly via `file://` without starting or managing a local HTTP server.
- Keep the browser UI responsive when displaying thousands of pairs.

**Non-Goals:**
- Running a local HTTP server (`http.server` / FastAPI / etc.).
- Cross-machine portability of PNG previews inside a standalone HTML file.

## Decisions

1. **Cached `file:///` image URIs instead of Base64 (`previewer.py`)**
   - `_load_cached_uris` returns `png_path.resolve().as_uri()` for existing `slide_<idx>.png` files in the local preview cache.
   - *Rationale*: Chromium/Edge allow `<img src="file:///...">` on `file://` pages without CORS restrictions, whereas `fetch()` to local `.json` files is blocked by `file://` CORS.
   - *Alternative considered*: Local HTTP server serving `/previews/...` — rejected to avoid background server lifecycle management.

2. **Deduplicated preview map in the report payload (`html_report.py`)**
   - `build_report_payload` stores `previews: { <content_hash>: { "<idx>": "<file:///...>" } }` once per unique deck hash and attaches `targetHash` / `refHash` to each pair, rather than repeating preview URIs on every `slideDiffs` entry.

3. **Paginated list rendering, in-place selection, and lazy thumbnails (`html_report.py`)**
   - Pair list renders in batches (`PAGE_SIZE = 100`) with a "Charger plus" button showing remaining count.
   - Clicking a pair updates `.active` on the previous/next `.pair-card` element (or re-renders only badge state when actions change) instead of calling `renderList()` from scratch.
   - Search input uses a ~150 ms debounce; `renderDetail()` resolves the selected pair via an `id -> pair` `Map`; slide thumbnails set `img.loading = "lazy"`.

## Risks / Trade-offs

- **Local cache dependency for thumbnails** → Moving the `.html` file to another machine or deleting `%LOCALAPPDATA%\pptx-dedup\previews` leaves thumbnails unavailable, while text diffs and cleanup script generation continue to work. Accepted per user preference.
- **Very large text-only JSON payloads** → Removing Base64 eliminates the primary bloat; if pure text diffs ever grow too large for inline JSON, a follow-up change can externalize them into `<script src="file:///.../data.js">` files (which bypass `file://` CORS).
