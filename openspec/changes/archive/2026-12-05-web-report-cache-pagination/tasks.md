# Tasks

## 1. Cached file:// Preview URIs

- [x] 1.1 Update `_load_cached_uris` in `src/pptx_dedup/previewer.py` to return `file:///` URIs (`png_path.resolve().as_uri()`) instead of Base64 `data:image/png;base64,...` strings, and update `tests/test_previewer.py` to verify `file:///` URIs are returned without reading PNG bytes.

## 2. Deduplicated Payload & Responsive UI

- [x] 2.1 Update `build_report_payload` in `src/pptx_dedup/html_report.py` to store preview URIs once per `content_hash` (`previews` map) with `targetHash` / `refHash` on each pair instead of duplicating preview URIs on every `slideDiffs` entry, and update `tests/test_html_report.py` to verify payload deduplication.
- [x] 2.2 Update the client-side JavaScript in `src/pptx_dedup/html_report.py` to: (a) paginate the pair list (`PAGE_SIZE = 100` with a "Charger plus" control), (b) update `.active` selection in place on pair click without rebuilding the list DOM, (c) debounce search input, (d) look up pairs by `Map`, and (e) set `loading="lazy"` on slide preview `<img>` elements; verify with `tests/test_html_report.py` and full pytest suite.
