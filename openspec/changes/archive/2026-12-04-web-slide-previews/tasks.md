# Tasks

## 1. PowerPoint COM Preview Exporter & Cache

- [x] 1.1 Implement `src/pptx_dedup/previewer.py` (`default_preview_cache_dir()`, `collect_needed_slides()`, `export_deck_previews()`, `render_previews_for_results()`) using PowerShell PowerPoint COM automation, `content_hash` PNG caching, and graceful error fallback; add unit tests in `tests/test_previewer.py` (mocking the COM subprocess) covering cache hit, single-open batching, and COM failure fallback, and verify `uv run pytest tests/test_previewer.py` passes.

## 2. HTML Report, Web CLI, and PowerShell Integration

- [x] 2.1 Update `src/pptx_dedup/html_report.py` to embed `previewUri` data URIs on slide diffs and render side-by-side thumbnails with a click-to-zoom modal; add tests in `tests/test_html_report.py` and verify `uv run pytest tests/test_html_report.py` passes.
- [x] 2.2 Update `src/pptx_dedup/web_cli.py` (enable previews by default, add `--no-previews` flag) and `pptx-dedup-web.ps1` (add `-NoPreviews` switch); update `tests/test_web_cli.py` to test default preview hook and `--no-previews`, then verify `uv run pytest` passes and `uv run pptx-dedup-web --help` shows `--no-previews`.
