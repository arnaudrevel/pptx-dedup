# Tasks

## 1. Shared Scan Pipeline & HTML Report Generator

- [x] 1.1 Extract a reusable `run_scan(...)` pipeline helper in `src/pptx_dedup/cli.py` (or a shared module) so `pptx-dedup` and `pptx-dedup-web` share identical scanning, caching, and comparison behavior; verify existing `uv run pytest` tests still pass.
- [x] 1.2 Implement `src/pptx_dedup/html_report.py` (`build_report_payload`, `render_html_report`) generating a self-contained HTML+CSS+JS report with master-detail pair list, type/search filters, toggle for identical slides, `file:///` links + copy-path buttons, and side-by-side slide/inline-token diffs; add unit tests in `tests/test_html_report.py` covering payload serialization, XSS-safe `</script>` escaping, and empty/non-empty reports, and verify `uv run pytest tests/test_html_report.py` passes.

## 2. Web CLI Entry Point & PowerShell Wrapper

- [x] 2.1 Implement `src/pptx_dedup/web_cli.py` (`pptx-dedup-web` with `directories`, `--threshold`, `--include-internal`, `--no-cache`, `--output`, `--no-open`), register `pptx-dedup-web` in `pyproject.toml`, and create `pptx-dedup-web.ps1` (with `-Output`, `-NoOpen`, `-NoCache`, `-Help`, and trailing-backslash handling); add tests in `tests/test_web_cli.py` and verify `uv run pytest` passes and `uv run pptx-dedup-web --help` works cleanly.
