# Tasks

## 1. Project Setup

- [x] 1.1 Create `pyproject.toml` (Python >=3.13, `rich>=13.0` dependency, `pytest` dev dependency, `pptx-dedup` console script entry point) and `src/pptx_dedup/__init__.py`, then verify `uv sync` installs the package and `uv run pytest --version` succeeds.

## 2. PPTX Parsing and Normalization

- [x] 2.1 Define data models (`SlideSignature`, `DeckIndex`, `SlideDiffItem`, `ComparisonResult`) in `src/pptx_dedup/models.py` and verify module import succeeds cleanly.
- [x] 2.2 Implement `src/pptx_dedup/parser.py` to compute raw SHA-256, normalized archive content hash (excluding `docProps/*` and ZIP timestamps/compression), and ordered `SlideSignature` list (paragraph text from `<a:p>`/`<a:t>` and referenced `ppt/media/*` hashes), handling corrupt/unreadable archives with non-fatal warnings; add unit tests in `tests/test_parser.py` covering metadata-only edits, media extraction, and corrupt `.pptx` handling, and verify `uv run pytest tests/test_parser.py` passes.

## 3. Directory Scanning and Comparison Engine

- [x] 3.1 Implement `src/pptx_dedup/scanner.py` for recursive `.pptx` discovery (ignoring `~$*.pptx` and non-`.pptx` files), path validation, and pair generation for single-directory, target-vs-reference, and `--include-internal` modes; add unit tests in `tests/test_scanner.py` and verify `uv run pytest tests/test_scanner.py` passes.
- [x] 3.2 Implement `src/pptx_dedup/comparator.py` with exact-clone bucketing, slide-count ratio pruning, two-pass `SequenceMatcher` slide alignment (exact `slide_hash` anchors + greedy pairing for modified slides), deck similarity scoring, and word/line text diffing; add unit tests in `tests/test_comparator.py` covering exact clones, inserted/removed slides, modified slide text, and threshold filtering, and verify `uv run pytest tests/test_comparator.py` passes.

## 4. Rich Terminal UI and CLI

- [x] 4.1 Implement `src/pptx_dedup/ui.py` using `rich` to render scan progress, the numbered summary table (match type, similarity %, slide delta counts, file paths), and the two-column side-by-side slide and text divergence view (highlighting added/removed slides and red/green text diffs), plus tests in `tests/test_ui.py` using `rich.console.Console(record=True)` and verify `uv run pytest tests/test_ui.py` passes.
- [x] 4.2 Implement `src/pptx_dedup/cli.py` (`argparse` with `directories`, `--threshold`, `--include-internal`, `--diff-all`, interactive inspection loop, and exit codes) and add end-to-end CLI tests in `tests/test_cli.py`; verify `uv run pytest` passes and `uv run pptx-dedup --help` displays usage cleanly.
