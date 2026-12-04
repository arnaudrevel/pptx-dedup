# Tasks

## 1. Scanning, Indexing, and Comparison Speedups

- [x] 1.1 Replace `rglob("*")` with `os.walk` directory pruning in `src/pptx_dedup/scanner.py`, switch `index_pptx` in `src/pptx_dedup/parser.py` to single-read `BytesIO`, parallelize cache-miss indexing in `src/pptx_dedup/cli.py`, and commit `put_deck` immediately in `src/pptx_dedup/cache.py`.
- [x] 1.2 Add `_DeckSummary` pre-filtering, word-level similarity for long slides, `real_quick_ratio`/`quick_ratio` upper-bound pruning, per-slide word-overlap filtering, and `exact_content` reclassification for all-`equal` alignments in `src/pptx_dedup/comparator.py`, plus tests in `tests/test_comparator.py`.

## 2. Batch PowerPoint COM Previews

- [x] 2.1 Implement single-session batch PowerPoint COM export with `subprocess.Popen` live progress in `src/pptx_dedup/previewer.py` and add batch test in `tests/test_previewer.py`; verify `uv run pytest` passes (43/43).
