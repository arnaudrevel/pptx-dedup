# Tasks

## 1. Local Index and Comparison Cache Module

- [x] 1.1 Implement `src/pptx_dedup/cache.py` (`IndexCache` backed by SQLite with `deck_cache` and `pair_cache` tables, `SCHEMA_VERSION`, `default_cache_path()`, `get_deck()`, `put_deck()`, `get_pair()`, `put_pair()`, and graceful error handling) and add unit tests in `tests/test_cache.py` covering deck cache hit/invalidation, pair diff cache hit/threshold-independence, error-entry exclusion, and corrupt cache recovery; verify `uv run pytest tests/test_cache.py` passes.

## 2. Comparator, CLI, and PowerShell Integration

- [x] 2.1 Integrate optional `IndexCache` lookup/storage into `compare_pairs` in `src/pptx_dedup/comparator.py`, wire `IndexCache` and `--no-cache` into `src/pptx_dedup/cli.py` (with `cache_path` parameter for testing), and add `-NoCache` forwarding to `pptx-dedup.ps1`; add end-to-end cache tests in `tests/test_cli.py` verifying cached runs skip both re-parsing and slide alignment and `--no-cache` bypasses both caches, then verify `uv run pytest` passes.
