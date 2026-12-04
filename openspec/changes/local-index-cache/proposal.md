# Proposal

## Why

Scanning large `.pptx` collections—especially over cloud-mounted drives such as Google Drive—requires reading and parsing every archive and running slide-by-slide sequence alignment (`SequenceMatcher`) across candidate pairs on every invocation. Adding a persistent local cache for both deck indexing and pairwise comparison/diff results eliminates redundant I/O and CPU work on repeated runs.

## What Changes

- Add a local SQLite-backed cache (`src/pptx_dedup/cache.py`) storing:
  1. **Deck index cache**: serialized `DeckIndex` entries keyed by resolved file path, file size, and modification timestamp (`mtime_ns`).
  2. **Comparison/diff cache**: serialized pairwise comparison outcomes (`match_kind`, `similarity`, `slide_diffs`) keyed by `(target_content_hash, ref_content_hash)`, independent of `--threshold`.
- Integrate both cache layers into the CLI indexing and comparison pipeline (enabled by default), while never caching failed/corrupt reads so transient I/O errors are retried.
- Add a `--no-cache` flag to `pptx-dedup` (and `-NoCache` to `pptx-dedup.ps1`) to bypass cached entries when a full re-index and re-comparison is desired.

## Capabilities

### New Capabilities

- `index-caching`: Persistent local caching of parsed `.pptx` deck signatures and pairwise slide-diff comparisons with automatic invalidation and explicit cache bypass.

### Modified Capabilities

<!-- None -->

## Impact

- New module `src/pptx_dedup/cache.py` and tests `tests/test_cache.py`.
- Updates to `src/pptx_dedup/comparator.py`, `src/pptx_dedup/cli.py`, `tests/test_cli.py`, and `pptx-dedup.ps1`.
- Uses Python standard library (`sqlite3`, `json`); no new external dependencies.
