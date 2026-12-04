# Design

## Context

`pptx-dedup` indexes every discovered `.pptx` file via `index_pptx(path)` and then runs `compare_pairs(...)` using `SequenceMatcher` slide alignment. On large or cloud-mounted folders (e.g., Google Drive), both archive reading and pairwise slide diffing dominate runtime on repeated runs. See [proposal.md](./proposal.md) for motivation.

## Goals / Non-Goals

**Goals:**
- Persist both `DeckIndex` data and pairwise `ComparisonResult` diff data locally across CLI invocations using only the Python standard library.
- Invalidate deck entries automatically when file size or `mtime_ns` changes, and key comparison entries by `(target_content_hash, ref_content_hash)` so changing `--threshold` still hits the cache.
- Keep cache failures non-fatal: fall back to direct indexing and comparison without crashing.

**Non-Goals:**
- Background cache pruning/GC daemon.

## Decisions

### 1. Single SQLite (`sqlite3`) database with two tables
Store both caches in `cache.db` under `%LOCALAPPDATA%\pptx-dedup\` on Windows (falling back to `~/.cache/pptx-dedup/` on POSIX):
- `deck_cache(path TEXT PRIMARY KEY, size INTEGER NOT NULL, mtime_ns INTEGER NOT NULL, schema_version INTEGER NOT NULL, payload TEXT NOT NULL)`
- `pair_cache(target_hash TEXT NOT NULL, ref_hash TEXT NOT NULL, schema_version INTEGER NOT NULL, similarity REAL NOT NULL, payload TEXT NOT NULL, PRIMARY KEY (target_hash, ref_hash, schema_version))`

### 2. Threshold-independent comparison caching
- Exact matches (`raw_hash` or `content_hash` equality) are already $O(1)$ and do not need `pair_cache`.
- Whenever `align_slides` runs for a pair `(target, reference)` that passes slide-count ratio pruning, `pair_cache` stores `(similarity, slide_diffs)` under `(target.content_hash, ref.content_hash)` **regardless of whether `similarity >= threshold`**.
- On subsequent runs, `compare_pairs` checks `pair_cache` before calling `align_slides`, reconstructs `SlideDiffItem` references against the current `target.slides` / `reference.slides` by slide index, and filters by `similarity >= threshold`.

### 3. CLI & PowerShell Integration
- `IndexCache` context manager in `src/pptx_dedup/cache.py` provides `get_deck`, `put_deck`, `get_pair`, and `put_pair`.
- `cli.py` accepts `--no-cache` (and optional `cache_path` keyword argument on `main()` for isolated testing).
- `pptx-dedup.ps1` adds `[switch]$NoCache` and forwards `--no-cache`.

## Risks / Trade-offs

- **Reconstructing `SlideDiffItem` from cached indices** → Store `(kind, target_slide_idx, ref_slide_idx, similarity)` in `pair_cache` and resolve `SlideSignature` objects from `target.slides` / `reference.slides` in $O(1)$, keeping the cached payload tiny and ensuring object references match the active `DeckIndex`.
- **Corrupt or locked `cache.db`** → Catch `sqlite3.Error` / `OSError` / `json.JSONDecodeError` around cache operations and fall back gracefully.
