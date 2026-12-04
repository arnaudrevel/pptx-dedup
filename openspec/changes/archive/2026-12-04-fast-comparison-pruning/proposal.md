# Proposal

## Why

Scanning large cloud-mounted `.pptx` collections (such as Google Drive) suffered from multiple bottlenecks: `rglob("*")` traversing non-`.pptx` files and virtual environments, double reads per `.pptx` during sequential indexing, $O(N \times M)$ character-level `SequenceMatcher` comparisons on unrelated decks sharing template slides, and per-deck PowerPoint COM subprocess launches without live progress. Additionally, decks whose slide text and media matched 100% but whose internal XML differed were misclassified as `near_duplicate` with `+0 / -0 / ~0`.

## What Changes

- **Fast directory scanning (`src/pptx_dedup/scanner.py`)**: Replace `rglob("*")` with `os.walk` pruning technical directories (`.git`, `.venv`, `venv`, `node_modules`, `__pycache__`, `.pytest_cache`).
- **Single-read parallel indexing (`src/pptx_dedup/parser.py`, `src/pptx_dedup/cli.py`, `src/pptx_dedup/cache.py`)**: Read each `.pptx` once into `BytesIO` for both SHA-256 and ZIP parsing, parallelize cache-miss indexing via `ThreadPoolExecutor`, display live filename progress, and commit `deck_cache` entries immediately.
- **Fast comparison pruning & exact-content reclassification (`src/pptx_dedup/comparator.py`)**: Add `_DeckSummary` pre-filtering (including template-slide ratio checks), word-level `SequenceMatcher` for longer slides (> 120 chars), `real_quick_ratio` / `quick_ratio` upper-bound pruning, per-slide word-overlap filtering, and reclassify all-`equal` slide alignments as `exact_content`.
- **Batch PowerPoint COM preview export (`src/pptx_dedup/previewer.py`)**: Export all missing slide previews in a single PowerShell/PowerPoint COM session using `subprocess.Popen` to stream live per-deck progress.

## Capabilities

### New Capabilities

<!-- None -->

### Modified Capabilities

- `pptx-comparison`: Add fast pre-filtering, word-level similarity for long slides, upper-bound pruning, and `exact_content` reclassification when all aligned slides are identical.

## Impact

- Updates to `src/pptx_dedup/scanner.py`, `src/pptx_dedup/parser.py`, `src/pptx_dedup/cache.py`, `src/pptx_dedup/cli.py`, `src/pptx_dedup/comparator.py`, `src/pptx_dedup/previewer.py`, `tests/test_comparator.py`, and `tests/test_previewer.py`.
