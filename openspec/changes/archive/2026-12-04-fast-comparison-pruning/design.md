# Design

## Context

Profiling on a 56-file Google Drive folder (`807` directories, `1,540` pairs) exposed four bottlenecks: `rglob("*")` traversal, sequential double-read `.pptx` indexing, $O(N \times M)$ character-level `SequenceMatcher` comparisons on unrelated domain decks, and per-deck PowerPoint COM launches. See [proposal.md](./proposal.md).

## Decisions

### 1. Directory discovery (`scanner.py`)
- Use `os.walk` with `dirnames[:] = [d for d in dirnames if d not in _SKIP_DIRS]` to prune `.git`, `.venv`, `venv`, `node_modules`, `__pycache__`, and `.pytest_cache` without per-file `stat()` calls on non-`.pptx` files.

### 2. Single-read parallel indexing (`parser.py`, `cli.py`, `cache.py`)
- `index_pptx` reads `path.read_bytes()` once, hashes it in memory, and parses `zipfile.ZipFile(io.BytesIO(raw_bytes), "r")`.
- `run_scan` indexes cache misses concurrently via `ThreadPoolExecutor(max_workers=min(6, len(to_index)))` while reading/writing SQLite (`IndexCache`) on the main thread and committing each `put_deck` immediately.

### 3. Comparison pruning, word-level similarity & reclassification (`comparator.py`)
- Precompute `_DeckSummary(slide_hashes, media_hashes, words)` once per valid deck. Reject pairs in `_is_obviously_unrelated` when shared slide/media ratios are below `threshold * 0.35` and word overlap is below `threshold * 0.35`.
- In `slide_similarity`, use character-level `SequenceMatcher` for short slides (`<= 120` chars) and word-level `SequenceMatcher` for longer slides, guarded by `len_bound` and `quick_ratio()`.
- In `_align_replace_hunk`, skip slide pairs with `< 15%` word overlap (when >= 5 words each and no shared media).
- In `compare_decks`, if `slide_diffs` is non-empty and every item has `kind == "equal"`, return `match_kind="exact_content"`, `similarity=1.0`.

### 4. Batch PowerPoint COM previews with `Popen` (`previewer.py`)
- Pass a JSON manifest of all missing-preview decks to a single `powershell.exe` + `PowerPoint.Application` session (`DisplayAlerts = 1`), using `$pres.Export` when all slides of a multi-slide deck are requested, and stream `OK|`/`ERR|` lines via `subprocess.Popen` to update the `rich` progress bar live.

## Risks / Trade-offs

- **Reading full `.pptx` into memory (`read_bytes`)** → Typical decks are 1–50 MB; 6 concurrent workers stay well within desktop RAM while avoiding DriveFS seek overhead.
