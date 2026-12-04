# Design

## Context

This is a greenfield Python 3.13 CLI project (`uv`-compatible) implementing a read-only `.pptx` duplicate and near-duplicate detector with a `rich` terminal interface. See [proposal.md](./proposal.md) for motivation and capability scope.

## Goals / Non-Goals

**Goals:**
- Index each `.pptx` file once so directory scans scale cleanly.
- Detect exact content clones regardless of ZIP recompression or volatile metadata (`docProps/*`, archive timestamps).
- Align slides accurately across inserted/deleted slides and display readable side-by-side text and slide-presence diffs in `rich`.
- Keep runtime dependencies minimal and Windows-friendly.

**Non-Goals:**
- Deleting, moving, or modifying any `.pptx` files (strictly read-only).
- Pixel/visual slide rendering (e.g., via LibreOffice or PowerPoint COM).
- Supporting legacy binary `.ppt` or non-OOXML formats.

## Decisions

### 1. Direct `zipfile` + `xml.etree.ElementTree` parsing over `python-pptx`
- **Decision**: Parse `.pptx` archives directly using Python's standard-library `zipfile` and `xml.etree.ElementTree`.
- **Rationale**: `python-pptx` pulls in `lxml` and `Pillow` and constructs full object trees, whereas we need raw archive entry hashes for structural equivalence plus fast extraction of paragraph text (`<a:p>` / `<a:t>`) and slide-to-media relationships (`ppt/slides/_rels/slide*.xml.rels`). Stdlib parsing has zero native build overhead on Windows and keeps `rich` as the sole runtime dependency.
- **Alternative considered**: `python-pptx` — simpler high-level API for shapes/tables, but slower for bulk indexing and does not expose raw ZIP entry bytes for normalized archive hashing.

### 2. Three-tier indexing and comparison pipeline
Each `.pptx` file is indexed once into a `DeckIndex`:
1. **Raw SHA-256**: Fast-path hash of the `.pptx` file bytes.
2. **Normalized Content Hash**: SHA-256 over sorted `(zip_entry_path, entry_bytes)` for `ppt/slides/*.xml`, `ppt/slides/_rels/*.rels`, `ppt/media/*`, and `ppt/notesSlides/*.xml`, deliberately excluding `docProps/*` and ZIP header timestamps/compression metadata. Files sharing this hash are reported as **Exact Clones (100%)**.
3. **Per-Slide Semantic Signatures**: Ordered list of `SlideSignature` objects containing slide number, extracted text lines (paragraphs from `<a:p>`), normalized full text, media content hashes referenced by that slide, and a per-slide `slide_hash`.

### 3. Two-pass slide alignment for near-duplicate diffs
- **Decision**: First align `SlideSignature` sequences using `difflib.SequenceMatcher` on `slide_hash` to anchor all unchanged slides despite insertions/deletions. Then, within any `replace` hunk (where both sides have unmatched slides), greedily pair slides with text/media similarity `>= 0.35` as `modified` pairs and emit remaining unmatched slides as `added` (`+`) or `removed` (`-`).
- **Rationale**: Handles both mid-deck slide insertions (no cascading false positives) and heavily edited slides that no longer share an exact `slide_hash`.
- **Deck Similarity Score**: Computed as the average similarity across the aligned slide slots (`1.0` for identical slides, text+media similarity for modified pairs, `0.0` for added/removed slides).

### 4. Performance pruning for large directory sets
- Exact clones (Tier 1 & Tier 2) are grouped in $O(N)$ hash buckets first.
- Pairwise semantic comparison (Tier 3) skips pairs whose slide counts `min(len_a, len_b) / max(len_a, len_b) < threshold` (since even if every overlapping slide were 100% identical, the deck score could not reach `threshold`).

### 5. Project layout and CLI interface
- **Layout**: `pyproject.toml` + `src/pptx_dedup/` (`models.py`, `parser.py`, `scanner.py`, `comparator.py`, `ui.py`, `cli.py`) + `tests/`.
- **CLI**: `pptx-dedup <dirs...> [--threshold 0.85] [--include-internal] [--diff-all]` via `argparse` with `rich` console output.

## Risks / Trade-offs

- **Image-only slides with no text** → Include referenced `ppt/media/*` SHA-256 hashes in each `SlideSignature` so slides with identical images still match and score accurately even when text is empty.
- **Large media-heavy decks** → Stream/hash media entries once per archive during indexing and cache by archive member path so shared media across slides is only hashed once.
- **Narrow terminal widths for side-by-side diffs** → Use `rich.table.Table(expand=True)` with `ratio=1` on both text columns and line-wrapped word/line diff highlighting so output adapts cleanly to terminal width.
