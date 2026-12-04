# Proposal

## Why

PowerPoint (`.pptx`) files are ZIP archives whose raw file hash changes whenever they are opened, saved, or slightly edited (due to volatile metadata like `docProps/core.xml` timestamps or ZIP recompression). As a result, standard file deduplicators miss exact-content clones and near-duplicates ("modifiés à la marge") spread across folders. We need a dedicated, read-only Python CLI utility with a `rich` terminal interface to detect both exact content clones and near-duplicates across one or more directories and inspect their differences side by side.

## What Changes

- Create a new Python CLI package (`pptx_dedup`) managed with `pyproject.toml` (`uv`/standard Python 3.13+).
- Implement multi-level `.pptx` inspection and comparison:
  - Raw file SHA-256 fast-path, normalized archive content hashing (excluding volatile metadata/timestamps), and per-slide semantic fingerprinting (normalized text + embedded media hashes).
  - Sequence-aligned slide matching (`difflib.SequenceMatcher`) to detect added, removed, and modified slides without index-shift false positives, plus word/line-level text diffs.
- Implement asymmetric directory scanning:
  - 1 directory argument: detect duplicates within that directory.
  - 2+ directory arguments: treat the first directory as the target and remaining directories as references (with an optional `--include-internal` flag to also report duplicates within the target).
- Build a `rich`-based terminal interface featuring scan progress, a summary table of exact clones and near-duplicates (above a configurable similarity threshold), and an interactive side-by-side diff viewer (plus `--diff-all` for non-interactive full output).

## Capabilities

### New Capabilities

- `pptx-comparison`: Multi-level `.pptx` content normalization, structural exact-clone detection, per-slide semantic similarity scoring, and sequence-aligned slide/text diffing.
- `directory-scanning`: Recursive `.pptx` discovery and comparison pairing across single-directory (internal) and multi-directory (target vs. references) modes.
- `rich-diff-ui`: `rich` terminal UI for scan progress, clone/near-duplicate summary tables, and side-by-side slide and text divergence inspection.

### Modified Capabilities

<!-- None: greenfield project -->

## Impact

- New Python project files (`pyproject.toml`, `src/pptx_dedup/`, `tests/`).
- Dependencies: `rich` (terminal UI), `python-pptx` or standard-library `zipfile` + `xml.etree.ElementTree` (to be decided in `design.md`), `pytest` for testing.
- Read-only operation on user files; no files are modified, moved, or deleted.
