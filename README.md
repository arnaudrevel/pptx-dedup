# pptx-dedup

A read-only Python utility to detect **exact** and **near-duplicate** PowerPoint (`.pptx`) presentations across one or more directories, featuring both a **Rich** terminal UI and a self-contained **HTML** report with PowerPoint slide previews.

## Why?

`.pptx` files are ZIP archives whose raw file hash changes whenever PowerPoint opens and saves a file (due to volatile metadata in `docProps/` or ZIP recompression), even if the slides did not change. Standard deduplicators also miss presentations that were only slightly edited.

`pptx-dedup` solves this with a three-tier pipeline:
1. **Raw SHA-256** fast-path for identical files.
2. **Normalized content hash** over slide XMLs, relationships, notes, and embedded media (ignoring `docProps/` and ZIP metadata) to catch 100% exact-content clones.
3. **Per-slide semantic similarity & sequence alignment** (`difflib.SequenceMatcher`) to score near-duplicates without index-shift false positives when slides are added or removed.

## Features

- **Single-directory or target-vs-reference mode**:
  - 1 directory: finds internal duplicates.
  - 2+ directories: compares the 1st directory (target) against the remaining directories (references), with `--include-internal` to also check within the target.
- **Rich terminal UI (`pptx-dedup`)**:
  - Progress bars, numbered summary table, clickable `file:///` terminal hyperlinks, and interactive side-by-side slide & word-level text diffs (`--diff-all` for non-interactive output).
- **Self-contained HTML report (`pptx-dedup-web`)**:
  - Master-detail browser UI with pair search/filtering, toggleable identical slides, word-level diff highlighting, and click-to-zoom **PNG slide previews** exported via PowerPoint COM on Windows (`--no-previews` to disable).
- **Local persistent cache**:
  - Caches indexed deck signatures and pairwise slide diffs in SQLite (`%LOCALAPPDATA%\pptx-dedup\cache.db`), plus rendered slide PNGs (`%LOCALAPPDATA%\pptx-dedup\previews\`). Use `--no-cache` to bypass.
- **PowerShell wrappers**:
  - `pptx-dedup.ps1` and `pptx-dedup-web.ps1` can be invoked from any working directory and safely handle Windows paths with spaces and trailing backslashes.

## Requirements

- Python 3.13+
- [`uv`](https://docs.astral.sh/uv/)
- *(Optional, Windows)* Microsoft PowerPoint installed for visual PNG slide previews in `pptx-dedup-web`

## Installation

```powershell
uv sync
```

## Usage

### Terminal UI (`pptx-dedup`)

```powershell
# Find duplicates within a single directory
uv run pptx-dedup C:\Docs\Presentations

# Compare a target directory against reference directories
uv run pptx-dedup C:\Docs\ToCheck C:\Docs\Archive C:\Docs\Templates

# Custom similarity threshold (default 0.85) and print all side-by-side diffs
uv run pptx-dedup C:\Docs\ToCheck C:\Docs\Archive -t 0.75 --diff-all

# Or via the PowerShell wrapper from any directory
.\pptx-dedup.ps1 C:\Docs\ToCheck C:\Docs\Archive -Threshold 0.80 -IncludeInternal
```

### HTML Visual Report (`pptx-dedup-web`)

```powershell
# Generate an interactive HTML report with slide previews and open it in the browser
uv run pptx-dedup-web C:\Docs\ToCheck C:\Docs\Archive

# Save to a specific file without opening, or skip PowerPoint PNG export
.\pptx-dedup-web.ps1 C:\Docs\ToCheck C:\Docs\Archive -Output .\report.html -NoOpen -NoPreviews
```

## Running Tests

```powershell
uv run pytest
```
