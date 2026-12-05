# pptx-dedup

A Python utility to detect **exact** and **near-duplicate** PowerPoint (`.pptx`) presentations across one or more directories, featuring both a **Rich** terminal UI and a self-contained **HTML** report with PowerPoint slide previews and safe Recycle Bin cleanup.

## Why?

`.pptx` files are ZIP archives whose raw file hash changes whenever PowerPoint opens and saves a file (due to volatile metadata in `docProps/` or ZIP recompression), even if the slides did not change. Standard deduplicators also miss presentations that were only slightly edited.

`pptx-dedup` solves this with a three-tier pipeline:
1. **Raw SHA-256** fast-path for identical files.
2. **Normalized content hash** over slide XMLs, relationships, notes, and embedded media (ignoring `docProps/` and ZIP metadata) to catch 100% exact-content clones.
3. **Per-slide semantic similarity & sequence alignment** (`difflib.SequenceMatcher` with Unicode NFKC & zero-width normalization) to score near-duplicates without index-shift false positives when slides are added or removed.

## Features

- **Single-directory or target-vs-reference mode**:
  - 1 directory: finds internal duplicates.
  - 2+ directories: compares the 1st directory (target) against the remaining directories (references), with `--include-internal` to also check within the target.
- **Rich terminal UI (`pptx-dedup`)**:
  - Progress bars, numbered summary table, clickable `file:///` terminal hyperlinks, and interactive side-by-side slide & word-level text diffs.
  - Hides identical slides by default for fast reading; toggle with `--show-equal` (`-ShowEqual`) or press `e` in interactive mode.
  - Explicitly labels slides whose text is identical but embedded media/images differ.
  - Supports `--diff-all` for non-interactive full diff output.
- **Interactive HTML report (`pptx-dedup-web`)**:
  - Master-detail browser UI with paginated pair list, debounced search/filtering, toggles for identical slides and PNG previews, expandable warning details, word-level diff highlighting, and click-to-zoom **PNG slide previews** exported via PowerPoint COM on Windows (`--no-previews` to disable).
  - References cached PNG previews directly via `file:///` URIs from `%LOCALAPPDATA%\pptx-dedup\previews\` (no Base64 bloat and no local server required).
- **Safe Recycle Bin cleanup & shortcut linking (CLI & Web)**:
  - Moves validated duplicates to the **Windows Recycle Bin** (never permanent deletion), or replaces them with a Windows shortcut (`<filename>.pptx.lnk`) pointing to the kept original before recycling the duplicate.
  - **Target-only safeguard**: in multi-directory mode, reference directories are protected and only target files can be deleted or linked.
  - In the CLI interactive loop: enter `d <num>` (delete) or `l <num>` (replace with `.lnk` shortcut) with confirmation; remaining pairs referencing the processed file are pruned automatically.
  - In the HTML report: mark target files for deletion or `.lnk` replacement and download a ready-to-run `cleanup-pptx.ps1` script.
- **Local persistent cache**:
  - Caches indexed deck signatures and pairwise slide diffs in SQLite (`%LOCALAPPDATA%\pptx-dedup\cache.db`), plus rendered slide PNGs (`%LOCALAPPDATA%\pptx-dedup\previews\`). Use `--no-cache` to bypass.
- **PowerShell wrappers**:
  - `pptx-dedup.ps1` and `pptx-dedup-web.ps1` can be invoked from any working directory and safely handle Windows paths with spaces and trailing backslashes.

## Requirements

- Python 3.13+
- [`uv`](https://docs.astral.sh/uv/)
- *(Optional, Windows)* Microsoft PowerPoint installed for visual PNG slide previews in `pptx-dedup-web`

## Installation

### Development / Local Run

```powershell
uv sync
```

### Install Globally as a Desktop/CLI Tool

Install `pptx-dedup` and `pptx-dedup-web` into your user `PATH` (`%USERPROFILE%\.local\bin`) so they can be launched from any folder:

```powershell
# Editable install (picks up local code changes automatically)
uv tool install --editable C:\path\to\pptx-dedup

# Or standalone copy
uv tool install C:\path\to\pptx-dedup
```

Once installed, run from any directory:

```powershell
pptx-dedup-web "C:\Docs\Presentations"
pptx-dedup "C:\Docs\Presentations"
```

### Windows Explorer Integration ("Send To" & Drag-and-Drop)

After installing with `uv tool install`, you can launch scans without opening a terminal:

- **Right-click → Send To**:
  1. Press `Win + R`, run `shell:sendto`, and press Enter.
  2. Create a shortcut pointing to `%USERPROFILE%\.local\bin\pptx-dedup-web.exe`.
  3. Right-click any folder in Explorer → **Send to → `pptx-dedup-web`** to scan it and open the HTML report.
- **Desktop drag-and-drop**: place the same shortcut on your Desktop and drop one or more folders onto it.

## Usage

### Terminal UI (`pptx-dedup`)

```powershell
# Find duplicates within a single directory
uv run pptx-dedup C:\Docs\Presentations

# Compare a target directory against reference directories
uv run pptx-dedup C:\Docs\ToCheck C:\Docs\Archive C:\Docs\Templates

# Custom similarity threshold (default 0.85), show identical slides, and print all diffs
uv run pptx-dedup C:\Docs\ToCheck C:\Docs\Archive -t 0.75 --show-equal --diff-all

# Or via the PowerShell wrapper from any directory
.\pptx-dedup.ps1 C:\Docs\ToCheck C:\Docs\Archive -Threshold 0.80 -IncludeInternal -ShowEqual
```

Interactive commands at the CLI prompt:
- `<num>`: inspect pair `#` side by side
- `d <num>`: send the eligible target file of pair `#` to the Windows Recycle Bin (with confirmation)
- `l <num>`: replace the eligible target file of pair `#` with a `.lnk` shortcut to the kept original and send the duplicate to the Recycle Bin
- `e`: toggle showing identical slides
- `q`: quit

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
