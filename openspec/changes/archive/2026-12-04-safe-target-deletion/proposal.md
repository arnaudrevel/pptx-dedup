# Proposal

## Why

Once the user has verified that a `.pptx` file is a true duplicate or unwanted near-duplicate, they need a safe way to clean it up directly from both the terminal CLI (`pptx-dedup`) and the HTML report (`pptx-dedup-web`) without risking accidental permanent deletion or touching reference directories.

## What Changes

- Add a Windows Recycle Bin deletion helper (`src/pptx_dedup/trash.py`) with target-only protection (reference files in multi-directory mode cannot be deleted).
- Extend `pptx-dedup` (`src/pptx_dedup/cli.py`) interactive mode with a `d <num>` command (and confirmation prompt) to send a validated duplicate's target file to the Windows Recycle Bin and prune any remaining pairs referencing that deleted file.
- Extend `src/pptx_dedup/html_report.py` (and `web_cli.py`) so users can mark eligible target files for deletion directly in the browser UI and download a ready-to-run PowerShell cleanup script (`cleanup-pptx.ps1`) that moves only those selected files to the Windows Recycle Bin.

## Capabilities

### New Capabilities

- `safe-deletion`: Reversible Windows Recycle Bin deletion with target-only safeguards across both the interactive CLI and static HTML report cleanup-script export.

### Modified Capabilities

<!-- None -->

## Impact

- New module `src/pptx_dedup/trash.py` and tests `tests/test_trash.py`.
- Updates to `src/pptx_dedup/cli.py`, `src/pptx_dedup/html_report.py`, `src/pptx_dedup/web_cli.py`, `tests/test_cli.py`, `tests/test_html_report.py`, and `tests/test_web_cli.py`.
