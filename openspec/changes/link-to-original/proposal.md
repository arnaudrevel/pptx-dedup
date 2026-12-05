# Proposal

## Why

Deleting a duplicate `.pptx` removes it completely from its folder, which breaks folder-based organization when the user wants a presentation to remain accessible from multiple contexts (e.g. a course folder referencing a canonical deck elsewhere). Offering to replace a duplicate with a Windows shortcut (`.lnk`) pointing to the original preserves folder navigation while still reclaiming storage and keeping the operation 100% reversible via the Windows Recycle Bin.

## What Changes

- **Shortcut creation + reversible duplicate removal (`src/pptx_dedup/trash.py`, `src/pptx_dedup/cli.py`)**: Add a Windows shortcut helper that creates `<duplicate>.pptx.lnk` pointing to the original `.pptx` via `WScript.Shell` **before** moving the duplicate `.pptx` to the Windows Recycle Bin.
- **Interactive CLI `l <num>` command (`src/pptx_dedup/cli.py`)**: Add `l #` alongside `d #` in the interactive loop, respecting target-only protection in multi-directory mode and `[1/2/a]` selection in single-directory mode, with explicit confirmation and session-list pruning.
- **HTML report action selection & `cleanup-pptx.ps1` (`src/pptx_dedup/html_report.py`)**: Allow marking each eligible file either for deletion (Recycle Bin) or for replacement with a `.lnk` shortcut pointing to its paired original, and generate `cleanup-pptx.ps1` to execute both actions safely (creating `.lnk` before sending the duplicate to the Recycle Bin).

## Capabilities

### New Capabilities

<!-- None -->

### Modified Capabilities

- `safe-deletion`: Extend safe duplicate cleanup in both the interactive CLI (`l <num>`) and `cleanup-pptx.ps1` to support replacing an eligible duplicate with a `<filename>.pptx.lnk` shortcut pointing to the original before moving the duplicate to the Windows Recycle Bin.
- `web-diff-report`: Extend the HTML report's per-pair file actions so users can choose between deleting a file or replacing it with a shortcut to the original, with mutually exclusive selection and updated `cleanup-pptx.ps1` export.

## Impact

- Updates to `src/pptx_dedup/trash.py`, `src/pptx_dedup/cli.py`, `src/pptx_dedup/html_report.py`, and their corresponding tests (`tests/test_trash.py`, `tests/test_cli.py`, `tests/test_html_report.py`).
- Windows-only COM (`WScript.Shell`) shortcut creation; works on both local NTFS drives and Google Drive virtual mounts (`K:\Mon Drive\...`) without administrator privileges.
