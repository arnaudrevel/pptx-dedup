# Design

## Context

`pptx-dedup` already supports reversible duplicate deletion via the Windows Recycle Bin (`send_to_recycle_bin` in `src/pptx_dedup/trash.py`, `d #` in `src/pptx_dedup/cli.py`, and `cleanup-pptx.ps1` in `src/pptx_dedup/html_report.py`). Many user collections live on cloud-mounted drives such as Google Drive (`K:\Mon Drive\...`), where NTFS symlinks and hardlinks are unsupported or require elevated privileges. See `proposal.md` for motivation.

## Goals / Non-Goals

**Goals:**
- Provide a reversible "replace duplicate with shortcut to original" action in both the interactive CLI (`l <num>`) and the HTML report (`cleanup-pptx.ps1`).
- Ensure full compatibility with local NTFS drives and Google Drive virtual mounts (`K:\Mon Drive\...`) without administrator privileges.
- Guarantee no data loss if shortcut creation fails.

**Non-Goals:**
- Cross-platform (macOS/Linux) symlink or `.desktop` creation — this tool targets Windows PowerPoint workflows (`os.name == "nt"`).
- Automatically resolving `.lnk` targets during future `.pptx` scans (`.lnk` files are already ignored by `discover_pptx_files` since they do not end in `.pptx`).

## Decisions

### 1. Windows `.lnk` shortcuts via `WScript.Shell` instead of NTFS symlinks or hardlinks
- **Decision**: Use Windows `.lnk` shortcuts (`WScript.Shell` COM `CreateShortcut`).
- **Alternatives considered**:
  - *NTFS symbolic links (`mklink` / `os.symlink`)*: Unsupported on Google Drive virtual mounts (`K:\Mon Drive`) and requires Administrator privileges or Windows Developer Mode.
  - *NTFS hardlinks (`mklink /H`)*: Fails across different drives (`C:` vs `K:`) and unsupported on Google Drive.
- **Rationale**: `.lnk` works on every Windows filesystem including Google Drive, needs no elevation, opens transparently in PowerPoint when double-clicked, and is ignored by future `.pptx` scans.

### 2. Shortcut filename `<original_name>.pptx.lnk`
- **Decision**: Append `.lnk` to the full duplicate filename (e.g., `Presentation.pptx` -> `Presentation.pptx.lnk`).
- **Alternatives considered**: `Presentation.lnk` (replacing `.pptx` with `.lnk`).
- **Rationale**: Preserves the `.pptx` extension visibly and avoids filename collisions if another file with the same stem (e.g., `Presentation.pdf` or `Presentation.docx`) exists in the same folder.

### 3. Shortcut-first execution order
- **Decision**: Always create and verify `<duplicate>.pptx.lnk` **before** moving `<duplicate>.pptx` to the Windows Recycle Bin.
- **Rationale**: If `WScript.Shell` or filesystem permissions fail, the duplicate `.pptx` remains intact and no data is lost.

### 4. CLI implementation (`trash.py` + `cli.py`)
- Add `create_windows_shortcut(shortcut_path: Path, target_path: Path) -> None` and `replace_with_shortcut(duplicate_path: Path, original_path: Path, *, trash_fn=send_to_recycle_bin) -> Path` in `src/pptx_dedup/trash.py`.
- In Python, create the `.lnk` via `powershell -NoProfile -NonInteractive -Command` calling `(New-Object -ComObject WScript.Shell).CreateShortcut(...)` (no extra third-party dependency like `pywin32` needed), verify `shortcut_path.is_file()`, then call `trash_fn(duplicate_path)`.
- In `cli.py`, extend `_interactive_loop` to accept `l <num>` alongside `d <num>`, reusing `_choose_deletion_target` (or a generalized `_choose_pair_sides`) to return `(duplicate_path, original_path)` and accepting an injectable `link_fn` for unit testing.

### 5. HTML report state & `cleanup-pptx.ps1` (`html_report.py`)
- Replace `markedPaths = new Set()` with `markedActions = new Map()` mapping `duplicatePath -> { action: "delete" | "link", target: originalPath | null }`.
- Render two mutually exclusive action controls (`Supprimer` / `Lien (.lnk)`) on each eligible file card. In single-directory mode, when file A is marked (`delete` or `link` -> B), disable/prevent marking B in the same pair so both files cannot be deleted/linked simultaneously.
- Generate `cleanup-pptx.ps1` with two arrays (`$deleteFiles` and `$linkEntries` of `@{ Dup = '...'; Orig = '...' }`), executing link-first (`WScript.Shell` + `SendToRecycleBin`) and then deletions (`SendToRecycleBin`).

## Risks / Trade-offs

- **[Risk] Creating a shortcut in CLI spawns a short PowerShell subprocess per `l #` command (~0.3s)** -> Acceptable because `l #` is an interactive per-pair action; avoids adding `pywin32` as a runtime dependency.
- **[Risk] In single-directory mode, a file appearing in multiple pairs could be marked as `link -> B` in pair 1 and `original` in pair 2** -> In the HTML report, prevent marking a file as `delete`/`link` if it is already referenced as the `orig` target of another marked `link` entry (or clear conflicting state cleanly).
