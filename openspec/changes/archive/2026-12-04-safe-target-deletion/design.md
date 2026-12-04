# Design

## Context

`pptx-dedup` and `pptx-dedup-web` are currently read-only. The user wants to delete validated duplicates safely (Windows Recycle Bin only, target directory only) from both the CLI and the static HTML report (via exported `.ps1` cleanup script). See [proposal.md](./proposal.md) for motivation.

## Goals / Non-Goals

**Goals:**
- Send deleted files to the Windows Recycle Bin without adding external Python dependencies.
- Enforce target-only deletion in multi-directory mode in both CLI and HTML report.
- Keep session state consistent after CLI deletion by pruning all pairs referencing the deleted file.

**Non-Goals:**
- Adding a background HTTP server to `pptx-dedup-web`.
- Permanent (`unlink`) deletion or deleting files from reference directories.

## Decisions

### 1. Zero-dependency Windows Recycle Bin helper (`src/pptx_dedup/trash.py`)
- **Decision**: Implement `send_to_recycle_bin(path: Path) -> None` using `ctypes.windll.shell32.SHFileOperationW` (`FO_DELETE = 3`, `FOF_ALLOWUNDO = 0x40`, `FOF_NOCONFIRMATION = 0x10`, `FOF_SILENT = 0x4`, double-null-terminated UTF-16 path).
- **Rationale**: In-process, synchronous, zero subprocess overhead, and zero external dependencies (`send2trash` not needed). Injectable `trash_fn` parameter on `cli.main()` allows unit tests to verify deletion without touching the real Recycle Bin.

### 2. Target-only eligibility rule
- `ScanPlan` already separates `target_files` and `reference_files`.
- In multi-directory mode (`bool(plan.reference_files)`), `target_deletable = True` and `ref_deletable = False`.
- In single-directory mode (`not plan.reference_files`), both `target` and `reference` belong to the single target directory, so both are eligible (`target_deletable = True`, `ref_deletable = True`).

### 3. CLI interactive deletion UX
- Prompt accepts `<num>` (inspect side-by-side), `d <num>` (send eligible file to Recycle Bin after `o/N` confirmation), or `q` (quit).
- In single-directory mode, `d <num>` asks `[1] Cible` / `[2] Référence` / `[a] Annuler` before confirming; in multi-directory mode, it directly targets the Cible file (`dirA`) with `[o/N]` confirmation.
- After deletion, remove all pairs in `results` where `res.target.path == deleted_path` or `res.reference.path == deleted_path` and reprint the updated summary table (or exit message if 0 pairs remain).

### 4. HTML report selection & `cleanup-pptx.ps1` export
- Embed `isMultiDir: bool(plan.reference_files)` in `build_report_payload(...)`.
- In the HTML UI, show a `"Marquer Cible pour suppression"` toggle button/checkbox on each pair (and `"Marquer Réf."` only when `!data.isMultiDir`), tracking a `Set` of selected file paths.
- Highlight pairs whose file is marked for deletion and show a header button `"Télécharger cleanup-pptx.ps1 (N)"` that generates a `Blob` download of a PowerShell script using `[Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($path, 'OnlyErrorDialogs', 'SendToRecycleBin')` with UTF-8 BOM so Windows PowerShell 5.1 reads accented paths cleanly.

## Risks / Trade-offs

- **Windows-only `SHFileOperationW`** → Raise a clear `RuntimeError` if called on non-Windows OS; tests inject a mock `trash_fn`.
- **Single-quoted paths in generated `.ps1`** → Escape `'` as `''` in JS when building `cleanup-pptx.ps1`.
