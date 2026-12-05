# Tasks

## 1. Windows Shortcut Helper & Safety Order

- [x] 1.1 Implement `create_windows_shortcut(shortcut_path: Path, target_path: Path) -> None` and `replace_with_shortcut(duplicate_path: Path, original_path: Path, *, trash_fn=send_to_recycle_bin) -> Path` in `src/pptx_dedup/trash.py` creating `<duplicate>.pptx.lnk` before calling `trash_fn`, and verify with unit tests in `tests/test_trash.py` covering success order and failure preservation (duplicate untouched if shortcut creation fails).

## 2. Interactive CLI `l <num>` Command

- [x] 2.1 Extend `_interactive_loop` in `src/pptx_dedup/cli.py` to support `l <num>` (multi-directory target-to-reference and single-directory `[1/2/a]` selection, confirmation prompt, session-list pruning, and injectable `link_fn`), and verify with unit tests in `tests/test_cli.py`.

## 3. HTML Report Selection UI & `cleanup-pptx.ps1` Export

- [x] 3.1 Update `src/pptx_dedup/html_report.py` to provide mutually exclusive per-file `Supprimer` / `Lien (.lnk)` controls, single-directory pair protection (preventing marking both sides or an active link target), and updated `cleanup-pptx.ps1` generation that creates `<duplicate>.pptx.lnk` via `WScript.Shell` before `SendToRecycleBin`, and verify with unit tests in `tests/test_html_report.py`.

## 4. End-to-End Verification

- [x] 4.1 Run `.venv\Scripts\python.exe -m pytest -q` and confirm all tests pass without regressions.
