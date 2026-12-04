# Tasks

## 1. Windows Recycle Bin Helper

- [x] 1.1 Implement `src/pptx_dedup/trash.py` (`send_to_recycle_bin(path: Path)`) using `ctypes.windll.shell32.SHFileOperationW` and add unit tests in `tests/test_trash.py` (testing missing-file error and mocked `SHFileOperationW` flags/return codes); verify `uv run pytest tests/test_trash.py` passes.

## 2. Interactive CLI Deletion

- [x] 2.1 Update `src/pptx_dedup/cli.py` to support `d <num>` in the interactive loop with target-only protection in multi-directory mode, explicit confirmation, `trash_fn` injection for testing, and automatic pruning of pairs referencing the deleted file; add tests in `tests/test_cli.py` and verify `uv run pytest tests/test_cli.py` passes.

## 3. HTML Report Selection & Cleanup Script Export

- [x] 3.1 Update `src/pptx_dedup/html_report.py` and `src/pptx_dedup/web_cli.py` with `is_multi_dir` metadata, per-file deletion checkboxes/toggles (target-only when `is_multi_dir`), and client-side `cleanup-pptx.ps1` (`SendToRecycleBin`) download generation; add tests in `tests/test_html_report.py` and `tests/test_web_cli.py` and verify `uv run pytest` passes.
