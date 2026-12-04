# Tasks

## 1. Compact Side-by-Side Diff & Toggle

- [x] 1.1 Update `render_side_by_side_diff()` in `src/pptx_dedup/ui.py` to accept `show_equal: bool = False` (hiding `equal` slides by default and displaying the hidden-count note); add unit tests in `tests/test_ui.py` verifying `show_equal=False` vs `show_equal=True`, and verify `uv run pytest tests/test_ui.py` passes.
- [x] 1.2 Add `--show-equal` and interactive `e` toggle in `src/pptx_dedup/cli.py`, and `-ShowEqual` forwarding in `pptx-dedup.ps1`; add tests in `tests/test_cli.py` covering `--show-equal` and interactive `e`, then verify `uv run pytest` passes.
