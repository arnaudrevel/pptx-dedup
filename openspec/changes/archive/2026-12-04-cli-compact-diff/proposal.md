# Proposal

## Why

The web report's text mode is much easier to read on large presentations because it hides identical slides by default and surfaces only added, removed, and modified slides while letting the user toggle identical slides on demand. Adapting this behavior to the `rich` terminal UI makes `pptx-dedup` just as fast to scan visually in the terminal.

## What Changes

- Hide identical (`equal`) slides by default in `render_side_by_side_diff()` (`src/pptx_dedup/ui.py`), showing a compact summary note indicating how many identical slides were hidden.
- Add a `--show-equal` flag to `pptx-dedup` (`src/pptx_dedup/cli.py`) and `-ShowEqual` to `pptx-dedup.ps1` to display all slides including identical ones.
- Add an interactive `e` command in the CLI inspection loop to toggle showing identical slides on/off during the session.

## Capabilities

### New Capabilities

<!-- None -->

### Modified Capabilities

- `rich-diff-ui`: Hide identical slides by default in the side-by-side terminal diff view and support toggling them via `--show-equal` or interactive `e`.

## Impact

- Updates to `src/pptx_dedup/ui.py`, `src/pptx_dedup/cli.py`, `pptx-dedup.ps1`, `tests/test_ui.py`, and `tests/test_cli.py`.
