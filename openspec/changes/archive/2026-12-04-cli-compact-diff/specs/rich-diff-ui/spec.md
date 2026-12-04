# Spec Delta

## MODIFIED Requirements

### Requirement: Side-by-side slide and text divergence view
For any near-duplicate pair, the system SHALL render a two-column `rich` side-by-side view comparing the target presentation on the left and the reference presentation on the right, showing added (`+`), removed (`-`), and modified (`~`) slides with line/word-level text modifications, while hiding identical (`equal`) slides by default unless `--show-equal` or interactive toggle is enabled.

#### Scenario: Slide added or removed between target and reference
- **WHEN** the user inspects a near-duplicate pair where slides were added or removed
- **THEN** the side-by-side view clearly marks added slides (`+`) and removed slides (`-`) in their aligned positions alongside modified slides, and summarizes how many identical slides were hidden

#### Scenario: Text modified on an aligned slide
- **WHEN** the user inspects a near-duplicate pair with text edits on a matched slide
- **THEN** the side-by-side view displays the target and reference slide text in parallel columns with removed text highlighted in red and added text highlighted in green

## ADDED Requirements

### Requirement: Toggleable identical slides visibility in CLI
The system SHALL support a `--show-equal` CLI flag (and `-ShowEqual` in `pptx-dedup.ps1`) as well as an interactive `e` command in the CLI inspection loop to toggle whether identical slides are included in the side-by-side diff view.

#### Scenario: User passes `--show-equal`
- **WHEN** the user runs `pptx-dedup` with `--show-equal`
- **THEN** the side-by-side diff view includes identical slides alongside diverging slides

#### Scenario: User toggles identical slides interactively
- **WHEN** the user enters `e` at the interactive prompt
- **THEN** the system toggles the `show_equal` state for subsequent inspections in that session
