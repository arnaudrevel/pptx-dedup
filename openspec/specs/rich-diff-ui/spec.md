# rich-diff-ui Specification

## Purpose

Defines the `rich`-powered terminal user interface for displaying scan progress, summarizing detected exact clones and near-duplicates, and presenting side-by-side slide and text diffs.

## Requirements

### Requirement: Scan progress and summary table
The system SHALL display a `rich` progress indicator during file indexing and comparison, followed by a summary table listing each detected duplicate or near-duplicate pair with its index, classification (exact clone vs. near-duplicate), similarity percentage, slide delta summary (added/removed/modified counts), and file paths.

#### Scenario: Duplicates or near-duplicates found
- **WHEN** the scan completes with one or more matching pairs
- **THEN** the system renders a numbered `rich` table showing each pair's match type, similarity percentage, slide divergence summary, and paths

#### Scenario: No duplicates found
- **WHEN** the scan completes with zero matching pairs
- **THEN** the system displays a clear status panel indicating no duplicates or near-duplicates were found above the threshold

### Requirement: Side-by-side slide and text divergence view
For any near-duplicate pair, the system SHALL render a two-column `rich` side-by-side view comparing the target presentation on the left and the reference presentation on the right, highlighting added slides, removed slides, and line/word-level text modifications on matched slides.

#### Scenario: Slide added or removed between target and reference
- **WHEN** the user inspects a near-duplicate pair where slides were added or removed
- **THEN** the side-by-side view clearly marks added slides (`+`) and removed slides (`-`) in their aligned positions alongside unchanged or modified slides

#### Scenario: Text modified on an aligned slide
- **WHEN** the user inspects a near-duplicate pair with text edits on a matched slide
- **THEN** the side-by-side view displays the target and reference slide text in parallel columns with removed text highlighted in red and added text highlighted in green

### Requirement: Interactive inspection loop and non-interactive full diff mode
By default in an interactive terminal, the system SHALL prompt the user to select a pair number from the summary table to inspect its side-by-side diff (or quit), and SHALL support a `--diff-all` flag to print all near-duplicate side-by-side diffs non-interactively.

#### Scenario: Interactive inspection of a selected pair
- **WHEN** the summary table lists near-duplicates and the user enters a valid pair number at the prompt
- **THEN** the system renders the side-by-side diff for that pair and returns to the prompt until the user enters `q`

#### Scenario: Non-interactive `--diff-all` execution
- **WHEN** the user invokes the CLI with `--diff-all`
- **THEN** the system prints the summary table followed immediately by the side-by-side diff for every near-duplicate pair without waiting for interactive input
