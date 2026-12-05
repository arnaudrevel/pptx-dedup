# web-diff-report Specification

## Purpose

Defines the self-contained interactive HTML report and dedicated `pptx-dedup-web` CLI/PowerShell entry point for inspecting `.pptx` duplicates and side-by-side slide divergences in a web browser.

## Requirements

### Requirement: Self-contained HTML report generation
The system SHALL generate a single HTML report file containing all styles, client-side interactivity, and embedded JSON scan results without requiring external network, CDN, or local HTTP server resources, while referencing locally cached slide PNG previews via `file:///` URIs rather than embedding Base64 image data.

#### Scenario: Report generated for scan results
- **WHEN** `pptx-dedup-web` completes a scan with detected clones or near-duplicates
- **THEN** the system writes an HTML file containing the embedded pair list and slide diff data with no external stylesheet, script, or server dependencies, and references any cached slide PNGs by `file:///` URI

### Requirement: Master-detail pair navigation and filtering
The generated HTML page SHALL display a filterable and searchable list of detected pairs alongside a detail pane using progressive/paginated list rendering and in-place selection updates, allowing the user to switch between pairs without rebuilding the entire list or timing out the browser on large scans.

#### Scenario: Filtering and selecting a pair in the browser UI
- **WHEN** the user filters by match type (all, exact clones, near-duplicates) or searches by filename and selects a pair
- **THEN** the detail pane updates to show that pair's target and reference metadata and side-by-side slide comparison without rebuilding all list items in the DOM

#### Scenario: Large pair list renders incrementally
- **WHEN** the report contains more pairs than a single page batch size
- **THEN** the pair list renders only the initial batch and provides a control to load additional pairs progressively

### Requirement: Side-by-side slide and inline text divergence view
The HTML detail pane SHALL render a two-column side-by-side comparison showing added slides (`+`), removed slides (`-`), modified slides (`~`) with red/green inline text diffs, and a toggle to show or hide identical slides.

#### Scenario: Inspecting a near-duplicate pair in HTML
- **WHEN** a near-duplicate pair with added, removed, and modified slides is selected
- **THEN** the two-column view highlights added and removed slides, marks deleted vs. inserted text tokens on modified slides, and includes `file:///` links plus copy-path actions for both files

### Requirement: Dedicated web CLI and PowerShell entry point
The system SHALL provide a dedicated `pptx-dedup-web` CLI command (and `pptx-dedup-web.ps1` wrapper) supporting the standard scan flags (`directories`, `--threshold`, `--include-internal`, `--no-cache`) plus `--output` and `--no-open`.

#### Scenario: Running with default temporary output and `--no-open`
- **WHEN** the user runs `pptx-dedup-web` with `--output report.html --no-open`
- **THEN** the system writes the HTML report to `report.html` and exits cleanly without launching a browser

### Requirement: Mutually exclusive delete and link-to-original actions in HTML report
The HTML detail pane SHALL provide mutually exclusive controls on each eligible file to mark it for deletion or for replacement with a `.lnk` shortcut pointing to the other file in the pair, and SHALL prevent marking both files of a pair for replacement/deletion at the same time in single-directory mode.

#### Scenario: Switching between delete and link actions on an eligible file
- **WHEN** the user marks an eligible file for deletion and then selects "Lien (.lnk)" on that same file
- **THEN** the file's action switches from deletion to link replacement without duplicating the entry in the export count

#### Scenario: Single-directory mode protects the paired original
- **WHEN** in single-directory mode the user marks one file of a pair for replacement with a `.lnk` shortcut to the other file
- **THEN** the paired original file cannot simultaneously be marked for deletion or link replacement
