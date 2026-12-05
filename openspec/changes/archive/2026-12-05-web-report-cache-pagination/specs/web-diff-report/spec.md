# Spec Delta: web-diff-report

## MODIFIED Requirements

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
