# slide-preview-rendering Specification

## Purpose

Defines PowerPoint COM slide-to-PNG rendering, local preview caching by content hash, and visual side-by-side slide display with zoom in the HTML report.

## Requirements

### Requirement: On-demand slide PNG export via PowerPoint COM
The system SHALL export PNG previews only for slides belonging to detected duplicate or near-duplicate pairs using PowerPoint COM automation, without modifying the source `.pptx` files.

#### Scenario: Diverging pair detected in web report
- **WHEN** `pptx-dedup-web` finds a near-duplicate pair with modified, added, or removed slides
- **THEN** the system exports PNG images for the slides in that pair and includes them in the HTML report

### Requirement: Local preview caching by content hash
The system SHALL cache exported slide PNG files under `%LOCALAPPDATA%\pptx-dedup\previews\<content_hash>\` and reuse cached PNGs on subsequent runs without invoking PowerPoint again, exposing `file:///` URIs to the cached PNG files instead of Base64-encoding them into the report payload.

#### Scenario: Second run on unchanged presentations
- **WHEN** a presentation's `content_hash` already has cached PNG files for the requested slide indices
- **THEN** the system resolves the cached PNG `file:///` URIs directly from disk without launching PowerPoint COM or Base64-encoding image bytes

### Requirement: Side-by-side visual thumbnails and lightbox zoom in HTML
The HTML report SHALL display available slide PNG previews side by side alongside the text diff using lazy-loaded `<img>` elements referencing the cached `file:///` URIs, and SHALL allow clicking any preview thumbnail to view it enlarged in a modal overlay.

#### Scenario: User clicks a slide preview thumbnail
- **WHEN** the user clicks a slide PNG thumbnail in the HTML report
- **THEN** the page opens a full-size modal overlay for that slide image that closes on click or Escape

### Requirement: Graceful fallback and `--no-previews` opt-out
The system SHALL fall back to text-only diffs with a non-fatal warning if PowerPoint COM is unavailable or fails, and SHALL support `--no-previews` (`-NoPreviews` in PowerShell) to skip preview export.

#### Scenario: User runs with `--no-previews`
- **WHEN** the user invokes `pptx-dedup-web` with `--no-previews`
- **THEN** the system generates the HTML report without invoking PowerPoint COM
