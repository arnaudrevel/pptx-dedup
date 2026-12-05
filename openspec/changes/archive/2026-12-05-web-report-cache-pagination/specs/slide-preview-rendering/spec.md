# Spec Delta: slide-preview-rendering

## MODIFIED Requirements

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
