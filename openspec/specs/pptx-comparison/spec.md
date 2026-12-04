# pptx-comparison Specification

## Purpose

Defines how `.pptx` presentations are normalized, fingerprinted, compared for exact content equivalence, scored for near-duplicate similarity, and aligned slide by slide to surface structural and textual differences.

## Requirements

### Requirement: Normalized exact clone detection
The system SHALL detect two `.pptx` files as exact content clones (`exact_content`) when their slide XMLs and embedded media are identical—or when every aligned slide has identical normalized text and media signatures—even if their raw file hashes or internal XML structure differ.

#### Scenario: File reopened and saved without content edits
- **WHEN** two `.pptx` files have identical slide content and embedded media but differ in ZIP timestamps, compression levels, or `docProps` metadata
- **THEN** the system classifies the pair as an exact clone with 100% similarity

#### Scenario: Identical slide signatures with differing internal XML or notes
- **WHEN** two `.pptx` files have identical per-slide text and media signatures in the same order despite differing slide XML formatting or speaker notes
- **THEN** the system classifies the pair as an exact clone (`exact_content`) with 100% similarity rather than a `+0 / -0 / ~0` near-duplicate

#### Scenario: Content differs in at least one slide
- **WHEN** two `.pptx` files differ in text or embedded media on any slide
- **THEN** the system does not classify the pair as an exact clone

### Requirement: Per-slide semantic similarity scoring
The system SHALL compute a similarity percentage between two `.pptx` files based on aligned slide text and embedded media, and classify pairs meeting or exceeding the configured threshold as near-duplicates.

#### Scenario: Pair meets similarity threshold
- **WHEN** two non-identical `.pptx` files have a computed similarity score greater than or equal to the configured threshold (default 85%)
- **THEN** the system reports the pair as a near-duplicate along with its similarity percentage

#### Scenario: Pair falls below similarity threshold
- **WHEN** two `.pptx` files have a computed similarity score below the configured threshold
- **THEN** the system excludes the pair from the reported duplicate results

### Requirement: Sequence-aligned slide diffing
The system SHALL align slides between two compared presentations using sequence matching so that inserted or removed slides do not cause subsequent identical slides to be reported as modified.

#### Scenario: Slide inserted in the middle of a presentation
- **WHEN** presentation B inserts a new slide at position 3 while keeping slides 1, 2, and 3..N of presentation A unchanged
- **THEN** the system reports only 1 added slide and aligns all remaining slides as identical

#### Scenario: Slide text modified on a matched slide
- **WHEN** two aligned slides differ in their text content
- **THEN** the system marks the slide pair as modified and produces line- or word-level text differences between them

### Requirement: Graceful handling of unreadable or corrupt PPTX files
The system SHALL skip unreadable, password-protected, or malformed `.pptx` files with a non-fatal warning rather than crashing the scan.

#### Scenario: Corrupt PPTX archive encountered during scan
- **WHEN** a `.pptx` file cannot be opened as a valid archive or parsed
- **THEN** the system records a warning for that file and continues comparing remaining files

### Requirement: Fast pre-filtering of unrelated presentations
The system SHALL prune clearly unrelated presentation pairs and slide pairs using fast set-overlap and length/character-bag upper bounds before running sequence alignment, without dropping any pair whose true similarity meets the configured threshold.

#### Scenario: Unrelated presentations with similar slide counts
- **WHEN** two presentations have similar slide counts (passing the slide-count ratio check) but share insufficient slides, media, or vocabulary overlap
- **THEN** the system rejects the pair via fast pre-filtering without running full $O(N \times M)$ slide alignment

#### Scenario: True near-duplicate still detected
- **WHEN** two presentations are genuine near-duplicates with similarity at or above the threshold
- **THEN** the system reports the pair as a near-duplicate with aligned slide diffs
