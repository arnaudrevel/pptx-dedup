# Spec Delta

## MODIFIED Requirements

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

## ADDED Requirements

### Requirement: Fast pre-filtering of unrelated presentations
The system SHALL prune clearly unrelated presentation pairs and slide pairs using fast set-overlap and length/character-bag upper bounds before running sequence alignment, without dropping any pair whose true similarity meets the configured threshold.

#### Scenario: Unrelated presentations with similar slide counts
- **WHEN** two presentations have similar slide counts (passing the slide-count ratio check) but share insufficient slides, media, or vocabulary overlap
- **THEN** the system rejects the pair via fast pre-filtering without running full $O(N \times M)$ slide alignment

#### Scenario: True near-duplicate still detected
- **WHEN** two presentations are genuine near-duplicates with similarity at or above the threshold
- **THEN** the system reports the pair as a near-duplicate with aligned slide diffs
