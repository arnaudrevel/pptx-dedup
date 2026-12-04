# index-caching Specification

## Purpose

Provides persistent local caching of parsed `.pptx` deck signatures and pairwise slide-diff comparison results so repeated scans skip re-reading unchanged files and recomputing slide alignments.

## Requirements

### Requirement: Cache hit on unchanged files
The system SHALL store parsed `DeckIndex` signatures in a local persistent cache keyed by resolved file path, file size, and modification timestamp, and SHALL reuse the cached entry on subsequent runs when those attributes match.

#### Scenario: Second scan on unmodified files
- **WHEN** a `.pptx` file has the same resolved path, byte size, and `mtime_ns` as a previously cached entry
- **THEN** the system returns the cached `DeckIndex` without opening or parsing the `.pptx` archive

### Requirement: Automatic invalidation on file modification
The system SHALL invalidate and re-index any cached `.pptx` entry whose file size or modification timestamp has changed since it was cached.

#### Scenario: File edited between scans
- **WHEN** a cached `.pptx` file is modified (changing its size or `mtime_ns`)
- **THEN** the system re-parses the `.pptx` file and updates the cache entry with the new `DeckIndex`

### Requirement: Pairwise comparison and slide-diff caching
The system SHALL cache computed pairwise similarity scores and aligned `SlideDiffItem` sequences keyed by `(target_content_hash, ref_content_hash)`, and SHALL reuse cached comparison results on subsequent runs even if `--threshold` changes.

#### Scenario: Repeated comparison of unchanged presentations
- **WHEN** two presentations with previously compared `content_hash` values are compared again
- **THEN** the system reuses the cached similarity score and slide diff without re-running slide sequence alignment, and applies the active `--threshold` filter

### Requirement: Transient errors are not cached
The system SHALL NOT store failed or corrupt `DeckIndex` results in the cache so transient read or cloud-sync errors are retried on the next scan.

#### Scenario: File fails to parse during a scan
- **WHEN** indexing a `.pptx` file produces an error
- **THEN** the system does not persist an error entry for that file in the cache

### Requirement: Explicit cache bypass
The system SHALL support a `--no-cache` CLI flag (and `-NoCache` in the PowerShell wrapper) that bypasses reading from both the index cache and the comparison cache, forcing fresh indexing and comparison.

#### Scenario: User passes `--no-cache`
- **WHEN** the user runs `pptx-dedup` with `--no-cache`
- **THEN** the system parses every `.pptx` file from disk and recomputes pairwise comparisons regardless of existing cache entries
