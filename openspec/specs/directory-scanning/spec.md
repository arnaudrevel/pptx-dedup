# directory-scanning Specification

## Purpose

Defines how `.pptx` files are discovered recursively across one or more input directories and paired for comparison in single-directory or target-versus-reference mode.

## Requirements

### Requirement: Single-directory internal deduplication
When given exactly one directory argument, the system SHALL recursively discover all `.pptx` files within that directory and compare them against each other to find internal duplicates and near-duplicates.

#### Scenario: One directory provided
- **WHEN** the user passes a single directory path `dirA`
- **THEN** the system compares every unique unordered pair of `.pptx` files found recursively under `dirA`

### Requirement: Multi-directory target-versus-reference comparison
When given two or more directory arguments, the system SHALL treat the first directory as the target and all subsequent directories as references, comparing target files only against reference files by default.

#### Scenario: Multiple directories provided with default behavior
- **WHEN** the user passes `dirA dirB dirC` without `--include-internal`
- **THEN** the system compares each `.pptx` file in `dirA` against every `.pptx` file in `dirB` and `dirC`, and does not report pairs where both files are in `dirA` or both are in reference directories

#### Scenario: Multi-directory scan with internal target flag
- **WHEN** the user passes `dirA dirB` with `--include-internal`
- **THEN** the system compares `dirA` files against `dirB` files and also compares `dirA` files against each other

### Requirement: Ignore temporary PowerPoint lock files and non-PPTX files
The system SHALL ignore Office temporary lock files (such as `~$*.pptx`) and any files not ending in `.pptx` (case-insensitive).

#### Scenario: Temporary lock file present in directory
- **WHEN** a directory contains `~$deck.pptx` alongside `deck.pptx`
- **THEN** the system excludes `~$deck.pptx` from scanning and comparison

### Requirement: Read-only operation and input path validation
The system SHALL operate strictly in read-only mode on all scanned files and SHALL exit with a clear error message if any provided directory path does not exist or is not a directory.

#### Scenario: Non-existent directory argument
- **WHEN** the user passes a path that does not exist or is a regular file
- **THEN** the system displays an error message and exits with a non-zero status code without performing a scan
