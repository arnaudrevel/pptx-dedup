# safe-deletion Specification

## Purpose

Defines safe, reversible Windows Recycle Bin deletion of validated duplicate `.pptx` target files in both the interactive CLI and the self-contained HTML report.

## Requirements

### Requirement: Target-only deletion safeguard
In multi-directory mode, the system SHALL only allow deleting files belonging to the target (first) directory and SHALL protect files in reference directories from deletion. In single-directory mode, either file in a pair may be selected for deletion.

#### Scenario: Multi-directory mode protects reference files
- **WHEN** the user scans `dirA dirB` and attempts to delete or mark a file from a pair
- **THEN** only the `dirA` (target) file is eligible for deletion, and the `dirB` (reference) file cannot be selected or deleted

### Requirement: Reversible Recycle Bin deletion in CLI
The interactive CLI SHALL allow the user to delete an eligible duplicate file from a pair using `d <num>`, require explicit confirmation before deleting, move the file to the Windows Recycle Bin (never permanent unlink), and remove all pairs referencing the deleted file from the active session.

#### Scenario: User confirms deletion in interactive CLI
- **WHEN** the user enters `d 1` in the interactive prompt and confirms deletion
- **THEN** the system moves the pair's target `.pptx` file to the Recycle Bin and removes any remaining pairs containing that path from the session list

### Requirement: Interactive selection and PowerShell cleanup export in HTML report
The self-contained HTML report SHALL allow the user to toggle deletion selection on eligible target files and download a PowerShell script (`cleanup-pptx.ps1`) that sends the selected files to the Windows Recycle Bin.

#### Scenario: User selects files and exports cleanup script
- **WHEN** the user marks one or more target files in the HTML report and clicks the export button
- **THEN** the browser downloads a `cleanup-pptx.ps1` script containing only the selected unique target paths and using `SendToRecycleBin`
