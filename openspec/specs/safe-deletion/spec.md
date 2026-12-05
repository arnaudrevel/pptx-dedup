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
The self-contained HTML report SHALL allow the user to choose, for each eligible target file, between deleting the file (Recycle Bin) or replacing it with a Windows `.lnk` shortcut (`<filename>.pptx.lnk`) pointing to the paired original, and download a PowerShell script (`cleanup-pptx.ps1`) that executes the selected deletions and shortcut replacements safely.

#### Scenario: User selects files and exports cleanup script
- **WHEN** the user marks one or more target files in the HTML report and clicks the export button
- **THEN** the browser downloads a `cleanup-pptx.ps1` script containing only the selected unique target paths and using `SendToRecycleBin`

#### Scenario: User selects files for deletion and shortcut replacement and exports cleanup script
- **WHEN** the user marks one or more eligible files for deletion or link replacement in the HTML report and clicks the export button
- **THEN** the browser downloads a `cleanup-pptx.ps1` script that sends deletion-marked files to the Windows Recycle Bin via `SendToRecycleBin` and, for link-marked files, creates `<duplicate>.pptx.lnk` via `WScript.Shell` pointing to the paired original before sending the duplicate to the Windows Recycle Bin

### Requirement: Replace duplicate with Windows shortcut in CLI
The interactive CLI SHALL allow the user to replace an eligible duplicate file from a pair with a Windows `.lnk` shortcut (`<filename>.pptx.lnk`) pointing to the other file in the pair using `l <num>`, respecting target-only protection in multi-directory mode, prompting `[1/2/a]` in single-directory mode, requiring explicit confirmation, and removing all pairs referencing the replaced file from the active session.

#### Scenario: User replaces duplicate with shortcut in multi-directory CLI
- **WHEN** the user enters `l 1` in multi-directory mode and confirms
- **THEN** the system creates `<target>.pptx.lnk` pointing to the pair's reference `.pptx` file, moves the target `.pptx` file to the Windows Recycle Bin, and removes any remaining pairs containing that target path from the session list

#### Scenario: User replaces duplicate with shortcut in single-directory CLI
- **WHEN** the user enters `l 1` in single-directory mode, picks `[1]` or `[2]`, and confirms
- **THEN** the system creates `<chosen>.pptx.lnk` pointing to the other file in the pair, moves the chosen `.pptx` file to the Windows Recycle Bin, and removes any remaining pairs containing that path from the session list

### Requirement: Shortcut-first safety order
When replacing a duplicate `.pptx` with a Windows `.lnk` shortcut, the system SHALL create and verify the `.lnk` shortcut before moving the duplicate `.pptx` to the Windows Recycle Bin; if shortcut creation fails, the duplicate `.pptx` SHALL remain untouched.

#### Scenario: Shortcut creation failure preserves duplicate
- **WHEN** creating `<duplicate>.pptx.lnk` fails with an OS or COM error
- **THEN** the system reports the error and does not move `<duplicate>.pptx` to the Windows Recycle Bin
