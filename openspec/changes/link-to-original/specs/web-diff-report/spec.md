# Spec Delta

## ADDED Requirements

### Requirement: Mutually exclusive delete and link-to-original actions in HTML report
The HTML detail pane SHALL provide mutually exclusive controls on each eligible file to mark it for deletion or for replacement with a `.lnk` shortcut pointing to the other file in the pair, and SHALL prevent marking both files of a pair for replacement/deletion at the same time in single-directory mode.

#### Scenario: Switching between delete and link actions on an eligible file
- **WHEN** the user marks an eligible file for deletion and then selects "Lien (.lnk)" on that same file
- **THEN** the file's action switches from deletion to link replacement without duplicating the entry in the export count

#### Scenario: Single-directory mode protects the paired original
- **WHEN** in single-directory mode the user marks one file of a pair for replacement with a `.lnk` shortcut to the other file
- **THEN** the paired original file cannot simultaneously be marked for deletion or link replacement
