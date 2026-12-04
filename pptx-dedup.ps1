<#
.SYNOPSIS
    Détecte les doublons et quasi-doublons PowerPoint (.pptx) en lecture seule.

.DESCRIPTION
    Enveloppe PowerShell autour de l'utilitaire Python `pptx-dedup` (via `uv`).
    Peut être lancé depuis n'importe quel répertoire grâce à `--project $PSScriptRoot`.

    - Avec 1 répertoire : recherche les doublons internes.
    - Avec N répertoires : le 1er est la cible, les suivants servent de références.

.PARAMETER Directories
    Un ou plusieurs répertoires à analyser.

.PARAMETER Threshold
    Seuil de similarité entre 0.0 et 1.0 pour les quasi-doublons (défaut : 0.85).

.PARAMETER IncludeInternal
    En mode multi-répertoires, inclut aussi les doublons internes au 1er répertoire.

.PARAMETER DiffAll
    Affiche directement toutes les comparaisons côte à côte sans mode interactif.

.PARAMETER NoCache
    Ignore le cache local et force la réindexation et le recalcul des comparaisons.

.PARAMETER ShowEqual
    Affiche aussi les slides identiques dans la vue côte à côte.

.PARAMETER Help
    Affiche cette aide et quitte.

.EXAMPLE
    .\pptx-dedup.ps1 C:\Docs\Slides
    Recherche les doublons internes dans C:\Docs\Slides.

.EXAMPLE
    .\pptx-dedup.ps1 C:\Docs\ATrier C:\Docs\Archives -Threshold 0.80
    Compare ATrier contre Archives avec un seuil de similarité de 80%.

.EXAMPLE
    .\pptx-dedup.ps1 C:\Docs\ATrier C:\Docs\Archives -IncludeInternal -DiffAll
    Inclut les doublons internes à ATrier et affiche tous les diffs côte à côte.
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0, ValueFromRemainingArguments = $true)]
    [string[]]$Directories,

    [Alias("t")]
    [ValidateRange(0.0, 1.0)]
    [double]$Threshold = 0.85,

    [switch]$IncludeInternal,

    [switch]$DiffAll,

    [switch]$NoCache,

    [switch]$ShowEqual,

    [Alias("h")]
    [switch]$Help
)

if ($Help -or ($Directories -contains "--help") -or ($Directories -contains "-h")) {
    Get-Help -Full $PSCommandPath
    exit 0
}

if (-not $Directories -or $Directories.Count -eq 0) {
    Write-Host "Erreur : veuillez fournir au moins un répertoire." -ForegroundColor Red
    Write-Host ""
    Get-Help $PSCommandPath
    exit 2
}

if (-not (Get-Command uv -ErrorAction SilentlyContinue)) {
    Write-Host "Erreur : 'uv' est introuvable dans le PATH." -ForegroundColor Red
    exit 1
}

$cliArgs = @()
foreach ($dir in $Directories) {
    # PowerShell 5.1 escapes closing quotes when an argument with spaces ends with '\' (\").
    if ($dir -match '^[A-Za-z]:[\\/]+$') {
        $cliArgs += ($dir.Substring(0, 2) + "/")
    }
    else {
        $cleaned = $dir.TrimEnd('\', '/')
        if ([string]::IsNullOrEmpty($cleaned)) { $cleaned = $dir }
        $cliArgs += $cleaned
    }
}
$cliArgs += "--threshold", $Threshold.ToString([System.Globalization.CultureInfo]::InvariantCulture)

if ($IncludeInternal) {
    $cliArgs += "--include-internal"
}

if ($DiffAll) {
    $cliArgs += "--diff-all"
}

if ($NoCache) {
    $cliArgs += "--no-cache"
}

if ($ShowEqual) {
    $cliArgs += "--show-equal"
}

& uv run --project $PSScriptRoot pptx-dedup @cliArgs
exit $LASTEXITCODE
