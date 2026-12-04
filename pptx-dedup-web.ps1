<#
.SYNOPSIS
    Génère un rapport HTML interactif des doublons PowerPoint (.pptx) et l'ouvre dans le navigateur.

.DESCRIPTION
    Enveloppe PowerShell autour de `pptx-dedup-web` (via `uv`).
    Peut être lancé depuis n'importe quel répertoire grâce à `--project $PSScriptRoot`.

.PARAMETER Directories
    Un ou plusieurs répertoires à analyser.

.PARAMETER Threshold
    Seuil de similarité entre 0.0 et 1.0 pour les quasi-doublons (défaut : 0.85).

.PARAMETER IncludeInternal
    En mode multi-répertoires, inclut aussi les doublons internes au 1er répertoire.

.PARAMETER NoCache
    Ignore le cache local et force la réindexation et le recalcul des comparaisons.

.PARAMETER Output
    Chemin du fichier HTML à générer (défaut : fichier temporaire).

.PARAMETER NoOpen
    Génère le fichier HTML sans l'ouvrir automatiquement dans le navigateur.

.PARAMETER NoPreviews
    Désactive l'export des aperçus PNG des slides via PowerPoint COM.

.PARAMETER Help
    Affiche cette aide et quitte.

.EXAMPLE
    .\pptx-dedup-web.ps1 C:\Docs\ATrier C:\Docs\Archives
    Génère le rapport et l'ouvre dans le navigateur par défaut.

.EXAMPLE
    .\pptx-dedup-web.ps1 C:\Docs\Slides -Threshold 0.80 -Output .\rapport.html -NoOpen
    Génère .\rapport.html sans ouvrir le navigateur.
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0, ValueFromRemainingArguments = $true)]
    [string[]]$Directories,

    [Alias("t")]
    [ValidateRange(0.0, 1.0)]
    [double]$Threshold = 0.85,

    [switch]$IncludeInternal,

    [switch]$NoCache,

    [Alias("o")]
    [string]$Output,

    [switch]$NoOpen,

    [switch]$NoPreviews,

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

if ($NoCache) {
    $cliArgs += "--no-cache"
}

if ($Output) {
    $cliArgs += "--output", $Output
}

if ($NoOpen) {
    $cliArgs += "--no-open"
}

if ($NoPreviews) {
    $cliArgs += "--no-previews"
}

& uv run --project $PSScriptRoot pptx-dedup-web @cliArgs
exit $LASTEXITCODE
