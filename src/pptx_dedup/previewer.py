"""PowerPoint COM slide-to-PNG preview exporter with local content-hash caching."""

from __future__ import annotations

import base64
import os
import subprocess
from pathlib import Path
from typing import Callable

from pptx_dedup.models import ComparisonResult

PreviewRunner = Callable[[Path, Path, list[int]], None]

_PS_EXPORT_SCRIPT = r"""
param(
    [string]$PptxPath,
    [string]$OutDir,
    [string]$IndicesCsv
)
$ErrorActionPreference = 'Stop'
$pp = $null
$pres = $null
$spawned = $false
try {
    try {
        $pp = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
    }
    catch {
        $pp = New-Object -ComObject PowerPoint.Application
        $spawned = $true
    }
    # ReadOnly = msoTrue (-1), Untitled = msoFalse (0), WithWindow = msoFalse (0)
    $pres = $pp.Presentations.Open($PptxPath, -1, 0, 0)
    $indices = $IndicesCsv.Split(',') | ForEach-Object { [int]$_ }
    foreach ($idx in $indices) {
        if ($idx -ge 1 -and $idx -le $pres.Slides.Count) {
            $outFile = Join-Path $OutDir ("slide_{0}.png" -f $idx)
            $pres.Slides.Item($idx).Export($outFile, 'PNG', 960, 540)
        }
    }
}
finally {
    if ($pres -ne $null) {
        try { $pres.Close() } catch {}
    }
    if ($spawned -and $pp -ne $null) {
        try { $pp.Quit() } catch {}
    }
}
"""


def default_preview_cache_dir() -> Path:
    """Return the user-local directory for cached slide PNG previews."""
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        return Path(local_app_data) / "pptx-dedup" / "previews"
    return Path.home() / ".cache" / "pptx-dedup" / "previews"


def _run_powerpoint_export(
    pptx_path: Path,
    out_dir: Path,
    slide_indices: list[int],
) -> None:
    """Invoke PowerShell PowerPoint COM automation to export selected slides to PNG."""
    if os.name != "nt":
        raise RuntimeError("PowerPoint COM preview export is only supported on Windows.")

    indices_csv = ",".join(str(idx) for idx in sorted(set(slide_indices)))
    escaped_pptx = str(pptx_path.resolve()).replace("'", "''")
    escaped_out = str(out_dir.resolve()).replace("'", "''")
    inline_script = (
        f"& {{ {_PS_EXPORT_SCRIPT} }} "
        f"-PptxPath '{escaped_pptx}' -OutDir '{escaped_out}' -IndicesCsv '{indices_csv}'"
    )
    cmd = [
        "powershell",
        "-NoProfile",
        "-NonInteractive",
        "-Command",
        inline_script,
    ]
    proc = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        timeout=60,
        check=False,
    )
    if proc.returncode != 0:
        detail = proc.stderr.strip() or proc.stdout.strip() or f"exit code {proc.returncode}"
        raise RuntimeError(f"PowerPoint COM export failed: {detail}")


def collect_needed_slides(
    results: list[ComparisonResult],
) -> dict[str, tuple[Path, set[int]]]:
    """Collect unique (content_hash -> (path, slide_indices)) for all matched pairs."""
    needed: dict[str, tuple[Path, set[int]]] = {}
    for res in results:
        for item in res.slide_diffs:
            if item.target_slide is not None:
                entry = needed.setdefault(res.target.content_hash, (res.target.path, set()))
                entry[1].add(item.target_slide.index)
            if item.ref_slide is not None:
                entry = needed.setdefault(res.reference.content_hash, (res.reference.path, set()))
                entry[1].add(item.ref_slide.index)
    return needed


def export_deck_previews(
    pptx_path: Path,
    content_hash: str,
    slide_indices: set[int],
    *,
    cache_dir: Path | None = None,
    runner: PreviewRunner | None = None,
) -> tuple[dict[int, str], str | None]:
    """Export/load cached PNG data URIs for slide_indices; returns (uris, warning)."""
    if not slide_indices:
        return {}, None

    root_dir = cache_dir or default_preview_cache_dir()
    deck_dir = root_dir / content_hash
    deck_dir.mkdir(parents=True, exist_ok=True)

    missing = sorted(
        idx for idx in slide_indices if not (deck_dir / f"slide_{idx}.png").is_file()
    )

    warning: str | None = None
    if missing:
        export_fn = runner or _run_powerpoint_export
        try:
            export_fn(pptx_path, deck_dir, missing)
        except (OSError, subprocess.SubprocessError, RuntimeError) as exc:
            warning = f"{pptx_path.name}: {exc}"

    uris: dict[int, str] = {}
    for idx in sorted(slide_indices):
        png_path = deck_dir / f"slide_{idx}.png"
        if png_path.is_file():
            try:
                b64 = base64.b64encode(png_path.read_bytes()).decode("ascii")
                uris[idx] = f"data:image/png;base64,{b64}"
            except OSError:
                continue

    return uris, warning


def render_previews_for_results(
    results: list[ComparisonResult],
    *,
    cache_dir: Path | None = None,
    runner: PreviewRunner | None = None,
    on_progress: Callable[[], None] | None = None,
) -> tuple[dict[str, dict[int, str]], list[str]]:
    """Render/load cached PNG data URIs for all diverging slides in results."""
    needed = collect_needed_slides(results)
    previews_by_hash: dict[str, dict[int, str]] = {}
    warnings: list[str] = []

    for content_hash, (pptx_path, indices) in needed.items():
        uris, warn = export_deck_previews(
            pptx_path,
            content_hash,
            indices,
            cache_dir=cache_dir,
            runner=runner,
        )
        if uris:
            previews_by_hash[content_hash] = uris
        if warn is not None:
            warnings.append(warn)
        if on_progress is not None:
            on_progress()

    return previews_by_hash, warnings
