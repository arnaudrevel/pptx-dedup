"""PowerPoint COM slide-to-PNG preview exporter with local content-hash caching."""

from __future__ import annotations

import base64
import json
import os
import subprocess
import tempfile
from pathlib import Path
from typing import Callable

from pptx_dedup.models import ComparisonResult

PreviewRunner = Callable[[Path, Path, list[int]], None]
BatchPreviewRunner = Callable[[list[tuple[Path, Path, list[int]]]], dict[Path, str]]

_PS_BATCH_SCRIPT = r"""
param(
    [string]$ManifestPath
)
$ErrorActionPreference = 'Stop'
$jobs = Get-Content -LiteralPath $ManifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
if ($jobs -isnot [System.Array]) { $jobs = @($jobs) }
$pp = $null
$spawned = $false
try {
    try {
        $pp = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
    }
    catch {
        $pp = New-Object -ComObject PowerPoint.Application
        $spawned = $true
    }
    try { $pp.DisplayAlerts = 1 } catch {}

    foreach ($job in $jobs) {
        $pres = $null
        try {
            $pres = $pp.Presentations.Open($job.pptx, -1, 0, 0)
            $total = $pres.Slides.Count
            $indices = @($job.indices | ForEach-Object { [int]$_ })
            if ($indices.Count -eq $total -and $total -gt 1) {
                $tmpDir = Join-Path $job.outDir '_batch_tmp'
                if (Test-Path -LiteralPath $tmpDir) { Remove-Item -Recurse -Force $tmpDir }
                New-Item -ItemType Directory -Force -Path $tmpDir | Out-Null
                $pres.Export($tmpDir, 'PNG', 960, 540)
                Get-ChildItem -LiteralPath $tmpDir -Filter '*.png' | ForEach-Object {
                    if ($_.BaseName -match '(\d+)$') {
                        $num = [int]$matches[1]
                        $dest = Join-Path $job.outDir ("slide_{0}.png" -f $num)
                        Move-Item -LiteralPath $_.FullName -Destination $dest -Force
                    }
                }
                Remove-Item -Recurse -Force $tmpDir -ErrorAction SilentlyContinue
            }
            else {
                foreach ($idx in $indices) {
                    if ($idx -ge 1 -and $idx -le $total) {
                        $outFile = Join-Path $job.outDir ("slide_{0}.png" -f $idx)
                        $pres.Slides.Item($idx).Export($outFile, 'PNG', 960, 540)
                    }
                }
            }
        }
        catch {
            Write-Output ("ERR|{0}|{1}" -f $job.pptx, $_.Exception.Message)
            [Console]::Out.Flush()
        }
        finally {
            if ($pres -ne $null) {
                try { $pres.Close() } catch {}
            }
        }
        Write-Output ("OK|{0}" -f $job.pptx)
        [Console]::Out.Flush()
    }
}
finally {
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


def _run_powerpoint_batch_export(
    jobs: list[tuple[Path, Path, list[int]]],
    *,
    on_job_done: Callable[[], None] | None = None,
) -> dict[Path, str]:
    """Export slides for multiple decks in a single PowerShell/PowerPoint COM session."""
    if not jobs:
        return {}
    if os.name != "nt":
        raise RuntimeError("PowerPoint COM preview export is only supported on Windows.")

    manifest = [
        {
            "pptx": str(pptx_path.resolve()),
            "outDir": str(out_dir.resolve()),
            "indices": sorted(set(indices)),
        }
        for pptx_path, out_dir, indices in jobs
    ]

    manifest_path: Path | None = None
    errors: dict[Path, str] = {}
    try:
        with tempfile.NamedTemporaryFile(
            mode="w", suffix=".json", encoding="utf-8", delete=False
        ) as tmp:
            json.dump(manifest, tmp, ensure_ascii=False)
            manifest_path = Path(tmp.name)

        escaped_manifest = str(manifest_path.resolve()).replace("'", "''")
        inline_script = f"& {{ {_PS_BATCH_SCRIPT} }} -ManifestPath '{escaped_manifest}'"
        proc = subprocess.Popen(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", inline_script],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            bufsize=1,
        )
        assert proc.stdout is not None
        for raw_line in proc.stdout:
            line = raw_line.strip()
            if line.startswith("ERR|"):
                _, raw_path, msg = line.split("|", 2)
                errors[Path(raw_path)] = msg.strip()
            elif line.startswith("OK|"):
                if on_job_done is not None:
                    on_job_done()

        try:
            rc = proc.wait(timeout=max(90, 30 * len(jobs)))
        except subprocess.TimeoutExpired as exc:
            proc.kill()
            proc.wait()
            raise RuntimeError("PowerPoint COM export timed out.") from exc

        stderr_text = proc.stderr.read().strip() if proc.stderr is not None else ""
        if rc != 0 and not errors:
            detail = stderr_text or f"exit code {rc}"
            raise RuntimeError(f"PowerPoint COM export failed: {detail}")
    finally:
        if manifest_path is not None:
            manifest_path.unlink(missing_ok=True)

    return errors


def _run_powerpoint_export(
    pptx_path: Path,
    out_dir: Path,
    slide_indices: list[int],
) -> None:
    """Export slides for a single deck via batch COM helper."""
    errors = _run_powerpoint_batch_export([(pptx_path, out_dir, slide_indices)])
    if errors:
        raise RuntimeError(next(iter(errors.values())))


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


def _load_cached_uris(deck_dir: Path, slide_indices: set[int]) -> dict[int, str]:
    uris: dict[int, str] = {}
    for idx in sorted(slide_indices):
        png_path = deck_dir / f"slide_{idx}.png"
        if png_path.is_file():
            try:
                b64 = base64.b64encode(png_path.read_bytes()).decode("ascii")
                uris[idx] = f"data:image/png;base64,{b64}"
            except OSError:
                continue
    return uris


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

    return _load_cached_uris(deck_dir, slide_indices), warning


def render_previews_for_results(
    results: list[ComparisonResult],
    *,
    cache_dir: Path | None = None,
    runner: PreviewRunner | None = None,
    batch_runner: BatchPreviewRunner | None = None,
    on_progress: Callable[[], None] | None = None,
) -> tuple[dict[str, dict[int, str]], list[str]]:
    """Render/load cached PNG data URIs for all slides in matched pairs."""
    needed = collect_needed_slides(results)
    if not needed:
        return {}, []

    root_dir = cache_dir or default_preview_cache_dir()
    previews_by_hash: dict[str, dict[int, str]] = {}
    warnings: list[str] = []

    if runner is not None:
        for content_hash, (pptx_path, indices) in needed.items():
            uris, warn = export_deck_previews(
                pptx_path,
                content_hash,
                indices,
                cache_dir=root_dir,
                runner=runner,
            )
            if uris:
                previews_by_hash[content_hash] = uris
            if warn is not None:
                warnings.append(warn)
            if on_progress is not None:
                on_progress()
        return previews_by_hash, warnings

    jobs: list[tuple[Path, Path, list[int]]] = []
    deck_dirs: dict[str, Path] = {}
    for content_hash, (pptx_path, indices) in needed.items():
        deck_dir = root_dir / content_hash
        deck_dir.mkdir(parents=True, exist_ok=True)
        deck_dirs[content_hash] = deck_dir
        missing = sorted(
            idx for idx in indices if not (deck_dir / f"slide_{idx}.png").is_file()
        )
        if missing:
            jobs.append((pptx_path, deck_dir, missing))
        elif on_progress is not None:
            on_progress()

    if jobs:
        try:
            if batch_runner is not None:
                errors = batch_runner(jobs)
                if on_progress is not None:
                    for _ in jobs:
                        on_progress()
            else:
                errors = _run_powerpoint_batch_export(jobs, on_job_done=on_progress)
            for path, msg in errors.items():
                warnings.append(f"{path.name}: {msg}")
        except (OSError, subprocess.SubprocessError, RuntimeError) as exc:
            warnings.append(str(exc))

    for content_hash, (_pptx_path, indices) in needed.items():
        uris = _load_cached_uris(deck_dirs[content_hash], indices)
        if uris:
            previews_by_hash[content_hash] = uris

    return previews_by_hash, warnings
