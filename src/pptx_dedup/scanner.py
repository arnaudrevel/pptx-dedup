"""Recursive PPTX file discovery and comparison pair generation."""

from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

_SKIP_DIRS = frozenset({".git", ".venv", "venv", "node_modules", "__pycache__", ".pytest_cache"})


@dataclass(frozen=True)
class ScanPlan:
    """Discovered PPTX files and candidate pairs to compare."""

    target_files: tuple[Path, ...]
    reference_files: tuple[Path, ...]
    all_files: tuple[Path, ...]
    pairs: tuple[tuple[Path, Path], ...]


def validate_directories(directories: list[Path]) -> list[Path]:
    """Validate that all input paths exist and are directories."""
    if not directories:
        raise ValueError("At least one directory path is required.")
    resolved: list[Path] = []
    for directory in directories:
        if not directory.exists():
            raise FileNotFoundError(f"Directory does not exist: {directory}")
        if not directory.is_dir():
            raise NotADirectoryError(f"Path is not a directory: {directory}")
        resolved.append(directory.resolve())
    return resolved


def discover_pptx_files(
    directory: Path,
    *,
    on_dir: Callable[[Path], None] | None = None,
) -> list[Path]:
    """Recursively discover .pptx files in directory, ignoring Office lock files."""
    found: dict[Path, Path] = {}
    for root, dirnames, filenames in os.walk(directory):
        if on_dir is not None:
            on_dir(Path(root))
        dirnames[:] = [d for d in dirnames if d not in _SKIP_DIRS]
        for name in filenames:
            if name.startswith("~$") or not name.lower().endswith(".pptx"):
                continue
            resolved = Path(root, name).resolve()
            found.setdefault(resolved, resolved)
    return sorted(found.values())


def build_scan_plan(
    directories: list[Path],
    *,
    include_internal: bool = False,
    on_dir: Callable[[Path], None] | None = None,
) -> ScanPlan:
    """Build a ScanPlan for single-directory or target-vs-reference mode."""
    resolved_dirs = validate_directories(directories)

    if len(resolved_dirs) == 1:
        files = tuple(discover_pptx_files(resolved_dirs[0], on_dir=on_dir))
        pairs = tuple(
            (files[i], files[j])
            for i in range(len(files))
            for j in range(i + 1, len(files))
        )
        return ScanPlan(
            target_files=files,
            reference_files=(),
            all_files=files,
            pairs=pairs,
        )

    target_files = tuple(discover_pptx_files(resolved_dirs[0], on_dir=on_dir))
    ref_set: dict[Path, None] = {}
    for ref_dir in resolved_dirs[1:]:
        for path in discover_pptx_files(ref_dir, on_dir=on_dir):
            ref_set[path] = None
    reference_files = tuple(sorted(ref_set.keys()))

    seen_pairs: set[tuple[Path, Path]] = set()
    pairs_list: list[tuple[Path, Path]] = []

    for t_path in target_files:
        for r_path in reference_files:
            if t_path == r_path:
                continue
            key = (t_path, r_path) if t_path < r_path else (r_path, t_path)
            if key not in seen_pairs:
                seen_pairs.add(key)
                pairs_list.append((t_path, r_path))

    if include_internal:
        for i in range(len(target_files)):
            for j in range(i + 1, len(target_files)):
                a, b = target_files[i], target_files[j]
                key = (a, b) if a < b else (b, a)
                if key not in seen_pairs:
                    seen_pairs.add(key)
                    pairs_list.append((a, b))

    all_files = tuple(sorted(set(target_files) | set(reference_files)))
    return ScanPlan(
        target_files=target_files,
        reference_files=reference_files,
        all_files=all_files,
        pairs=tuple(pairs_list),
    )
