"""Data models for PPTX indexing, comparison, and diff reporting."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal

DiffKind = Literal["equal", "modified", "added", "removed"]
MatchKind = Literal["exact_raw", "exact_content", "near_duplicate"]


@dataclass(frozen=True)
class SlideSignature:
    """Normalized content signature for a single PowerPoint slide."""

    index: int
    title: str
    lines: tuple[str, ...]
    normalized_text: str
    media_hashes: tuple[str, ...]
    slide_hash: str


@dataclass(frozen=True)
class DeckIndex:
    """Indexed representation of a .pptx presentation."""

    path: Path
    raw_hash: str = ""
    content_hash: str = ""
    slides: tuple[SlideSignature, ...] = ()
    error: str | None = None

    @property
    def is_valid(self) -> bool:
        """Return True if the presentation was parsed without fatal errors."""
        return self.error is None


@dataclass(frozen=True)
class SlideDiffItem:
    """Aligned comparison result for a single slide slot between target and reference."""

    kind: DiffKind
    target_slide: SlideSignature | None
    ref_slide: SlideSignature | None
    similarity: float


@dataclass(frozen=True)
class ComparisonResult:
    """Comparison outcome between a target presentation and a reference presentation."""

    target: DeckIndex
    reference: DeckIndex
    match_kind: MatchKind
    similarity: float
    slide_diffs: tuple[SlideDiffItem, ...] = field(default_factory=tuple)

    @property
    def added_count(self) -> int:
        """Slides present in target but absent in reference."""
        return sum(1 for item in self.slide_diffs if item.kind == "added")

    @property
    def removed_count(self) -> int:
        """Slides absent in target but present in reference."""
        return sum(1 for item in self.slide_diffs if item.kind == "removed")

    @property
    def modified_count(self) -> int:
        """Aligned slides whose content differs."""
        return sum(1 for item in self.slide_diffs if item.kind == "modified")

    @property
    def equal_count(self) -> int:
        """Aligned slides with identical signatures."""
        return sum(1 for item in self.slide_diffs if item.kind == "equal")
