"""Comparison engine: exact-clone detection, slide alignment, and text diffing."""

from __future__ import annotations

import re
from collections import Counter
from difflib import SequenceMatcher
from pathlib import Path
from typing import TYPE_CHECKING, Callable

from pptx_dedup.models import ComparisonResult, DeckIndex, SlideDiffItem, SlideSignature

if TYPE_CHECKING:
    from pptx_dedup.cache import IndexCache

_MODIFIED_PAIR_MIN_SIM = 0.35
_TOKEN_RE = re.compile(r"\S+|\s+")


def _media_similarity(a: tuple[str, ...], b: tuple[str, ...]) -> float:
    """Compute multiset Jaccard similarity between two media hash tuples."""
    if not a and not b:
        return 1.0
    if not a or not b:
        return 0.0
    ca, cb = Counter(a), Counter(b)
    intersection = sum((ca & cb).values())
    union = sum((ca | cb).values())
    return intersection / union if union else 1.0


def slide_similarity(a: SlideSignature, b: SlideSignature) -> float:
    """Compute similarity in [0.0, 1.0] between two slides."""
    if a.slide_hash == b.slide_hash:
        return 1.0

    has_text = bool(a.normalized_text or b.normalized_text)
    has_media = bool(a.media_hashes or b.media_hashes)

    if not has_text and not has_media:
        return 1.0

    text_sim = (
        SequenceMatcher(None, a.normalized_text, b.normalized_text, autojunk=False).ratio()
        if has_text
        else 1.0
    )
    media_sim = _media_similarity(a.media_hashes, b.media_hashes) if has_media else 1.0

    if has_text and has_media:
        return 0.7 * text_sim + 0.3 * media_sim
    if has_text:
        return text_sim
    return media_sim


def _align_replace_hunk(
    t_chunk: tuple[SlideSignature, ...],
    r_chunk: tuple[SlideSignature, ...],
) -> list[SlideDiffItem]:
    """Greedily pair modified slides within a SequenceMatcher replace hunk."""
    candidates: list[tuple[float, int, int]] = []
    for ti, t_slide in enumerate(t_chunk):
        for rj, r_slide in enumerate(r_chunk):
            sim = slide_similarity(t_slide, r_slide)
            if sim >= _MODIFIED_PAIR_MIN_SIM:
                candidates.append((sim, ti, rj))

    candidates.sort(key=lambda item: (-item[0], item[1], item[2]))
    used_t: set[int] = set()
    used_r: set[int] = set()
    matched_t_to_r: dict[int, tuple[int, float]] = {}

    for sim, ti, rj in candidates:
        if ti not in used_t and rj not in used_r:
            used_t.add(ti)
            used_r.add(rj)
            matched_t_to_r[ti] = (rj, sim)

    items: list[SlideDiffItem] = []
    emitted_r: set[int] = set()

    for ti, t_slide in enumerate(t_chunk):
        if ti in matched_t_to_r:
            rj, sim = matched_t_to_r[ti]
            # Emit any unmatched reference slides before this matched index
            for prev_r in range(rj):
                if prev_r not in used_r and prev_r not in emitted_r:
                    items.append(SlideDiffItem("removed", None, r_chunk[prev_r], 0.0))
                    emitted_r.add(prev_r)
            items.append(SlideDiffItem("modified", t_slide, r_chunk[rj], sim))
            emitted_r.add(rj)
        else:
            items.append(SlideDiffItem("added", t_slide, None, 0.0))

    for rj, r_slide in enumerate(r_chunk):
        if rj not in emitted_r:
            items.append(SlideDiffItem("removed", None, r_slide, 0.0))

    return items


def align_slides(
    target_slides: tuple[SlideSignature, ...],
    ref_slides: tuple[SlideSignature, ...],
) -> tuple[SlideDiffItem, ...]:
    """Align two slide sequences using exact hash anchors + fuzzy replace pairing."""
    t_hashes = [s.slide_hash for s in target_slides]
    r_hashes = [s.slide_hash for s in ref_slides]
    matcher = SequenceMatcher(None, t_hashes, r_hashes, autojunk=False)

    diffs: list[SlideDiffItem] = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            for ti, rj in zip(range(i1, i2), range(j1, j2)):
                diffs.append(SlideDiffItem("equal", target_slides[ti], ref_slides[rj], 1.0))
        elif tag == "delete":
            for ti in range(i1, i2):
                diffs.append(SlideDiffItem("added", target_slides[ti], None, 0.0))
        elif tag == "insert":
            for rj in range(j1, j2):
                diffs.append(SlideDiffItem("removed", None, ref_slides[rj], 0.0))
        elif tag == "replace":
            diffs.extend(
                _align_replace_hunk(target_slides[i1:i2], ref_slides[j1:j2])
            )
    return tuple(diffs)


def compare_decks(
    target: DeckIndex,
    reference: DeckIndex,
    *,
    threshold: float = 0.85,
    cache: IndexCache | None = None,
) -> ComparisonResult | None:
    """Compare a target DeckIndex against a reference DeckIndex."""
    if not target.is_valid or not reference.is_valid:
        return None

    if target.raw_hash == reference.raw_hash:
        diffs = tuple(
            SlideDiffItem("equal", ts, rs, 1.0)
            for ts, rs in zip(target.slides, reference.slides)
        )
        return ComparisonResult(target, reference, "exact_raw", 1.0, diffs)

    if target.content_hash == reference.content_hash:
        diffs = tuple(
            SlideDiffItem("equal", ts, rs, 1.0)
            for ts, rs in zip(target.slides, reference.slides)
        )
        return ComparisonResult(target, reference, "exact_content", 1.0, diffs)

    max_slides = max(len(target.slides), len(reference.slides))
    if max_slides == 0:
        return ComparisonResult(target, reference, "exact_content", 1.0, ())

    min_slides = min(len(target.slides), len(reference.slides))
    if (min_slides / max_slides) < threshold:
        return None

    cached = cache.get_pair(target, reference) if cache is not None else None
    if cached is not None:
        similarity, slide_diffs = cached
    else:
        slide_diffs = align_slides(target.slides, reference.slides)
        similarity = (
            sum(item.similarity for item in slide_diffs) / len(slide_diffs)
            if slide_diffs
            else 1.0
        )
        if cache is not None:
            cache.put_pair(target.content_hash, reference.content_hash, similarity, slide_diffs)

    if similarity < threshold:
        return None

    return ComparisonResult(target, reference, "near_duplicate", similarity, slide_diffs)


def compare_pairs(
    pairs: tuple[tuple[Path, Path], ...],
    decks_by_path: dict[Path, DeckIndex],
    *,
    threshold: float = 0.85,
    cache: IndexCache | None = None,
    on_progress: Callable[[], None] | None = None,
) -> list[ComparisonResult]:
    """Compare all candidate pairs and return matching results sorted by similarity."""
    results: list[ComparisonResult] = []
    for target_path, ref_path in pairs:
        target_deck = decks_by_path.get(target_path)
        ref_deck = decks_by_path.get(ref_path)
        if target_deck is not None and ref_deck is not None:
            result = compare_decks(
                target_deck,
                ref_deck,
                threshold=threshold,
                cache=cache,
            )
            if result is not None:
                results.append(result)
        if on_progress is not None:
            on_progress()

    results.sort(
        key=lambda r: (-r.similarity, str(r.target.path), str(r.reference.path))
    )
    return results


def diff_inline_tokens(
    target_text: str,
    ref_text: str,
) -> tuple[list[tuple[str, str]], list[tuple[str, str]]]:
    """Return (target_segments, ref_segments) with ('equal'|'delete'|'insert', text)."""
    t_tokens = _TOKEN_RE.findall(target_text)
    r_tokens = _TOKEN_RE.findall(ref_text)
    matcher = SequenceMatcher(None, t_tokens, r_tokens, autojunk=False)

    t_out: list[tuple[str, str]] = []
    r_out: list[tuple[str, str]] = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        t_seg = "".join(t_tokens[i1:i2])
        r_seg = "".join(r_tokens[j1:j2])
        if tag == "equal":
            if t_seg:
                t_out.append(("equal", t_seg))
                r_out.append(("equal", r_seg))
        elif tag == "delete":
            if t_seg:
                t_out.append(("delete", t_seg))
        elif tag == "insert":
            if r_seg:
                r_out.append(("insert", r_seg))
        elif tag == "replace":
            if t_seg:
                t_out.append(("delete", t_seg))
            if r_seg:
                r_out.append(("insert", r_seg))
    return t_out, r_out
