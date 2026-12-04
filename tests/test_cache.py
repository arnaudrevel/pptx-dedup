"""Unit tests for pptx_dedup.cache."""

from __future__ import annotations

from pathlib import Path

from pptx_dedup.cache import IndexCache
from pptx_dedup.comparator import align_slides
from pptx_dedup.models import DeckIndex
from pptx_dedup.parser import index_pptx
from tests.test_parser import make_pptx


def test_deck_cache_hit_and_invalidation(tmp_path: Path) -> None:
    db_path = tmp_path / "cache.db"
    pptx_path = make_pptx(tmp_path / "deck.pptx", [["Slide 1"], ["Slide 2"]])
    stat = pptx_path.stat()
    deck = index_pptx(pptx_path)

    with IndexCache(db_path) as cache:
        assert cache.get_deck(pptx_path, stat.st_size, stat.st_mtime_ns) is None
        cache.put_deck(deck, stat.st_size, stat.st_mtime_ns)

    with IndexCache(db_path) as cache:
        cached = cache.get_deck(pptx_path, stat.st_size, stat.st_mtime_ns)
        assert cached is not None
        assert cached.content_hash == deck.content_hash
        assert cached.slides == deck.slides
        # Invalidated when size or mtime_ns changes
        assert cache.get_deck(pptx_path, stat.st_size + 1, stat.st_mtime_ns) is None
        assert cache.get_deck(pptx_path, stat.st_size, stat.st_mtime_ns + 1) is None


def test_error_deck_is_not_cached(tmp_path: Path) -> None:
    db_path = tmp_path / "cache.db"
    bad_path = tmp_path / "bad.pptx"
    bad_path.write_bytes(b"corrupt")
    stat = bad_path.stat()
    bad_deck = DeckIndex(path=bad_path, error="bad zip")

    with IndexCache(db_path) as cache:
        cache.put_deck(bad_deck, stat.st_size, stat.st_mtime_ns)
        assert cache.get_deck(bad_path, stat.st_size, stat.st_mtime_ns) is None


def test_pair_cache_stores_and_reconstructs_slide_diffs(tmp_path: Path) -> None:
    db_path = tmp_path / "cache.db"
    t_path = make_pptx(tmp_path / "t.pptx", [["Intro"], ["Budget 2026"], ["Extra"]])
    r_path = make_pptx(tmp_path / "r.pptx", [["Intro"], ["Budget 2025"]])
    t_deck = index_pptx(t_path)
    r_deck = index_pptx(r_path)
    diffs = align_slides(t_deck.slides, r_deck.slides)
    sim = sum(d.similarity for d in diffs) / len(diffs)

    with IndexCache(db_path) as cache:
        assert cache.get_pair(t_deck, r_deck) is None
        cache.put_pair(t_deck.content_hash, r_deck.content_hash, sim, diffs)

    with IndexCache(db_path) as cache:
        cached = cache.get_pair(t_deck, r_deck)
        assert cached is not None
        cached_sim, cached_diffs = cached
        assert cached_sim == sim
        assert cached_diffs == diffs


def test_corrupt_cache_db_falls_back_gracefully(tmp_path: Path) -> None:
    db_path = tmp_path / "cache.db"
    db_path.write_bytes(b"not a sqlite database")
    deck_path = make_pptx(tmp_path / "deck.pptx", [["Slide 1"]])
    stat = deck_path.stat()
    deck = index_pptx(deck_path)

    with IndexCache(db_path) as cache:
        assert cache.get_deck(deck_path, stat.st_size, stat.st_mtime_ns) is None
        cache.put_deck(deck, stat.st_size, stat.st_mtime_ns)
