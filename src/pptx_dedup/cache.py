"""Persistent SQLite cache for PPTX deck indices and pairwise slide diffs."""

from __future__ import annotations

import json
import os
import sqlite3
from pathlib import Path
from typing import Any

from pptx_dedup.models import DeckIndex, DiffKind, SlideDiffItem, SlideSignature

SCHEMA_VERSION = 2


def default_cache_path() -> Path:
    """Return the platform-appropriate user cache database path."""
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        return Path(local_app_data) / "pptx-dedup" / "cache.db"
    return Path.home() / ".cache" / "pptx-dedup" / "cache.db"


def _serialize_deck(deck: DeckIndex) -> str:
    payload = {
        "raw_hash": deck.raw_hash,
        "content_hash": deck.content_hash,
        "slides": [
            {
                "index": s.index,
                "title": s.title,
                "lines": list(s.lines),
                "normalized_text": s.normalized_text,
                "media_hashes": list(s.media_hashes),
                "slide_hash": s.slide_hash,
            }
            for s in deck.slides
        ],
    }
    return json.dumps(payload, ensure_ascii=False)


def _deserialize_deck(path: Path, raw_json: str) -> DeckIndex:
    data: dict[str, Any] = json.loads(raw_json)
    slides = tuple(
        SlideSignature(
            index=int(s["index"]),
            title=str(s["title"]),
            lines=tuple(str(line) for line in s["lines"]),
            normalized_text=str(s["normalized_text"]),
            media_hashes=tuple(str(h) for h in s["media_hashes"]),
            slide_hash=str(s["slide_hash"]),
        )
        for s in data["slides"]
    )
    return DeckIndex(
        path=path,
        raw_hash=str(data["raw_hash"]),
        content_hash=str(data["content_hash"]),
        slides=slides,
    )


class IndexCache:
    """SQLite-backed cache for DeckIndex and pairwise SlideDiffItem results."""

    def __init__(self, db_path: Path | None = None) -> None:
        self.db_path = db_path or default_cache_path()
        self._conn: sqlite3.Connection | None = None
        try:
            self.db_path.parent.mkdir(parents=True, exist_ok=True)
            conn = sqlite3.connect(self.db_path)
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS deck_cache (
                    path TEXT PRIMARY KEY,
                    size INTEGER NOT NULL,
                    mtime_ns INTEGER NOT NULL,
                    schema_version INTEGER NOT NULL,
                    payload TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS pair_cache (
                    target_hash TEXT NOT NULL,
                    ref_hash TEXT NOT NULL,
                    schema_version INTEGER NOT NULL,
                    similarity REAL NOT NULL,
                    payload TEXT NOT NULL,
                    PRIMARY KEY (target_hash, ref_hash, schema_version)
                )
                """
            )
            conn.commit()
            self._conn = conn
        except (OSError, sqlite3.Error):
            self._conn = None

    def __enter__(self) -> IndexCache:
        return self

    def __exit__(self, *_exc: object) -> None:
        self.close()

    def close(self) -> None:
        """Commit any pending writes and close the database connection."""
        if self._conn is not None:
            try:
                self._conn.commit()
                self._conn.close()
            except sqlite3.Error:
                pass
            finally:
                self._conn = None

    def get_deck(self, path: Path, size: int, mtime_ns: int) -> DeckIndex | None:
        """Return a cached DeckIndex if size and mtime_ns match, else None."""
        if self._conn is None:
            return None
        try:
            row = self._conn.execute(
                """
                SELECT size, mtime_ns, schema_version, payload
                FROM deck_cache
                WHERE path = ?
                """,
                (str(path.resolve()),),
            ).fetchone()
            if row is None:
                return None
            row_size, row_mtime_ns, row_version, payload = row
            if row_size != size or row_mtime_ns != mtime_ns or row_version != SCHEMA_VERSION:
                return None
            return _deserialize_deck(path, payload)
        except (sqlite3.Error, json.JSONDecodeError, KeyError, TypeError, ValueError):
            return None

    def put_deck(self, deck: DeckIndex, size: int, mtime_ns: int) -> None:
        """Store a valid DeckIndex in the cache; ignores invalid/error decks."""
        if self._conn is None or not deck.is_valid:
            return
        try:
            payload = _serialize_deck(deck)
            self._conn.execute(
                """
                INSERT OR REPLACE INTO deck_cache (path, size, mtime_ns, schema_version, payload)
                VALUES (?, ?, ?, ?, ?)
                """,
                (str(deck.path.resolve()), size, mtime_ns, SCHEMA_VERSION, payload),
            )
            self._conn.commit()
        except sqlite3.Error:
            pass

    def get_pair(
        self,
        target: DeckIndex,
        reference: DeckIndex,
    ) -> tuple[float, tuple[SlideDiffItem, ...]] | None:
        """Return cached (similarity, slide_diffs) for two content hashes, else None."""
        if self._conn is None:
            return None
        try:
            row = self._conn.execute(
                """
                SELECT similarity, payload
                FROM pair_cache
                WHERE target_hash = ? AND ref_hash = ? AND schema_version = ?
                """,
                (target.content_hash, reference.content_hash, SCHEMA_VERSION),
            ).fetchone()
            if row is None:
                return None
            similarity, payload = row
            t_by_idx = {s.index: s for s in target.slides}
            r_by_idx = {s.index: s for s in reference.slides}
            raw_items: list[list[Any]] = json.loads(payload)
            diffs: list[SlideDiffItem] = []
            for kind, t_idx, r_idx, item_sim in raw_items:
                t_slide = t_by_idx[int(t_idx)] if t_idx is not None else None
                r_slide = r_by_idx[int(r_idx)] if r_idx is not None else None
                kind_typed: DiffKind = kind
                diffs.append(SlideDiffItem(kind_typed, t_slide, r_slide, float(item_sim)))
            return float(similarity), tuple(diffs)
        except (sqlite3.Error, json.JSONDecodeError, KeyError, TypeError, ValueError):
            return None

    def put_pair(
        self,
        target_hash: str,
        ref_hash: str,
        similarity: float,
        slide_diffs: tuple[SlideDiffItem, ...],
    ) -> None:
        """Store pairwise similarity and aligned slide diffs in the cache."""
        if self._conn is None:
            return
        try:
            raw_items = [
                [
                    item.kind,
                    item.target_slide.index if item.target_slide is not None else None,
                    item.ref_slide.index if item.ref_slide is not None else None,
                    item.similarity,
                ]
                for item in slide_diffs
            ]
            payload = json.dumps(raw_items)
            self._conn.execute(
                """
                INSERT OR REPLACE INTO pair_cache (
                    target_hash, ref_hash, schema_version, similarity, payload
                )
                VALUES (?, ?, ?, ?, ?)
                """,
                (target_hash, ref_hash, SCHEMA_VERSION, similarity, payload),
            )
        except sqlite3.Error:
            pass
