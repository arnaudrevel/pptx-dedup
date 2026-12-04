"""PPTX archive normalization, text/media extraction, and fingerprinting."""

from __future__ import annotations

import hashlib
import io
import posixpath
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from pptx_dedup.models import DeckIndex, SlideSignature

_SLIDE_RE = re.compile(r"^ppt/slides/slide(\d+)\.xml$")
_ZERO_WIDTH_TRANS = str.maketrans("", "", "\u200b\u200c\u200d\ufeff\xad")
_CONTENT_PREFIXES = (
    "ppt/slides/",
    "ppt/media/",
    "ppt/notesSlides/",
)


def _local_name(tag: str) -> str:
    """Return the XML local tag name without namespace."""
    if "}" in tag:
        return tag.rsplit("}", 1)[1]
    return tag


def _sha256_file(path: Path) -> str:
    """Compute raw SHA-256 hex digest of a file."""
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _extract_slide_lines(xml_bytes: bytes) -> tuple[str, ...]:
    """Extract non-empty paragraph lines from a slide XML payload."""
    root = ET.fromstring(xml_bytes)
    lines: list[str] = []
    for elem in root.iter():
        if _local_name(elem.tag) == "p":
            parts = [
                node.text
                for node in elem.iter()
                if _local_name(node.tag) == "t" and node.text
            ]
            raw = unicodedata.normalize("NFKC", "".join(parts)).translate(_ZERO_WIDTH_TRANS)
            paragraph = " ".join(raw.split())
            if paragraph:
                lines.append(paragraph)
    return tuple(lines)


def _ordered_slide_entries(zf: zipfile.ZipFile) -> list[str]:
    """Return slide XML member names in presentation order."""
    names = set(zf.namelist())
    slide_names = [n for n in names if _SLIDE_RE.match(n)]
    slide_names.sort(key=lambda n: int(_SLIDE_RE.match(n).group(1)))  # type: ignore[union-attr]

    pres_path = "ppt/presentation.xml"
    rels_path = "ppt/_rels/presentation.xml.rels"
    if pres_path not in names or rels_path not in names:
        return slide_names

    try:
        rels_root = ET.fromstring(zf.read(rels_path))
        rid_to_target: dict[str, str] = {}
        for rel in rels_root:
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target")
            if rid and target:
                resolved = posixpath.normpath(posixpath.join("ppt", target))
                rid_to_target[rid] = resolved

        pres_root = ET.fromstring(zf.read(pres_path))
        ordered: list[str] = []
        seen: set[str] = set()
        for elem in pres_root.iter():
            if _local_name(elem.tag) == "sldId":
                rid = next(
                    (v for k, v in elem.attrib.items() if _local_name(k) == "id"),
                    None,
                )
                if rid and rid in rid_to_target:
                    target = rid_to_target[rid]
                    if target in names and target not in seen:
                        ordered.append(target)
                        seen.add(target)

        if ordered:
            # Append any orphan slide XMLs not referenced in presentation.xml
            for name in slide_names:
                if name not in seen:
                    ordered.append(name)
            return ordered
    except ET.ParseError:
        pass

    return slide_names


def _slide_media_hashes(
    zf: zipfile.ZipFile,
    slide_member: str,
    media_hashes: dict[str, str],
    names: set[str],
) -> tuple[str, ...]:
    """Return sorted SHA-256 hashes of media files referenced by a slide."""
    slide_dir = posixpath.dirname(slide_member)
    slide_file = posixpath.basename(slide_member)
    rels_member = posixpath.join(slide_dir, "_rels", f"{slide_file}.rels")
    if rels_member not in names:
        return ()

    try:
        rels_root = ET.fromstring(zf.read(rels_member))
    except ET.ParseError:
        return ()

    found: list[str] = []
    for rel in rels_root:
        target = rel.attrib.get("Target")
        if not target:
            continue
        resolved = posixpath.normpath(posixpath.join(slide_dir, target))
        if resolved in media_hashes:
            found.append(media_hashes[resolved])
    return tuple(sorted(found))


def index_pptx(path: Path) -> DeckIndex:
    """Index a .pptx file into a DeckIndex; captures errors non-fatally."""
    try:
        raw_bytes = path.read_bytes()
        raw_hash = hashlib.sha256(raw_bytes).hexdigest()
        with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
            names = set(zf.namelist())

            # Normalized archive content hash (excludes docProps/*, [Content_Types].xml, ZIP metadata)
            content_digest = hashlib.sha256()
            relevant_entries = sorted(
                n for n in names if n.startswith(_CONTENT_PREFIXES) and not n.endswith("/")
            )
            media_hashes: dict[str, str] = {}
            for entry in relevant_entries:
                data = zf.read(entry)
                content_digest.update(entry.encode("utf-8"))
                content_digest.update(b"\0")
                content_digest.update(data)
                content_digest.update(b"\0")
                if entry.startswith("ppt/media/"):
                    media_hashes[entry] = hashlib.sha256(data).hexdigest()

            content_hash = content_digest.hexdigest()

            slide_entries = _ordered_slide_entries(zf)
            slides: list[SlideSignature] = []
            for idx, slide_member in enumerate(slide_entries, start=1):
                lines = _extract_slide_lines(zf.read(slide_member))
                normalized_text = "\n".join(line.lower() for line in lines)
                title = lines[0][:80] if lines else "(No text)"
                slide_media = _slide_media_hashes(zf, slide_member, media_hashes, names)

                sig_digest = hashlib.sha256()
                sig_digest.update(normalized_text.encode("utf-8"))
                sig_digest.update(b"\0")
                sig_digest.update(",".join(slide_media).encode("utf-8"))

                slides.append(
                    SlideSignature(
                        index=idx,
                        title=title,
                        lines=lines,
                        normalized_text=normalized_text,
                        media_hashes=slide_media,
                        slide_hash=sig_digest.hexdigest(),
                    )
                )

        return DeckIndex(
            path=path,
            raw_hash=raw_hash,
            content_hash=content_hash,
            slides=tuple(slides),
        )
    except (OSError, zipfile.BadZipFile, ET.ParseError, KeyError, RuntimeError) as exc:
        return DeckIndex(path=path, error=str(exc))
