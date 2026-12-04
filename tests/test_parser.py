"""Unit tests for pptx_dedup.parser."""

from __future__ import annotations

import zipfile
from pathlib import Path

from pptx_dedup.parser import index_pptx

_DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_PRES_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def _slide_xml(paragraphs: list[str]) -> str:
    p_blocks = "".join(
        f"<a:p><a:r><a:t>{text}</a:t></a:r></a:p>" for text in paragraphs
    )
    return (
        f'<?xml version="1.0" encoding="UTF-8"?>'
        f'<p:sld xmlns:a="{_DRAWING_NS}" xmlns:p="{_PRES_NS}">'
        f"<p:cSld><p:spTree><p:sp><p:txBody>{p_blocks}</p:txBody></p:sp></p:spTree></p:cSld>"
        f"</p:sld>"
    )


def make_pptx(
    path: Path,
    slides: list[list[str]],
    *,
    core_xml: str = "<cp:coreProperties>v1</cp:coreProperties>",
    media: dict[str, bytes] | None = None,
    slide_media_refs: dict[int, list[str]] | None = None,
    compress_type: int = zipfile.ZIP_DEFLATED,
) -> Path:
    """Create a minimal valid .pptx archive for testing."""
    with zipfile.ZipFile(path, "w", compression=compress_type) as zf:
        zf.writestr("docProps/core.xml", core_xml)
        zf.writestr("[Content_Types].xml", "<Types/>")

        rel_entries = []
        sld_ids = []
        for idx, paragraphs in enumerate(slides, start=1):
            zf.writestr(f"ppt/slides/slide{idx}.xml", _slide_xml(paragraphs))
            rid = f"rId{idx}"
            rel_entries.append(
                f'<Relationship Id="{rid}" Type="slide" Target="slides/slide{idx}.xml"/>'
            )
            sld_ids.append(f'<p:sldId id="{255 + idx}" r:id="{rid}"/>')

            if slide_media_refs and idx in slide_media_refs:
                s_rels = "".join(
                    f'<Relationship Id="rM{m_i}" Type="image" Target="../media/{m_name}"/>'
                    for m_i, m_name in enumerate(slide_media_refs[idx], start=1)
                )
                zf.writestr(
                    f"ppt/slides/_rels/slide{idx}.xml.rels",
                    f'<Relationships xmlns="{_PKG_REL_NS}">{s_rels}</Relationships>',
                )

        zf.writestr(
            "ppt/_rels/presentation.xml.rels",
            f'<Relationships xmlns="{_PKG_REL_NS}">{"".join(rel_entries)}</Relationships>',
        )
        zf.writestr(
            "ppt/presentation.xml",
            f'<p:presentation xmlns:p="{_PRES_NS}" xmlns:r="{_REL_NS}">'
            f"<p:sldIdLst>{''.join(sld_ids)}</p:sldIdLst></p:presentation>",
        )
        if media:
            for name, payload in media.items():
                zf.writestr(f"ppt/media/{name}", payload)
    return path


def test_metadata_and_compression_changes_keep_same_content_hash(tmp_path: Path) -> None:
    a = make_pptx(
        tmp_path / "a.pptx",
        [["Intro", "Bullet 1"], ["Conclusion"]],
        core_xml="<cp:coreProperties><dcterms:modified>2026-01-01</dcterms:modified></cp:coreProperties>",
        compress_type=zipfile.ZIP_STORED,
    )
    b = make_pptx(
        tmp_path / "b.pptx",
        [["Intro", "Bullet 1"], ["Conclusion"]],
        core_xml="<cp:coreProperties><dcterms:modified>2026-12-04</dcterms:modified></cp:coreProperties>",
        compress_type=zipfile.ZIP_DEFLATED,
    )

    idx_a = index_pptx(a)
    idx_b = index_pptx(b)

    assert idx_a.is_valid and idx_b.is_valid
    assert idx_a.raw_hash != idx_b.raw_hash
    assert idx_a.content_hash == idx_b.content_hash
    assert len(idx_a.slides) == 2
    assert idx_a.slides[0].lines == ("Intro", "Bullet 1")


def test_media_hashes_captured_per_slide(tmp_path: Path) -> None:
    deck = make_pptx(
        tmp_path / "media.pptx",
        [[], ["Slide 2"]],
        media={"img1.png": b"fake-png-bytes"},
        slide_media_refs={1: ["img1.png"]},
    )

    idx = index_pptx(deck)
    assert idx.is_valid
    assert idx.slides[0].title == "(No text)"
    assert len(idx.slides[0].media_hashes) == 1
    assert idx.slides[1].media_hashes == ()


def test_corrupt_pptx_returns_non_fatal_error(tmp_path: Path) -> None:
    bad = tmp_path / "corrupt.pptx"
    bad.write_bytes(b"not a zip archive at all")

    idx = index_pptx(bad)
    assert not idx.is_valid
    assert idx.error is not None
    assert idx.slides == ()


def test_unicode_nfkc_and_zero_width_chars_are_normalized(tmp_path: Path) -> None:
    a = make_pptx(tmp_path / "a.pptx", [["Cafe\u0301\u200b  123"]])
    b = make_pptx(tmp_path / "b.pptx", [["Café 123"]])

    idx_a = index_pptx(a)
    idx_b = index_pptx(b)
    assert idx_a.slides[0].slide_hash == idx_b.slides[0].slide_hash
