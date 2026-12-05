"""Self-contained interactive HTML report generator for PPTX comparisons."""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path
from typing import Any

from pptx_dedup.comparator import diff_inline_tokens
from pptx_dedup.models import ComparisonResult, DeckIndex, SlideDiffItem


def _safe_uri(path: Path) -> str:
    try:
        return path.resolve().as_uri()
    except ValueError:
        return ""


def _serialize_slide_diff(item: SlideDiffItem) -> dict[str, Any]:
    if item.kind == "equal":
        assert item.target_slide is not None and item.ref_slide is not None
        return {
            "kind": "equal",
            "targetIndex": item.target_slide.index,
            "refIndex": item.ref_slide.index,
            "title": item.target_slide.title,
            "similarity": 1.0,
        }

    if item.kind == "added":
        assert item.target_slide is not None
        return {
            "kind": "added",
            "targetIndex": item.target_slide.index,
            "refIndex": None,
            "similarity": 0.0,
            "targetLines": list(item.target_slide.lines),
        }

    if item.kind == "removed":
        assert item.ref_slide is not None
        return {
            "kind": "removed",
            "targetIndex": None,
            "refIndex": item.ref_slide.index,
            "similarity": 0.0,
            "refLines": list(item.ref_slide.lines),
        }

    assert item.target_slide is not None and item.ref_slide is not None
    t_body = "\n".join(item.target_slide.lines) or "(Pas de texte)"
    r_body = "\n".join(item.ref_slide.lines) or "(Pas de texte)"
    t_seg, r_seg = diff_inline_tokens(t_body, r_body)
    return {
        "kind": "modified",
        "targetIndex": item.target_slide.index,
        "refIndex": item.ref_slide.index,
        "similarity": item.similarity,
        "mediaOnly": t_body.lower() == r_body.lower(),
        "targetTokens": [[k, text] for k, text in t_seg],
        "refTokens": [[k, text] for k, text in r_seg],
    }


def build_report_payload(
    results: list[ComparisonResult],
    *,
    threshold: float,
    total_files: int,
    is_multi_dir: bool = False,
    invalid_decks: list[DeckIndex] | None = None,
    previews_by_hash: dict[str, dict[int, str]] | None = None,
    preview_warnings: list[str] | None = None,
) -> dict[str, Any]:
    """Build a JSON-serializable report payload from comparison results."""
    preview_map = previews_by_hash or {}
    previews: dict[str, dict[str, str]] = {}
    pairs_data: list[dict[str, Any]] = []
    for idx, res in enumerate(results, start=1):
        t_hash = res.target.content_hash
        r_hash = res.reference.content_hash
        if t_hash not in previews and t_hash in preview_map:
            previews[t_hash] = {str(k): v for k, v in preview_map[t_hash].items()}
        if r_hash not in previews and r_hash in preview_map:
            previews[r_hash] = {str(k): v for k, v in preview_map[r_hash].items()}
        pairs_data.append(
            {
                "id": idx,
                "matchKind": res.match_kind,
                "similarity": res.similarity,
                "addedCount": res.added_count,
                "removedCount": res.removed_count,
                "modifiedCount": res.modified_count,
                "equalCount": res.equal_count,
                "targetHash": t_hash,
                "refHash": r_hash,
                "target": {
                    "name": res.target.path.name,
                    "path": str(res.target.path),
                    "uri": _safe_uri(res.target.path),
                    "slideCount": len(res.target.slides),
                },
                "reference": {
                    "name": res.reference.path.name,
                    "path": str(res.reference.path),
                    "uri": _safe_uri(res.reference.path),
                    "slideCount": len(res.reference.slides),
                },
                "slideDiffs": [_serialize_slide_diff(item) for item in res.slide_diffs],
            }
        )

    warnings = [
        {"path": str(deck.path), "error": deck.error or "Unknown error"}
        for deck in (invalid_decks or [])
    ]

    return {
        "generatedAt": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "threshold": threshold,
        "totalFiles": total_files,
        "isMultiDir": is_multi_dir,
        "warnings": warnings,
        "previewWarnings": preview_warnings or [],
        "previews": previews,
        "pairs": pairs_data,
    }


_HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>PPTX Dedup — Comparaison côte à côte</title>
<style>
  :root {
    --bg: #0f172a;
    --surface: #1e293b;
    --surface-2: #273449;
    --border: #334155;
    --text: #e2e8f0;
    --muted: #94a3b8;
    --accent: #38bdf8;
    --green-bg: rgba(34, 197, 94, 0.16);
    --green-fg: #86efac;
    --red-bg: rgba(239, 68, 68, 0.18);
    --red-fg: #fca5a5;
    --yellow-bg: rgba(234, 179, 8, 0.16);
    --yellow-fg: #fde047;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
    background: var(--bg);
    color: var(--text);
    height: 100vh;
    display: flex;
    flex-direction: column;
  }
  header {
    padding: 12px 20px;
    background: var(--surface);
    border-bottom: 1px solid var(--border);
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 16px;
    flex-wrap: wrap;
  }
  header h1 { margin: 0; font-size: 16px; font-weight: 600; color: var(--accent); }
  .header-right { display: flex; align-items: center; gap: 12px; flex-wrap: wrap; }
  .stats { font-size: 13px; color: var(--muted); }
  .export-btn {
    padding: 7px 12px;
    border-radius: 6px;
    border: 1px solid rgba(239, 68, 68, 0.5);
    background: var(--red-bg);
    color: var(--red-fg);
    font-size: 12px;
    font-weight: 600;
    cursor: pointer;
  }
  .export-btn:disabled { opacity: 0.45; cursor: not-allowed; }
  .file-actions { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }
  .mark-btn, .link-btn {
    padding: 4px 10px;
    font-size: 11px;
    border-radius: 5px;
    border: 1px solid var(--border);
    background: var(--bg);
    color: var(--text);
    cursor: pointer;
  }
  .mark-btn:disabled, .link-btn:disabled {
    opacity: 0.45;
    cursor: not-allowed;
  }
  .mark-btn.marked {
    background: var(--red-bg);
    border-color: rgba(239, 68, 68, 0.6);
    color: var(--red-fg);
    font-weight: 600;
  }
  .link-btn.marked {
    background: rgba(56, 189, 248, 0.16);
    border-color: rgba(56, 189, 248, 0.6);
    color: var(--accent);
    font-weight: 600;
  }
  .protected-tag { font-size: 11px; color: var(--muted); font-style: italic; }
  .badge-trash { background: var(--red-bg); color: var(--red-fg); }
  .badge-link { background: rgba(56, 189, 248, 0.16); color: var(--accent); }
  .layout {
    flex: 1;
    display: grid;
    grid-template-columns: 360px 1fr;
    min-height: 0;
  }
  .sidebar {
    border-right: 1px solid var(--border);
    background: var(--surface);
    display: flex;
    flex-direction: column;
    min-height: 0;
  }
  .controls {
    padding: 12px;
    border-bottom: 1px solid var(--border);
    display: flex;
    flex-direction: column;
    gap: 8px;
  }
  .search-input {
    width: 100%;
    padding: 8px 10px;
    border-radius: 6px;
    border: 1px solid var(--border);
    background: var(--bg);
    color: var(--text);
    font-size: 13px;
  }
  .filter-row { display: flex; gap: 6px; }
  .filter-btn {
    flex: 1;
    padding: 6px 8px;
    border-radius: 6px;
    border: 1px solid var(--border);
    background: var(--bg);
    color: var(--muted);
    font-size: 12px;
    cursor: pointer;
  }
  .filter-btn.active {
    background: var(--accent);
    color: #0f172a;
    border-color: var(--accent);
    font-weight: 600;
  }
  .pair-list {
    flex: 1;
    overflow-y: auto;
    padding: 8px;
    display: flex;
    flex-direction: column;
    gap: 6px;
  }
  .pair-card {
    padding: 10px 12px;
    border-radius: 8px;
    border: 1px solid var(--border);
    background: var(--bg);
    cursor: pointer;
    text-align: left;
    color: var(--text);
    width: 100%;
  }
  .pair-card:hover { border-color: var(--accent); }
  .pair-card.active {
    border-color: var(--accent);
    background: var(--surface-2);
  }
  .pair-top {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 6px;
    gap: 8px;
  }
  .badge {
    font-size: 11px;
    font-weight: 600;
    padding: 2px 7px;
    border-radius: 999px;
  }
  .badge-exact { background: var(--green-bg); color: var(--green-fg); }
  .badge-near { background: var(--yellow-bg); color: var(--yellow-fg); }
  .sim-score { font-size: 13px; font-weight: 700; }
  .pair-names { font-size: 12px; line-height: 1.4; word-break: break-word; }
  .pair-deltas { font-size: 11px; color: var(--muted); margin-top: 4px; }
  .load-more-btn {
    padding: 8px 12px;
    border-radius: 8px;
    border: 1px dashed var(--border);
    background: var(--surface);
    color: var(--accent);
    font-size: 12px;
    font-weight: 600;
    cursor: pointer;
    width: 100%;
    text-align: center;
  }
  .load-more-btn:hover { border-color: var(--accent); background: var(--surface-2); }
  .detail {
    overflow-y: auto;
    padding: 20px;
    display: flex;
    flex-direction: column;
    gap: 16px;
  }
  .detail-header {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 14px 16px;
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 14px;
  }
  .file-box { display: flex; flex-direction: column; gap: 6px; min-width: 0; }
  .file-label { font-size: 11px; text-transform: uppercase; letter-spacing: 0.04em; color: var(--muted); }
  .file-link {
    color: var(--accent);
    font-size: 13px;
    word-break: break-all;
    text-decoration: none;
  }
  .file-link:hover { text-decoration: underline; }
  .copy-btn {
    align-self: flex-start;
    padding: 4px 10px;
    font-size: 11px;
    border-radius: 5px;
    border: 1px solid var(--border);
    background: var(--bg);
    color: var(--text);
    cursor: pointer;
  }
  .copy-btn:hover { border-color: var(--accent); }
  .toolbar {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 12px;
    flex-wrap: wrap;
    font-size: 13px;
    color: var(--muted);
  }
  .toolbar-toggles { display: flex; gap: 16px; align-items: center; flex-wrap: wrap; }
  .toolbar label { display: flex; align-items: center; gap: 6px; cursor: pointer; }
  .slide-grid { display: flex; flex-direction: column; gap: 10px; }
  .slide-row {
    display: grid;
    grid-template-columns: 96px 1fr 1fr;
    gap: 10px;
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 10px 12px;
  }
  .slide-row.equal { opacity: 0.72; }
  .slide-meta {
    font-size: 12px;
    font-weight: 600;
    color: var(--muted);
    display: flex;
    flex-direction: column;
    justify-content: center;
    align-items: center;
    text-align: center;
    border-right: 1px solid var(--border);
    padding-right: 8px;
  }
  .slide-col {
    font-size: 13px;
    line-height: 1.5;
    white-space: pre-wrap;
    word-break: break-word;
    padding: 8px 10px;
    border-radius: 6px;
    background: var(--bg);
  }
  .slide-col.added { background: var(--green-bg); border: 1px solid rgba(34, 197, 94, 0.35); }
  .slide-col.removed { background: var(--red-bg); border: 1px solid rgba(239, 68, 68, 0.35); }
  .slide-col.empty { color: var(--muted); font-style: italic; }
  .diff-del { background: rgba(239, 68, 68, 0.35); color: #fecaca; padding: 1px 2px; border-radius: 3px; text-decoration: line-through; }
  .diff-ins { background: rgba(34, 197, 94, 0.35); color: #bbf7d0; padding: 1px 2px; border-radius: 3px; }
  .slide-thumb {
    display: block;
    width: 100%;
    height: auto;
    border-radius: 6px;
    border: 1px solid var(--border);
    margin-bottom: 8px;
    cursor: zoom-in;
    background: #fff;
  }
  .zoom-modal {
    position: fixed;
    inset: 0;
    background: rgba(15, 23, 42, 0.9);
    display: none;
    align-items: center;
    justify-content: center;
    padding: 24px;
    z-index: 1000;
    cursor: zoom-out;
  }
  .zoom-modal.open { display: flex; }
  .zoom-modal img {
    max-width: 94vw;
    max-height: 92vh;
    border-radius: 8px;
    box-shadow: 0 20px 60px rgba(0, 0, 0, 0.6);
    background: #fff;
  }
  .empty-state {
    margin: auto;
    text-align: center;
    color: var(--muted);
    max-width: 420px;
    line-height: 1.6;
  }
  .warning-box {
    background: var(--yellow-bg);
    border: 1px solid rgba(234, 179, 8, 0.4);
    color: var(--yellow-fg);
    padding: 10px 14px;
    border-radius: 8px;
    font-size: 12px;
  }
  .warning-box summary {
    cursor: pointer;
    font-weight: 600;
  }
  .warning-list {
    margin: 8px 0 0 18px;
    padding: 0;
    line-height: 1.5;
    word-break: break-word;
  }
</style>
</head>
<body>
<header>
  <h1>PPTX Dedup — Comparaison visuelle</h1>
  <div class="header-right">
    <div class="stats" id="header-stats"></div>
    <button type="button" id="export-cleanup-btn" class="export-btn" disabled>Télécharger cleanup-pptx.ps1 (0)</button>
  </div>
</header>
<div class="layout">
  <aside class="sidebar">
    <div class="controls">
      <input type="search" id="search-input" class="search-input" placeholder="Filtrer par nom ou chemin...">
      <div class="filter-row">
        <button class="filter-btn active" data-filter="all">Tous</button>
        <button class="filter-btn" data-filter="exact">Clones</button>
        <button class="filter-btn" data-filter="near">Quasi-doublons</button>
      </div>
    </div>
    <div class="pair-list" id="pair-list"></div>
  </aside>
  <main class="detail" id="detail-pane"></main>
</div>
<div class="zoom-modal" id="zoom-modal"><img id="zoom-img" alt="Aperçu slide"></div>

<script id="report-data" type="application/json">__REPORT_JSON__</script>
<script>
(function () {
  const data = JSON.parse(document.getElementById("report-data").textContent);
  const statsEl = document.getElementById("header-stats");
  const listEl = document.getElementById("pair-list");
  const detailEl = document.getElementById("detail-pane");
  const searchEl = document.getElementById("search-input");
  const exportBtn = document.getElementById("export-cleanup-btn");
  const zoomModal = document.getElementById("zoom-modal");
  const zoomImg = document.getElementById("zoom-img");
  const filterBtns = Array.from(document.querySelectorAll(".filter-btn"));

  zoomModal.addEventListener("click", () => zoomModal.classList.remove("open"));
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") zoomModal.classList.remove("open");
  });

  const PAGE_SIZE = 100;
  let activeFilter = "all";
  let searchQuery = "";
  let selectedId = data.pairs.length ? data.pairs[0].id : null;
  let showEqualSlides = false;
  let showPreviews = true;
  let currentPairs = [];
  let renderedCount = 0;
  let loadMoreBtn = null;
  let searchTimer = null;
  const markedActions = new Map();
  const pairById = new Map(data.pairs.map(p => [p.id, p]));
  const cardById = new Map();

  function getPreviewUri(hash, slideIndex) {
    if (!hash || slideIndex == null || !data.previews) return null;
    const deckMap = data.previews[hash];
    return deckMap ? (deckMap[String(slideIndex)] || null) : null;
  }

  function isLinkTarget(path) {
    for (const entry of markedActions.values()) {
      if (entry.action === "link" && entry.orig === path) return true;
    }
    return false;
  }

  function updateExportButton() {
    exportBtn.textContent = "Télécharger cleanup-pptx.ps1 (" + markedActions.size + ")";
    exportBtn.disabled = markedActions.size === 0;
  }

  exportBtn.addEventListener("click", () => {
    if (!markedActions.size) return;
    const deleteLines = [];
    const linkLines = [];
    for (const [dupPath, entry] of markedActions.entries()) {
      const escDup = dupPath.replace(/'/g, "''");
      if (entry.action === "link") {
        const escOrig = entry.orig.replace(/'/g, "''");
        linkLines.push("    @{ Dup = '" + escDup + "'; Orig = '" + escOrig + "' }");
      } else {
        deleteLines.push("    '" + escDup + "'");
      }
    }
    const lines = [
      "Add-Type -AssemblyName Microsoft.VisualBasic",
      "$ErrorActionPreference = 'Stop'",
      "$linkEntries = @(",
      linkLines.join(",\\r\\n"),
      ")",
      "$deleteFiles = @(",
      deleteLines.join(",\\r\\n"),
      ")",
      "if ($linkEntries.Count -gt 0) {",
      "    $ws = New-Object -ComObject WScript.Shell",
      "    foreach ($entry in $linkEntries) {",
      "        if (-not (Test-Path -LiteralPath $entry.Dup)) {",
      "            Write-Host ('Introuvable : ' + $entry.Dup) -ForegroundColor Yellow",
      "            continue",
      "        }",
      "        if (-not (Test-Path -LiteralPath $entry.Orig)) {",
      "            Write-Host ('Original introuvable, doublon conservé : ' + $entry.Orig) -ForegroundColor Red",
      "            continue",
      "        }",
      "        $lnkPath = $entry.Dup + '.lnk'",
      "        $sc = $ws.CreateShortcut($lnkPath)",
      "        $sc.TargetPath = $entry.Orig",
      "        $sc.WorkingDirectory = (Split-Path -Parent $entry.Orig)",
      "        $sc.Save()",
      "        if (-not (Test-Path -LiteralPath $lnkPath)) {",
      "            throw ('Échec création raccourci : ' + $lnkPath)",
      "        }",
      "        [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($entry.Dup, 'OnlyErrorDialogs', 'SendToRecycleBin')",
      "        Write-Host ('Lien créé et doublon envoyé à la Corbeille : ' + $lnkPath + ' -> ' + $entry.Orig) -ForegroundColor Cyan",
      "    }",
      "}",
      "foreach ($f in $deleteFiles) {",
      "    if (Test-Path -LiteralPath $f) {",
      "        [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($f, 'OnlyErrorDialogs', 'SendToRecycleBin')",
      "        Write-Host ('Envoyé à la Corbeille : ' + $f) -ForegroundColor Green",
      "    } else {",
      "        Write-Host ('Introuvable : ' + $f) -ForegroundColor Yellow",
      "    }",
      "}",
      ""
    ];
    const blob = new Blob(["\\ufeff" + lines.join("\\r\\n")], { type: "text/plain;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "cleanup-pptx.ps1";
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  });

  const exactCount = data.pairs.filter(p => p.matchKind !== "near_duplicate").length;
  const nearCount = data.pairs.filter(p => p.matchKind === "near_duplicate").length;
  statsEl.textContent =
    data.totalFiles + " fichier(s) · " +
    data.pairs.length + " paire(s) (" + exactCount + " clone(s), " + nearCount + " quasi-doublon(s)) · Seuil " +
    Math.round(data.threshold * 100) + "% · " + data.generatedAt;

  function filteredPairs() {
    const q = searchQuery.trim().toLowerCase();
    return data.pairs.filter(p => {
      if (activeFilter === "exact" && p.matchKind === "near_duplicate") return false;
      if (activeFilter === "near" && p.matchKind !== "near_duplicate") return false;
      if (!q) return true;
      return p.target.path.toLowerCase().includes(q) || p.reference.path.toLowerCase().includes(q);
    });
  }

  function makeEl(tag, className, text) {
    const el = document.createElement(tag);
    if (className) el.className = className;
    if (text !== undefined) el.textContent = text;
    return el;
  }

  function copyPath(btn, pathText) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(pathText).then(() => {
        btn.textContent = "Copié !";
        setTimeout(() => { btn.textContent = "Copier le chemin"; }, 1200);
      });
    }
  }

  function buildFileBox(labelText, info, otherInfo, canDelete) {
    const box = makeEl("div", "file-box");
    box.appendChild(makeEl("div", "file-label", labelText + " (" + info.slideCount + " slides)"));
    const link = makeEl("a", "file-link", info.path);
    if (info.uri) link.href = info.uri;
    box.appendChild(link);
    const actions = makeEl("div", "file-actions");
    const btn = makeEl("button", "copy-btn", "Copier le chemin");
    btn.type = "button";
    btn.addEventListener("click", () => copyPath(btn, info.path));
    actions.appendChild(btn);

    if (canDelete) {
      const current = markedActions.get(info.path);
      const isDelete = current && current.action === "delete";
      const isLinkHere = current && current.action === "link" && current.orig === otherInfo.path;
      const isLinkElsewhere = current && current.action === "link" && current.orig !== otherInfo.path;
      const blockedByOther = (!data.isMultiDir && markedActions.has(otherInfo.path)) || isLinkTarget(info.path);

      const markBtn = makeEl(
        "button",
        "mark-btn" + (isDelete ? " marked" : ""),
        isDelete ? "Marqué (Corbeille) ✓" : "Marquer pour la Corbeille"
      );
      markBtn.type = "button";
      markBtn.disabled = blockedByOther && !isDelete;
      markBtn.addEventListener("click", () => {
        if (isDelete) {
          markedActions.delete(info.path);
        } else {
          markedActions.set(info.path, { action: "delete", orig: null });
        }
        updateExportButton();
        renderList({ resetLimit: false });
        renderDetail();
      });
      actions.appendChild(markBtn);

      let linkLabel = "Remplacer par un lien (.lnk)";
      if (isLinkHere) {
        linkLabel = "Lien (.lnk) ✓";
      } else if (isLinkElsewhere) {
        const linkedName = current.orig.split(/[\\/]/).pop() || current.orig;
        linkLabel = "Lié vers " + linkedName + " (basculer)";
      }
      const linkBtn = makeEl(
        "button",
        "link-btn" + (isLinkHere ? " marked" : ""),
        linkLabel
      );
      linkBtn.type = "button";
      linkBtn.disabled = blockedByOther && !isLinkHere;
      linkBtn.addEventListener("click", () => {
        if (isLinkHere) {
          markedActions.delete(info.path);
        } else {
          markedActions.set(info.path, { action: "link", orig: otherInfo.path });
        }
        updateExportButton();
        renderList({ resetLimit: false });
        renderDetail();
      });
      actions.appendChild(linkBtn);
    } else {
      actions.appendChild(makeEl("span", "protected-tag", "Référence protégée"));
    }

    box.appendChild(actions);
    return box;
  }

  function appendThumb(container, uri, altText) {
    if (!showPreviews || !uri) return;
    const img = makeEl("img", "slide-thumb");
    img.loading = "lazy";
    img.src = uri;
    img.alt = altText;
    img.addEventListener("click", () => {
      zoomImg.src = uri;
      zoomImg.alt = altText;
      zoomModal.classList.add("open");
    });
    container.appendChild(img);
  }

  function renderTokens(container, tokens) {
    for (const [kind, chunk] of tokens) {
      if (kind === "delete") {
        container.appendChild(makeEl("span", "diff-del", chunk));
      } else if (kind === "insert") {
        container.appendChild(makeEl("span", "diff-ins", chunk));
      } else {
        container.appendChild(document.createTextNode(chunk));
      }
    }
  }

  function buildWarningBox(summaryText, items) {
    const box = makeEl("div", "warning-box");
    const details = document.createElement("details");
    const summary = makeEl("summary", "", summaryText);
    details.appendChild(summary);
    const list = makeEl("ul", "warning-list");
    for (const item of items) {
      list.appendChild(makeEl("li", "", item));
    }
    details.appendChild(list);
    box.appendChild(details);
    return box;
  }

  function renderDetail() {
    detailEl.innerHTML = "";
    if (data.warnings && data.warnings.length) {
      const items = data.warnings.map(w => w.path + (w.error ? " — " + w.error : ""));
      detailEl.appendChild(
        buildWarningBox(
          data.warnings.length + " fichier(s) ignoré(s) (corrompus ou illisibles).",
          items
        )
      );
    }
    if (data.previewWarnings && data.previewWarnings.length) {
      detailEl.appendChild(
        buildWarningBox(
          "Aperçus PowerPoint indisponibles pour " + data.previewWarnings.length + " fichier(s) (affichage texte seul).",
          data.previewWarnings
        )
      );
    }

    const pair = selectedId != null ? pairById.get(selectedId) : null;
    if (!pair) {
      const msg = data.pairs.length
        ? "Aucune paire ne correspond au filtre actuel."
        : "Aucun doublon ou quasi-doublon détecté au-dessus du seuil.";
      detailEl.appendChild(makeEl("div", "empty-state", msg));
      return;
    }

    const header = makeEl("div", "detail-header");
    header.appendChild(buildFileBox("Cible", pair.target, pair.reference, true));
    header.appendChild(buildFileBox("Référence", pair.reference, pair.target, !data.isMultiDir));
    detailEl.appendChild(header);

    const toolbar = makeEl("div", "toolbar");
    const kindText = pair.matchKind === "near_duplicate"
      ? "Quasi-doublon · " + (pair.similarity * 100).toFixed(1) + "% (+" + pair.addedCount + " / -" + pair.removedCount + " / ~" + pair.modifiedCount + ")"
      : "Clone exact · 100.0% (" + pair.equalCount + " slides identiques)";
    toolbar.appendChild(makeEl("div", "", kindText));

    const toggles = makeEl("div", "toolbar-toggles");

    const previewLabel = makeEl("label");
    const previewCheckbox = document.createElement("input");
    previewCheckbox.type = "checkbox";
    previewCheckbox.checked = showPreviews;
    previewCheckbox.addEventListener("change", () => {
      showPreviews = previewCheckbox.checked;
      renderDetail();
    });
    previewLabel.appendChild(previewCheckbox);
    previewLabel.appendChild(document.createTextNode("Afficher les aperçus PNG"));
    toggles.appendChild(previewLabel);

    const toggleLabel = makeEl("label");
    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.checked = showEqualSlides;
    checkbox.addEventListener("change", () => {
      showEqualSlides = checkbox.checked;
      renderDetail();
    });
    toggleLabel.appendChild(checkbox);
    toggleLabel.appendChild(document.createTextNode("Afficher les slides identiques (" + pair.equalCount + ")"));
    toggles.appendChild(toggleLabel);

    toolbar.appendChild(toggles);
    detailEl.appendChild(toolbar);

    const grid = makeEl("div", "slide-grid");
    const visibleDiffs = pair.slideDiffs.filter(d => showEqualSlides || d.kind !== "equal");

    if (!visibleDiffs.length) {
      grid.appendChild(makeEl("div", "empty-state", "Toutes les slides sont identiques. Cochez « Afficher les slides identiques » pour les consulter."));
    }

    for (const d of visibleDiffs) {
      const row = makeEl("div", "slide-row " + d.kind);
      const meta = makeEl("div", "slide-meta");
      if (d.kind === "equal") {
        meta.textContent = "Slide " + d.targetIndex + " == " + d.refIndex;
        row.appendChild(meta);
        const leftCol = makeEl("div", "slide-col");
        appendThumb(leftCol, getPreviewUri(pair.targetHash, d.targetIndex), "Cible Slide " + d.targetIndex);
        leftCol.appendChild(document.createTextNode(d.title));
        const rightCol = makeEl("div", "slide-col");
        appendThumb(rightCol, getPreviewUri(pair.refHash, d.refIndex), "Référence Slide " + d.refIndex);
        rightCol.appendChild(document.createTextNode(d.title));
        row.appendChild(leftCol);
        row.appendChild(rightCol);
      } else if (d.kind === "added") {
        meta.textContent = "+ Slide " + d.targetIndex;
        row.appendChild(meta);
        const leftCol = makeEl("div", "slide-col added");
        appendThumb(leftCol, getPreviewUri(pair.targetHash, d.targetIndex), "Slide " + d.targetIndex);
        const leftText = (d.targetLines && d.targetLines.length) ? d.targetLines.join("\\n") : "(Pas de texte)";
        leftCol.appendChild(document.createTextNode(leftText));
        row.appendChild(leftCol);
        row.appendChild(makeEl("div", "slide-col empty", "(absent dans la référence)"));
      } else if (d.kind === "removed") {
        meta.textContent = "- Slide " + d.refIndex;
        row.appendChild(meta);
        row.appendChild(makeEl("div", "slide-col empty", "(absent dans la cible)"));
        const rightCol = makeEl("div", "slide-col removed");
        appendThumb(rightCol, getPreviewUri(pair.refHash, d.refIndex), "Slide " + d.refIndex);
        const rightText = (d.refLines && d.refLines.length) ? d.refLines.join("\\n") : "(Pas de texte)";
        rightCol.appendChild(document.createTextNode(rightText));
        row.appendChild(rightCol);
      } else {
        meta.textContent = "Slide " + d.targetIndex + " ~~ " + d.refIndex + "\\n(" + Math.round(d.similarity * 100) + "%)";
        row.appendChild(meta);
        const leftCol = makeEl("div", "slide-col");
        appendThumb(leftCol, getPreviewUri(pair.targetHash, d.targetIndex), "Cible Slide " + d.targetIndex);
        if (d.mediaOnly) {
          leftCol.appendChild(makeEl("div", "protected-tag", "Texte identique — médias différents"));
        }
        renderTokens(leftCol, d.targetTokens || []);
        const rightCol = makeEl("div", "slide-col");
        appendThumb(rightCol, getPreviewUri(pair.refHash, d.refIndex), "Référence Slide " + d.refIndex);
        if (d.mediaOnly) {
          rightCol.appendChild(makeEl("div", "protected-tag", "Texte identique — médias différents"));
        }
        renderTokens(rightCol, d.refTokens || []);
        row.appendChild(leftCol);
        row.appendChild(rightCol);
      }
      grid.appendChild(row);
    }
    detailEl.appendChild(grid);
  }

  function buildPairCard(p) {
    const btn = makeEl("button", "pair-card" + (p.id === selectedId ? " active" : ""));
    btn.type = "button";
    const top = makeEl("div", "pair-top");
    const badgeClass = p.matchKind === "near_duplicate" ? "badge badge-near" : "badge badge-exact";
    const badgeText = p.matchKind === "near_duplicate" ? "Quasi-doublon" : "Clone exact";
    top.appendChild(makeEl("span", badgeClass, badgeText));
    const tAct = markedActions.get(p.target.path);
    const rAct = markedActions.get(p.reference.path);
    if ((tAct && tAct.action === "delete") || (rAct && rAct.action === "delete")) {
      top.appendChild(makeEl("span", "badge badge-trash", "Corbeille"));
    }
    if ((tAct && tAct.action === "link" && tAct.orig === p.reference.path) || (rAct && rAct.action === "link" && rAct.orig === p.target.path)) {
      top.appendChild(makeEl("span", "badge badge-link", "Lien (.lnk)"));
    }
    top.appendChild(makeEl("span", "sim-score", (p.similarity * 100).toFixed(1) + "%"));
    btn.appendChild(top);
    btn.appendChild(makeEl("div", "pair-names", p.target.name + " ↔ " + p.reference.name));
    const delta = p.matchKind === "near_duplicate"
      ? "+" + p.addedCount + " / -" + p.removedCount + " / ~" + p.modifiedCount
      : p.equalCount + " slides identiques";
    btn.appendChild(makeEl("div", "pair-deltas", delta));
    btn.addEventListener("click", () => {
      if (selectedId === p.id) return;
      const prev = cardById.get(selectedId);
      if (prev) prev.classList.remove("active");
      selectedId = p.id;
      btn.classList.add("active");
      renderDetail();
    });
    return btn;
  }

  function appendPairBatch(batchSize) {
    if (loadMoreBtn) {
      loadMoreBtn.remove();
      loadMoreBtn = null;
    }
    const end = Math.min(renderedCount + (batchSize || PAGE_SIZE), currentPairs.length);
    const fragment = document.createDocumentFragment();
    for (let i = renderedCount; i < end; i++) {
      const p = currentPairs[i];
      const card = buildPairCard(p);
      cardById.set(p.id, card);
      fragment.appendChild(card);
    }
    listEl.appendChild(fragment);
    renderedCount = end;

    const remaining = currentPairs.length - renderedCount;
    if (remaining > 0) {
      loadMoreBtn = makeEl(
        "button",
        "load-more-btn",
        "Charger plus (" + remaining + " restante(s))"
      );
      loadMoreBtn.type = "button";
      loadMoreBtn.addEventListener("click", () => appendPairBatch(PAGE_SIZE));
      listEl.appendChild(loadMoreBtn);
    }
  }

  function renderList(opts) {
    const resetLimit = !opts || opts.resetLimit !== false;
    const targetCount = resetLimit ? PAGE_SIZE : Math.max(PAGE_SIZE, renderedCount);
    listEl.innerHTML = "";
    cardById.clear();
    loadMoreBtn = null;
    renderedCount = 0;
    currentPairs = filteredPairs();
    if (currentPairs.length && !currentPairs.some(p => p.id === selectedId)) {
      selectedId = currentPairs[0].id;
    } else if (!currentPairs.length) {
      selectedId = null;
    }
    appendPairBatch(targetCount);
    renderDetail();
  }

  filterBtns.forEach(btn => {
    btn.addEventListener("click", () => {
      activeFilter = btn.dataset.filter;
      filterBtns.forEach(b => b.classList.toggle("active", b === btn));
      renderList();
    });
  });

  searchEl.addEventListener("input", () => {
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
      searchQuery = searchEl.value;
      renderList();
    }, 150);
  });

  renderList();
})();
</script>
</body>
</html>
"""


def render_html_report(
    results: list[ComparisonResult],
    *,
    threshold: float,
    total_files: int,
    is_multi_dir: bool = False,
    invalid_decks: list[DeckIndex] | None = None,
    previews_by_hash: dict[str, dict[int, str]] | None = None,
    preview_warnings: list[str] | None = None,
) -> str:
    """Render a self-contained HTML report string."""
    payload = build_report_payload(
        results,
        threshold=threshold,
        total_files=total_files,
        is_multi_dir=is_multi_dir,
        invalid_decks=invalid_decks,
        previews_by_hash=previews_by_hash,
        preview_warnings=preview_warnings,
    )
    safe_json = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    return _HTML_TEMPLATE.replace("__REPORT_JSON__", safe_json)
