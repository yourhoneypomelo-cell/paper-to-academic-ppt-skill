"""PDF ingestion, vertical-first XY-cut column reordering, chrome stripping,
3-level selective OCR, structured table extraction, caption-anchored 300-DPI
hybrid vector figure cropping, auxiliary readers, and 4-state metadata audit.

All-English source code (P11/D5); runtime CJK paper tokens use ASCII \\uXXXX escapes.
Optional Tier-2 packages are imported lazily with deterministic fallback chains.
"""

from __future__ import annotations

import csv
import html.parser
import io
import json
import math
import pathlib
import re
import shutil
import statistics
import tempfile
import time
import xml.etree.ElementTree as ET
import zipfile
from typing import Any

from . import make_issue, sha256_bytes, sha256_file
from .runtime import run_subprocess_safe

OCR_PAGE_TIMEOUT_S = 18
OCR_TOTAL_BUDGET_S = 120

FIG_CAPTION_RE = re.compile(
    r"^\s*(?:(Extended\s+Data\s+Fig(?:ure)?\.?|Supplementary\s+Fig(?:ure)?\.?|"
    r"Figure|Fig\.?|Scheme|Algorithm|Chart|"
    r"\u9644\u56fe|\u56fe)\s*(S?\d+(?:\.\d+)?))\s*(?:[:.\uFF1A\u3002)\-])?\s*(.*)$",
    re.I,
)
TBL_CAPTION_RE = re.compile(
    r"^\s*(?:(Extended\s+Data\s+Table|Supplementary\s+Table|Table|Tab\.?|"
    r"\u9644\u8868|\u8868)\s*(S?\d+(?:\.\d+)?))\s*(?:[:.\uFF1A\u3002)\-])?\s*(.*)$",
    re.I,
)
EQ_RE = re.compile(r"\((S?\d+(?:\.\d+)?)\)\s*$")
SECTION_RE = re.compile(
    r"^\s*((?:\d+(?:\.\d+){0,3}|[IVX]{1,4}|[A-Z])\.?\s+[A-Z\u4e00-\u9fff][^\n]{1,90}|"
    r"(?:Abstract|Introduction|Related\s+Work|Background|Method(?:s|ology)?|"
    r"Experimental\s+Setup|Experiments?|Results?|Ablation(?:\s+Study)?|"
    r"Discussion|Limitations?|Conclusion(?:s)?|References|Appendix|"
    r"\u6458\u8981|\u5f15\u8a00|\u76f8\u5173\u5de5\u4f5c|\u65b9\u6cd5|\u5b9e\u9a8c|\u7ed3\u679c|\u8ba8\u8bba|\u5c40\u9650|\u7ed3\u8bba|\u53c2\u8003\u6587\u732e)\s*)$",
    re.I,
)
SUP_CITE_RE = re.compile(r"^[\[\(]?\d+(?:\s*[,;\u2013\u2014-]\s*\d+)*[\]\)]?$")
SUP_BASE_EXCLUDE_RE = re.compile(
    r"(?:10|\u00d7|e|\^|\b(?:m|cm|mm|km|nm|um|kg|g|mg|s|ms|h|L|mL|mol|K|R|x|y|z|n|k|d|p|t|2|v)|[\u03c7\u03c3\u03b1\u03b2])$",
    re.I,
)
GARBAGE_RE = re.compile(r"(?:\(cid:\d+\)|[\ufffd\ue000-\uf8ff])")
ARXIV_STAMP_RE = re.compile(r"(arxiv:|biorxiv|medrxiv|chemrxiv|preprint|doi:|submitted|confidential)", re.I)
CONTINUED_RE = re.compile(r"(\(cont(?:inued)?\.?\)|\u7eed\u8868|\u7eed\))", re.I)
GENERIC_DOMAIN_TOKENS = {"", "other", "general", "misc", "unknown", "n/a", "none", "\u5176\u4ed6", "\u7efc\u5408"}

DOMAIN_KEYWORDS: dict[str, set[str]] = {
    "machine_learning": {
        "neural", "transformer", "attention", "routing", "classification", "imagenet", "cifar",
        "accuracy", "gradient", "backpropagation", "epoch", "llm", "lora", "embedding", "gflops",
        "latency", "vit", "resnet", "benchmark", "dataset", "ablation", "f1", "token", "layer",
    },
    "quantum": {
        "qubit", "qubits", "quantum", "superconducting", "entanglement", "hamiltonian",
        "cryogenic", "bloch", "decoherence", "gate fidelity", "surface code", "ising", "spin",
    },
    "chemistry_catalysis": {
        "catalyst", "catalytic", "kinetics", "oxidation", "activation energy", "turnover",
        "tof", "mol", "kj/mol", "reactor", "adsorption", "desorption", "ceo2", "palladium",
        "molecule", "ligand", "yield", "synthesis", "spectroscopy", "ghsv", "xrd", "xps",
    },
    "materials_membrane": {
        "membrane", "polymer", "flux", "lmh", "bar", "rejection", "porosity", "tensile",
        "permeability", "nanoparticle", "alloy", "crystal", "sem", "tem", "substrate",
    },
    "biology_medicine": {
        "cell", "protein", "gene", "rna", "dna", "patient", "clinical", "cohort", "tumor",
        "assay", "mice", "expression", "pathway", "antibody", "kinase", "genome", "pcr",
    },
    "physics": {
        "photon", "laser", "plasma", "optics", "relativity", "boson", "fermion", "magnetic",
        "thermal", "lattice", "scattering", "wavelength", "amplitude", "electron",
    },
}


def parse_subpanel_set(caption: str) -> list[str]:
    """Extract declared subpanel letters such as (a)-(d), (a, b), A-C from a caption."""
    found: set[str] = set()
    # Range form: (a)-(d) or (a–c) or a-d
    for m in re.finditer(r"\(([a-zA-Z])\)\s*[\u2013\u2014\-~]\s*\(([a-zA-Z])\)", caption):
        a, b = m.group(1).lower(), m.group(2).lower()
        if ord(a) <= ord(b) and ord(b) - ord(a) <= 12:
            for c in range(ord(a), ord(b) + 1):
                found.add(chr(c))
    for m in re.finditer(r"\(([a-zA-Z])\s*[\u2013\u2014\-~]\s*([a-zA-Z])\)", caption):
        a, b = m.group(1).lower(), m.group(2).lower()
        if ord(a) <= ord(b) and ord(b) - ord(a) <= 12:
            for c in range(ord(a), ord(b) + 1):
                found.add(chr(c))
    # Explicit single tags: (a) ... (b) ...
    for m in re.finditer(r"(?:^|[\s,;:])\(([a-lA-L])\)(?=\s|$|[,;:.])", caption):
        found.add(m.group(1).lower())
    return sorted(found)


def _norm_header_key(text: str) -> str:
    return re.sub(r"\d+", "#", re.sub(r"\s+", " ", text.strip())).lower()


def _detect_chrome_lines(
    raw_pages: list[dict[str, Any]],
) -> tuple[list[list[dict[str, Any]]], list[list[dict[str, Any]]]]:
    """Separate body lines from page chrome (margin line numbers, rotated stamps,
    repeating headers/footers, standalone page numbers)."""
    n_pages = len(raw_pages)
    top_counts: dict[str, int] = {}
    bot_counts: dict[str, int] = {}
    for pg in raw_pages:
        h = max(1.0, float(pg["height"]))
        seen_top: set[str] = set()
        seen_bot: set[str] = set()
        for ln in pg["lines"]:
            txt = ln["text"].strip()
            if not txt:
                continue
            y0, y1 = ln["bbox"][1], ln["bbox"][3]
            key = _norm_header_key(txt)
            if y1 <= 0.065 * h and key not in seen_top:
                seen_top.add(key)
                top_counts[key] = top_counts.get(key, 0) + 1
            elif y0 >= 0.935 * h and key not in seen_bot:
                seen_bot.add(key)
                bot_counts[key] = bot_counts.get(key, 0) + 1

    min_repeat = 3 if n_pages >= 5 else (2 if n_pages >= 2 else 999)
    rep_top = {k for k, v in top_counts.items() if v >= max(min_repeat, math.ceil(0.4 * n_pages))}
    rep_bot = {k for k, v in bot_counts.items() if v >= max(min_repeat, math.ceil(0.4 * n_pages))}

    body_pages: list[list[dict[str, Any]]] = []
    chrome_pages: list[list[dict[str, Any]]] = []

    for pg in raw_pages:
        w = max(1.0, float(pg["width"]))
        h = max(1.0, float(pg["height"]))
        lines = pg["lines"]
        chrome_idx: set[int] = set()

        # 1. Margin / gutter monotonic line numbers (bioRxiv / NeurIPS)
        strips: dict[str, list[tuple[int, float, int]]] = {"left": [], "right": [], "gutter": []}
        for idx, ln in enumerate(lines):
            t = ln["text"].strip()
            if not re.match(r"^\d{1,4}$", t):
                continue
            x0, y0, x1, _y1 = ln["bbox"]
            if (x1 - x0) > 0.06 * w:
                continue
            xm = 0.5 * (x0 + x1)
            val = int(t)
            if x1 <= 0.11 * w:
                strips["left"].append((idx, y0, val))
            elif x0 >= 0.89 * w:
                strips["right"].append((idx, y0, val))
            elif abs(xm - 0.5 * w) <= 0.025 * w:
                strips["gutter"].append((idx, y0, val))
        for items in strips.values():
            if len(items) < 8:
                continue
            items.sort(key=lambda x: x[1])
            diffs = [items[k + 1][2] - items[k][2] for k in range(len(items) - 1)]
            mono_ok = sum(1 for d in diffs if d in (1, 5))
            if mono_ok >= max(6, int(0.7 * len(diffs))):
                for idx, _y, _v in items:
                    chrome_idx.add(idx)

        # 2. Rotated arXiv / preprint stamps in outer 8% strip (float tolerance per RV1-17)
        for idx, ln in enumerate(lines):
            if idx in chrome_idx:
                continue
            dx, dy = ln.get("dir", (1.0, 0.0))
            is_rot = (abs(dx - 1.0) > 0.05) or (abs(dy) > 0.05)
            if not is_rot:
                continue
            x0, _y0, x1, _y1 = ln["bbox"]
            near_edge = (x1 <= 0.08 * w) or (x0 >= 0.92 * w)
            narrow = (x1 - x0) <= 0.06 * w
            if near_edge and narrow and (ARXIV_STAMP_RE.search(ln["text"]) or len(ln["text"].strip()) >= 12):
                chrome_idx.add(idx)

        # 3. Repeating headers / footers & standalone page numbers
        printed_page = None
        for idx, ln in enumerate(lines):
            if idx in chrome_idx:
                continue
            t = ln["text"].strip()
            y0, y1 = ln["bbox"][1], ln["bbox"][3]
            key = _norm_header_key(t)
            if y1 <= 0.065 * h and key in rep_top:
                chrome_idx.add(idx)
            elif y0 >= 0.935 * h and key in rep_bot:
                chrome_idx.add(idx)
            elif (y1 <= 0.065 * h or y0 >= 0.935 * h) and re.match(r"^(?:p\.?\s*)?\d{1,4}$", t, re.I):
                chrome_idx.add(idx)
                printed_page = re.sub(r"\D+", "", t)

        pg["printed_page"] = printed_page
        body = [ln for i, ln in enumerate(lines) if i not in chrome_idx]
        chrome = [
            {"text": lines[i]["text"], "bbox": [round(c, 2) for c in lines[i]["bbox"]]}
            for i in sorted(chrome_idx)
        ]
        body_pages.append(body)
        chrome_pages.append(chrome)
    return body_pages, chrome_pages


def _split_gutter_straddling_lines(lines: list[dict[str, Any]], page_w: float) -> tuple[list[dict[str, Any]], int]:
    """Split lines that straddle a multi-column gutter AT the internal gap (fixes v1 L219 inversion!)."""
    out: list[dict[str, Any]] = []
    splits = 0
    for ln in lines:
        spans = ln.get("spans") or []
        if len(spans) < 2:
            out.append(ln)
            continue
        x0, y0, x1, y1 = ln["bbox"]
        # Only inspect non-short lines that cross near center third
        if not (x0 < 0.45 * page_w and x1 > 0.55 * page_w):
            out.append(ln)
            continue
        sorted_sp = sorted(spans, key=lambda s: s["bbox"][0])
        median_size = statistics.median([max(6.0, float(s.get("size", 9.5))) for s in sorted_sp])
        min_gap = max(12.0, 2.5 * (0.28 * median_size))
        best_gap = 0.0
        best_pos = -1
        for k in range(len(sorted_sp) - 1):
            gx0 = sorted_sp[k]["bbox"][2]
            gx1 = sorted_sp[k + 1]["bbox"][0]
            gap = gx1 - gx0
            gmid = 0.5 * (gx0 + gx1)
            if gap >= min_gap and 0.30 * page_w <= gmid <= 0.70 * page_w and gap > best_gap:
                best_gap = gap
                best_pos = k
        if best_pos >= 0:
            left_sp = sorted_sp[: best_pos + 1]
            right_sp = sorted_sp[best_pos + 1 :]
            # Skip splitting obvious table rows with >=4 short separated cells
            large_gaps = sum(
                1 for k in range(len(sorted_sp) - 1) if (sorted_sp[k + 1]["bbox"][0] - sorted_sp[k]["bbox"][2]) >= min_gap
            )
            if large_gaps <= 2 and len("".join(s["text"] for s in left_sp).strip()) >= 8 and len("".join(s["text"] for s in right_sp).strip()) >= 8:
                for grp in (left_sp, right_sp):
                    bx0 = min(s["bbox"][0] for s in grp)
                    by0 = min(s["bbox"][1] for s in grp)
                    bx1 = max(s["bbox"][2] for s in grp)
                    by1 = max(s["bbox"][3] for s in grp)
                    out.append(
                        {
                            "text": " ".join(s["text"].strip() for s in grp if s["text"].strip()),
                            "bbox": [bx0, by0, bx1, by1],
                            "size": statistics.median([float(s.get("size", 9.5)) for s in grp]),
                            "dir": ln.get("dir", (1.0, 0.0)),
                            "spans": grp,
                            "gutter_split": True,
                        }
                    )
                splits += 1
                continue
        out.append(ln)
    return out, splits


def _find_vertical_cut(lines: list[dict[str, Any]], page_w: float) -> float | None:
    """Find best vertical column gutter separating at least 2 lines on each side."""
    if len(lines) < 4:
        return None
    min_gap = max(10.0, 0.018 * page_w)
    # Build X coverage intervals
    intervals = sorted((ln["bbox"][0], ln["bbox"][2]) for ln in lines)
    merged: list[list[float]] = []
    for a, b in intervals:
        if not merged or a > merged[-1][1]:
            merged.append([a, b])
        else:
            merged[-1][1] = max(merged[-1][1], b)
    best_x = None
    best_gap = 0.0
    for k in range(len(merged) - 1):
        g0, g1 = merged[k][1], merged[k + 1][0]
        gap = g1 - g0
        if gap < min_gap:
            continue
        cx = 0.5 * (g0 + g1)
        left_n = sum(1 for ln in lines if ln["bbox"][2] <= cx + 0.5)
        right_n = sum(1 for ln in lines if ln["bbox"][0] >= cx - 0.5)
        if left_n >= 2 and right_n >= 2 and gap > best_gap:
            best_gap = gap
            best_x = cx
    return best_x


def _find_horizontal_cut(lines: list[dict[str, Any]], line_h: float) -> float | None:
    if len(lines) < 2:
        return None
    min_gap = max(14.0, 1.2 * line_h)
    intervals = sorted((ln["bbox"][1], ln["bbox"][3]) for ln in lines)
    merged: list[list[float]] = []
    for a, b in intervals:
        if not merged or a > merged[-1][1]:
            merged.append([a, b])
        else:
            merged[-1][1] = max(merged[-1][1], b)
    for k in range(len(merged) - 1):
        g0, g1 = merged[k][1], merged[k + 1][0]
        if (g1 - g0) >= min_gap:
            return 0.5 * (g0 + g1)
    return None


def _xy_cut_order(lines: list[dict[str, Any]], page_w: float, line_h: float, depth: int = 0) -> list[dict[str, Any]]:
    """Vertical-first recursive XY-cut (RV1-08) preventing 2-col L1->R1->L2->R2 zigzag."""
    if len(lines) <= 1 or depth >= 8:
        return sorted(lines, key=lambda ln: (round(ln["bbox"][1], 1), round(ln["bbox"][0], 1)))

    # Step 1: isolate true spanning bands (width > 0.62*W crossing page center)
    spanning = [
        ln for ln in lines
        if (ln["bbox"][2] - ln["bbox"][0]) > 0.62 * page_w
        and ln["bbox"][0] < 0.42 * page_w
        and ln["bbox"][2] > 0.58 * page_w
    ]
    if spanning and len(spanning) < len(lines):
        spanning.sort(key=lambda ln: ln["bbox"][1])
        # Group lines into vertical slices between spanning bands
        ordered: list[dict[str, Any]] = []
        non_span = [ln for ln in lines if ln not in spanning]
        prev_y = -1e9
        for sp in spanning:
            sy0, sy1 = sp["bbox"][1], sp["bbox"][3]
            above = [ln for ln in non_span if prev_y <= 0.5 * (ln["bbox"][1] + ln["bbox"][3]) < sy0]
            if above:
                ordered.extend(_xy_cut_order(above, page_w, line_h, depth + 1))
            ordered.append(sp)
            prev_y = sy1
        below = [ln for ln in non_span if 0.5 * (ln["bbox"][1] + ln["bbox"][3]) >= prev_y]
        if below:
            ordered.extend(_xy_cut_order(below, page_w, line_h, depth + 1))
        # Safety: include any line whose midpoint fell strictly inside [sy0, sy1]
        seen_ids = {id(x) for x in ordered}
        leftover = [ln for ln in lines if id(ln) not in seen_ids]
        if leftover:
            ordered.extend(sorted(leftover, key=lambda ln: (ln["bbox"][1], ln["bbox"][0])))
        return ordered

    # Step 2: prefer VERTICAL column-gutter cut BEFORE horizontal cut!
    vx = _find_vertical_cut(lines, page_w)
    if vx is not None:
        left = [ln for ln in lines if ln["bbox"][2] <= vx + 0.5]
        right = [ln for ln in lines if ln["bbox"][0] >= vx - 0.5]
        if left and right and len(left) + len(right) == len(lines):
            return _xy_cut_order(left, page_w, line_h, depth + 1) + _xy_cut_order(right, page_w, line_h, depth + 1)

    # Step 3: horizontal cut only when no clean vertical gutter exists
    hy = _find_horizontal_cut(lines, line_h)
    if hy is not None:
        top = [ln for ln in lines if ln["bbox"][3] <= hy + 0.5]
        bot = [ln for ln in lines if ln["bbox"][1] >= hy - 0.5]
        if top and bot and len(top) + len(bot) == len(lines):
            return _xy_cut_order(top, page_w, line_h, depth + 1) + _xy_cut_order(bot, page_w, line_h, depth + 1)

    return sorted(lines, key=lambda ln: (round(ln["bbox"][1], 1), round(ln["bbox"][0], 1)))


def _detach_superscript_citations(spans: list[dict[str, Any]], median_size: float) -> str:
    """Assemble line text while detaching elevated numeric citation superscripts (RV1-17)."""
    parts: list[str] = []
    if not spans:
        return ""
    base_y = statistics.median([float(s["bbox"][3]) for s in spans])
    for sp in spans:
        txt = str(sp.get("text", ""))
        stripped = txt.strip()
        if not stripped:
            if parts and not parts[-1].endswith(" "):
                parts.append(" ")
            continue
        sz = float(sp.get("size", median_size))
        flags = int(sp.get("flags", 0))
        y1 = float(sp["bbox"][3])
        is_super = bool((flags & 1) or (sz <= 0.78 * median_size and y1 < base_y - 0.14 * median_size))
        if is_super and SUP_CITE_RE.match(stripped):
            prev = "".join(parts).rstrip()
            if prev and not SUP_BASE_EXCLUDE_RE.search(prev[-6:]):
                continue
        parts.append(txt)
    return re.sub(r"[ \t]+", " ", "".join(parts)).strip()


def _extract_raw_pages_fitz(pdf_path: pathlib.Path) -> tuple[list[dict[str, Any]], str | None]:
    import fitz

    try:
        doc = fitz.open(str(pdf_path))
    except Exception as exc:  # noqa: BLE001
        return [], f"fitz_open_error: {exc}"
    if doc.is_encrypted:
        doc.close()
        return [], "encrypted_pdf"
    pages: list[dict[str, Any]] = []
    for pi in range(len(doc)):
        pg = doc[pi]
        w, h = float(pg.rect.width), float(pg.rect.height)
        raw_dict = pg.get_text("dict")
        all_sizes = [
            float(sp["size"])
            for b in raw_dict.get("blocks", []) if b.get("type") == 0
            for ln in b.get("lines", [])
            for sp in ln.get("spans", [])
            if sp.get("text", "").strip()
        ]
        med_size = statistics.median(all_sizes) if all_sizes else 9.5
        lines: list[dict[str, Any]] = []
        render_mode3_chars = 0
        render_mode3_garbage = 0
        for b in raw_dict.get("blocks", []):
            if b.get("type") != 0:
                continue
            for ln in b.get("lines", []):
                spans = ln.get("spans", [])
                if not spans:
                    continue
                for sp in spans:
                    t = sp.get("text", "")
                    if sp.get("flags", 0) and sp.get("char_flags", 0) == 0 and sp.get("alpha", 255) == 0:
                        render_mode3_chars += len(t.strip())
                        render_mode3_garbage += len(GARBAGE_RE.findall(t))
                text_clean = _detach_superscript_citations(spans, med_size)
                if not text_clean:
                    continue
                d_vec = ln.get("dir", (1.0, 0.0))
                lines.append(
                    {
                        "text": text_clean,
                        "bbox": [float(c) for c in ln["bbox"]],
                        "size": statistics.median([float(s.get("size", med_size)) for s in spans]),
                        "dir": (float(d_vec[0]), float(d_vec[1])),
                        "spans": [
                            {
                                "text": str(s.get("text", "")),
                                "bbox": [float(c) for c in s["bbox"]],
                                "size": float(s.get("size", med_size)),
                                "flags": int(s.get("flags", 0)),
                            }
                            for s in spans
                        ],
                    }
                )
        img_area = 0.0
        for info in pg.get_image_info(xrefs=False):
            bb = info.get("bbox")
            if bb:
                img_area += max(0.0, (bb[2] - bb[0]) * (bb[3] - bb[1]))
        raster_ratio = min(1.0, img_area / max(1.0, w * h))
        pages.append(
            {
                "pdf_page": pi + 1,
                "width": w,
                "height": h,
                "median_font_pt": round(med_size, 2),
                "raster_area_ratio": round(raster_ratio, 4),
                "render_mode3_chars": render_mode3_chars,
                "render_mode3_garbage": render_mode3_garbage,
                "lines": lines,
                "extractor": "fitz",
            }
        )
    doc.close()
    return pages, None


def _extract_raw_pages_pdftotext_bbox(pdf_path: pathlib.Path) -> tuple[list[dict[str, Any]], str | None]:
    """Fallback using `pdftotext -bbox-layout` XML (NEVER plain `-layout`!)."""
    exe = shutil.which("pdftotext")
    if not exe:
        return [], "pdftotext_missing"
    res = run_subprocess_safe([exe, "-bbox-layout", str(pdf_path), "-"], timeout=45)
    if not res["ok"]:
        low = res["stderr"].lower()
        if "password" in low or "encrypt" in low:
            return [], "encrypted_pdf"
        return [], f"pdftotext_failed: {res['stderr'].strip()[:200]}"
    try:
        root = ET.fromstring(res["stdout"])
    except ET.ParseError as exc:
        return [], f"bbox_xml_parse_error: {exc}"
    pages: list[dict[str, Any]] = []
    for pi, pg_el in enumerate(root.iter(), 0):
        if not pg_el.tag.endswith("}page") and pg_el.tag != "page":
            continue
        w = float(pg_el.attrib.get("width", "595"))
        h = float(pg_el.attrib.get("height", "842"))
        lines: list[dict[str, Any]] = []
        for ln_el in pg_el.iter():
            if not ln_el.tag.endswith("}line") and ln_el.tag != "line":
                continue
            words = [w_el for w_el in ln_el if w_el.tag.endswith("}word") or w_el.tag == "word"]
            if not words:
                continue
            spans = [
                {
                    "text": (w_el.text or ""),
                    "bbox": [
                        float(w_el.attrib.get("xMin", 0)),
                        float(w_el.attrib.get("yMin", 0)),
                        float(w_el.attrib.get("xMax", 0)),
                        float(w_el.attrib.get("yMax", 0)),
                    ],
                    "size": max(6.0, float(w_el.attrib.get("yMax", 10)) - float(w_el.attrib.get("yMin", 0))),
                    "flags": 0,
                }
                for w_el in words
                if (w_el.text or "").strip()
            ]
            if not spans:
                continue
            txt = " ".join(s["text"].strip() for s in spans)
            lines.append(
                {
                    "text": txt,
                    "bbox": [
                        min(s["bbox"][0] for s in spans),
                        min(s["bbox"][1] for s in spans),
                        max(s["bbox"][2] for s in spans),
                        max(s["bbox"][3] for s in spans),
                    ],
                    "size": statistics.median([s["size"] for s in spans]),
                    "dir": (1.0, 0.0),
                    "spans": spans,
                }
            )
        pages.append(
            {
                "pdf_page": len(pages) + 1,
                "width": w,
                "height": h,
                "median_font_pt": 9.5,
                "raster_area_ratio": 0.5 if sum(len(l["text"]) for l in lines) < 80 else 0.0,
                "render_mode3_chars": 0,
                "render_mode3_garbage": 0,
                "lines": lines,
                "extractor": "pdftotext-bbox-layout",
            }
        )
    return pages, None


def _extract_raw_pages_pdfplumber(pdf_path: pathlib.Path) -> tuple[list[dict[str, Any]], str | None]:
    import pdfplumber

    try:
        with pdfplumber.open(str(pdf_path)) as pdf:
            pages = []
            for pi, pg in enumerate(pdf.pages):
                w, h = float(pg.width or 595), float(pg.height or 842)
                words = pg.extract_words() or []
                by_y: dict[int, list[dict[str, Any]]] = {}
                for wd in words:
                    yk = int(round(float(wd["top"]) / 3.0))
                    by_y.setdefault(yk, []).append(wd)
                lines = []
                for yk in sorted(by_y):
                    grp = sorted(by_y[yk], key=lambda x: float(x["x0"]))
                    spans = [
                        {
                            "text": str(g.get("text", "")),
                            "bbox": [float(g["x0"]), float(g["top"]), float(g["x1"]), float(g["bottom"])],
                            "size": max(6.0, float(g["bottom"]) - float(g["top"])),
                            "flags": 0,
                        }
                        for g in grp
                    ]
                    lines.append(
                        {
                            "text": " ".join(s["text"] for s in spans),
                            "bbox": [
                                min(s["bbox"][0] for s in spans),
                                min(s["bbox"][1] for s in spans),
                                max(s["bbox"][2] for s in spans),
                                max(s["bbox"][3] for s in spans),
                            ],
                            "size": statistics.median([s["size"] for s in spans]),
                            "dir": (1.0, 0.0),
                            "spans": spans,
                        }
                    )
                pages.append(
                    {
                        "pdf_page": pi + 1,
                        "width": w,
                        "height": h,
                        "median_font_pt": 9.5,
                        "raster_area_ratio": min(1.0, 0.5 if pg.images else 0.0),
                        "render_mode3_chars": 0,
                        "render_mode3_garbage": 0,
                        "lines": lines,
                        "extractor": "pdfplumber",
                    }
                )
            return pages, None
    except Exception as exc:  # noqa: BLE001
        if "password" in str(exc).lower() or "encrypt" in str(exc).lower():
            return [], "encrypted_pdf"
        return [], f"pdfplumber_error: {exc}"


def _extract_raw_pages_pypdf(pdf_path: pathlib.Path) -> tuple[list[dict[str, Any]], str | None]:
    import pypdf

    try:
        reader = pypdf.PdfReader(str(pdf_path))
        if reader.is_encrypted:
            return [], "encrypted_pdf"
        pages = []
        for pi, pg in enumerate(reader.pages):
            txt = pg.extract_text() or ""
            mb = pg.mediabox
            w, h = float(mb.width), float(mb.height)
            lines = []
            for li, ln in enumerate(txt.splitlines()):
                s = ln.strip()
                if s:
                    y = 40.0 + li * 12.0
                    lines.append({"text": s, "bbox": [40.0, y, w - 40.0, y + 10.0], "size": 9.5, "dir": (1.0, 0.0), "spans": []})
            pages.append(
                {
                    "pdf_page": pi + 1,
                    "width": w,
                    "height": h,
                    "median_font_pt": 9.5,
                    "raster_area_ratio": 0.5 if len(txt.strip()) < 80 else 0.0,
                    "render_mode3_chars": 0,
                    "render_mode3_garbage": 0,
                    "lines": lines,
                    "extractor": "pypdf",
                }
            )
        return pages, None
    except Exception as exc:  # noqa: BLE001
        return [], f"pypdf_error: {exc}"


def _run_tesseract_on_image(
    img_path: pathlib.Path,
    tess_langs: list[str],
    timeout: int = OCR_PAGE_TIMEOUT_S,
) -> tuple[str, list[dict[str, Any]], str | None]:
    exe = shutil.which("tesseract")
    if not exe:
        return "", [], "tesseract_missing"
    wanted = [lg for lg in ("chi_sim", "eng") if lg in tess_langs]
    lang_arg = "+".join(wanted) if wanted else ("eng" if "eng" in tess_langs else (tess_langs[0] if tess_langs else "eng"))
    res = run_subprocess_safe([exe, str(img_path), "stdout", "-l", lang_arg, "tsv"], timeout=timeout)
    if not res["ok"]:
        return "", [], res["stderr"].strip()[:180] or f"tesseract rc={res['rc']}"
    words_by_line: dict[tuple[str, str, str], list[str]] = {}
    low_conf_digits: list[dict[str, Any]] = []
    reader = csv.DictReader(io.StringIO(res["stdout"]), delimiter="\t")
    for row in reader:
        txt = (row.get("text") or "").strip()
        if not txt:
            continue
        key = (row.get("block_num", "0"), row.get("par_num", "0"), row.get("line_num", "0"))
        words_by_line.setdefault(key, []).append(txt)
        try:
            conf = float(row.get("conf", "-1"))
        except ValueError:
            conf = -1.0
        if 0 <= conf < 80 and re.search(r"\d", txt):
            low_conf_digits.append({"token": txt, "conf": round(conf, 1)})
    joined = "\n".join(" ".join(ws) for ws in words_by_line.values())
    return joined, low_conf_digits, None


def _render_pdf_page_png(pdf_path: pathlib.Path, page_1based: int, dst_png: pathlib.Path, dpi: int = 200, clip_norm: list[float] | None = None) -> bool:
    try:
        import fitz

        doc = fitz.open(str(pdf_path))
        pg = doc[page_1based - 1]
        if clip_norm:
            r = pg.rect
            rect = fitz.Rect(
                r.x0 + clip_norm[0] * r.width,
                r.y0 + clip_norm[1] * r.height,
                r.x0 + clip_norm[2] * r.width,
                r.y0 + clip_norm[3] * r.height,
            )
            pix = pg.get_pixmap(clip=rect, dpi=dpi, alpha=False)
        else:
            pix = pg.get_pixmap(dpi=dpi, alpha=False)
        pix.save(str(dst_png))
        doc.close()
        return dst_png.is_file() and dst_png.stat().st_size > 0
    except Exception:  # noqa: BLE001
        pass
    ppm = shutil.which("pdftoppm")
    if not ppm:
        return False
    prefix = dst_png.with_suffix("")
    r = run_subprocess_safe(
        [ppm, "-png", "-r", str(dpi), "-f", str(page_1based), "-l", str(page_1based), "-singlefile", str(pdf_path), str(prefix)],
        timeout=30,
    )
    out_file = pathlib.Path(f"{prefix}.png")
    if r["ok"] and out_file.is_file():
        if clip_norm:
            try:
                from PIL import Image

                im = Image.open(out_file)
                w, h = im.size
                crop = im.crop((int(clip_norm[0] * w), int(clip_norm[1] * h), int(clip_norm[2] * w), int(clip_norm[3] * h)))
                crop.save(dst_png)
            except Exception:  # noqa: BLE001
                if out_file != dst_png:
                    shutil.move(str(out_file), str(dst_png))
        elif out_file != dst_png:
            shutil.move(str(out_file), str(dst_png))
        return dst_png.is_file()
    return False


def _border_ink_ratio(png_path: pathlib.Path) -> float:
    """Measure fraction of dark ink pixels in the outer 2px border (R3-01)."""
    try:
        from PIL import Image

        im = Image.open(png_path).convert("L")
        w, h = im.size
        if w < 8 or h < 8:
            return 0.0
        px = im.load()
        dark = 0
        total = 0
        for y in (0, 1, h - 2, h - 1):
            for x in range(w):
                total += 1
                if px[x, y] < 180:
                    dark += 1
        for x in (0, 1, w - 2, w - 1):
            for y in range(2, h - 2):
                total += 1
                if px[x, y] < 180:
                    dark += 1
        return dark / max(1, total)
    except Exception:  # noqa: BLE001
        return 0.0


def _extract_figures_and_crops(
    pdf_path: pathlib.Path,
    ordered_pages: list[dict[str, Any]],
    crops_dir: pathlib.Path,
    overrides: dict[str, tuple[int, list[float]]],
) -> list[dict[str, Any]]:
    """Caption-anchored hybrid vector/raster 300-DPI figure extraction (R3-01, R4-09)."""
    crops_dir.mkdir(parents=True, exist_ok=True)
    figures: list[dict[str, Any]] = []
    fitz_doc = None
    try:
        import fitz

        fitz_doc = fitz.open(str(pdf_path))
    except Exception:  # noqa: BLE001
        fitz_doc = None

    fig_seq = 0
    for pg_info in ordered_pages:
        pno = pg_info["pdf_page"]
        w, h = float(pg_info["width"]), float(pg_info["height"])
        med_pt = float(pg_info.get("median_font_pt", 9.5))
        lines = pg_info["lines"]
        i = 0
        while i < len(lines):
            ln = lines[i]
            m = FIG_CAPTION_RE.match(ln["text"])
            if not m:
                i += 1
                continue
            # Merge immediate caption continuation lines within 1.4*size
            cap_lines = [ln]
            j = i + 1
            while j < len(lines):
                nxt = lines[j]
                if FIG_CAPTION_RE.match(nxt["text"]) or TBL_CAPTION_RE.match(nxt["text"]) or SECTION_RE.match(nxt["text"]):
                    break
                ygap = nxt["bbox"][1] - cap_lines[-1]["bbox"][3]
                if 0 <= ygap <= max(8.0, 0.85 * cap_lines[-1]["size"]) and abs(nxt["size"] - cap_lines[0]["size"]) <= 1.2:
                    cap_lines.append(nxt)
                    j += 1
                else:
                    break
            cap_text = " ".join(c["text"].strip() for c in cap_lines)
            cap_box = [
                min(c["bbox"][0] for c in cap_lines),
                min(c["bbox"][1] for c in cap_lines),
                max(c["bbox"][2] for c in cap_lines),
                max(c["bbox"][3] for c in cap_lines),
            ]
            fig_seq += 1
            raw_kind = m.group(1).strip()
            raw_num = m.group(2).strip()
            fid = f"F{raw_num}" if f"F{raw_num}" not in {f["id"] for f in figures} else f"F{fig_seq}"
            subpanels = parse_subpanel_set(cap_text)

            # Determine column band
            cap_w = cap_box[2] - cap_box[0]
            if cap_w >= 0.52 * w:
                band_x0, band_x1 = 0.04 * w, 0.96 * w
            elif 0.5 * (cap_box[0] + cap_box[2]) < 0.5 * w:
                band_x0, band_x1 = 0.03 * w, 0.51 * w
            else:
                band_x0, band_x1 = 0.49 * w, 0.97 * w

            # Find nearest body-text fence above caption
            fence_y = 0.06 * h
            col_w = band_x1 - band_x0
            for cand in lines:
                if cand in cap_lines:
                    continue
                if cand["bbox"][3] >= cap_box[1] - 4:
                    continue
                if cand["bbox"][2] < band_x0 or cand["bbox"][0] > band_x1:
                    continue
                cw = cand["bbox"][2] - cand["bbox"][0]
                if cw >= 0.62 * col_w and abs(cand["size"] - med_pt) <= 0.18 * med_pt and len(cand["text"]) >= 40:
                    fence_y = max(fence_y, cand["bbox"][3] + 3.0)

            crop_rect = None
            min_label_pt = None
            if fitz_doc is not None:
                fpg = fitz_doc[pno - 1]
                rects: list[tuple[float, float, float, float]] = []
                # Images (skip tiny icons < 36pt)
                for im in fpg.get_image_info(xrefs=False):
                    bb = im.get("bbox")
                    if not bb:
                        continue
                    iw, ih = bb[2] - bb[0], bb[3] - bb[1]
                    if iw < 36 or ih < 36:
                        continue
                    if bb[1] >= fence_y - 6 and bb[3] <= cap_box[1] + 6 and bb[2] >= band_x0 and bb[0] <= band_x1:
                        rects.append((bb[0], bb[1], bb[2], bb[3]))
                # Vector drawings (skip full-page borders > 90% and tiny rules)
                for dr in fpg.get_drawings():
                    r = dr.get("rect")
                    if r is None:
                        continue
                    dw, dh = float(r.width), float(r.height)
                    if dw * dh > 0.90 * w * h:
                        continue
                    if dw < 6 and dh < 6:
                        continue
                    if r.y0 >= fence_y - 6 and r.y1 <= cap_box[1] + 6 and r.x1 >= band_x0 and r.x0 <= band_x1:
                        rects.append((float(r.x0), float(r.y0), float(r.x1), float(r.y1)))
                if rects:
                    ux0 = min(r[0] for r in rects)
                    uy0 = min(r[1] for r in rects)
                    ux1 = max(r[2] for r in rects)
                    uy1 = max(r[3] for r in rects)
                    # Union short tick/legend/panel-title labels inside figure band without swallowing body prose
                    tick_sizes = []
                    for cand in lines:
                        if cand in cap_lines:
                            continue
                        cb = cand["bbox"]
                        cw = cb[2] - cb[0]
                        is_body_prose = (
                            cw >= 0.62 * col_w
                            and abs(cand["size"] - med_pt) <= 0.18 * med_pt
                            and len(cand["text"]) >= 45
                        )
                        if (
                            not is_body_prose
                            and cb[2] >= max(band_x0, ux0 - 48)
                            and cb[0] <= min(band_x1, ux1 + 48)
                            and cb[0] >= band_x0 - 8
                            and cb[2] <= band_x1 + 8
                            and cb[1] >= max(fence_y - 2, uy0 - 28)
                            and cb[3] <= min(cap_box[1] - 2, uy1 + 22)
                        ):
                            ux0 = min(ux0, cb[0])
                            uy0 = min(uy0, cb[1])
                            ux1 = max(ux1, cb[2])
                            uy1 = max(uy1, cb[3])
                            tick_sizes.append(float(cand["size"]))
                    if tick_sizes:
                        min_label_pt = round(min(tick_sizes), 2)
                    # Filter tiny logos or hairline bars
                    rw, rh = ux1 - ux0, uy1 - uy0
                    ar = max(rw / max(1.0, rh), rh / max(1.0, rw))
                    if rw >= 72 and rh >= 48 and ar <= 12:
                        crop_rect = [max(0.0, ux0 - 6.0), max(0.0, uy0 - 6.0), min(w, ux1 + 6.0), min(h, uy1 + 6.0)]

            crop_file = None
            crop_sha = None
            bbox_norm = None
            border_warn = False
            if crop_rect is not None:
                bn = [crop_rect[0] / w, crop_rect[1] / h, crop_rect[2] / w, crop_rect[3] / h]
                dst = crops_dir / f"{fid}_p{pno}.png"
                if _render_pdf_page_png(pdf_path, pno, dst, dpi=300, clip_norm=bn):
                    if _border_ink_ratio(dst) > 0.15:
                        exp = [
                            max(0.0, crop_rect[0] - 10.0) / w,
                            max(0.0, crop_rect[1] - 10.0) / h,
                            min(w, crop_rect[2] + 10.0) / w,
                            min(h, crop_rect[3] + 10.0) / h,
                        ]
                        _render_pdf_page_png(pdf_path, pno, dst, dpi=300, clip_norm=exp)
                        bn = exp
                        if _border_ink_ratio(dst) > 0.15:
                            border_warn = True
                    crop_file = dst.name
                    crop_sha = sha256_file(dst)
                    bbox_norm = [round(c, 4) for c in bn]

            figures.append(
                {
                    "id": fid,
                    "label": f"{raw_kind} {raw_num}",
                    "kind_raw": raw_kind,
                    "num": raw_num,
                    "pdf_page": pno,
                    "caption": cap_text,
                    "subpanel_set": subpanels,
                    "crop_file": crop_file,
                    "crop_sha256": crop_sha,
                    "bbox_norm": bbox_norm,
                    "crop_dpi": 300 if crop_file else None,
                    "crop_scope": "full_figure",
                    "min_pdf_font_pt": min_label_pt,
                    "border_ink_warning": border_warn,
                }
            )
            i = j

    # Explicit --crop-override entries (e.g. "F1b=2:0.35,0.12,0.65,0.34")
    for ov_id, (ov_page, ov_box) in overrides.items():
        if ov_page < 1 or ov_page > len(ordered_pages):
            continue
        dst = crops_dir / f"{ov_id}_p{ov_page}.png"
        if _render_pdf_page_png(pdf_path, ov_page, dst, dpi=300, clip_norm=ov_box):
            sha = sha256_file(dst)
            updated = False
            for f in figures:
                if f["id"] == ov_id:
                    f.update(
                        {
                            "pdf_page": ov_page,
                            "crop_file": dst.name,
                            "crop_sha256": sha,
                            "bbox_norm": [round(c, 4) for c in ov_box],
                            "crop_dpi": 300,
                            "crop_scope": "manual_override",
                        }
                    )
                    updated = True
                    break
            if not updated:
                m_num = re.search(r"(\d+)", ov_id)
                figures.append(
                    {
                        "id": ov_id,
                        "label": f"Figure {ov_id.lstrip('F')}",
                        "kind_raw": "Figure",
                        "num": m_num.group(1) if m_num else ov_id,
                        "pdf_page": ov_page,
                        "caption": f"Manual subpanel zoom crop {ov_id} (page {ov_page})",
                        "subpanel_set": [],
                        "crop_file": dst.name,
                        "crop_sha256": sha,
                        "bbox_norm": [round(c, 4) for c in ov_box],
                        "crop_dpi": 300,
                        "crop_scope": "subpanel_zoom",
                        "min_pdf_font_pt": None,
                        "border_ink_warning": _border_ink_ratio(dst) > 0.15,
                    }
                )

    if fitz_doc is not None:
        fitz_doc.close()
    return figures


def _parse_booktabs_table_on_page(
    fitz_page: Any,
    cap_box: list[float],
    page_w: float,
    page_h: float,
    pdf_page: int,
) -> dict[str, Any] | None:
    """Parse borderless booktabs table using horizontal rules + hierarchical headers."""
    h_rules: list[tuple[float, float, float]] = []
    for dr in fitz_page.get_drawings():
        r = dr.get("rect")
        if r is None:
            continue
        if float(r.height) <= 3.0 and float(r.width) >= 0.42 * page_w:
            y = 0.5 * (float(r.y0) + float(r.y1))
            if y >= cap_box[3] - 4 and y <= min(page_h, cap_box[3] + 380):
                h_rules.append((y, float(r.x0), float(r.x1)))
    if len(h_rules) < 3:
        return None
    h_rules.sort(key=lambda x: x[0])
    # Deduplicate near-identical Y lines
    dedup: list[tuple[float, float, float]] = []
    for yr in h_rules:
        if not dedup or yr[0] - dedup[-1][0] > 4.0:
            dedup.append(yr)
    if len(dedup) < 3:
        return None
    top_y, tx0, tx1 = dedup[0]
    mid_y = dedup[1][0]
    bot_y = dedup[-1][0]
    if bot_y - top_y < 25:
        return None

    # Collect text spans inside [top_y, bot_y] x [tx0-6, tx1+6]
    raw_spans: list[dict[str, Any]] = []
    raw_dict = fitz_page.get_text("dict")
    for b in raw_dict.get("blocks", []):
        if b.get("type") != 0:
            continue
        for ln in b.get("lines", []):
            d_vec = ln.get("dir", (1.0, 0.0))
            rot = abs(d_vec[0]) < 0.2 and abs(d_vec[1]) > 0.8
            for sp in ln.get("spans", []):
                t = sp.get("text", "").strip()
                if not t:
                    continue
                bb = sp["bbox"]
                cy = 0.5 * (bb[1] + bb[3])
                cx = 0.5 * (bb[0] + bb[2])
                if top_y - 2 <= cy <= bot_y + 2 and tx0 - 8 <= cx <= tx1 + 8:
                    raw_spans.append({"text": t, "bbox": list(bb), "cx": cx, "cy": cy, "rotated": rot})
    if not raw_spans:
        return None

    # Transpose if dominantly rotated 90/270 deg
    if sum(1 for s in raw_spans if s["rotated"]) > 0.6 * len(raw_spans):
        for s in raw_spans:
            x0, y0, x1, y1 = s["bbox"]
            s["bbox"] = [y0, x0, y1, x1]
            s["cx"], s["cy"] = s["cy"], s["cx"]

    header_sp = [s for s in raw_spans if s["cy"] < mid_y]
    body_sp = [s for s in raw_spans if s["cy"] >= mid_y]
    if not body_sp:
        return None

    def _cluster_rows(items: list[dict[str, Any]], ytol: float = 5.5) -> list[list[dict[str, Any]]]:
        items_s = sorted(items, key=lambda s: (s["cy"], s["cx"]))
        rows: list[list[dict[str, Any]]] = []
        for it in items_s:
            if not rows or abs(it["cy"] - statistics.mean([x["cy"] for x in rows[-1]])) > ytol:
                rows.append([it])
            else:
                rows[-1].append(it)
        for r in rows:
            r.sort(key=lambda x: x["cx"])
        return rows

    body_rows = _cluster_rows(body_sp)
    header_rows = _cluster_rows(header_sp)

    # Cluster leaf columns by X centers of body + bottom header spans
    ref_spans = list(body_sp) + (header_rows[-1] if header_rows else [])
    x_intervals = sorted((s["bbox"][0], s["bbox"][2]) for s in ref_spans)
    col_bounds: list[list[float]] = []
    for a, b in x_intervals:
        if not col_bounds or a > col_bounds[-1][1] + 6.0:
            col_bounds.append([a, b])
        else:
            col_bounds[-1][1] = max(col_bounds[-1][1], b)
    if len(col_bounds) < 2:
        return None

    def _col_idx(cx: float) -> int:
        best_i = 0
        best_d = 1e9
        for ci, (a, b) in enumerate(col_bounds):
            if a - 4 <= cx <= b + 4:
                return ci
            d = min(abs(cx - a), abs(cx - b))
            if d < best_d:
                best_d = d
                best_i = ci
        return best_i

    # Propagate hierarchical multi-row headers (e.g., "CIFAR-10 / F1 (%)")
    leaf_labels = [""] * len(col_bounds)
    parent_labels = [""] * len(col_bounds)
    if header_rows:
        for sp in header_rows[-1]:
            ci = _col_idx(sp["cx"])
            leaf_labels[ci] = (leaf_labels[ci] + " " + sp["text"]).strip()
        if len(header_rows) >= 2:
            # Find cmidrules inside [top_y, mid_y] to assign spanning parents accurately
            cmids = []
            for dr in fitz_page.get_drawings():
                r = dr.get("rect")
                if r is not None and float(r.height) <= 2.5 and 20 <= float(r.width) < 0.85 * (tx1 - tx0):
                    cy = 0.5 * (float(r.y0) + float(r.y1))
                    if top_y + 2 < cy < mid_y - 2:
                        cmids.append((float(r.x0), float(r.x1)))
            for sp in header_rows[0]:
                # Check if sp sits above a cmidrule
                matched_cmid = [cm for cm in cmids if cm[0] - 8 <= sp["cx"] <= cm[1] + 8]
                if matched_cmid:
                    cx0, cx1 = matched_cmid[0]
                    for ci, (a, b) in enumerate(col_bounds):
                        if 0.5 * (a + b) >= cx0 - 6 and 0.5 * (a + b) <= cx1 + 6:
                            parent_labels[ci] = sp["text"]
                else:
                    ci = _col_idx(sp["cx"])
                    if not leaf_labels[ci]:
                        leaf_labels[ci] = sp["text"]
                    else:
                        parent_labels[ci] = sp["text"]

    composite_headers: list[str] = []
    header_units: dict[str, str] = {}
    for ci in range(len(col_bounds)):
        leaf = leaf_labels[ci] or f"Col_{ci + 1}"
        parent = parent_labels[ci]
        comp = f"{parent} / {leaf}" if (parent and parent != leaf) else leaf
        composite_headers.append(comp)
        um = re.search(r"\(([^)]{1,18})\)|(\u00d710[\u207b\-]?\d+|x10\^?-?\d+)", comp)
        if um:
            header_units[comp] = um.group(1) or um.group(2)

    parsed_rows: list[dict[str, Any]] = []
    for br in body_rows:
        cells = [""] * len(col_bounds)
        for sp in br:
            ci = _col_idx(sp["cx"])
            cells[ci] = (cells[ci] + " " + sp["text"]).strip()
        if any(cells):
            parsed_rows.append(
                {
                    "pdf_page": pdf_page,
                    "row_label": cells[0],
                    "values": {composite_headers[ci]: cells[ci] for ci in range(len(col_bounds))},
                }
            )
    return {
        "headers": composite_headers,
        "header_units": header_units,
        "rows": parsed_rows,
        "bbox": [round(tx0, 1), round(top_y, 1), round(tx1, 1), round(bot_y, 1)],
    }


def _extract_tables(pdf_path: pathlib.Path, ordered_pages: list[dict[str, Any]]) -> list[dict[str, Any]]:
    tables: list[dict[str, Any]] = []
    by_num: dict[str, dict[str, Any]] = {}
    fitz_doc = None
    try:
        import fitz

        fitz_doc = fitz.open(str(pdf_path))
    except Exception:  # noqa: BLE001
        fitz_doc = None

    for pg_info in ordered_pages:
        pno = pg_info["pdf_page"]
        w, h = float(pg_info["width"]), float(pg_info["height"])
        for ln in pg_info["lines"]:
            m = TBL_CAPTION_RE.match(ln["text"])
            if not m:
                continue
            raw_kind, raw_num = m.group(1).strip(), m.group(2).strip()
            cap_text = ln["text"].strip()
            parsed = None
            if fitz_doc is not None:
                parsed = _parse_booktabs_table_on_page(fitz_doc[pno - 1], ln["bbox"], w, h, pno)
            is_cont = bool(CONTINUED_RE.search(cap_text)) and raw_num in by_num
            if is_cont and parsed:
                by_num[raw_num]["rows"].extend(parsed["rows"])
                if pno not in by_num[raw_num]["pdf_pages"]:
                    by_num[raw_num]["pdf_pages"].append(pno)
                continue
            tid = f"T{raw_num}" if f"T{raw_num}" not in {t["id"] for t in tables} else f"T{len(tables) + 1}"
            entry = {
                "id": tid,
                "label": f"{raw_kind} {raw_num}",
                "num": raw_num,
                "pdf_page": pno,
                "pdf_pages": [pno],
                "caption": cap_text,
                "headers": parsed["headers"] if parsed else [],
                "header_units": parsed["header_units"] if parsed else {},
                "rows": parsed["rows"] if parsed else [],
                "row_count": len(parsed["rows"]) if parsed else 0,
                "parse_confidence": "high" if (parsed and parsed["rows"]) else "low_unparsed",
            }
            tables.append(entry)
            by_num[raw_num] = entry

    if fitz_doc is not None:
        fitz_doc.close()
    for t in tables:
        t["row_count"] = len(t["rows"])
    return tables


def extract_method_glossary(full_text: str, title: str, tables: list[dict[str, Any]]) -> list[str]:
    """Extract canonical casing/hyphenation for methods, datasets, and metrics (R4-08)."""
    terms: set[str] = set()
    # Title method token before colon
    if ":" in title:
        lead = title.split(":", 1)[0].strip()
        if 2 <= len(lead) <= 32:
            terms.add(lead)
    # CamelCase or hyphenated model/dataset identifiers
    for m in re.finditer(r"\b(?:[A-Z][a-z]+[A-Z][A-Za-z0-9-]*|[A-Z]{2,}[a-z]*-\d+[A-Za-z0-9]*|[A-Z][a-z]+-\d+)\b", full_text):
        tok = m.group(0)
        if 2 <= len(tok) <= 32:
            terms.add(tok)
    for t in tables:
        for r in t.get("rows", []):
            rl = re.sub(r"\s*[\(\[].*?[\)\]]", "", str(r.get("row_label", ""))).strip()
            if 2 <= len(rl) <= 32 and re.search(r"[A-Za-z]", rl):
                terms.add(rl)
    return sorted(terms)[:80]


def audit_input_metadata(
    case_data: dict[str, Any],
    doc_structure: dict[str, Any],
    full_text: str,
) -> dict[str, Any]:
    """4-state input metadata audit (consistent | interdisciplinary_overlap |
    conflict_detected | label_absent_or_generic) + field-level diffs (R3-12)."""
    cd = case_data if isinstance(case_data, dict) else {}
    raw_label = str(cd.get("domain") or cd.get("discipline") or cd.get("field") or "").strip()
    low_label = raw_label.lower()
    low_text = (doc_structure.get("title", "") + " " + full_text[:12000]).lower()

    field_diffs: list[dict[str, str]] = []
    # Check title hint mismatch if supplied
    hint_title = str(cd.get("paper_title_hint") or cd.get("title") or "").strip()
    actual_title = str(doc_structure.get("title") or "").strip()
    if hint_title and actual_title:
        ht = {w for w in re.findall(r"[a-z0-9]{3,}", hint_title.lower())}
        at = {w for w in re.findall(r"[a-z0-9]{3,}", actual_title.lower())}
        if ht and at and (len(ht & at) / max(1, min(len(ht), len(at)))) < 0.25:
            field_diffs.append({"field": "title", "metadata": hint_title, "source": actual_title})

    if low_label in GENERIC_DOMAIN_TOKENS or not low_text.strip():
        return {
            "declared_domain": raw_label or None,
            "detected_domains": [],
            "verdict": "label_absent_or_generic",
            "field_diffs": field_diffs,
            "note": "Generic or absent domain tag; rely strictly on actual source documents.",
        }

    # Strip explicitly negated phrases so "No quantum circuits/qubits were used" is not counted as domain evidence
    affirm_text = re.sub(
        r"\b(?:no|neither|without|not\s+used|not\s+involve\w*|unlike|rather\s+than)\b[^.!?\n]{0,110}",
        " ",
        low_text,
    )
    # Score text against domain buckets (title weighted 2x)
    title_low = actual_title.lower()
    scores: dict[str, int] = {}
    for dom, kws in DOMAIN_KEYWORDS.items():
        sc = 0
        for kw in kws:
            if " " in kw:
                if kw in affirm_text:
                    sc += 2
                if kw in title_low:
                    sc += 3
            else:
                hits = len(re.findall(rf"\b{re.escape(kw)}\b", affirm_text))
                if hits:
                    sc += min(3, hits)
                if re.search(rf"\b{re.escape(kw)}\b", title_low):
                    sc += 3
        if sc > 0:
            scores[dom] = sc
    ranked = sorted(scores.items(), key=lambda x: x[1], reverse=True)
    top_score = ranked[0][1] if ranked else 0
    secondary_floor = max(3, math.ceil(0.35 * top_score))
    detected = [d for i, (d, s) in enumerate(ranked) if (i == 0 and s >= 3) or (i > 0 and s >= secondary_floor)][:3]

    # Map declared label to buckets
    label_buckets: set[str] = set()
    label_aliases = {
        "machine_learning": ("machine learning", "computer science", "ai", "deep learning", "nlp", "vision", "cs."),
        "quantum": ("quantum", "qubit"),
        "chemistry_catalysis": ("chemistry", "catalysis", "chemical", "organic"),
        "materials_membrane": ("materials", "polymer", "membrane"),
        "biology_medicine": ("biology", "medicine", "biomedical", "genomics", "clinical", "life science"),
        "physics": ("physics", "optics", "astrophysics"),
    }
    for dom, aliases in label_aliases.items():
        if any(a in low_label for a in aliases):
            label_buckets.add(dom)

    if not label_buckets or not detected:
        verdict = "label_absent_or_generic" if not label_buckets else "interdisciplinary_overlap"
    elif label_buckets & {detected[0]}:
        verdict = "consistent"
    elif label_buckets & set(detected):
        verdict = "interdisciplinary_overlap"
    else:
        verdict = "conflict_detected"
        field_diffs.append({"field": "domain", "metadata": raw_label, "source": ", ".join(detected)})

    return {
        "declared_domain": raw_label,
        "detected_domains": detected,
        "domain_scores": dict(ranked[:4]),
        "verdict": verdict,
        "field_diffs": field_diffs,
        "note": (
            "Metadata domain conflicts with actual source text; follow source files exclusively."
            if verdict == "conflict_detected"
            else "Domain audit completed."
        ),
    }


class _HTMLTextStripper(html.parser.HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self._skip = False
        self.parts: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag in ("script", "style"):
            self._skip = True

    def handle_endtag(self, tag: str) -> None:
        if tag in ("script", "style"):
            self._skip = False
        elif tag in ("p", "div", "li", "tr", "br", "h1", "h2", "h3"):
            self.parts.append("\n")

    def handle_data(self, data: str) -> None:
        if not self._skip:
            self.parts.append(data)


def read_auxiliary_file(path: pathlib.Path) -> dict[str, Any]:
    """Thin reader for non-PDF text/table inputs (.md/.txt/.json/.csv/.tsv/.docx/.html/.tex/.xlsx)."""
    ext = path.suffix.lower()
    base = {"file": path.name, "path": str(path), "ext": ext, "status": "ok", "sha256": sha256_file(path)}
    try:
        if ext in (".md", ".txt", ".tex"):
            txt = path.read_text(encoding="utf-8", errors="replace")
            base["text_preview"] = txt[:4000]
            base["char_count"] = len(txt)
            base["line_count"] = txt.count("\n") + 1
        elif ext == ".json":
            obj = json.loads(path.read_text(encoding="utf-8", errors="replace"))
            base["top_keys"] = list(obj.keys())[:30] if isinstance(obj, dict) else None
            base["text_preview"] = json.dumps(obj, ensure_ascii=False)[:3000]
        elif ext in (".csv", ".tsv"):
            delim = "\t" if ext == ".tsv" else ","
            with path.open("r", encoding="utf-8", errors="replace", newline="") as f:
                rows = list(csv.reader(f, delimiter=delim))
            base["headers"] = rows[0] if rows else []
            base["row_count"] = max(0, len(rows) - 1)
            base["sample_rows"] = rows[1:6]
        elif ext in (".html", ".htm"):
            p = _HTMLTextStripper()
            p.feed(path.read_text(encoding="utf-8", errors="replace"))
            txt = re.sub(r"\n{3,}", "\n\n", "".join(p.parts)).strip()
            base["text_preview"] = txt[:4000]
            base["char_count"] = len(txt)
        elif ext == ".docx":
            with zipfile.ZipFile(path, "r") as zf:
                xml_bytes = zf.read("word/document.xml")
            root = ET.fromstring(xml_bytes)
            paras = ["".join(t.text or "" for t in p.iter() if t.tag.endswith("}t")) for p in root.iter() if p.tag.endswith("}p")]
            txt = "\n".join(x for x in paras if x.strip())
            base["text_preview"] = txt[:4000]
            base["paragraph_count"] = len([x for x in paras if x.strip()])
        elif ext == ".xlsx":
            import openpyxl

            wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
            sheets = {}
            for sname in wb.sheetnames[:10]:
                ws = wb[sname]
                srows = [list(r) for _, r in zip(range(12), ws.iter_rows(values_only=True))]
                sheets[sname] = {"sample_rows": srows}
            wb.close()
            base["sheets"] = sheets
    except Exception as exc:  # noqa: BLE001
        base["status"] = "failed"
        base["error"] = f"{type(exc).__name__}: {exc}"
    return base


def convert_svg_to_png(svg_path: pathlib.Path, out_png: pathlib.Path) -> tuple[bool, str]:
    """Rasterize .svg to 300-DPI PNG since python-pptx rejects raw SVG."""
    out_png.parent.mkdir(parents=True, exist_ok=True)
    rsvg = shutil.which("rsvg-convert")
    if rsvg:
        r = run_subprocess_safe([rsvg, "-d", "300", "-p", "300", "-o", str(out_png), str(svg_path)], timeout=30)
        if r["ok"] and out_png.is_file():
            return True, "rsvg-convert"
    ink = shutil.which("inkscape")
    if ink:
        r = run_subprocess_safe([ink, str(svg_path), "--export-type=png", "--export-dpi=300", f"--export-filename={out_png}"], timeout=45)
        if r["ok"] and out_png.is_file():
            return True, "inkscape"
    return False, "no_svg_rasterizer (install rsvg-convert or inkscape)"


def ingest_pdf_file(
    pdf_path: pathlib.Path,
    crops_dir: pathlib.Path,
    *,
    tess_langs: list[str],
    skip_ocr: bool = False,
    overrides: dict[str, tuple[int, list[float]]] | None = None,
) -> dict[str, Any]:
    """Full PDF extraction pipeline returning pages, blocks, chrome, structure, crops, issues."""
    issues: dict[str, list[dict[str, Any]]] = {
        "missing_material": [],
        "indeterminable": [],
        "execution_failed": [],
    }
    if not pdf_path.is_file():
        issues["missing_material"].append(
            make_issue("ING-MISS-1", "missing_material", "file_absent", pdf_path.name, f"PDF not found: {pdf_path}")
        )
        return {"file": pdf_path.name, "status": "failed", "issues": issues, "pages": [], "figures": [], "tables": [], "equations": [], "sections": []}

    head = pdf_path.read_bytes()[:5]
    if head != b"%PDF-":
        issues["execution_failed"].append(
            make_issue("ING-BAD-1", "execution_failed", "parse_failed", pdf_path.name, "File does not begin with %PDF- magic header")
        )
        return {"file": pdf_path.name, "status": "failed", "issues": issues, "pages": [], "figures": [], "tables": [], "equations": [], "sections": []}

    raw_pages: list[dict[str, Any]] = []
    used_extractor = None
    last_err = None
    for name, fn in (
        ("fitz", _extract_raw_pages_fitz),
        ("pdftotext-bbox-layout", _extract_raw_pages_pdftotext_bbox),
        ("pdfplumber", _extract_raw_pages_pdfplumber),
        ("pypdf", _extract_raw_pages_pypdf),
    ):
        try:
            rp, err = fn(pdf_path)
        except (ImportError, ModuleNotFoundError) as exc:
            last_err = f"{name}_unavailable: {exc}"
            continue
        if err == "encrypted_pdf":
            issues["execution_failed"].append(
                make_issue("ING-ENC-1", "execution_failed", "encrypted_pdf", pdf_path.name, "PDF is encrypted / password-protected")
            )
            return {"file": pdf_path.name, "status": "failed", "encrypted": True, "issues": issues, "pages": [], "figures": [], "tables": [], "equations": [], "sections": []}
        if rp:
            raw_pages = rp
            used_extractor = name
            break
        last_err = err

    if not raw_pages:
        issues["execution_failed"].append(
            make_issue("ING-FAIL-1", "execution_failed", "parse_failed", pdf_path.name, f"All PDF extractors failed: {last_err}")
        )
        return {"file": pdf_path.name, "status": "failed", "issues": issues, "pages": [], "figures": [], "tables": [], "equations": [], "sections": []}

    body_pages, chrome_pages = _detect_chrome_lines(raw_pages)
    ordered_pages: list[dict[str, Any]] = []
    ocr_used = False
    ocr_elapsed = 0.0
    unreadable_pages: list[int] = []
    block_seq = 0
    current_section = ""
    sections: list[dict[str, Any]] = []

    for idx, pg in enumerate(raw_pages):
        pno = pg["pdf_page"]
        w, h = float(pg["width"]), float(pg["height"])
        med_pt = float(pg.get("median_font_pt", 9.5))
        split_lines, n_splits = _split_gutter_straddling_lines(body_pages[idx], w)
        ord_lines = _xy_cut_order(split_lines, w, max(10.0, 1.25 * med_pt))
        page_text = "\n".join(l["text"] for l in ord_lines)
        non_ws = len(re.sub(r"\s+", "", page_text))
        garb_n = len(GARBAGE_RE.findall(page_text))
        garb_ratio = garb_n / max(1, non_ws)
        rm3_bad = pg["render_mode3_chars"] > 20 and (pg["render_mode3_garbage"] / max(1, pg["render_mode3_chars"])) >= 0.10

        # 3-level selective OCR (R3-09)
        need_ocr_reason = None
        if non_ws < 80 and pg["raster_area_ratio"] >= 0.25:
            need_ocr_reason = "low_text_raster_page"
        elif non_ws > 0 and garb_ratio >= 0.15:
            need_ocr_reason = "garbage_cmap"
        elif rm3_bad:
            need_ocr_reason = "corrupt_hidden_ocr"

        page_ocr = False
        low_conf_digits: list[dict[str, Any]] = []
        if need_ocr_reason and not skip_ocr:
            if ocr_elapsed < OCR_TOTAL_BUDGET_S and shutil.which("tesseract"):
                t0 = time.time()
                with tempfile.TemporaryDirectory(prefix="p2s_ocr_") as td:
                    png_p = pathlib.Path(td) / f"p{pno}.png"
                    if _render_pdf_page_png(pdf_path, pno, png_p, dpi=220):
                        rem_t = max(5, int(min(OCR_PAGE_TIMEOUT_S, OCR_TOTAL_BUDGET_S - ocr_elapsed)))
                        ocr_txt, lcd, oerr = _run_tesseract_on_image(png_p, tess_langs, timeout=rem_t)
                        ocr_elapsed += time.time() - t0
                        if ocr_txt.strip() and not oerr:
                            page_ocr = True
                            ocr_used = True
                            low_conf_digits = lcd
                            page_text = (page_text + "\n" + ocr_txt).strip() if need_ocr_reason == "low_text_raster_page" and page_text else ocr_txt.strip()
                            for li, oln in enumerate(ocr_txt.splitlines()):
                                if oln.strip():
                                    ord_lines.append({"text": oln.strip(), "bbox": [20.0, 20.0 + li * 12.0, w - 20.0, 30.0 + li * 12.0], "size": 9.5, "dir": (1.0, 0.0), "spans": []})
                            if lcd:
                                issues["indeterminable"].append(
                                    make_issue(
                                        f"OCR-CONF-P{pno}", "indeterminable", "low_ocr_confidence",
                                        f"{pdf_path.name}:p{pno}",
                                        f"{len(lcd)} OCR digit token(s) below confidence 80",
                                        mitigation="Verify manually against scanned page image; logged in uncertainty.",
                                    )
                                )
                        else:
                            unreadable_pages.append(pno)
                            issues["execution_failed"].append(
                                make_issue(f"OCR-ERR-P{pno}", "execution_failed", "parse_failed", f"{pdf_path.name}:p{pno}", f"OCR failed ({need_ocr_reason}): {oerr}")
                            )
            else:
                unreadable_pages.append(pno)
                sub = "missing_binary" if not shutil.which("tesseract") else "budget_exhausted"
                issues["execution_failed"].append(
                    make_issue(f"OCR-SKIP-P{pno}", "execution_failed", sub, f"{pdf_path.name}:p{pno}", f"OCR required ({need_ocr_reason}) but unavailable/capped")
                )

        # Assign compact block handles (B001..) for short-handle hydration, tracking reading-order sections
        def _is_section_heading(line_obj: dict[str, Any]) -> bool:
            txt_s = str(line_obj.get("text") or "").strip()
            if not txt_s or len(txt_s) > 95 or txt_s.isdigit():
                return False
            if FIG_CAPTION_RE.match(txt_s) or TBL_CAPTION_RE.match(txt_s):
                return False
            if SECTION_RE.match(txt_s):
                return True
            # Detect unnumbered bold/larger-font academic headings (e.g., NeurIPS "Model Architecture", "Training")
            sz = float(line_obj.get("size", med_pt))
            y0_ln = float(line_obj["bbox"][1])
            if pno == 1 and y0_ln < 0.35 * h:
                return False
            if (
                sz >= 1.09 * med_pt
                and 3 <= len(txt_s) <= 72
                and not txt_s.endswith((".", ",", ";", ":"))
                and not any(sym in txt_s for sym in ("=", "\u2211", "\u222b", "(", ")"))
                and bool(re.search(r"[A-Za-z\u4e00-\u9fff]{3,}", txt_s))
            ):
                return True
            return False

        blocks: list[dict[str, Any]] = []
        buf: list[str] = []
        buf_box = None
        buf_sec = current_section
        for ln in ord_lines:
            is_hdg = _is_section_heading(ln)
            if is_hdg:
                if buf and buf_box:
                    block_seq += 1
                    blocks.append({"block_id": f"B{block_seq:03d}", "pdf_page": pno, "section": buf_sec, "text": " ".join(buf), "bbox_norm": [round(buf_box[0]/w, 4), round(buf_box[1]/h, 4), round(buf_box[2]/w, 4), round(buf_box[3]/h, 4)]})
                    buf = []
                    buf_box = None
                current_section = ln["text"].strip()
                sections.append({"title": current_section, "pdf_page": pno, "y0_norm": round(float(ln["bbox"][1]) / max(1.0, h), 4)})
                buf_sec = current_section
            if not buf:
                buf = [ln["text"]]
                buf_box = list(ln["bbox"])
                buf_sec = current_section
            elif not is_hdg and len(" ".join(buf)) + len(ln["text"]) < 420 and (ln["bbox"][1] - buf_box[3]) < max(14.0, 1.3 * med_pt) and abs(ln["bbox"][0] - buf_box[0]) < 45:
                buf.append(ln["text"])
                buf_box = [min(buf_box[0], ln["bbox"][0]), min(buf_box[1], ln["bbox"][1]), max(buf_box[2], ln["bbox"][2]), max(buf_box[3], ln["bbox"][3])]
            else:
                block_seq += 1
                blocks.append({"block_id": f"B{block_seq:03d}", "pdf_page": pno, "section": buf_sec, "text": " ".join(buf), "bbox_norm": [round(buf_box[0]/w, 4), round(buf_box[1]/h, 4), round(buf_box[2]/w, 4), round(buf_box[3]/h, 4)]})
                buf = [ln["text"]]
                buf_box = list(ln["bbox"])
                buf_sec = current_section
        if buf and buf_box:
            block_seq += 1
            blocks.append({"block_id": f"B{block_seq:03d}", "pdf_page": pno, "section": buf_sec, "text": " ".join(buf), "bbox_norm": [round(buf_box[0]/w, 4), round(buf_box[1]/h, 4), round(buf_box[2]/w, 4), round(buf_box[3]/h, 4)]})

        ordered_pages.append(
            {
                "pdf_page": pno,
                "printed_page": pg.get("printed_page"),
                "width": round(w, 2),
                "height": round(h, 2),
                "median_font_pt": med_pt,
                "gutter_splits": n_splits,
                "garbage_cmap_ratio": round(garb_ratio, 4),
                "ocr_used": page_ocr,
                "ocr_reason": need_ocr_reason,
                "ocr_low_conf_digits": low_conf_digits,
                "text": page_text,
                "blocks": blocks,
                "chrome": chrome_pages[idx],
                "lines": ord_lines,
            }
        )

    figures = _extract_figures_and_crops(pdf_path, ordered_pages, crops_dir, overrides or {})
    tables = _extract_tables(pdf_path, ordered_pages)

    # Extract title, sections, equations
    title = ""
    if ordered_pages and ordered_pages[0]["lines"]:
        top_lines = [l for l in ordered_pages[0]["lines"] if l["bbox"][1] < 0.35 * ordered_pages[0]["height"]]
        if top_lines:
            best = max(top_lines, key=lambda l: (round(l["size"], 1), -l["bbox"][1]))
            title = best["text"].strip()

    equations: list[dict[str, Any]] = []
    for pg in ordered_pages:
        for ln in pg["lines"]:
            t = ln["text"].strip()
            em = EQ_RE.search(t)
            if em and any(sym in t for sym in ("=", "+", "-", "\u2211", "\u222b", "/")) and len(t) <= 120:
                equations.append({"id": f"Eq{em.group(1)}", "label": f"Eq. ({em.group(1)})", "num": em.group(1), "pdf_page": pg["pdf_page"], "text": t})

    # Strip heavy `lines` spans from saved JSON copy to keep pages.json compact
    compact_pages = [{k: v for k, v in pg.items() if k != "lines"} for pg in ordered_pages]
    parse_status = "ok"
    if unreadable_pages:
        parse_status = "failed" if len(unreadable_pages) == len(ordered_pages) else "partial"

    return {
        "file": pdf_path.name,
        "path": str(pdf_path),
        "sha256": sha256_file(pdf_path),
        "status": parse_status,
        "encrypted": False,
        "extractor": used_extractor,
        "page_count": len(compact_pages),
        "ocr_used": ocr_used,
        "unreadable_pages": unreadable_pages,
        "title": title,
        "sections": sections,
        "figures": figures,
        "tables": tables,
        "equations": equations,
        "pages": compact_pages,
        "issues": issues,
    }


def parse_crop_overrides(raw_specs: list[str]) -> dict[str, tuple[int, list[float]]]:
    """Parse --crop-override entries of form 'ID=page:x0,y0,x1,y1' (normalized 0..1)."""
    out: dict[str, tuple[int, list[float]]] = {}
    for spec in raw_specs:
        if "=" not in spec or ":" not in spec:
            raise ValueError(f"Invalid --crop-override '{spec}'; expected ID=page:x0,y0,x1,y1")
        cid, rest = spec.split("=", 1)
        p_str, coords_str = rest.split(":", 1)
        coords = [float(x.strip()) for x in coords_str.split(",")]
        if len(coords) != 4 or not (0 <= coords[0] < coords[2] <= 1 and 0 <= coords[1] < coords[3] <= 1):
            raise ValueError(f"Invalid normalized bbox in '{spec}'")
        out[cid.strip()] = (int(p_str.strip()), coords)
    return out
