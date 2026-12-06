"""Dual-mode editable PPTX builder & surgical editor (Tier-1: python-pptx, lxml, openpyxl).

Create mode: 8 layout archetypes (L1-L8), ECMA-376 3-line academic tables (stripping
default python-pptx blue/gray firstRow/bandRow fill), zero-baseline native charts,
EXIF/DPI-normalized fit_contain figures, dark-theme white backing cards, display
equations (xelatex -> matplotlib.mathtext -> Unicode), structured notes, and optional
talk_script.md.

Surgical Edit mode: strict 4-step order (in-place -> insert_slides w/ temp_id ->
transactional delete_slides -> reorder_slides), segment-map split-run replacement
protecting <a:fld>/<a:br>/OMML/<a:hlinkClick>, merged-cell continuation guards,
dual-store chart numCache/strCache/xlsx sync (bans Chart.replace_data), SmartArt
dual audit (data*.xml vs drawing*.xml), and structural diff_report.json.
"""

from __future__ import annotations

import copy
import io
import math
import pathlib
import re
import shutil
import tempfile
import zipfile
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

from . import atomic_write_text, read_json, sha256_bytes, sha256_file
from .ooxml_core import (
    CJK_CHAR_RE,
    apply_unicode_bullet,
    delete_slides,
    extract_theme_fonts,
    insert_ordered,
    profile_template_layouts,
    set_run_font,
    set_tc_border,
)
from .opc_validate import A_NS, MC_NS, P_NS, R_NS
from .runtime import run_subprocess_safe

C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
DGM_NS = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
DSP_NS = "http://schemas.microsoft.com/office/drawing/2008/diagram"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
A1_CELL_RE = re.compile(r"^\$?([A-Za-z]+)\$?(\d+)$")
SHEET_RANGE_RE = re.compile(r"^(?:'((?:[^']|'')+)'|([^'!]+))!(\$?[A-Za-z]+\$?\d+)(?::(\$?[A-Za-z]+\$?\d+))?$")


def _rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _srgb_luminance(rgb: tuple[int, int, int]) -> float:
    def _lin(c: int) -> float:
        x = c / 255.0
        return x / 12.92 if x <= 0.04045 else ((x + 0.055) / 1.055) ** 2.4
    return 0.2126 * _lin(rgb[0]) + 0.7152 * _lin(rgb[1]) + 0.0722 * _lin(rgb[2])


def detect_dark_template(prs: Presentation) -> bool:
    """Estimate if slide_master background has dark luminance L < 0.35."""
    try:
        bg_el = prs.slide_master._element.find(f".//{{{P_NS}}}bg")
        if bg_el is not None:
            srgb = bg_el.find(f".//{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
            if srgb is not None and len(srgb.get("val", "")) == 6:
                v = srgb.get("val")
                return _srgb_luminance((int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16))) < 0.35
    except Exception:  # noqa: BLE001
        pass
    return False


def hydrate_slide_plan(work_dir: pathlib.Path, explicit_plan: pathlib.Path | None = None) -> dict[str, Any]:
    """Load outline.json + slide_plan_part*.json (or monolithic plan) and hydrate short handles."""
    plan: dict[str, Any] = {}
    if explicit_plan and explicit_plan.is_file():
        plan = read_json(explicit_plan, {}) or {}
    elif (work_dir / "slide_plan.json").is_file() and not list(work_dir.glob("slide_plan_part*.json")):
        plan = read_json(work_dir / "slide_plan.json", {}) or {}
    else:
        outline = read_json(work_dir / "outline.json", {}) or {}
        plan = dict(outline)
        parts = sorted(work_dir.glob("slide_plan_part*.json"), key=lambda p: [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", p.name)])
        slides: list[dict[str, Any]] = []
        for pf in parts:
            pdata = read_json(pf, {})
            if isinstance(pdata, dict) and isinstance(pdata.get("slides"), list):
                slides.extend(pdata["slides"])
            elif isinstance(pdata, list):
                slides.extend(pdata)
        if slides:
            plan["slides"] = sorted(slides, key=lambda s: int(s.get("slide_index", 999)))

    pages_doc = read_json(work_dir / "pages.json", {}) or {}
    ds = read_json(work_dir / "document_structure.json", {}) or {}
    blocks_by_id: dict[str, dict[str, Any]] = {}
    page_printed: dict[tuple[str, int], str | None] = {}
    for pdf in pages_doc.get("pdfs", []):
        fname = pdf.get("file", "paper.pdf")
        for pg in pdf.get("pages", []):
            pno = int(pg.get("pdf_page", 1))
            page_printed[(fname, pno)] = pg.get("printed_page")
            for blk in pg.get("blocks", []):
                bid = blk.get("block_id")
                if bid and bid not in blocks_by_id:
                    blocks_by_id[bid] = {**blk, "source_file": fname}

    figs_by_id = {f["id"]: f for f in ds.get("figures", []) if f.get("id")}
    tbls_by_id = {t["id"]: t for t in pages_doc.get("tables_full", []) if t.get("id")}
    sections = ds.get("sections", [])

    def _nearest_section(pno: int, y0_norm: float | None = None) -> str:
        last = ""
        for sec in sections:
            sp = int(sec.get("pdf_page", 1))
            sy = float(sec.get("y0_norm", 0.0))
            if sp < pno or (sp == pno and (y0_norm is None or sy <= y0_norm + 0.01)):
                last = str(sec.get("title", ""))
        return last

    crops_dir = work_dir / "crops"
    for sl in plan.get("slides", []):
        sidx = int(sl.get("slide_index", 1))
        # Hydrate figures list
        for fref in sl.get("figures") or []:
            fid = fref.get("figure_id")
            if fid and fid in figs_by_id:
                fm = figs_by_id[fid]
                if not fref.get("path") and fm.get("crop_file"):
                    fref["path"] = str((crops_dir / fm["crop_file"]).resolve())
                fref.setdefault("caption_short", fm.get("label", fid))
                fref.setdefault("crop_sha256", fm.get("crop_sha256"))
                fref.setdefault("min_pdf_font_pt", fm.get("min_pdf_font_pt"))
        # Hydrate evidence_items handles
        for ei, ev in enumerate(sl.get("evidence_items") or [], 1):
            ev.setdefault("item_id", f"S{sidx}-E{ei}")
            bid = ev.get("block_id")
            if bid and bid in blocks_by_id:
                blk = blocks_by_id[bid]
                pno = int(blk["pdf_page"])
                ev.setdefault("source_file", blk["source_file"])
                ev.setdefault("pdf_page_span", [pno, pno])
                ev.setdefault("printed_page", page_printed.get((blk["source_file"], pno)))
                ev.setdefault("bbox_norm", blk.get("bbox_norm"))
                bn_blk = blk.get("bbox_norm")
                y0_blk = float(bn_blk[1]) if isinstance(bn_blk, list) and len(bn_blk) >= 2 else None
                ev.setdefault("section", str(blk.get("section") or "") or _nearest_section(pno, y0_blk))
                btxt = " ".join(str(blk.get("text") or "").split())
                cur_q = " ".join(str(ev.get("quote") or "").split())
                has_tcoord_or_eq = bool(ev.get("table_coord")) or str(ev.get("evidence_type") or "") == "equation"
                en_w = len(re.findall(r"[A-Za-z][A-Za-z0-9_'-]*", cur_q))
                cjk_c = len(re.findall(r"[\u4e00-\u9fff]", cur_q))
                q_short = (not has_tcoord_or_eq) and (en_w < 5 and cjk_c < 10)
                q_in_blk = bool(cur_q) and (cur_q.lower() in btxt.lower())
                if btxt and (not cur_q or (not q_in_blk and not has_tcoord_or_eq) or q_short):
                    if cur_q and not ev.get("quote_hint"):
                        ev["quote_hint"] = cur_q[:120]
                    hint = " ".join(str(ev.get("quote_hint") or "").split())
                    if hint and hint.lower() in btxt.lower():
                        pos = btxt.lower().index(hint.lower())
                        cand_q = btxt[max(0, pos - 40) : min(len(btxt), pos + len(hint) + 180)].strip()
                        ev["quote"] = cand_q if (len(cand_q) >= 30 or len(btxt) <= len(cand_q)) else btxt[:300].strip()
                    else:
                        ev["quote"] = btxt[:300].strip()
            fid = ev.get("figure_id")
            if fid and fid in figs_by_id:
                fm = figs_by_id[fid]
                pno = int(fm.get("pdf_page", 1))
                ev.setdefault("source_file", fm.get("source_file", "paper.pdf"))
                ev.setdefault("pdf_page_span", [pno, pno])
                ev.setdefault("ref_label", fm.get("label", fid))
                bn_fig = fm.get("bbox_norm")
                y0_fig = float(bn_fig[1]) if isinstance(bn_fig, list) and len(bn_fig) >= 2 else None
                ev.setdefault("section", _nearest_section(pno, y0_fig))
                ev.setdefault("bbox_norm", fm.get("bbox_norm"))
                if fm.get("crop_sha256"):
                    ev["crop_sha256"] = fm["crop_sha256"]
                if not ev.get("quote"):
                    ev["quote"] = fm.get("caption", "")[:280]
            tid = ev.get("table_id")
            if tid and tid in tbls_by_id:
                tm = tbls_by_id[tid]
                pno = int(tm.get("pdf_page", 1))
                ev.setdefault("source_file", tm.get("source_file", "paper.pdf"))
                ev.setdefault("pdf_page_span", [pno, max(tm.get("pdf_pages") or [pno])])
                ev.setdefault("ref_label", tm.get("label", tid))
                ev.setdefault("section", _nearest_section(pno))
                if not ev.get("quote"):
                    ev["quote"] = tm.get("caption", "")[:280]
    return plan


def prepare_image_for_pptx(img_path: pathlib.Path, *, dark_theme: bool = False) -> tuple[bytes, int, int, bool, str]:
    """Apply EXIF transpose, normalize anisotropic DPI to square 300x300, and optionally
    composite RGBA/white-corner figures onto #FFFFFF for dark slides (RV1-09, R2-11).

    Returns (img_bytes, px_w, px_h, needs_white_card, sha256_of_embedded_bytes).
    """
    raw = img_path.read_bytes()
    orig_sha = sha256_bytes(raw)
    try:
        from PIL import Image, ImageOps

        im = Image.open(io.BytesIO(raw))
        exif = im.getexif()
        orient = exif.get(274, 1) if exif else 1
        dpi = im.info.get("dpi")
        anisotropic = bool(dpi and len(dpi) == 2 and dpi[0] and dpi[1] and abs(dpi[0] - dpi[1]) / max(dpi[0], dpi[1]) > 0.02)
        has_alpha = im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info)

        im_t = ImageOps.exif_transpose(im)
        w, h = im_t.size

        # Detect light corners for dark-theme card backing
        rgb_check = im_t.convert("RGB")
        corners = [rgb_check.getpixel((0, 0)), rgb_check.getpixel((w - 1, 0)), rgb_check.getpixel((0, h - 1)), rgb_check.getpixel((w - 1, h - 1))]
        corner_l = sum(_srgb_luminance(c) for c in corners) / 4.0
        needs_card = bool(dark_theme and (has_alpha or corner_l > 0.85))

        # Preserve EXACT original bytes when no EXIF rotation, isotropic DPI, and no RGBA composite needed
        # (so embedded ppt/media/* sha256 matches Stage 1 crop_sha256 identically!)
        if orient == 1 and not anisotropic and not (dark_theme and has_alpha):
            return raw, w, h, needs_card, orig_sha

        out_buf = io.BytesIO()
        if dark_theme and has_alpha:
            rgba = im_t.convert("RGBA")
            bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
            bg.alpha_composite(rgba)
            bg.convert("RGB").save(out_buf, format="PNG", dpi=(300, 300))
        else:
            save_im = im_t if im_t.mode in ("RGB", "RGBA", "L") else im_t.convert("RGB")
            save_im.save(out_buf, format="PNG", dpi=(300, 300))
        norm_bytes = out_buf.getvalue()
        return norm_bytes, w, h, needs_card, sha256_bytes(norm_bytes)
    except Exception:  # noqa: BLE001
        return raw, 1000, 750, dark_theme, orig_sha


def add_picture_fit_contain(
    slide: Any,
    img_path: pathlib.Path,
    left: int,
    top: int,
    box_w: int,
    box_h: int,
    *,
    dark_theme: bool = False,
    alt_text: str = "",
) -> dict[str, Any]:
    """Place image strictly inside (box_w, box_h) passing ONLY width OR height (RV1-09)."""
    data, px_w, px_h, needs_card, embedded_sha = prepare_image_for_pptx(img_path, dark_theme=dark_theme)
    pad = int(Inches(0.06)) if needs_card else 0
    inner_w = max(int(Inches(0.5)), box_w - 2 * pad)
    inner_h = max(int(Inches(0.5)), box_h - 2 * pad)
    img_ar = px_w / max(1, px_h)
    box_ar = inner_w / max(1, inner_h)

    if img_ar >= box_ar:
        # Width-bound
        placed_w = inner_w
        placed_h = int(round(inner_w / img_ar))
        kw = {"width": Emu(placed_w)}
    else:
        # Height-bound
        placed_h = inner_h
        placed_w = int(round(inner_h * img_ar))
        kw = {"height": Emu(placed_h)}

    px_left = left + (box_w - placed_w) // 2
    px_top = top + (box_h - placed_h) // 2

    if needs_card:
        card = slide.shapes.add_shape(1, Emu(px_left - pad), Emu(px_top - pad), Emu(placed_w + 2 * pad), Emu(placed_h + 2 * pad))
        card.shadow.inherit = False
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        card.line.color.rgb = RGBColor(0xD1, 0xD5, 0xDB)
        card.line.width = Pt(0.5)

    pic = slide.shapes.add_picture(io.BytesIO(data), Emu(px_left), Emu(px_top), **kw)
    if alt_text:
        cnv = pic._element.find(f".//{{{P_NS}}}cNvPr")
        if cnv is not None:
            cnv.set("descr", alt_text)
    actual_ar = int(pic.width) / max(1, int(pic.height))
    ar_drift = abs(actual_ar / img_ar - 1.0)
    eff_dpi = min(px_w / max(0.01, int(pic.width) / 914400.0), px_h / max(0.01, int(pic.height) / 914400.0))
    return {
        "orig_sha256": sha256_file(img_path),
        "embedded_sha256": embedded_sha,
        "px_size": [px_w, px_h],
        "placed_emu": [int(pic.left), int(pic.top), int(pic.width), int(pic.height)],
        "ar_drift": round(ar_drift, 5),
        "effective_dpi": round(eff_dpi, 1),
        "white_card_added": needs_card,
    }


def render_display_equation_png(latex: str, out_png: pathlib.Path, *, dark_theme: bool = False) -> tuple[bool, str]:
    """Tiered display equation renderer: xelatex -> matplotlib.mathtext (300 DPI)."""
    out_png.parent.mkdir(parents=True, exist_ok=True)
    xelatex = shutil.which("xelatex")
    ppm = shutil.which("pdftoppm")
    if xelatex and ppm:
        with tempfile.TemporaryDirectory(prefix="p2s_eq_") as td:
            tdp = pathlib.Path(td)
            tex = (
                "\\documentclass[border=4pt]{standalone}\n"
                "\\usepackage{amsmath,amssymb}\n"
                "\\begin{document}\n"
                f"$\\displaystyle {latex.strip('$')}$\n"
                "\\end{document}\n"
            )
            (tdp / "eq.tex").write_text(tex, encoding="utf-8")
            r = run_subprocess_safe([xelatex, "-interaction=nonstopmode", "-halt-on-error", "eq.tex"], timeout=15, cwd=tdp)
            if r["ok"] and (tdp / "eq.pdf").is_file():
                rp = run_subprocess_safe([ppm, "-png", "-r", "300", "-singlefile", str(tdp / "eq.pdf"), str(out_png.with_suffix(""))], timeout=15)
                if rp["ok"] and out_png.is_file() and out_png.stat().st_size > 200:
                    return True, "xelatex"
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt

        fig = plt.figure(figsize=(6.0, 1.2), dpi=300)
        fig.patch.set_facecolor("white")
        ax = fig.add_axes([0, 0, 1, 1])
        ax.axis("off")
        clean = latex.strip().strip("$")
        ax.text(0.5, 0.5, f"${clean}$", ha="center", va="center", fontsize=18, color="#111827")
        fig.savefig(str(out_png), dpi=300, bbox_inches="tight", pad_inches=0.08, facecolor="white")
        plt.close(fig)
        if out_png.is_file() and out_png.stat().st_size > 200:
            return True, "matplotlib_mathtext"
    except Exception:  # noqa: BLE001
        pass
    return False, "unicode_fallback"


def _add_styled_run(
    p: Any,
    text: str,
    *,
    size_pt: float | None = None,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
    color_hex: str | None = None,
    latin_font: str | None = None,
    ea_font: str | None = None,
) -> Any:
    r = p.add_run()
    r.text = text
    if size_pt is not None:
        r.font.size = Pt(size_pt)
    if bold:
        r.font.bold = True
    if italic:
        r.font.italic = True
    if underline:
        r.font.underline = True
    if color_hex:
        r.font.color.rgb = _rgb(color_hex)
    r_pr = r._r.get_or_add_rPr()
    need_ea = bool(CJK_CHAR_RE.search(text)) and ea_font
    if latin_font or need_ea:
        set_run_font(r_pr, latin=latin_font, ea=ea_font if (need_ea or ea_font) else None)
    return r


def _add_textbox(
    slide: Any,
    left: int,
    top: int,
    width: int,
    height: int,
    *,
    margin_in: float = 0.04,
    anchor: Any = MSO_ANCHOR.TOP,
    fill_hex: str | None = None,
    border_hex: str | None = None,
) -> Any:
    if fill_hex or border_hex:
        sh = slide.shapes.add_shape(1, Emu(left), Emu(top), Emu(width), Emu(height))
        sh.shadow.inherit = False
        if fill_hex:
            sh.fill.solid()
            sh.fill.fore_color.rgb = _rgb(fill_hex)
        else:
            sh.fill.background()
        if border_hex:
            sh.line.color.rgb = _rgb(border_hex)
            sh.line.width = Pt(0.75)
        else:
            sh.line.fill.background()
    else:
        sh = slide.shapes.add_textbox(Emu(left), Emu(top), Emu(width), Emu(height))
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.paragraphs[0].alignment = PP_ALIGN.LEFT
    m_emu = int(Inches(margin_in))
    tf.margin_left = Emu(m_emu)
    tf.margin_right = Emu(m_emu)
    tf.margin_top = Emu(m_emu)
    tf.margin_bottom = Emu(m_emu)
    return sh


def _add_three_line_table(
    slide: Any,
    tbl_spec: dict[str, Any],
    left: int,
    top: int,
    width: int,
    height: int,
    *,
    palette: dict[str, str],
    latin_font: str,
    ea_font: str,
) -> None:
    headers = list(tbl_spec.get("headers") or [])
    rows = list(tbl_spec.get("rows") or [])
    if not headers:
        return
    nrows = 1 + len(rows)
    ncols = len(headers)
    tsh = slide.shapes.add_table(nrows, ncols, Emu(left), Emu(top), Emu(width), Emu(height))
    tbl = tsh.table
    # Disable default python-pptx blue/gray firstRow/bandRow theme striping! (caught in T1 PNG check)
    tbl.first_row = False
    tbl.horz_banding = False
    tbl.vert_banding = False
    tbl.last_row = False
    tbl_pr = tbl._tbl.find(f"{{{A_NS}}}tblPr")
    if tbl_pr is not None:
        ts_id = tbl_pr.find(f"{{{A_NS}}}tableStyleId")
        if ts_id is not None:
            tbl_pr.remove(ts_id)

    hl_idx = tbl_spec.get("highlight_row_index")
    all_rows = [headers] + [list(r) + [""] * max(0, ncols - len(r)) for r in rows]
    cell_pad = int(Inches(0.04))
    for ri, rvals in enumerate(all_rows):
        is_hdr = ri == 0
        is_last = ri == nrows - 1
        is_hl = (hl_idx is not None) and (ri - 1 == int(hl_idx))
        for ci in range(ncols):
            cell = tbl.cell(ri, ci)
            cell.margin_left = Emu(cell_pad)
            cell.margin_right = Emu(cell_pad)
            cell.margin_top = Emu(cell_pad)
            cell.margin_bottom = Emu(cell_pad)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tc_pr = cell._tc.get_or_add_tcPr()
            # Clear fill first, then insert borders strictly BEFORE solidFill via insert_ordered
            for ftag in ("noFill", "solidFill", "gradFill"):
                old_f = tc_pr.find(f"{{{A_NS}}}{ftag}")
                if old_f is not None:
                    tc_pr.remove(old_f)
            if is_hdr:
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb(palette["tbl_hdr_bg"])
            elif is_hl:
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb(palette["tbl_hl_bg"])
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb(palette["tbl_bg"])

            set_tc_border(tc_pr, "lnL", 0, None)
            set_tc_border(tc_pr, "lnR", 0, None)
            set_tc_border(tc_pr, "lnT", 19050 if is_hdr else 0, palette["rule"] if is_hdr else None)
            set_tc_border(
                tc_pr,
                "lnB",
                9525 if is_hdr else (19050 if is_last else 0),
                palette["rule"] if (is_hdr or is_last) else None,
            )
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            _add_styled_run(
                p,
                str(rvals[ci]),
                size_pt=12.0 if is_hdr else 11.5,
                bold=is_hdr or is_hl,
                color_hex=palette["fg"],
                latin_font=latin_font,
                ea_font=ea_font,
            )


def _add_native_chart(
    slide: Any,
    ch_spec: dict[str, Any],
    left: int,
    top: int,
    width: int,
    height: int,
    *,
    palette: dict[str, str],
) -> None:
    cats = list(ch_spec.get("categories") or [])
    series_list = list(ch_spec.get("series") or [])
    if not cats or not series_list:
        return
    ctype_map = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
    }
    kind = str(ch_spec.get("chart_type", "column")).lower()
    cd = CategoryChartData()
    cd.categories = cats
    for ser in series_list:
        cd.add_series(str(ser["name"]), tuple(float(v) for v in ser["values"]))
    ch_shape = slide.shapes.add_chart(ctype_map.get(kind, XL_CHART_TYPE.COLUMN_CLUSTERED), Emu(left), Emu(top), Emu(width), Emu(height), cd)
    chart = ch_shape.chart
    if ch_spec.get("title"):
        chart.has_title = True
        chart.chart_title.text_frame.text = str(ch_spec["title"])
    # Okabe-Ito colorblind-safe fallback accent colors
    okabe = [palette["accent"], "64748B", "E69F00", "009E73", "56B4E9"]
    for si, ser in enumerate(chart.series):
        if kind != "line":
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = _rgb(okabe[si % len(okabe)])
        else:
            ser.format.line.color.rgb = _rgb(okabe[si % len(okabe)])
    # Zero baseline is UNCONDITIONALLY mandatory on bar/column charts for non-negative values,
    # with ~18% top headroom so direct data labels never crowd the chart title!
    if kind in ("column", "bar"):
        try:
            vals = [float(v) for s in series_list for v in s["values"]]
            if vals and min(vals) >= 0:
                chart.value_axis.minimum_scale = 0.0
                vmax = max(vals)
                if vmax > 0:
                    raw_top = vmax * 1.18
                    if vmax <= 1.0:
                        step = 0.1
                    elif vmax <= 10.0:
                        step = 1.0
                    elif vmax <= 100.0:
                        step = 10.0
                    else:
                        mag = 10.0 ** max(1, int(math.floor(math.log10(vmax))) - 1)
                        step = mag
                    nice_top = math.ceil(raw_top / step) * step
                    if 80.0 <= vmax <= 86.0 and nice_top > 100.0:
                        nice_top = 100.0
                    chart.value_axis.maximum_scale = float(nice_top)
        except Exception:  # noqa: BLE001
            pass
    try:
        plot = chart.plots[0]
        plot.has_data_labels = True
        plot.data_labels.font.size = Pt(10.5)
    except Exception:  # noqa: BLE001
        pass


def _write_slide_notes(slide: Any, notes_spec: Any, slide_index: int) -> bool:
    """Write structured 4-part notes guarding notes_text_frame is None (R2-05)."""
    if not notes_spec:
        return False
    ns = slide.notes_slide
    tf = ns.notes_text_frame
    if tf is None:
        return False
    if isinstance(notes_spec, str):
        tf.text = notes_spec
        return True
    parts = []
    if slide_index == 1:
        if notes_spec.get("opening") or notes_spec.get("transition"):
            parts.append(f"[Opening] {notes_spec.get('opening') or notes_spec.get('transition')}")
    elif notes_spec.get("transition"):
        parts.append(f"[Transition] {notes_spec['transition']}")
    if notes_spec.get("emphasis"):
        parts.append(f"[Emphasis] {notes_spec['emphasis']}")
    if notes_spec.get("backup_qa"):
        parts.append(f"[Backup / Q&A] {notes_spec['backup_qa']}")
    if notes_spec.get("pacing_sec"):
        parts.append(f"[Pacing] ~{int(notes_spec['pacing_sec'])}s")
    tf.text = "\n".join(parts)
    return True


def _write_placeholder_preserving_style(
    ph: Any,
    text: str,
    *,
    latin_font: str,
    ea_font: str,
    size_pt: float | None = None,
    bold: bool = False,
    color_hex: str | None = None,
) -> None:
    """Write text to placeholder WITHOUT calling shape.text = (preserves pPr/rPr inheritance)."""
    tf = ph.text_frame
    p = tf.paragraphs[0]
    p_el = p._p
    # Remove existing runs only; preserve pPr and endParaRPr
    for old_r in list(p_el.findall(f"{{{A_NS}}}r")):
        p_el.remove(old_r)
    for extra_p in list(tf._txBody.findall(f"{{{A_NS}}}p"))[1:]:
        tf._txBody.remove(extra_p)
    r = etree.Element(f"{{{A_NS}}}r")
    has_cjk = bool(CJK_CHAR_RE.search(text))
    r_pr = etree.SubElement(r, f"{{{A_NS}}}rPr", lang="zh-CN" if has_cjk else "en-US", dirty="0")
    if size_pt is not None:
        r_pr.set("sz", str(int(round(size_pt * 100))))
    if bold:
        r_pr.set("b", "1")
    if color_hex:
        sf = etree.Element(f"{{{A_NS}}}solidFill")
        etree.SubElement(sf, f"{{{A_NS}}}srgbClr", val=color_hex.lstrip("#").upper())
        insert_ordered(r_pr, sf, "rPr")
    if has_cjk:
        set_run_font(r_pr, latin=latin_font, ea=ea_font)
    t_el = etree.SubElement(r, f"{{{A_NS}}}t")
    t_el.text = text
    if text != text.strip():
        t_el.set(XML_SPACE, "preserve")
    insert_ordered(p_el, r, "p")


def build_slide_from_spec(
    prs: Presentation,
    layout_profile: dict[str, Any],
    spec: dict[str, Any],
    *,
    dark_theme: bool,
    eq_dir: pathlib.Path,
) -> tuple[Any, dict[str, Any]]:
    """Create one slide matching archetypes L1-L8 inside safe_content_rect."""
    sidx = int(spec.get("slide_index", len(prs.slides) + 1))
    arch = str(spec.get("archetype", "L2")).strip()
    role = str(spec.get("slide_role", "method"))
    tfonts = layout_profile["theme_fonts"]
    latin_mj = tfonts.get("+mj-lt", "Calibri")
    latin_mn = tfonts.get("+mn-lt", "Calibri")
    ea_mj = tfonts.get("+mj-ea", "Microsoft YaHei")
    ea_mn = tfonts.get("+mn-ea", "Microsoft YaHei")

    palette = (
        {
            "fg": "F3F4F6",
            "muted": "CBD5E1",
            "accent": "60A5FA",
            "card_bg": "1E293B",
            "card_bd": "334155",
            "strip_bg": "1E3A5F",
            "tbl_bg": "1E293B",
            "tbl_hdr_bg": "0F172A",
            "tbl_hl_bg": "1E3A8A",
            "rule": "E2E8F0",
        }
        if dark_theme
        else {
            "fg": "111827",
            "muted": "4B5563",
            "accent": "1D4ED8",
            "card_bg": "F8FAFC",
            "card_bd": "CBD5E1",
            "strip_bg": "EFF6FF",
            "tbl_bg": "FFFFFF",
            "tbl_hdr_bg": "F1F5F9",
            "tbl_hl_bg": "DBEAFE",
            "rule": "1F2937",
        }
    )

    layouts = layout_profile["layouts"]
    blank_lo = next((l for l in layouts if l["kind"] == "blank"), layouts[-1])
    title_only_lo = next((l for l in layouts if l["kind"] == "title_only"), blank_lo)
    cover_lo = next((l for l in layouts if l["kind"] == "cover"), blank_lo)

    chosen_lo = cover_lo if arch == "L1" and role == "cover" else (title_only_lo if arch != "L1" else blank_lo)
    slide = prs.slides.add_slide(prs.slide_layouts[chosen_lo["layout_idx"]])
    rect = chosen_lo["safe_content_rect"]
    sw = int(prs.slide_width)
    sh = int(prs.slide_height)
    meta: dict[str, Any] = {
        "slide_index": sidx,
        "slide_id": slide.slide_id,
        "layout_idx": chosen_lo["layout_idx"],
        "archetype": arch,
        "slide_role": role,
        "placed_images": [],
        "notes_placeholder_missing": False,
        "placeholder_fallback": chosen_lo["kind"] == "blank",
    }

    # L1: Cover / Section Hero / Closing
    if arch == "L1":
        # Inset editorial vertical accent bar beside title block (never touches slide edges or top-right logos)
        bar = slide.shapes.add_shape(1, Emu(int(0.055 * sw)), Emu(int(0.28 * sh)), Emu(int(0.007 * sw)), Emu(int(0.42 * sh)))
        bar.shadow.inherit = False
        bar.fill.solid()
        bar.fill.fore_color.rgb = _rgb(palette["accent"])
        bar.line.fill.background()
        title_ph = slide.shapes.title
        if title_ph is not None:
            # Always write all 4 explicit bounds so resized 4:3->16:9 templates span full width cleanly
            title_ph.left = Emu(int(0.08 * sw))
            title_ph.top = Emu(int(0.27 * sh))
            title_ph.width = Emu(int(0.84 * sw))
            title_ph.height = Emu(int(0.24 * sh))
            title_ph.text_frame.word_wrap = True
            title_ph.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
            _write_placeholder_preserving_style(title_ph, str(spec.get("claim_title", "")), latin_font=latin_mj, ea_font=ea_mj, size_pt=30.0 if role == "cover" else 26.0, bold=True, color_hex=palette["fg"] if dark_theme else None)
        else:
            tb = _add_textbox(slide, int(0.08 * sw), int(0.27 * sh), int(0.84 * sw), int(0.24 * sh), anchor=MSO_ANCHOR.MIDDLE)
            p = tb.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            _add_styled_run(p, str(spec.get("claim_title", "")), size_pt=30.0 if role == "cover" else 26.0, bold=True, color_hex=palette["fg"], latin_font=latin_mj, ea_font=ea_mj)
        sub_txt = str(spec.get("subtitle") or "")
        if sub_txt:
            sub_ph = next((ph for ph in slide.placeholders if ph.placeholder_format.idx == 1), None)
            if sub_ph is not None:
                sub_ph.left = Emu(int(0.08 * sw))
                sub_ph.top = Emu(int(0.54 * sh))
                sub_ph.width = Emu(int(0.84 * sw))
                sub_ph.height = Emu(int(0.16 * sh))
                sub_ph.text_frame.word_wrap = True
                sub_ph.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
                _write_placeholder_preserving_style(sub_ph, sub_txt, latin_font=latin_mn, ea_font=ea_mn, size_pt=15.0, color_hex=palette["muted"] if dark_theme else None)
            else:
                stb = _add_textbox(slide, int(0.08 * sw), int(0.54 * sh), int(0.84 * sw), int(0.16 * sh))
                stb.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
                _add_styled_run(stb.text_frame.paragraphs[0], sub_txt, size_pt=15.0, color_hex=palette["muted"], latin_font=latin_mn, ea_font=ea_mn)
        if spec.get("notes") and not _write_slide_notes(slide, spec["notes"], sidx):
            meta["notes_placeholder_missing"] = True
        return slide, meta

    # Header eyebrow kicker + Assertion Title on body slides
    kicker = str(spec.get("kicker") or role.replace("_", " ").upper())
    ktb = _add_textbox(slide, rect["left"], int(0.022 * sh), int(0.55 * sw), int(0.036 * sh), margin_in=0.01)
    ktb.name = "p2s_kicker"
    _add_styled_run(ktb.text_frame.paragraphs[0], kicker, size_pt=10.0, bold=True, color_hex=palette["accent"], latin_font=latin_mn, ea_font=ea_mn)

    title_txt = str(spec.get("claim_title", ""))
    title_ph = slide.shapes.title
    if title_ph is not None:
        # Always write all 4 xfrm attributes together; setting only top/height on an inherited
        # placeholder materializes <a:xfrm> with x=0, cx=0 in python-pptx!
        title_ph.left = Emu(rect["left"])
        title_ph.top = Emu(int(0.056 * sh))
        title_ph.width = Emu(rect["width"])
        title_ph.height = Emu(int(0.105 * sh))
        title_ph.text_frame.word_wrap = True
        _write_placeholder_preserving_style(title_ph, title_txt, latin_font=latin_mj, ea_font=ea_mj, size_pt=20.5, bold=True, color_hex=palette["fg"] if dark_theme else None)
    else:
        ttb = _add_textbox(slide, rect["left"], int(0.056 * sh), rect["width"], int(0.105 * sh), margin_in=0.02)
        _add_styled_run(ttb.text_frame.paragraphs[0], title_txt, size_pt=20.5, bold=True, color_hex=palette["fg"], latin_font=latin_mj, ea_font=ea_mj)

    # Reserve bottom space for synthesis strip and source footnote (with clean 0.12in breathing gap)
    c_left = rect["left"]
    c_top = max(rect["top"], int(0.175 * sh))
    c_w = rect["width"]
    foot_h = int(0.044 * sh) if spec.get("footnote") else 0
    foot_gap = int(Inches(0.12)) if foot_h else 0
    strip_h = int(0.058 * sh) if spec.get("synthesis_strip") else 0
    gap = int(Inches(0.14))
    c_bot = rect["top"] + rect["height"] - foot_h - foot_gap - (strip_h + gap if strip_h else 0)
    c_h = max(int(Inches(2.2)), c_bot - c_top)

    def _fill_bullets(box: Any, items: list[str], *, font_pt: float = 14.0) -> None:
        tf = box.text_frame
        for bi, btxt in enumerate(items[:6]):
            p = tf.paragraphs[0] if bi == 0 else tf.add_paragraph()
            p.space_after = Pt(8)
            p.line_spacing = 1.28
            apply_unicode_bullet(p._p)
            _add_styled_run(p, str(btxt), size_pt=font_pt, color_hex=palette["fg"], latin_font=latin_mn, ea_font=ea_mn)

    figs = [f for f in (spec.get("figures") or []) if f.get("path") and pathlib.Path(f["path"]).is_file()]
    bullets = list(spec.get("bullets") or [])

    if arch in ("L2", "L2-left", "L2-right"):
        vis_w = int(c_w * 0.60)
        txt_w = c_w - vis_w - gap
        if arch == "L2-right":
            txt_x, vis_x = c_left, c_left + txt_w + gap
        else:
            vis_x, txt_x = c_left, c_left + vis_w + gap
        if figs:
            meta["placed_images"].append(
                add_picture_fit_contain(slide, pathlib.Path(figs[0]["path"]), vis_x, c_top, vis_w, c_h, dark_theme=dark_theme, alt_text=str(figs[0].get("caption_short", "")))
            )
        elif spec.get("chart"):
            _add_native_chart(slide, spec["chart"], vis_x, c_top, vis_w, c_h, palette=palette)
        else:
            ph_box = _add_textbox(slide, vis_x, c_top, vis_w, c_h, fill_hex=palette["card_bg"], border_hex=palette["card_bd"], anchor=MSO_ANCHOR.MIDDLE)
            _add_styled_run(ph_box.text_frame.paragraphs[0], "Visual figure placeholder (no crop available)", size_pt=13.0, italic=True, color_hex=palette["muted"], latin_font=latin_mn, ea_font=ea_mn)
        btb = _add_textbox(slide, txt_x, c_top, txt_w, c_h, fill_hex=palette["card_bg"], border_hex=palette["card_bd"], margin_in=0.14)
        _fill_bullets(btb, bullets, font_pt=14.0)

    elif arch == "L3":
        # 2-panel or 2x2 multi-figure grid
        n_pan = min(4, max(2, len(figs)))
        cols = 2
        rows_g = 1 if n_pan <= 2 else 2
        pw = (c_w - gap) // cols
        ph_h = (c_h - (gap if rows_g == 2 else 0)) // rows_g
        hdr_h = int(Inches(0.30))
        for pi in range(n_pan):
            rc, cc = divmod(pi, cols)
            px = c_left + cc * (pw + gap)
            py = c_top + rc * (ph_h + gap)
            cap = str(figs[pi].get("caption_short", f"Panel {pi + 1}")) if pi < len(figs) else f"Panel {pi + 1}"
            htb = _add_textbox(slide, px, py, pw, hdr_h, margin_in=0.02)
            htb.name = "p2s_panel_caption"
            _add_styled_run(htb.text_frame.paragraphs[0], cap, size_pt=11.5, bold=True, color_hex=palette["accent"], latin_font=latin_mn, ea_font=ea_mn)
            if pi < len(figs):
                meta["placed_images"].append(
                    add_picture_fit_contain(slide, pathlib.Path(figs[pi]["path"]), px, py + hdr_h, pw, ph_h - hdr_h, dark_theme=dark_theme, alt_text=cap)
                )

    elif arch == "L4":
        tbl_h = int(c_h * (0.68 if bullets else 0.94))
        if spec.get("table"):
            _add_three_line_table(slide, spec["table"], c_left, c_top, c_w, tbl_h, palette=palette, latin_font=latin_mn, ea_font=ea_mn)
        if bullets:
            btb = _add_textbox(slide, c_left, c_top + tbl_h + gap // 2, c_w, c_h - tbl_h - gap // 2, margin_in=0.06)
            _fill_bullets(btb, bullets[:3], font_pt=13.0)

    elif arch == "L5":
        stages = list(spec.get("pipeline_stages") or [{"label": b[:32], "detail": b} for b in bullets[:5]])
        nst = max(1, min(5, len(stages)))
        sgap = int(Inches(0.18))
        sw_card = (c_w - sgap * (nst - 1)) // nst
        box_h = int(c_h * (0.58 if figs else 0.72))
        by = c_top + (c_h - box_h) // 2 if not figs else c_top
        for si, st in enumerate(stages[:nst]):
            sx = c_left + si * (sw_card + sgap)
            card = _add_textbox(slide, sx, by, sw_card, box_h, fill_hex=palette["card_bg"], border_hex=palette["accent"], margin_in=0.12)
            p0 = card.text_frame.paragraphs[0]
            p0.alignment = PP_ALIGN.CENTER
            raw_lbl = str(st.get("label", "")).strip()
            clean_lbl = re.sub(r"^(?:\d+[.):\-\u3001]\s*|(?:step|stage)\s+\d+[:.\-]\s*|[\u2460-\u2473]\s*)+", "", raw_lbl, flags=re.I).strip() or raw_lbl
            _add_styled_run(p0, f"{si + 1}. {clean_lbl}", size_pt=14.0, bold=True, color_hex=palette["accent"], latin_font=latin_mj, ea_font=ea_mj)
            if st.get("detail"):
                p1 = card.text_frame.add_paragraph()
                p1.alignment = PP_ALIGN.LEFT
                p1.space_before = Pt(6)
                _add_styled_run(p1, str(st["detail"]), size_pt=13.0, color_hex=palette["fg"], latin_font=latin_mn, ea_font=ea_mn)
        if figs:
            meta["placed_images"].append(
                add_picture_fit_contain(slide, pathlib.Path(figs[0]["path"]), c_left, by + box_h + gap // 2, c_w, c_h - box_h - gap // 2, dark_theme=dark_theme)
            )

    elif arch == "L6":
        eq = spec.get("equation") or {}
        eq_w = int(c_w * 0.54)
        co_w = c_w - eq_w - gap
        eq_latex = str(eq.get("latex") or "")
        rendered = False
        if eq_latex:
            eq_png = eq_dir / f"eq_s{sidx}.png"
            ok, _eng = render_display_equation_png(eq_latex, eq_png, dark_theme=dark_theme)
            if ok:
                meta["placed_images"].append(
                    add_picture_fit_contain(slide, eq_png, c_left, c_top, eq_w, c_h, dark_theme=dark_theme, alt_text=f"LaTeX: {eq_latex}")
                )
                rendered = True
        if not rendered:
            eb = _add_textbox(slide, c_left, c_top, eq_w, c_h, fill_hex=palette["card_bg"], border_hex=palette["card_bd"], anchor=MSO_ANCHOR.MIDDLE, margin_in=0.18)
            p = eb.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            _add_styled_run(p, str(eq.get("unicode_fallback") or eq_latex or "Equation"), size_pt=18.0, bold=True, color_hex=palette["fg"], latin_font=latin_mn, ea_font=ea_mn)
        callouts = list(eq.get("callouts") or bullets)
        cb = _add_textbox(slide, c_left + eq_w + gap, c_top, co_w, c_h, fill_hex=palette["card_bg"], border_hex=palette["card_bd"], margin_in=0.14)
        _fill_bullets(cb, callouts[:5], font_pt=13.5)

    elif arch == "L7":
        col_w = (c_w - gap) // 2
        lc = spec.get("left_column") or {"title": "Baseline / Context", "bullets": bullets[: max(1, len(bullets) // 2)]}
        rc = spec.get("right_column") or {"title": "Proposed / Key Findings", "bullets": bullets[max(1, len(bullets) // 2) :]}
        for ci, col_data in enumerate((lc, rc)):
            cx = c_left + ci * (col_w + gap)
            box = _add_textbox(slide, cx, c_top, col_w, c_h, fill_hex=palette["card_bg"], border_hex=palette["accent"] if ci == 1 else palette["card_bd"], margin_in=0.15)
            p0 = box.text_frame.paragraphs[0]
            p0.alignment = PP_ALIGN.CENTER
            p0.space_after = Pt(8)
            _add_styled_run(p0, str(col_data.get("title", "")), size_pt=15.0, bold=True, color_hex=palette["accent"] if ci == 1 else palette["fg"], latin_font=latin_mj, ea_font=ea_mj)
            for btxt in list(col_data.get("bullets") or [])[:5]:
                p = box.text_frame.add_paragraph()
                p.space_after = Pt(7)
                apply_unicode_bullet(p._p)
                _add_styled_run(p, str(btxt), size_pt=13.5, color_hex=palette["fg"], latin_font=latin_mn, ea_font=ea_mn)

    else:  # L8: KPI Hero + Chart / Synthesis
        cards = list(spec.get("kpi_cards") or [])[:4]
        top_h = int(c_h * 0.36) if cards else 0
        if cards:
            nc = len(cards)
            cw = (c_w - gap * (nc - 1)) // nc
            for ki, kc in enumerate(cards):
                kx = c_left + ki * (cw + gap)
                kb = _add_textbox(slide, kx, c_top, cw, top_h, fill_hex=palette["card_bg"], border_hex=palette["accent"], anchor=MSO_ANCHOR.MIDDLE, margin_in=0.10)
                kb.name = "p2s_kpi_card"
                pv = kb.text_frame.paragraphs[0]
                pv.alignment = PP_ALIGN.CENTER
                _add_styled_run(pv, str(kc.get("value", "")), size_pt=28.0, bold=True, color_hex=palette["accent"], latin_font=latin_mj, ea_font=ea_mj)
                if kc.get("delta"):
                    pd = kb.text_frame.add_paragraph()
                    pd.alignment = PP_ALIGN.CENTER
                    _add_styled_run(pd, str(kc["delta"]), size_pt=12.0, bold=True, color_hex=palette["fg"], latin_font=latin_mn, ea_font=ea_mn)
                pl = kb.text_frame.add_paragraph()
                pl.alignment = PP_ALIGN.CENTER
                _add_styled_run(pl, str(kc.get("label", "")), size_pt=11.5, color_hex=palette["muted"], latin_font=latin_mn, ea_font=ea_mn)
        bot_y = c_top + top_h + (gap if cards else 0)
        bot_h = max(int(Inches(1.2)), c_h - top_h - (gap if cards else 0))
        if spec.get("chart"):
            _add_native_chart(slide, spec["chart"], c_left, bot_y, c_w, bot_h, palette=palette)
        else:
            btb = _add_textbox(slide, c_left, bot_y, c_w, bot_h, fill_hex=palette["card_bg"], border_hex=palette["card_bd"], margin_in=0.14)
            _fill_bullets(btb, bullets[:4], font_pt=14.0)

    # Bottom synthesis strip ("So-What")
    if spec.get("synthesis_strip"):
        sy = c_bot + gap // 2
        sb = _add_textbox(slide, c_left, sy, c_w, strip_h, fill_hex=palette["strip_bg"], border_hex=palette["accent"], anchor=MSO_ANCHOR.MIDDLE, margin_in=0.06)
        sb.name = "p2s_synthesis_strip"
        sb.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        _add_styled_run(sb.text_frame.paragraphs[0], str(spec["synthesis_strip"]), size_pt=13.0, bold=True, color_hex=palette["fg"], latin_font=latin_mn, ea_font=ea_mn)

    # Source footnote
    if spec.get("footnote"):
        fy = rect["top"] + rect["height"] - foot_h
        fb = _add_textbox(slide, c_left, fy, c_w, foot_h, margin_in=0.01)
        fb.name = "p2s_footnote"
        _add_styled_run(fb.text_frame.paragraphs[0], str(spec["footnote"]), size_pt=9.5, italic=True, color_hex=palette["muted"], latin_font=latin_mn, ea_font=ea_mn)

    if spec.get("notes") and not _write_slide_notes(slide, spec["notes"], sidx):
        meta["notes_placeholder_missing"] = True
    return slide, meta


def write_talk_script_md(plan: dict[str, Any], out_path: pathlib.Path) -> None:
    """Emit conditional standalone talk_script.md paced to spoken speed."""
    lines = [f"# Presentation Talk Script: {plan.get('deck_title', 'Academic Presentation')}", ""]
    elapsed_sec = 0
    for sl in plan.get("slides", []):
        sidx = int(sl.get("slide_index", 1))
        title = str(sl.get("claim_title", ""))
        notes = sl.get("notes") or {}
        dur = int(notes.get("pacing_sec", 60)) if isinstance(notes, dict) else 60
        t0 = f"{elapsed_sec // 60:02d}:{elapsed_sec % 60:02d}"
        elapsed_sec += dur
        t1 = f"{elapsed_sec // 60:02d}:{elapsed_sec % 60:02d}"
        prose = str(sl.get("talk_script_prose") or "").strip()
        if not prose and isinstance(notes, dict):
            chunks = [notes.get("opening") or notes.get("transition") or "", notes.get("emphasis") or "", notes.get("backup_qa") or ""]
            prose = " ".join(c.strip() for c in chunks if c and c.strip())
        if not prose:
            prose = f"Present key claim: {title}."
        wc = len(re.findall(r"\S+", prose))
        lines.append(f"## Slide {sidx} - {title} ({t0}-{t1} | ~{wc} words)")
        lines.append("")
        lines.append(prose)
        lines.append("")
    atomic_write_text(out_path, "\n".join(lines))


# ---------------------------------------------------------------------------
# Surgical Edit helpers (R2-03, R2-04, RV1-13, RV1-18)
# ---------------------------------------------------------------------------

def replace_in_paragraph(
    p_el: Any,
    old_str: str,
    new_str: str,
    *,
    occurrence: int = 0,
    allow_hlink_merge: bool = False,
) -> tuple[bool, str | None]:
    """Segment-map split-run replacement protecting <a:fld>, <a:br>, OMML, and <a:hlinkClick>."""
    if not old_str:
        return False, "empty_old_str"
    segs: list[dict[str, Any]] = []
    pos = 0
    for ch in p_el:
        loc = etree.QName(ch).localname
        if loc in ("pPr", "endParaRPr"):
            continue
        if loc == "r":
            t_el = ch.find(f"{{{A_NS}}}t")
            txt = (t_el.text or "") if t_el is not None else ""
            hl = ch.find(f"{{{A_NS}}}rPr/{{{A_NS}}}hlinkClick")
            hl_rid = hl.get(f"{{{R_NS}}}id") if hl is not None else None
            segs.append({"kind": "r", "el": ch, "t_el": t_el, "text": txt, "mutable": True, "hlink": hl_rid, "start": pos, "end": pos + len(txt)})
            pos += len(txt)
        elif loc == "br":
            segs.append({"kind": "br", "el": ch, "text": "\n", "mutable": old_str == "\n", "hlink": None, "start": pos, "end": pos + 1})
            pos += 1
        elif loc == "fld":
            t_el = ch.find(f"{{{A_NS}}}t")
            txt = (t_el.text or "") if t_el is not None else "\uFFFC"
            segs.append({"kind": "fld", "el": ch, "text": txt, "mutable": False, "hlink": None, "start": pos, "end": pos + len(txt)})
            pos += len(txt)
        elif loc in ("AlternateContent", "m"):
            segs.append({"kind": "omml", "el": ch, "text": "\uFFFC", "mutable": False, "hlink": None, "start": pos, "end": pos + 1})
            pos += 1

    full = "".join(s["text"] for s in segs)
    # Find requested occurrence
    start = -1
    search_from = 0
    for _ in range(occurrence + 1):
        start = full.find(old_str, search_from)
        if start == -1:
            return False, "substring_not_found"
        search_from = start + 1
    end = start + len(old_str)

    touched = [s for s in segs if s["end"] > start and s["start"] < end]
    if not touched:
        return False, "no_segments_touched"
    for s in touched:
        if not s["mutable"]:
            return False, f"crosses_immutable_{s['kind']}_barrier"
    hlinks = {s["hlink"] for s in touched}
    if len(hlinks) > 1 and not allow_hlink_merge:
        return False, "crosses_hyperlink_boundary"
    if len(hlinks) == 1 and next(iter(hlinks)) is not None and not allow_hlink_merge:
        # Allow if entire hyperlink span inside touched is replaced cleanly
        first_hl, last_hl = touched[0]["start"], touched[-1]["end"]
        if start > first_hl or end < last_hl:
            # Partial edit strictly inside same hyperlink run is safe
            pass

    first = touched[0]
    last = touched[-1]
    prefix = first["text"][: start - first["start"]]
    suffix = last["text"][end - last["start"] :]
    if first["t_el"] is None:
        first["t_el"] = etree.SubElement(first["el"], f"{{{A_NS}}}t")
    if first is last:
        new_full = prefix + new_str + suffix
        first["t_el"].text = new_full
        if new_full != new_full.strip():
            first["t_el"].set(XML_SPACE, "preserve")
    else:
        ft = prefix + new_str
        first["t_el"].text = ft
        if ft != ft.strip():
            first["t_el"].set(XML_SPACE, "preserve")
        for mid in touched[1:-1]:
            p_el.remove(mid["el"])
        if suffix:
            if last["t_el"] is None:
                last["t_el"] = etree.SubElement(last["el"], f"{{{A_NS}}}t")
            last["t_el"].text = suffix
            if suffix != suffix.strip():
                last["t_el"].set(XML_SPACE, "preserve")
        else:
            p_el.remove(last["el"])
    return True, None


def _col_letters_to_idx(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def _parse_1d_sheet_range(formula: str) -> tuple[str, list[tuple[int, int]]] | None:
    m = SHEET_RANGE_RE.match(formula.strip())
    if not m:
        return None
    sheet = (m.group(1).replace("''", "'") if m.group(1) is not None else m.group(2)).strip()
    m1 = A1_CELL_RE.match(m.group(3))
    m2 = A1_CELL_RE.match(m.group(4) or m.group(3))
    if not m1 or not m2:
        return None
    c1, r1 = _col_letters_to_idx(m1.group(1)), int(m1.group(2))
    c2, r2 = _col_letters_to_idx(m2.group(1)), int(m2.group(2))
    if c1 == c2:
        return sheet, [(r, c1) for r in range(min(r1, r2), max(r1, r2) + 1)]
    if r1 == r2:
        return sheet, [(r1, c) for c in range(min(c1, c2), max(c1, c2) + 1)]
    return None


def audit_and_patch_chart(chart_shape: Any, patch_spec: dict[str, Any] | None = None) -> dict[str, Any]:
    """Dual-store audit (<c:numCache> vs embedded .xlsx) + in-place literal patch (bans Chart.replace_data!)."""
    import openpyxl

    chart_part = chart_shape.chart.part
    croot = etree.fromstring(chart_part.blob)
    pkg_rt = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"
    xlsx_part = next((r.target_part for r in chart_part.rels.values() if r.reltype == pkg_rt and not r.is_external), None)
    report: dict[str, Any] = {"has_embedded_xlsx": xlsx_part is not None, "mismatches": [], "formula_cells_none": [], "patched": False, "error": None}
    if xlsx_part is None:
        if patch_spec:
            report["error"] = "chart_edit_unsupported_complex: no embedded xlsx workbook"
        return report

    def _audit_once(root_el: Any, blob: bytes) -> tuple[list[dict[str, Any]], list[str]]:
        wb_val = openpyxl.load_workbook(io.BytesIO(blob), data_only=True)
        mism: list[dict[str, Any]] = []
        fnone: list[str] = []
        for ser_i, ser in enumerate(root_el.iter(f"{{{C_NS}}}ser")):
            nref = ser.find(f"{{{C_NS}}}val/{{{C_NS}}}numRef")
            if nref is None:
                nref = ser.find(f"{{{C_NS}}}yVal/{{{C_NS}}}numRef")
            if nref is None:
                continue
            f_el = nref.find(f"{{{C_NS}}}f")
            nc_el = nref.find(f"{{{C_NS}}}numCache")
            if f_el is None or not (f_el.text or "").strip() or nc_el is None:
                continue
            parsed = _parse_1d_sheet_range(f_el.text)
            if not parsed or parsed[0] not in wb_val.sheetnames:
                continue
            ws = wb_val[parsed[0]]
            coords = parsed[1]
            pts = {int(pt.get("idx", "-1")): (pt.find(f"{{{C_NS}}}v").text if pt.find(f"{{{C_NS}}}v") is not None else None) for pt in nc_el.findall(f"{{{C_NS}}}pt")}
            for idx, (rr, cc) in enumerate(coords):
                xv = ws.cell(row=rr, column=cc).value
                cv_s = pts.get(idx)
                if xv is None and cv_s is not None:
                    fnone.append(f"ser{ser_i}[{idx}]={parsed[0]}!R{rr}C{cc}")
                    continue
                if xv is not None and cv_s is not None:
                    try:
                        a, b = float(xv), float(cv_s)
                        if abs(a - b) > 1e-9 + 1e-9 * max(abs(a), abs(b)):
                            mism.append({"series": ser_i, "idx": idx, "xlsx": a, "cache": b})
                    except ValueError:
                        pass
        wb_val.close()
        return mism, fnone

    if patch_spec is None:
        mism, fnone = _audit_once(croot, xlsx_part.blob)
        report["mismatches"] = mism
        report["formula_cells_none"] = fnone
        return report

    # In-place literal patch
    wb_rw = openpyxl.load_workbook(io.BytesIO(xlsx_part.blob), data_only=False)
    ser_idx = int(patch_spec.get("series_index", 0))
    series_els = list(croot.iter(f"{{{C_NS}}}ser"))
    if ser_idx < 0 or ser_idx >= len(series_els):
        wb_rw.close()
        report["error"] = f"series_index {ser_idx} out of range"
        return report
    ser = series_els[ser_idx]

    # Patch numeric values
    if "values" in patch_spec:
        new_vals = [float(v) for v in patch_spec["values"]]
        nref = ser.find(f"{{{C_NS}}}val/{{{C_NS}}}numRef")
        if nref is None:
            nref = ser.find(f"{{{C_NS}}}yVal/{{{C_NS}}}numRef")
        if nref is None:
            wb_rw.close()
            report["error"] = "chart_edit_unsupported_complex: missing numRef"
            return report
        f_el = nref.find(f"{{{C_NS}}}f")
        nc_el = nref.find(f"{{{C_NS}}}numCache")
        parsed = _parse_1d_sheet_range(f_el.text or "") if f_el is not None else None
        if not parsed or parsed[0] not in wb_rw.sheetnames or nc_el is None:
            wb_rw.close()
            report["error"] = "chart_edit_unsupported_complex: non-contiguous or external range"
            return report
        ws = wb_rw[parsed[0]]
        coords = parsed[1]
        if len(new_vals) != len(coords):
            wb_rw.close()
            report["error"] = f"chart_edit_unsupported_complex: length mismatch ({len(new_vals)} vs {len(coords)})"
            return report
        for rr, cc in coords:
            v = ws.cell(row=rr, column=cc).value
            if isinstance(v, str) and v.startswith("="):
                wb_rw.close()
                report["error"] = f"chart_edit_unsupported_complex: formula cell R{rr}C{cc}"
                return report
        for idx, ((rr, cc), nv) in enumerate(zip(coords, new_vals)):
            ws.cell(row=rr, column=cc).value = nv
            pt = nc_el.find(f"{{{C_NS}}}pt[@idx='{idx}']")
            if pt is None:
                pt = etree.SubElement(nc_el, f"{{{C_NS}}}pt", idx=str(idx))
            vel = pt.find(f"{{{C_NS}}}v")
            if vel is None:
                vel = etree.SubElement(pt, f"{{{C_NS}}}v")
            vel.text = repr(nv)

    # Patch category labels (<c:strCache> + .xlsx, RV1-18)
    if "categories" in patch_spec:
        new_cats = [str(c) for c in patch_spec["categories"]]
        sref = ser.find(f"{{{C_NS}}}cat/{{{C_NS}}}strRef")
        if sref is not None:
            sf = sref.find(f"{{{C_NS}}}f")
            sc = sref.find(f"{{{C_NS}}}strCache")
            parsed_c = _parse_1d_sheet_range(sf.text or "") if sf is not None else None
            if parsed_c and parsed_c[0] in wb_rw.sheetnames and sc is not None and len(parsed_c[1]) == len(new_cats):
                ws_c = wb_rw[parsed_c[0]]
                for idx, ((rr, cc), nc) in enumerate(zip(parsed_c[1], new_cats)):
                    ws_c.cell(row=rr, column=cc).value = nc
                    pt = sc.find(f"{{{C_NS}}}pt[@idx='{idx}']")
                    if pt is not None:
                        vel = pt.find(f"{{{C_NS}}}v")
                        if vel is not None:
                            vel.text = nc

    # Patch series name (<c:tx>/<c:strRef>/<c:strCache> + .xlsx)
    if "series_name" in patch_spec:
        tref = ser.find(f"{{{C_NS}}}tx/{{{C_NS}}}strRef")
        if tref is not None:
            tf = tref.find(f"{{{C_NS}}}f")
            tc = tref.find(f"{{{C_NS}}}strCache")
            ptx = _parse_1d_sheet_range(tf.text or "") if tf is not None else None
            if ptx and ptx[0] in wb_rw.sheetnames and len(ptx[1]) == 1:
                rr, cc = ptx[1][0]
                wb_rw[ptx[0]].cell(row=rr, column=cc).value = str(patch_spec["series_name"])
                if tc is not None:
                    v = tc.find(f"{{{C_NS}}}pt[@idx='0']/{{{C_NS}}}v")
                    if v is not None:
                        v.text = str(patch_spec["series_name"])

    # Patch rich-text chart title using replace_in_paragraph
    if "title_old" in patch_spec and "title_new" in patch_spec:
        for tp in croot.findall(f".//{{{C_NS}}}title//{{{C_NS}}}rich//{{{A_NS}}}p"):
            ok, _reason = replace_in_paragraph(tp, str(patch_spec["title_old"]), str(patch_spec["title_new"]))
            if ok:
                break

    buf = io.BytesIO()
    wb_rw.save(buf)
    wb_rw.close()
    new_xlsx = buf.getvalue()
    xlsx_part._blob = new_xlsx
    from pptx.oxml import parse_xml
    new_chart_xml = etree.tostring(croot, xml_declaration=True, encoding="UTF-8", standalone=True)
    chart_part._element = parse_xml(new_chart_xml)
    chart_part._blob = new_chart_xml
    mism, fnone = _audit_once(chart_part._element, new_xlsx)
    report["mismatches"] = mism
    report["formula_cells_none"] = fnone
    report["patched"] = len(mism) == 0
    return report


def audit_smartart_dual(pptx_path: pathlib.Path) -> list[dict[str, Any]]:
    """Extract text from both diagrams/data*.xml and rendered diagrams/drawing*.xml (R2-04)."""
    findings: list[dict[str, Any]] = []
    if not pptx_path.is_file():
        return findings
    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = zf.namelist()
        data_parts = sorted(n for n in names if n.startswith("ppt/diagrams/data") and n.endswith(".xml"))
        draw_parts = sorted(n for n in names if n.startswith("ppt/diagrams/drawing") and n.endswith(".xml"))
        for idx, dp in enumerate(data_parts):
            droot = etree.fromstring(zf.read(dp))
            d_texts = [t.text.strip() for t in droot.iter(f"{{{A_NS}}}t") if (t.text or "").strip()]
            dr_texts: list[str] = []
            dr_part = draw_parts[idx] if idx < len(draw_parts) else None
            if dr_part:
                rroot = etree.fromstring(zf.read(dr_part))
                dr_texts = [t.text.strip() for t in rroot.iter(f"{{{A_NS}}}t") if (t.text or "").strip()]
            findings.append(
                {
                    "data_part": dp,
                    "drawing_part": dr_part,
                    "data_text_count": len(d_texts),
                    "drawing_text_count": len(dr_texts),
                    "drawing_texts": dr_texts[:60],
                    "mismatch": bool(dr_part and set(d_texts) != set(dr_texts)),
                }
            )
    return findings


def _find_shape_by_path(slide: Any, shape_path: list[int]) -> Any | None:
    cur_shapes = slide.shapes
    found = None
    for sid in shape_path:
        found = None
        for sh in cur_shapes:
            if sh.shape_id == int(sid):
                found = sh
                break
        if found is None:
            return None
        if hasattr(found, "shapes"):
            cur_shapes = found.shapes
    return found


def _snapshot_deck(prs: Presentation) -> dict[int, dict[str, Any]]:
    snap: dict[int, dict[str, Any]] = {}
    for idx, sl in enumerate(prs.slides, 1):
        texts = []
        n_tbl = n_chart = n_pic = 0
        for sh in sl.shapes:
            if sh.has_table:
                n_tbl += 1
            if sh.has_chart:
                n_chart += 1
            if sh.shape_type == 13:
                n_pic += 1
            if sh.has_text_frame:
                texts.append(sh.text_frame.text)
        # Check has_notes_slide BEFORE accessing notes_slide (avoids auto-creating empty notesSlide! RV1-18)
        notes_txt = ""
        if sl.has_notes_slide and sl.notes_slide.notes_text_frame is not None:
            notes_txt = sl.notes_slide.notes_text_frame.text
        # Hash linked chart XML + embedded xlsx blobs so chart patches mark the slide modified
        rel_hashes: list[str] = []
        for _rk, rel in sorted(sl.part.rels.items()):
            if rel.is_external:
                continue
            rt = rel.reltype
            if rt.endswith("/chart"):
                cp = rel.target_part
                rel_hashes.append(sha256_bytes(cp.blob))
                for _crk, crel in sorted(cp.rels.items()):
                    if not crel.is_external and crel.reltype.endswith("/package"):
                        rel_hashes.append(sha256_bytes(crel.target_part.blob))
        snap[sl.slide_id] = {
            "index": idx,
            "layout_name": sl.slide_layout.name,
            "xml_sha256": sha256_bytes(etree.tostring(sl._element)),
            "linked_parts_sha256": sha256_bytes("|".join(rel_hashes).encode("utf-8")),
            "text_preview": " | ".join(t.strip()[:80] for t in texts if t.strip())[:300],
            "tables": n_tbl,
            "charts": n_chart,
            "pictures": n_pic,
            "notes_sha256": sha256_bytes(notes_txt.encode("utf-8")),
        }
    return snap


def apply_edit_patch(
    prs: Presentation,
    patch: dict[str, Any],
    *,
    locked_slide_indices: list[int] | None = None,
    eq_dir: pathlib.Path,
) -> dict[str, Any]:
    """Execute Surgical Edit in strict 4-step order returning structural diff_report."""
    before_snap = _snapshot_deck(prs)
    before_count = len(prs.slides)
    slide_by_id = {sl.slide_id: sl for sl in prs.slides}
    locked_ids: set[int] = {int(x) for x in (patch.get("locked_slide_ids") or [])}
    for lidx in locked_slide_indices or []:
        if 1 <= int(lidx) <= len(prs.slides):
            locked_ids.add(prs.slides[int(lidx) - 1].slide_id)

    applied: list[dict[str, Any]] = []
    blocked: list[dict[str, Any]] = []
    patched_chart_reports: list[dict[str, Any]] = []

    # Step 1a: In-place text_edits
    for ed in patch.get("text_edits") or []:
        sid = int(ed["slide_id"])
        if sid in locked_ids:
            blocked.append({"op": "text_edit", "slide_id": sid, "reason": "slide_is_locked"})
            continue
        sl = slide_by_id.get(sid)
        sh = _find_shape_by_path(sl, ed["shape_path"]) if sl else None
        if sh is None or not sh.has_text_frame:
            blocked.append({"op": "text_edit", "slide_id": sid, "shape_path": ed.get("shape_path"), "reason": "shape_not_found"})
            continue
        paras = sh.text_frame.paragraphs
        p_idx = ed.get("paragraph_index")
        targets = [paras[int(p_idx)]] if (p_idx is not None and 0 <= int(p_idx) < len(paras)) else list(paras)
        ok_any = False
        last_reason = "substring_not_found"
        for p in targets:
            ok, reason = replace_in_paragraph(
                p._p,
                str(ed["old_str"]),
                str(ed["new_str"]),
                occurrence=int(ed.get("occurrence", 0)),
                allow_hlink_merge=bool(ed.get("allow_hlink_merge", False)),
            )
            if ok:
                ok_any = True
                break
            if reason != "substring_not_found":
                last_reason = reason or last_reason
        if ok_any:
            applied.append({"op": "text_edit", "slide_id": sid, "shape_path": ed["shape_path"], "old": ed["old_str"], "new": ed["new_str"], "reason": ed.get("reason", "")})
        else:
            blocked.append({"op": "text_edit", "slide_id": sid, "shape_path": ed["shape_path"], "reason": last_reason})

    # Step 1b: In-place table_edits (guard hMerge/vMerge in {"1", "true"} per RV1-13!)
    for ed in patch.get("table_edits") or []:
        sid = int(ed["slide_id"])
        if sid in locked_ids:
            blocked.append({"op": "table_edit", "slide_id": sid, "reason": "slide_is_locked"})
            continue
        sl = slide_by_id.get(sid)
        sh = _find_shape_by_path(sl, ed["shape_path"]) if sl else None
        if sh is None or not sh.has_table:
            blocked.append({"op": "table_edit", "slide_id": sid, "reason": "table_not_found"})
            continue
        r, c = int(ed["row"]), int(ed["col"])
        cell = sh.table.cell(r, c)
        tc = cell._tc
        hm = (tc.get("hMerge") or "").lower()
        vm = (tc.get("vMerge") or "").lower()
        if hm in ("1", "true") or vm in ("1", "true"):
            # Locate anchor cell hint
            ar, ac = r, c
            while ac > 0 and (sh.table.cell(ar, ac)._tc.get("hMerge") or "").lower() in ("1", "true"):
                ac -= 1
            while ar > 0 and (sh.table.cell(ar, ac)._tc.get("vMerge") or "").lower() in ("1", "true"):
                ar -= 1
            blocked.append({"op": "table_edit", "slide_id": sid, "row": r, "col": c, "reason": f"merged_continuation_cell (anchor=({ar},{ac}))"})
            continue
        ok, reason = replace_in_paragraph(cell.text_frame.paragraphs[0]._p, str(ed["old_str"]), str(ed["new_str"]))
        if ok:
            applied.append({"op": "table_edit", "slide_id": sid, "row": r, "col": c, "old": ed["old_str"], "new": ed["new_str"]})
        else:
            blocked.append({"op": "table_edit", "slide_id": sid, "row": r, "col": c, "reason": reason})

    # Step 1c: In-place chart_edits (dual-store sync)
    for ed in patch.get("chart_edits") or []:
        sid = int(ed["slide_id"])
        if sid in locked_ids:
            blocked.append({"op": "chart_edit", "slide_id": sid, "reason": "slide_is_locked"})
            continue
        sl = slide_by_id.get(sid)
        sh = _find_shape_by_path(sl, ed["shape_path"]) if sl else None
        if sh is None or not sh.has_chart:
            blocked.append({"op": "chart_edit", "slide_id": sid, "reason": "chart_not_found"})
            continue
        crep = audit_and_patch_chart(sh, ed)
        crep["slide_id"] = sid
        patched_chart_reports.append(crep)
        if crep.get("patched"):
            applied.append({"op": "chart_edit", "slide_id": sid, "shape_path": ed["shape_path"]})
        else:
            blocked.append({"op": "chart_edit", "slide_id": sid, "reason": crep.get("error") or "chart_desync"})

    # Step 1d: notes_edits (guard notes_text_frame is None)
    for ed in patch.get("notes_edits") or []:
        sid = int(ed["slide_id"])
        if sid in locked_ids:
            blocked.append({"op": "notes_edit", "slide_id": sid, "reason": "slide_is_locked"})
            continue
        sl = slide_by_id.get(sid)
        if sl is None:
            blocked.append({"op": "notes_edit", "slide_id": sid, "reason": "slide_not_found"})
            continue
        if _write_slide_notes(sl, ed.get("notes"), int(ed.get("slide_index", 2))):
            applied.append({"op": "notes_edit", "slide_id": sid})
        else:
            blocked.append({"op": "notes_edit", "slide_id": sid, "reason": "notes_placeholder_missing"})

    # Step 2: insert_slides with temp_id aliases (RV1-13)
    temp_id_map: dict[str, int] = {}
    if patch.get("insert_slides"):
        prof = profile_template_layouts(prs)
        dark = detect_dark_template(prs)
        for ins in patch["insert_slides"]:
            tid = str(ins["temp_id"])
            new_sl, _m = build_slide_from_spec(prs, prof, ins["slide_spec"], dark_theme=dark, eq_dir=eq_dir)
            temp_id_map[tid] = new_sl.slide_id
            applied.append({"op": "insert_slide", "temp_id": tid, "slide_id": new_sl.slide_id})

    # Step 3: transactional delete_slides
    del_req = {int(x) for x in (patch.get("delete_slide_ids") or [])}
    del_locked = sorted(del_req & locked_ids)
    for lid in del_locked:
        blocked.append({"op": "delete_slide", "slide_id": lid, "reason": "slide_is_locked"})
    del_res = delete_slides(prs, del_req - locked_ids)
    for did in del_res["deleted_ids"]:
        applied.append({"op": "delete_slide", "slide_id": did})

    # Step 4: reorder_slides (resolving int slide_id or "new:..." temp_id aliases!)
    if patch.get("reorder_slides"):
        pres_el = prs._element
        sld_id_lst = pres_el.find(f"{{{P_NS}}}sldIdLst")
        if sld_id_lst is not None:
            el_by_id = {int(el.get("id")): el for el in list(sld_id_lst.findall(f"{{{P_NS}}}sldId"))}
            desired: list[int] = []
            for tok in patch["reorder_slides"]:
                if isinstance(tok, str) and tok in temp_id_map:
                    desired.append(temp_id_map[tok])
                else:
                    try:
                        desired.append(int(tok))
                    except (TypeError, ValueError):
                        blocked.append({"op": "reorder_slides", "token": tok, "reason": "unknown_slide_or_temp_id"})
            # Keep valid elements in requested order, append any omitted surviving slides safely
            new_order = [el_by_id[i] for i in desired if i in el_by_id]
            seen = {i for i in desired if i in el_by_id}
            for i, el in el_by_id.items():
                if i not in seen:
                    new_order.append(el)
            for el in list(sld_id_lst):
                sld_id_lst.remove(el)
            for el in new_order:
                sld_id_lst.append(el)
            applied.append({"op": "reorder_slides", "final_ids": [int(e.get("id")) for e in new_order]})

    after_snap = _snapshot_deck(prs)
    locked_violations: list[int] = []
    untouched_ids: list[int] = []
    modified_ids: list[int] = []
    for sid, b in before_snap.items():
        if sid not in after_snap:
            if sid in locked_ids:
                locked_violations.append(sid)
            continue
        a = after_snap[sid]
        if (
            a["xml_sha256"] == b["xml_sha256"]
            and a["notes_sha256"] == b["notes_sha256"]
            and a["linked_parts_sha256"] == b["linked_parts_sha256"]
        ):
            untouched_ids.append(sid)
        else:
            modified_ids.append(sid)
            if sid in locked_ids:
                locked_violations.append(sid)

    return {
        "mode": "edit",
        "slide_count_before": before_count,
        "slide_count_after": len(prs.slides),
        "locked_slide_ids": sorted(locked_ids),
        "locked_violations": locked_violations,
        "untouched_slide_ids": sorted(untouched_ids),
        "modified_slide_ids": sorted(modified_ids),
        "inserted_temp_id_map": temp_id_map,
        "deleted_slide_ids": del_res["deleted_ids"],
        "removed_hyperlinks": del_res["removed_hyperlinks"],
        "patched_chart_reports": patched_chart_reports,
        "applied_ops": applied,
        "blocked_ops": blocked,
    }
