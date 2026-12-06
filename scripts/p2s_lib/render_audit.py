"""Rendering, split absdiff visual audit (RV1-01), recursive grpSp geometry,
PIL.ImageFont per-script run metrics, pdftotext tofu check, WCAG contrast,
24x12 ASCII occupancy grids, and repro_manifest builder.
"""

from __future__ import annotations

import math
import pathlib
import re
import shutil
import tempfile
from typing import Any

from lxml import etree

from . import VERSION, sha256_file
from .ooxml_core import CJK_CHAR_RE, audit_symbol_bullet_fonts, extract_theme_fonts
from .opc_validate import A_NS, P_NS
from .runtime import convert_office_isolated, run_subprocess_safe

TOFU_RE = re.compile(r"[\ufffd\u25a1\u25af\ue000-\uf8ff]")


def _render_pdf_to_padded_pngs(pdf_path: pathlib.Path, preview_dir: pathlib.Path, dpi: int = 150) -> list[pathlib.Path]:
    """Render PDF to canonical zero-padded preview/slide-{i:02d}.png (RV1-11)."""
    preview_dir.mkdir(parents=True, exist_ok=True)
    for old in preview_dir.glob("slide-*.png"):
        old.unlink()

    with tempfile.TemporaryDirectory(prefix="p2s_ppm_", dir=str(preview_dir.parent)) as td:
        tdp = pathlib.Path(td)
        ppm = shutil.which("pdftoppm")
        raw_pngs: list[pathlib.Path] = []
        if ppm:
            r = run_subprocess_safe([ppm, "-png", "-r", str(dpi), str(pdf_path), str(tdp / "s")], timeout=120)
            if r["ok"]:
                raw_pngs = sorted(
                    tdp.glob("s-*.png"),
                    key=lambda p: int(re.search(r"(\d+)$", p.stem).group(1)) if re.search(r"(\d+)$", p.stem) else 0,
                )
        if not raw_pngs:
            try:
                import fitz

                doc = fitz.open(str(pdf_path))
                for i in range(len(doc)):
                    out_p = tdp / f"s-{i + 1:03d}.png"
                    doc[i].get_pixmap(dpi=dpi, alpha=False).save(str(out_p))
                    raw_pngs.append(out_p)
                doc.close()
            except Exception:  # noqa: BLE001
                return []

        final_pngs: list[pathlib.Path] = []
        for idx, rp in enumerate(raw_pngs, 1):
            dst = preview_dir / f"slide-{idx:02d}.png"
            shutil.move(str(rp), str(dst))
            final_pngs.append(dst)
        return final_pngs


def _build_empty_layout_reference_pngs(
    pptx_path: pathlib.Path,
    used_layout_indices: list[int],
    work_dir: pathlib.Path,
    dpi: int = 150,
    cache_dir: pathlib.Path | None = None,
) -> dict[int, pathlib.Path]:
    """Render 1 empty slide per used slide_layout so absdiff ignores full-bleed master chrome.

    Caches rendered empty-layout PNGs by slideMaster+slideLayout+theme hash across rebuilds
    to avoid repeating LibreOffice conversion on unchanged templates.
    """
    import hashlib
    import zipfile
    from pptx import Presentation
    from .ooxml_core import delete_slides

    ref_map: dict[int, pathlib.Path] = {}
    unique_idx = sorted(set(used_layout_indices))
    if not unique_idx:
        return ref_map

    # Fingerprint template master/layouts/theme for sound cross-rebuild caching
    tpl_key = ""
    if cache_dir is not None:
        h = hashlib.sha256()
        try:
            with zipfile.ZipFile(pptx_path, "r") as zf:
                for nm in sorted(zf.namelist()):
                    if nm.startswith(("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/")):
                        h.update(nm.encode("utf-8"))
                        h.update(zf.read(nm))
            tpl_key = f"{h.hexdigest()[:12]}_L{'-'.join(str(i) for i in unique_idx)}_d{dpi}"
        except Exception:  # noqa: BLE001
            tpl_key = ""

    ref_dir = (cache_dir / tpl_key) if (cache_dir is not None and tpl_key) else (work_dir / "_empty_layout_refs")
    pngs_dir = ref_dir / "pngs"
    if tpl_key and pngs_dir.is_dir():
        cached = [pngs_dir / f"slide-{pos:02d}.png" for pos in range(1, len(unique_idx) + 1)]
        if all(p.is_file() and p.stat().st_size > 200 for p in cached):
            return {li: p for li, p in zip(unique_idx, cached)}

    ref_dir.mkdir(parents=True, exist_ok=True)
    empty_pptx = ref_dir / "empty_layouts.pptx"
    empty_pdf = ref_dir / "empty_layouts.pdf"
    try:
        prs = Presentation(str(pptx_path))
        all_ids = {s.slide_id for s in prs.slides}
        delete_slides(prs, all_ids)
        for li in unique_idx:
            if 0 <= li < len(prs.slide_layouts):
                prs.slides.add_slide(prs.slide_layouts[li])
        prs.save(str(empty_pptx))
        conv = convert_office_isolated(empty_pptx, empty_pdf, target_format="pdf", work_dir=ref_dir, timeout=90)
        if not conv["ok"]:
            return ref_map
        pngs = _render_pdf_to_padded_pngs(empty_pdf, pngs_dir, dpi=dpi)
        for li, png_p in zip(unique_idx, pngs):
            ref_map[li] = png_p
    except Exception:  # noqa: BLE001
        return {}
    return ref_map


def _build_contact_sheet(pngs: list[pathlib.Path], out_path: pathlib.Path, *, cols: int = 2, tile_w: int = 640) -> pathlib.Path | None:
    """Compose all rendered slide PNGs into one single compact contact_sheet.png for 1-call VLM review."""
    if len(pngs) < 2:
        return None
    try:
        from PIL import Image, ImageDraw

        thumbs: list[Any] = []
        tile_h = 360
        for p in pngs:
            im = Image.open(p).convert("RGB")
            w, h = im.size
            th = max(120, int(round(tile_w * h / max(1, w))))
            if not thumbs:
                tile_h = th
            thumbs.append(im.resize((tile_w, tile_h), Image.Resampling.LANCZOS))
        pad = 12
        rows = math.ceil(len(thumbs) / cols)
        sheet_w = cols * tile_w + (cols + 1) * pad
        sheet_h = rows * tile_h + (rows + 1) * pad
        canvas = Image.new("RGB", (sheet_w, sheet_h), (241, 245, 249))
        draw = ImageDraw.Draw(canvas)
        for idx, th in enumerate(thumbs):
            rr, cc = divmod(idx, cols)
            x = pad + cc * (tile_w + pad)
            y = pad + rr * (tile_h + pad)
            canvas.paste(th, (x, y))
            draw.rectangle([x - 1, y - 1, x + tile_w, y + tile_h], outline=(148, 163, 184), width=1)
            badge = f"S{idx + 1:02d}"
            draw.rectangle([x + 4, y + 4, x + 38, y + 22], fill=(15, 23, 42))
            draw.text((x + 8, y + 7), badge, fill=(255, 255, 255))
        canvas.save(str(out_path), format="PNG", optimize=True)
        return out_path
    except Exception:  # noqa: BLE001
        return None


def _walk_shapes_world(shapes: Any, tx: float = 0.0, ty: float = 0.0, sx: float = 1.0, sy: float = 1.0) -> list[dict[str, Any]]:
    """Recursively collect shape bounding boxes in world EMU coords, handling <p:grpSp> affine transforms."""
    out: list[dict[str, Any]] = []
    for sh in shapes:
        el = sh._element
        loc = etree.QName(el).localname
        if loc == "cxnSp":
            continue
        bx, by, bw, bh = float(sh.left), float(sh.top), float(sh.width), float(sh.height)
        wx = tx + bx * sx
        wy = ty + by * sy
        ww = bw * sx
        wh = bh * sy
        if loc == "grpSp":
            xfrm = el.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
            if xfrm is not None:
                ch_off = xfrm.find(f"{{{A_NS}}}chOff")
                ch_ext = xfrm.find(f"{{{A_NS}}}chExt")
                cx = float(ch_off.get("x", "0")) if ch_off is not None else 0.0
                cy = float(ch_off.get("y", "0")) if ch_off is not None else 0.0
                cw = float(ch_ext.get("cx", "0")) if ch_ext is not None else 0.0
                ch = float(ch_ext.get("cy", "0")) if ch_ext is not None else 0.0
                if cw > 0 and ch > 0:
                    nsx = ww / cw
                    nsy = wh / ch
                    out.extend(_walk_shapes_world(sh.shapes, wx - cx * nsx, wy - cy * nsy, nsx, nsy))
                    continue
        kind = "B"
        txt = ""
        if sh.has_table:
            kind = "G"
        elif sh.has_chart:
            kind = "G"
        elif sh.shape_type == 13:
            kind = "F"
        elif sh.has_text_frame:
            txt = sh.text_frame.text.strip()
            kind = "T" if (sh.is_placeholder and "TITLE" in str(sh.placeholder_format.type)) else ("B" if txt else "D")
        else:
            kind = "D"
        out.append({"id": sh.shape_id, "name": sh.name, "kind": kind, "text": txt, "bbox": [wx, wy, wx + ww, wy + wh], "shape": sh})
    return out


def _box_iou_and_contain(a: list[float], b: list[float]) -> tuple[float, float, float]:
    ix0, iy0 = max(a[0], b[0]), max(a[1], b[1])
    ix1, iy1 = min(a[2], b[2]), min(a[3], b[3])
    iw, ih = max(0.0, ix1 - ix0), max(0.0, iy1 - iy0)
    inter = iw * ih
    if inter <= 0:
        return 0.0, 0.0, 0.0
    aa = max(1.0, (a[2] - a[0]) * (a[3] - a[1]))
    ba = max(1.0, (b[2] - b[0]) * (b[3] - b[1]))
    return inter / (aa + ba - inter), inter / ba, inter / aa


def _measure_run_width_px(text: str, pt: float, *, bold: bool, font_en: tuple[str, int] | None, font_zh: tuple[str, int] | None, condensed_fallback: bool, cache: dict[Any, Any]) -> float:
    """Measure run width splitting Latin vs CJK per character using PIL.ImageFont w/ .ttc index (RV1-15)."""
    size_px = max(6, int(round(pt * 96.0 / 72.0)))
    try:
        from PIL import ImageFont

        def _get_font(spec: tuple[str, int] | None) -> Any:
            if not spec or not spec[0] or not pathlib.Path(spec[0]).is_file():
                return None
            k = (spec[0], spec[1], size_px)
            if k not in cache:
                try:
                    cache[k] = ImageFont.truetype(spec[0], size_px, index=spec[1])
                except OSError:
                    cache[k] = None
            return cache[k]

        fe = _get_font(font_en)
        fz = _get_font(font_zh)
        if fe is not None or fz is not None:
            total = 0.0
            for ch in text:
                is_cjk = bool(CJK_CHAR_RE.match(ch))
                fnt = fz if (is_cjk and fz is not None) else (fe or fz)
                if fnt is not None:
                    total += float(fnt.getlength(ch))
                else:
                    total += size_px * (1.02 if is_cjk else 0.56)
            return total * (1.10 if bold else 1.0)
    except Exception:  # noqa: BLE001
        pass
    mult = (1.10 if bold else 1.0) * (1.45 if condensed_fallback else 1.0)
    total = 0.0
    for ch in text:
        total += size_px * (1.02 if CJK_CHAR_RE.match(ch) else 0.56)
    return total * mult


def _build_ascii_grid(boxes: list[dict[str, Any]], sw: float, sh: float, cols: int = 24, rows: int = 12) -> list[str]:
    """Emit compact 24x12 ASCII occupancy grid for text-only LLM visual audits (R4-10)."""
    grid = [["." for _ in range(cols)] for _ in range(rows)]
    for b in boxes:
        if b["kind"] == "D" and not b["text"]:
            continue
        x0, y0, x1, y1 = b.get("eff_bbox") or b["bbox"]
        c0 = max(0, min(cols - 1, int(x0 / max(1.0, sw) * cols)))
        c1 = max(0, min(cols - 1, int((x1 - 1) / max(1.0, sw) * cols)))
        r0 = max(0, min(rows - 1, int(y0 / max(1.0, sh) * rows)))
        r1 = max(0, min(rows - 1, int((y1 - 1) / max(1.0, sh) * rows)))
        ch = b["kind"]
        for rr in range(r0, r1 + 1):
            for cc in range(c0, c1 + 1):
                if grid[rr][cc] == ".":
                    grid[rr][cc] = ch
                elif grid[rr][cc] != ch:
                    grid[rr][cc] = "!"
    return ["".join(r) for r in grid]


def _wcag_contrast(rgb1: tuple[int, int, int], rgb2: tuple[int, int, int]) -> float:
    def _lum(rgb: tuple[int, int, int]) -> float:
        def _lin(c: int) -> float:
            x = c / 255.0
            return x / 12.92 if x <= 0.04045 else ((x + 0.055) / 1.055) ** 2.4
        return 0.2126 * _lin(rgb[0]) + 0.7152 * _lin(rgb[1]) + 0.0722 * _lin(rgb[2])

    l1, l2 = _lum(rgb1), _lum(rgb2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def render_and_audit_deck(
    pptx_path: pathlib.Path,
    stage_dir: pathlib.Path,
    *,
    pdf_filename: str,
    font_matches: dict[str, Any] | None = None,
    orig_starting_deck: pathlib.Path | None = None,
    untouched_slide_ids: list[int] | None = None,
    slide_roles: dict[int, str] | None = None,
    skip_render: bool = False,
    empty_ref_cache_dir: pathlib.Path | None = None,
    orig_ref_cache_dir: pathlib.Path | None = None,
    skip_orig_render: bool = False,
) -> dict[str, Any]:
    """Render PPTX -> PDF -> slide-{i:02d}.png and run complete visual + geometry + tofu audit."""
    from pptx import Presentation

    prs = Presentation(str(pptx_path))
    sw = float(prs.slide_width)
    sh = float(prs.slide_height)
    n_slides = len(prs.slides)
    layout_list = list(prs.slide_layouts)
    slide_layout_idx = [layout_list.index(sl.slide_layout) if sl.slide_layout in layout_list else 0 for sl in prs.slides]

    pdf_path = stage_dir / pdf_filename
    preview_dir = stage_dir / "preview"
    conv_res: dict[str, Any] = {"ok": False, "backend": None, "skipped": skip_render}
    pngs: list[pathlib.Path] = []
    pdf_magic_ok = False
    pdf_pages = 0
    pdffonts_text = ""
    pdfinfo_text = ""
    pdf_text = ""

    if not skip_render:
        conv_res = convert_office_isolated(pptx_path, pdf_path, target_format="pdf", work_dir=stage_dir, timeout=120)
        if conv_res["ok"] and pdf_path.is_file() and pdf_path.stat().st_size > 0:
            pdf_magic_ok = pdf_path.read_bytes()[:5] == b"%PDF-"
        if pdf_magic_ok:
            pngs = _render_pdf_to_padded_pngs(pdf_path, preview_dir, dpi=150)
            p_info = shutil.which("pdfinfo")
            if p_info:
                ri = run_subprocess_safe([p_info, str(pdf_path)], timeout=20)
                if ri["ok"]:
                    pdfinfo_text = ri["stdout"].strip()[:500]
                    mp = re.search(r"Pages:\s*(\d+)", ri["stdout"])
                    if mp:
                        pdf_pages = int(mp.group(1))
            if pdf_pages == 0:
                pdf_pages = len(pngs)
            p_fonts = shutil.which("pdffonts")
            if p_fonts:
                rf = run_subprocess_safe([p_fonts, str(pdf_path)], timeout=20)
                if rf["ok"]:
                    pdffonts_text = rf["stdout"].strip()[:800]
            p_txt = shutil.which("pdftotext")
            if p_txt:
                rt = run_subprocess_safe([p_txt, str(pdf_path), "-"], timeout=30)
                if rt["ok"]:
                    pdf_text = rt["stdout"]

    # Empty-layout reference PNGs for TRUE blank-frame & edge-clip absdiff (RV1-01!)
    empty_refs: dict[int, pathlib.Path] = {}
    contact_sheet_rel: str | None = None
    if pdf_magic_ok and pngs:
        empty_refs = _build_empty_layout_reference_pngs(
            pptx_path, slide_layout_idx, stage_dir, dpi=150, cache_dir=empty_ref_cache_dir
        )
        cs_p = _build_contact_sheet(pngs, stage_dir / "contact_sheet.png")
        if cs_p and cs_p.is_file():
            contact_sheet_rel = cs_p.name

    # Original starting-deck PNGs for SEPARATE unchanged-slide preservation check (RV1-01!), cached by SHA-256
    orig_png_by_id: dict[int, pathlib.Path] = {}
    untouched_set = set(untouched_slide_ids or [])
    if pdf_magic_ok and orig_starting_deck and orig_starting_deck.is_file() and untouched_set and not skip_orig_render:
        orig_sha = sha256_file(orig_starting_deck)[:12]
        orig_dir = (orig_ref_cache_dir / f"orig_{orig_sha}") if orig_ref_cache_dir else (stage_dir / "_orig_deck_refs")
        orig_pngs_dir = orig_dir / "pngs"
        oprs = Presentation(str(orig_starting_deck))
        n_orig = len(oprs.slides)
        cached_opngs = [orig_pngs_dir / f"slide-{pos:02d}.png" for pos in range(1, n_orig + 1)]
        if orig_ref_cache_dir and cached_opngs and all(p.is_file() and p.stat().st_size > 200 for p in cached_opngs):
            opngs = cached_opngs
        else:
            orig_dir.mkdir(parents=True, exist_ok=True)
            orig_pdf = orig_dir / "orig.pdf"
            oc = convert_office_isolated(orig_starting_deck, orig_pdf, target_format="pdf", work_dir=orig_dir, timeout=90)
            opngs = _render_pdf_to_padded_pngs(orig_pdf, orig_pngs_dir, dpi=150) if (oc["ok"] and orig_pdf.is_file()) else []
        for osl, op in zip(oprs.slides, opngs):
            orig_png_by_id[osl.slide_id] = op

    # Resolve primary font files for PIL width metrics
    tfonts = extract_theme_fonts(prs)
    fmap = font_matches or {}
    en_match = (fmap.get(tfonts.get("+mn-lt", "Calibri")) or {}).get("en")
    zh_match = (fmap.get(tfonts.get("+mn-ea", "Microsoft YaHei")) or {}).get("zh_cn")
    font_en = (en_match["file"], int(en_match.get("index", 0))) if en_match and en_match.get("file") else None
    font_zh = (zh_match["file"], int(zh_match.get("index", 0))) if zh_match and zh_match.get("file") else None
    cond_fb = any(bool(v.get("condensed_to_regular")) for v in fmap.values() if isinstance(v, dict))
    font_cache: dict[Any, Any] = {}

    pptx_all_text_parts: list[str] = []
    slide_audits: list[dict[str, Any]] = []
    blank_frame_slides: list[int] = []
    preservation_fail_slides: list[int] = []

    for idx, sl in enumerate(prs.slides, 1):
        role = (slide_roles or {}).get(idx, "")
        is_sparse = role in ("cover", "section_divider", "qa", "agenda") or idx == 1
        boxes = _walk_shapes_world(sl.shapes)

        # Exclude empty background cards enclosing >= 1 foreground box at >= 0.85 containment
        fg_boxes = [b for b in boxes if b["kind"] != "D" or b["text"]]
        non_bg_boxes: list[dict[str, Any]] = []
        for b in fg_boxes:
            if not b["text"] and b["kind"] not in ("F", "G"):
                encloses = any(_box_iou_and_contain(b["bbox"], o["bbox"])[1] >= 0.85 for o in fg_boxes if o is not b)
                if encloses:
                    continue
            non_bg_boxes.append(b)

        overlaps = []
        for i in range(len(non_bg_boxes)):
            for j in range(i + 1, len(non_bg_boxes)):
                iou, _cb, _ca = _box_iou_and_contain(non_bg_boxes[i]["bbox"], non_bg_boxes[j]["bbox"])
                if iou > 0.05:
                    overlaps.append({"a": non_bg_boxes[i]["id"], "b": non_bg_boxes[j]["id"], "iou": round(iou, 3)})

        overflows = []
        min_body_pt = None
        min_tbl_pt = None
        wcag_warns = []
        bg_rgb = (255, 255, 255)
        try:
            bg_srgb = prs.slide_master._element.find(f".//{{{P_NS}}}bg//{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
            if bg_srgb is not None and len(bg_srgb.get("val", "")) == 6:
                hv = bg_srgb.get("val")
                bg_rgb = (int(hv[0:2], 16), int(hv[2:4], 16), int(hv[4:6], 16))
        except Exception:  # noqa: BLE001
            pass

        for b in boxes:
            sh_obj = b["shape"]
            if sh_obj.has_text_frame:
                pptx_all_text_parts.append(sh_obj.text_frame.text)
                bw_px = max(20.0, (b["bbox"][2] - b["bbox"][0]) / 914400.0 * 96.0 - 8.0)
                bh_px = max(10.0, (b["bbox"][3] - b["bbox"][1]) / 914400.0 * 96.0)
                est_h = 0.0
                is_kicker = (b["name"] == "p2s_kicker") or (b["bbox"][1] < 0.07 * sh and b["bbox"][3] < 0.11 * sh)
                is_footnote = (b["name"] == "p2s_footnote") or (b["bbox"][1] >= 0.84 * sh)
                is_micro_label = b["name"] in ("p2s_kpi_card", "p2s_panel_caption")
                for p in sh_obj.text_frame.paragraphs:
                    p_w = 0.0
                    max_pt = 0.0
                    has_cjk = bool(CJK_CHAR_RE.search(p.text))
                    for r in p.runs:
                        rpt = float(r.font.size.pt) if r.font.size else 13.0
                        max_pt = max(max_pt, rpt)
                        if b["kind"] == "B" and r.text.strip():
                            # Ignore eyebrow kickers, source footnotes, and compact KPI/panel sublabels when measuring body floor
                            if not is_footnote and not is_micro_label and not (is_kicker and rpt <= 11.5):
                                min_body_pt = rpt if min_body_pt is None else min(min_body_pt, rpt)
                        p_w += _measure_run_width_px(r.text, rpt, bold=bool(r.font.bold), font_en=font_en, font_zh=font_zh, condensed_fallback=cond_fb, cache=font_cache)
                        try:
                            if r.font.color and r.font.color.type == 1 and r.font.color.rgb:
                                c = r.font.color.rgb
                                cr = _wcag_contrast((c[0], c[1], c[2]), bg_rgb)
                                thresh = 3.0 if (rpt >= 24 or (rpt >= 18 and r.font.bold)) else 4.5
                                # Skip if shape itself has an explicit solid fill card
                                if cr < thresh and sh_obj.fill.type != 1:
                                    wcag_warns.append({"shape_id": b["id"], "contrast": round(cr, 2), "min": thresh})
                        except Exception:  # noqa: BLE001
                            pass
                    if max_pt <= 0.0:
                        max_pt = 12.0
                    n_lines = max(1, int(math.ceil(p_w / bw_px))) if p.text.strip() else 1
                    lh = (max_pt * 96.0 / 72.0) * (1.35 if has_cjk else 1.20)
                    est_h += n_lines * lh + 4.0
                # Use actual text-content height inside tall container cards for fair whitespace calculation
                if b["kind"] == "B" and b["text"]:
                    eff_h_emu = max(int(0.35 * 914400.0), int((est_h + 18.0) / 96.0 * 914400.0))
                    b["eff_bbox"] = [b["bbox"][0], b["bbox"][1], b["bbox"][2], min(b["bbox"][3], b["bbox"][1] + eff_h_emu)]
                if bh_px > 0 and est_h > bh_px * (1.30 if is_footnote else 1.15) and b["text"]:
                    overflows.append({"shape_id": b["id"], "est_h_px": round(est_h, 1), "box_h_px": round(bh_px, 1), "ratio": round(est_h / bh_px, 2)})
            elif sh_obj.has_table:
                tbl = sh_obj.table
                for row in tbl.rows:
                    for cell in row.cells:
                        if (cell._tc.get("hMerge") or "").lower() in ("1", "true") or (cell._tc.get("vMerge") or "").lower() in ("1", "true"):
                            continue
                        pptx_all_text_parts.append(cell.text_frame.text)
                        for p in cell.text_frame.paragraphs:
                            for r in p.runs:
                                if r.text.strip() and r.font.size:
                                    rpt = float(r.font.size.pt)
                                    min_tbl_pt = rpt if min_tbl_pt is None else min(min_tbl_pt, rpt)

        # Visual PNG absdiff checks (RV1-01 split!)
        vis: dict[str, Any] = {"rendered": False, "blank_frame": False, "edge_clip_px": 0, "preserved_ok": None}
        if idx <= len(pngs):
            try:
                import numpy as np
                from PIL import Image

                im = Image.open(pngs[idx - 1])
                vis["rendered"] = True
                vis["png"] = f"preview/{pngs[idx - 1].name}"
                vis["size"] = list(im.size)
                vis["mode"] = im.mode
                if im.mode in ("RGBA", "LA"):
                    alpha = np.asarray(im.getchannel("A"))
                    if int(alpha.max()) == 0:
                        vis["blank_frame"] = True
                        vis["blank_reason"] = "fully_transparent"
                arr = np.asarray(im.convert("RGB"), dtype=np.int16)
                if float(np.var(arr)) < 1.0 and non_bg_boxes:
                    vis["blank_frame"] = True
                    vis["blank_reason"] = "flat_variance"
                # (1) Blank-frame ALWAYS diffs against empty slide_layout PNG!
                ref_p = empty_refs.get(slide_layout_idx[idx - 1])
                if ref_p and ref_p.is_file():
                    ref_im = Image.open(ref_p).convert("RGB").resize(im.size)
                    ref_arr = np.asarray(ref_im, dtype=np.int16)
                else:
                    ref_arr = np.broadcast_to(np.array(bg_rgb, dtype=np.int16), arr.shape).copy()
                diff = np.max(np.abs(arr - ref_arr), axis=2)
                frac = float(np.mean(diff > 18))
                vis["empty_layout_diff_frac"] = round(frac, 5)
                blank_thresh = 0.0003 if is_sparse else 0.0015
                if non_bg_boxes and frac < blank_thresh:
                    vis["blank_frame"] = True
                    vis["blank_reason"] = f"absdiff_below_{blank_thresh}"
                # 4px outer edge clip on diff > 24
                h_px, w_px = diff.shape
                border_mask = np.zeros_like(diff, dtype=bool)
                border_mask[:4, :] = True
                border_mask[max(0, h_px - 4) :, :] = True
                border_mask[:, :4] = True
                border_mask[:, max(0, w_px - 4) :] = True
                vis["edge_clip_px"] = int(np.sum((diff > 24) & border_mask))

                # (2) SEPARATE unchanged-slide preservation check against original starting deck!
                if sl.slide_id in untouched_set and sl.slide_id in orig_png_by_id:
                    oim = Image.open(orig_png_by_id[sl.slide_id]).convert("RGB").resize(im.size)
                    oarr = np.asarray(oim, dtype=np.int16)
                    odiff = float(np.mean(np.max(np.abs(arr - oarr), axis=2) > 18))
                    vis["orig_slide_diff_frac"] = round(odiff, 5)
                    vis["preserved_ok"] = odiff <= 0.002
                    if not vis["preserved_ok"]:
                        preservation_fail_slides.append(idx)
            except Exception as exc:  # noqa: BLE001
                vis["audit_error"] = str(exc)

        if vis["blank_frame"]:
            blank_frame_slides.append(idx)

        grid = _build_ascii_grid(non_bg_boxes, sw, sh, cols=24, rows=12)
        occ_cells = sum(1 for row in grid for ch in row if ch != ".")
        ws_ratio = round(1.0 - occ_cells / (24.0 * 12.0), 3)

        slide_audits.append(
            {
                "slide_index": idx,
                "slide_id": sl.slide_id,
                "layout_idx": slide_layout_idx[idx - 1],
                "min_body_pt": min_body_pt,
                "min_table_pt": min_tbl_pt,
                "overlap_count": len(overlaps),
                "overlaps": overlaps[:5],
                "overflow_count": len(overflows),
                "overflows": overflows[:5],
                "wcag_warning_count": len(wcag_warns),
                "whitespace_ratio": ws_ratio,
                "ascii_grid_24x12": grid,
                "visual": vis,
            }
        )

    # pdftotext round-trip CJK retention & tofu check (R4-10, RV1-02)
    pptx_joined = "\n".join(pptx_all_text_parts)
    pptx_cjk = [ch for ch in pptx_joined if "\u4e00" <= ch <= "\u9fff"]
    cjk_retention = None
    tofu_hits = 0
    if pdf_magic_ok and pdf_text:
        tofu_hits = len(TOFU_RE.findall(pdf_text))
        if pptx_cjk:
            # Bag-of-char retention count capped per distinct char
            from collections import Counter
            need = Counter(pptx_cjk)
            got = Counter(ch for ch in pdf_text if "\u4e00" <= ch <= "\u9fff")
            matched = sum(min(cnt, got.get(ch, 0)) for ch, cnt in need.items())
            cjk_retention = round(matched / len(pptx_cjk), 4)
        else:
            cjk_retention = 1.0

    bullet_risks = audit_symbol_bullet_fonts(pptx_path)

    return {
        "schema_version": "p2s.render_record.v2",
        "pptx_file": pptx_path.name,
        "pptx_sha256": sha256_file(pptx_path),
        "slide_count": n_slides,
        "render_status": "skipped" if skip_render else ("ok" if (pdf_magic_ok and len(pngs) == n_slides) else ("unavailable" if not conv_res.get("backend") else "failed")),
        "renderer_backend": conv_res.get("backend"),
        "renderer_missing_fonts": conv_res.get("missing_fonts", []),
        "renderer_error": conv_res.get("error"),
        "pdf_file": pdf_path.name if pdf_magic_ok else None,
        "pdf_magic_ok": pdf_magic_ok,
        "pdf_page_count": pdf_pages,
        "png_count": len(pngs),
        "png_files": [f"preview/{p.name}" for p in pngs],
        "contact_sheet": contact_sheet_rel,
        "blank_frame_slides": blank_frame_slides,
        "preservation_fail_slides": preservation_fail_slides,
        "pdftotext_checked": bool(pdf_magic_ok and shutil.which("pdftotext")),
        "cjk_expected_chars": len(pptx_cjk),
        "cjk_retention_ratio": cjk_retention,
        "tofu_hits": tofu_hits,
        "bullet_symbol_font_risks": bullet_risks,
        "pdffonts_head": pdffonts_text,
        "pdfinfo_head": pdfinfo_text,
        "slides": slide_audits,
    }


def build_repro_manifest(
    probe: dict[str, Any],
    contract: dict[str, Any],
    pptx_path: pathlib.Path,
    pdf_path: pathlib.Path | None,
    stage_dir: pathlib.Path,
    cli_args: list[str],
    canvas_info: dict[str, Any],
) -> dict[str, Any]:
    """Runtime repro_manifest.json enabling third-party identical-layout replay (R4-06)."""
    font_hashes: dict[str, str] = {}
    for _fam, fm in (probe.get("font_matches") or {}).items():
        if not isinstance(fm, dict):
            continue
        for key in ("en", "zh_cn"):
            sub = fm.get(key) or {}
            fp = sub.get("file")
            if fp and fp not in font_hashes and pathlib.Path(fp).is_file():
                try:
                    font_hashes[fp] = sha256_file(pathlib.Path(fp))
                except OSError:
                    pass
    out_hashes = {pptx_path.name: sha256_file(pptx_path)}
    if pdf_path and pdf_path.is_file():
        out_hashes[pdf_path.name] = sha256_file(pdf_path)
    return {
        "schema_version": "p2s.repro_manifest.v2",
        "skill_lib_version": VERSION,
        "case_id": contract.get("case_id"),
        "mode": contract.get("mode"),
        "python_version": (probe.get("environment") or {}).get("python_version"),
        "python_packages": (probe.get("environment") or {}).get("python_packages"),
        "tools_available": {
            k: v.get("path") for k, v in ((probe.get("environment") or {}).get("tools") or {}).items() if v.get("available")
        },
        "input_sha256": probe.get("input_sha256", {}),
        "canvas": {
            "width_emu": canvas_info.get("slide_width_emu"),
            "height_emu": canvas_info.get("slide_height_emu"),
            "aspect_ratio": canvas_info.get("aspect_ratio"),
        },
        "theme_fonts": canvas_info.get("theme_fonts", {}),
        "font_matches": probe.get("font_matches", {}),
        "font_file_sha256": font_hashes,
        "deterministic_zip_date_time": [2020, 1, 1, 0, 0, 0],
        "replay_command": ["python3", "-B", "scripts/2_build_render.py", *cli_args],
        "stage_dir": str(stage_dir),
        "output_sha256": out_hashes,
    }
