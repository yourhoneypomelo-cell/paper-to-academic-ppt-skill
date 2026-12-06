"""OOXML / DrawingML core helpers (Tier-1: python-pptx + lxml).

Includes:
- 8 ECMA-376 child-element order tables & insert_ordered()
- .potx/.ppsx/.pptm/.potm/.ppsm/.ppt/.odp normalization (strips VBA Override + rel)
- Transactional delete_slides() cleaning p14:sectionLst, custShowLst, hlinksldjump, notesSlide
- Theme font resolution (+mj/+mn, empty a:ea -> script="Hans") & set_run_font(latin, ea, cs)
- Safe Unicode bullet helpers + Wingdings/Symbol bullet risk audit
- Sparse placeholder indexing, safe_content_rect & master keep_out_rects
- Raw-byte deterministic ZIP repacker (never re-serializes XML via xml.etree!)
"""

from __future__ import annotations

import pathlib
import posixpath
import re
import shutil
import tempfile
import zipfile
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.util import Inches

from . import atomic_write_bytes
from .opc_validate import A_NS, ECMA_CHILD_ORDERS, P14_NS, P_NS, R_NS, REL_NS
from .runtime import convert_office_isolated

CJK_CHAR_RE = re.compile(r"[\u3000-\u303f\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\uff00-\uffef]")
SYMBOL_BULLET_FONTS = {"wingdings", "wingdings 2", "wingdings 3", "webdings", "symbol", "marlett", "zapf dingbats"}
STORED_MEDIA_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".mp4", ".m4a", ".zip", ".woff2"}

MACRO_AND_TEMPLATE_CTS = (
    b"presentationml.template.main+xml",
    b"presentationml.slideshow.main+xml",
    b"presentationml.presentation.macroEnabled.main+xml",
    b"presentationml.template.macroEnabled.main+xml",
    b"presentationml.slideshow.macroEnabled.main+xml",
)
PRES_MAIN_BYTES = b"presentationml.presentation.main+xml"
VBA_REL_TYPE = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"


def insert_ordered(parent: Any, child: Any, order_key: str | None = None) -> Any:
    """Insert or move child into parent respecting exact ECMA-376 child order."""
    key = order_key or etree.QName(parent).localname
    ranks = ECMA_CHILD_ORDERS.get(key)
    if child.getparent() is parent:
        parent.remove(child)
    if not ranks:
        parent.append(child)
        return child
    cloc = etree.QName(child).localname
    if cloc not in ranks:
        # Unknown extension elements go immediately before extLst (if any)
        for i, existing in enumerate(parent):
            if etree.QName(existing).localname == "extLst":
                parent.insert(i, child)
                return child
        parent.append(child)
        return child
    target_rank = ranks[cloc]
    insert_idx = len(parent)
    for i, existing in enumerate(parent):
        eloc = etree.QName(existing).localname
        if eloc in ranks and ranks[eloc] > target_rank:
            insert_idx = i
            break
    parent.insert(insert_idx, child)
    return child


def normalize_deck_input(
    src_path: pathlib.Path | None,
    work_dir: pathlib.Path,
    *,
    aspect_ratio: str = "16:9",
) -> tuple[pathlib.Path | None, dict[str, Any]]:
    """Normalize .potx/.ppsx/.pptm/.potm/.ppsm/.ppt/.odp to clean .pptx for python-pptx."""
    work_dir.mkdir(parents=True, exist_ok=True)
    if src_path is None:
        dst = work_dir / "generated_base.pptx"
        prs = Presentation()
        dims = {
            "4:3": (10.0, 7.5),
            "16:10": (12.0, 7.5),
            "a4": (11.693, 8.268),
            "16:9": (13.333, 7.5),
        }
        w_in, h_in = dims.get(aspect_ratio.lower(), (13.333, 7.5))
        prs.slide_width = Inches(w_in)
        prs.slide_height = Inches(h_in)
        prs.save(str(dst))
        return dst, {"source": None, "action": "synthesized_blank", "aspect_ratio": aspect_ratio}

    src = src_path.resolve()
    ext = src.suffix.lower()
    if ext == ".pptx":
        return src, {"source": str(src), "action": "direct_pptx"}

    if ext in (".potx", ".ppsx", ".pptm", ".potm", ".ppsm"):
        dst = work_dir / f"normalized_{src.stem}.pptx"
        strip_vba = ext in (".pptm", ".potm", ".ppsm")
        with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                nm = info.filename
                if strip_vba and nm.lower() == "ppt/vbaproject.bin":
                    continue
                data = zin.read(nm)
                if nm == "[Content_Types].xml":
                    for old_ct in MACRO_AND_TEMPLATE_CTS:
                        data = data.replace(old_ct, PRES_MAIN_BYTES)
                    if strip_vba:
                        # Remove <Override PartName="/ppt/vbaProject.bin" .../> cleanly
                        ct_text = data.decode("utf-8")
                        ct_text = re.sub(
                            r'<Override\b[^>]*PartName="/ppt/vbaProject\.bin"[^>]*/?>',
                            "",
                            ct_text,
                            flags=re.I,
                        )
                        data = ct_text.encode("utf-8")
                elif strip_vba and nm == "ppt/_rels/presentation.xml.rels":
                    rel_text = data.decode("utf-8")
                    rel_text = re.sub(
                        r'<Relationship\b[^>]*(?:vbaProject\.bin|' + re.escape(VBA_REL_TYPE) + r')[^>]*/?>',
                        "",
                        rel_text,
                        flags=re.I,
                    )
                    data = rel_text.encode("utf-8")
                compress = zipfile.ZIP_STORED if posixpath.splitext(nm)[1].lower() in STORED_MEDIA_EXTS else zipfile.ZIP_DEFLATED
                zi = zipfile.ZipInfo(nm, date_time=(2020, 1, 1, 0, 0, 0))
                zi.compress_type = compress
                zi.external_attr = 0o644 << 16
                zout.writestr(zi, data)
        return dst, {"source": str(src), "action": "raw_zip_normalized", "stripped_vba": strip_vba}

    if ext in (".ppt", ".odp"):
        dst = work_dir / f"converted_{src.stem}.pptx"
        res = convert_office_isolated(src, dst, target_format="pptx", work_dir=work_dir)
        if res["ok"] and dst.is_file():
            return dst, {"source": str(src), "action": "office_converted", "backend": res.get("backend")}
        return None, {"source": str(src), "action": "conversion_failed", "error": res.get("error")}

    return None, {"source": str(src), "action": "unsupported_extension", "ext": ext}


def delete_slides(prs: Presentation, target_sld_ids: set[int]) -> dict[str, Any]:
    """Transactionally delete slides by immutable p:sldId/@id (R2-01).

    Cleans p14:sectionLst, p:custShowLst, cross-slide hlinksldjump references,
    and outbound notesSlide/comment relationships before dropping p:sldId & rel.
    """
    if not target_sld_ids:
        return {"deleted_ids": [], "removed_hyperlinks": []}

    pres_el = prs._element
    sld_id_lst = pres_el.find(f"{{{P_NS}}}sldIdLst")
    if sld_id_lst is None:
        return {"deleted_ids": [], "removed_hyperlinks": []}

    target_strs = {str(i) for i in target_sld_ids}
    to_remove: list[tuple[Any, int, str, str]] = []
    deleted_partnames: set[str] = set()
    deleted_rids: set[str] = set()
    for sld_id_el in list(sld_id_lst.findall(f"{{{P_NS}}}sldId")):
        sid = sld_id_el.get("id", "")
        if sid in target_strs:
            rid = sld_id_el.get(f"{{{R_NS}}}id", "")
            part = prs.part.related_part(rid)
            pn = str(part.partname)
            to_remove.append((sld_id_el, int(sid), rid, pn))
            deleted_partnames.add(pn)
            deleted_rids.add(rid)

    if not to_remove:
        return {"deleted_ids": [], "removed_hyperlinks": []}

    # 1. Clean p14:sectionLst (drop empty p14:section and empty p:ext)
    sec_uri = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"
    for ext_el in [e for e in pres_el.iter(f"{{{P_NS}}}ext") if e.get("uri") == sec_uri]:
        sec_lst = ext_el.find(f"{{{P14_NS}}}sectionLst")
        if sec_lst is None:
            continue
        for sec in list(sec_lst.findall(f"{{{P14_NS}}}section")):
            sl = sec.find(f"{{{P14_NS}}}sldIdLst")
            if sl is not None:
                for item in list(sl.findall(f"{{{P14_NS}}}sldId")):
                    if item.get("id") in target_strs:
                        sl.remove(item)
                if len(sl) == 0:
                    sec_lst.remove(sec)
        if len(sec_lst) == 0:
            ext_parent = ext_el.getparent()
            if ext_parent is not None:
                ext_parent.remove(ext_el)

    # 2. Clean p:custShowLst
    cs_lst = pres_el.find(f"{{{P_NS}}}custShowLst")
    if cs_lst is not None:
        for cs in list(cs_lst.findall(f"{{{P_NS}}}custShow")):
            sl = cs.find(f"{{{P_NS}}}sldLst")
            if sl is not None:
                for item in list(sl.findall(f"{{{P_NS}}}sld")):
                    if item.get(f"{{{R_NS}}}id") in deleted_rids:
                        sl.remove(item)

    # 3. Clean cross-slide hlinksldjump on surviving slides
    removed_hlinks: list[dict[str, Any]] = []
    for slide in prs.slides:
        if str(slide.part.partname) in deleted_partnames:
            continue
        sp = slide.part
        for hl in list(slide._element.iter(f"{{{A_NS}}}hlinkClick")):
            if hl.get("action") == "ppaction://hlinksldjump":
                hrid = hl.get(f"{{{R_NS}}}id", "")
                if hrid and hrid in sp.rels:
                    rel = sp.rels[hrid]
                    if not rel.is_external and str(rel.target_part.partname) in deleted_partnames:
                        parent = hl.getparent()
                        if parent is not None:
                            parent.remove(hl)
                        sp.drop_rel(hrid)
                        removed_hlinks.append({"slide_id": slide.slide_id, "dropped_rid": hrid, "target": str(rel.target_part.partname)})

    # 4. Drop outbound notesSlide (plus back-rel) and comments rels on deleted slides
    notes_rt = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
    comments_rt = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
    slide_rt = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
    for _el, _sid, rid, _pn in to_remove:
        sp = prs.part.related_part(rid)
        for r_key, rel in list(sp.rels.items()):
            if rel.reltype == notes_rt and not rel.is_external:
                npart = rel.target_part
                for nr_key, nrel in list(npart.rels.items()):
                    if nrel.reltype == slide_rt:
                        npart.drop_rel(nr_key)
                sp.drop_rel(r_key)
            elif rel.reltype == comments_rt:
                sp.drop_rel(r_key)

    # 5. Remove <p:sldId> then drop presentation relationship
    deleted_ids: list[int] = []
    for sld_id_el, sid, rid, _pn in to_remove:
        sld_id_lst.remove(sld_id_el)
        prs.part.drop_rel(rid)
        deleted_ids.append(sid)

    return {"deleted_ids": deleted_ids, "removed_hyperlinks": removed_hlinks}


def extract_theme_fonts(prs: Presentation) -> dict[str, str]:
    """Resolve +mj-lt/+mn-lt/+mj-ea/+mn-ea/+mj-cs/+mn-cs from theme1.xml (falling back to script=Hans)."""
    resolved = {
        "+mj-lt": "Calibri",
        "+mn-lt": "Calibri",
        "+mj-ea": "Microsoft YaHei",
        "+mn-ea": "Microsoft YaHei",
        "+mj-cs": "Arial",
        "+mn-cs": "Arial",
    }
    theme_rt = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
    try:
        master = prs.slide_master
        theme_part = next((r.target_part for r in master.part.rels.values() if r.reltype == theme_rt), None)
        if theme_part is None:
            return resolved
        troot = etree.fromstring(theme_part.blob)
        fscheme = troot.find(f".//{{{A_NS}}}fontScheme")
        if fscheme is None:
            return resolved
        for tag, pref in (("majorFont", "+mj"), ("minorFont", "+mn")):
            grp = fscheme.find(f"{{{A_NS}}}{tag}")
            if grp is None:
                continue
            lat = grp.find(f"{{{A_NS}}}latin")
            if lat is not None and lat.get("typeface"):
                resolved[f"{pref}-lt"] = lat.get("typeface")
            ea = grp.find(f"{{{A_NS}}}ea")
            ea_face = (ea.get("typeface") or "").strip() if ea is not None else ""
            if not ea_face:
                for script in ("Hans", "Hant", "Jpan"):
                    sf = grp.find(f"{{{A_NS}}}font[@script='{script}']")
                    if sf is not None and (sf.get("typeface") or "").strip():
                        ea_face = sf.get("typeface").strip()
                        break
            if ea_face:
                resolved[f"{pref}-ea"] = ea_face
            cs = grp.find(f"{{{A_NS}}}cs")
            cs_face = (cs.get("typeface") or "").strip() if cs is not None else ""
            if not cs_face:
                for script in ("Arab", "Hebr"):
                    sf = grp.find(f"{{{A_NS}}}font[@script='{script}']")
                    if sf is not None and (sf.get("typeface") or "").strip():
                        cs_face = sf.get("typeface").strip()
                        break
            if cs_face:
                resolved[f"{pref}-cs"] = cs_face
    except Exception:  # noqa: BLE001
        pass
    return resolved


def set_run_font(r_pr: Any, *, latin: str | None = None, ea: str | None = None, cs: str | None = None) -> None:
    """Write <a:latin>, <a:ea>, <a:cs> in exact ECMA-376 order inside a:rPr (R2-02)."""
    for tag, face in (("latin", latin), ("ea", ea), ("cs", cs)):
        if not face:
            continue
        el = r_pr.find(f"{{{A_NS}}}{tag}")
        if el is None:
            el = etree.Element(f"{{{A_NS}}}{tag}")
        el.set("typeface", face)
        insert_ordered(r_pr, el, "rPr")


def apply_unicode_bullet(p_el: Any, char: str = "\u2022", size_pct: int = 100000) -> None:
    """Set safe Unicode bullet via <a:buFontTx/> + <a:buChar> with clean left hanging indent."""
    p_pr = p_el.find(f"{{{A_NS}}}pPr")
    if p_pr is None:
        p_pr = etree.Element(f"{{{A_NS}}}pPr")
        insert_ordered(p_el, p_pr, "p")
    p_pr.set("algn", "l")
    p_pr.set("marL", "228600")
    p_pr.set("indent", "-171450")
    for rm_tag in ("buNone", "buAutoNum", "buChar", "buBlip", "buFont", "buFontTx", "buSzPct", "buSzPts", "buSzTx"):
        old = p_pr.find(f"{{{A_NS}}}{rm_tag}")
        if old is not None:
            p_pr.remove(old)
    sz = etree.Element(f"{{{A_NS}}}buSzPct", val=str(size_pct))
    bf = etree.Element(f"{{{A_NS}}}buFontTx")
    bc = etree.Element(f"{{{A_NS}}}buChar", char=char)
    insert_ordered(p_pr, sz, "pPr")
    insert_ordered(p_pr, bf, "pPr")
    insert_ordered(p_pr, bc, "pPr")


def audit_symbol_bullet_fonts(pptx_path: pathlib.Path) -> list[dict[str, str]]:
    """Detect Wingdings/Symbol/Webdings bullet fonts that degrade on Linux LibreOffice."""
    risks: list[dict[str, str]] = []
    if not pptx_path.is_file():
        return risks
    with zipfile.ZipFile(pptx_path, "r") as zf:
        for nm in sorted(zf.namelist()):
            if not (nm.startswith("ppt/") and nm.endswith(".xml")):
                continue
            if not any(k in nm for k in ("slideMasters/", "slideLayouts/", "slides/")):
                continue
            try:
                root = etree.fromstring(zf.read(nm))
            except etree.XMLSyntaxError:
                continue
            for bf in root.iter(f"{{{A_NS}}}buFont"):
                tf = (bf.get("typeface") or "").strip()
                if tf.lower() in SYMBOL_BULLET_FONTS:
                    risks.append({"part": nm, "typeface": tf})
    return risks


def set_tc_border(tc_pr: Any, side: str, width_emu: int, color_hex: str | None) -> None:
    """Insert a:lnL/lnR/lnT/lnB strictly BEFORE solidFill inside a:tcPr (R2-05)."""
    old = tc_pr.find(f"{{{A_NS}}}{side}")
    if old is not None:
        tc_pr.remove(old)
    ln = etree.Element(f"{{{A_NS}}}{side}", w=str(width_emu), cap="flat", cmpd="sng", algn="ctr")
    if color_hex is None or width_emu <= 0:
        etree.SubElement(ln, f"{{{A_NS}}}noFill")
    else:
        sf = etree.SubElement(ln, f"{{{A_NS}}}solidFill")
        etree.SubElement(sf, f"{{{A_NS}}}srgbClr", val=color_hex.lstrip("#").upper())
    insert_ordered(tc_pr, ln, "tcPr")


def profile_template_layouts(prs: Presentation) -> dict[str, Any]:
    """Index sparse p:ph/@idx placeholders, canvas ratio, safe_content_rect, and keep_out_rects."""
    w = int(prs.slide_width)
    h = int(prs.slide_height)
    ratio = w / max(1, h)
    if abs(ratio - 16 / 9) < 0.05:
        ratio_label = "16:9"
    elif abs(ratio - 4 / 3) < 0.05:
        ratio_label = "4:3"
    elif abs(ratio - 16 / 10) < 0.05:
        ratio_label = "16:10"
    elif abs(ratio - 1.414) < 0.05:
        ratio_label = "A4"
    else:
        ratio_label = f"custom({ratio:.2f})"

    # Master logo keep-out rects (< 12% area, ignoring > 60% full-bleed background)
    keep_out: list[dict[str, Any]] = []
    master_footer_tops: list[int] = []
    for sh in prs.slide_master.shapes:
        if sh.is_placeholder:
            pt = str(sh.placeholder_format.type)
            if any(k in pt for k in ("FOOTER", "DATE", "SLIDE_NUMBER")):
                master_footer_tops.append(int(sh.top))
            continue
        area_frac = (int(sh.width) * int(sh.height)) / max(1, w * h)
        if 0.001 <= area_frac < 0.12:
            near_edge = (
                int(sh.top) < 0.15 * h
                or int(sh.top + sh.height) > 0.85 * h
                or int(sh.left) < 0.12 * w
                or int(sh.left + sh.width) > 0.88 * w
            )
            if near_edge:
                keep_out.append(
                    {
                        "name": sh.name,
                        "left": int(sh.left),
                        "top": int(sh.top),
                        "width": int(sh.width),
                        "height": int(sh.height),
                    }
                )

    layouts_info: list[dict[str, Any]] = []
    for li, layout in enumerate(prs.slide_layouts):
        phs = []
        title_bottom = None
        title_left = None
        footer_tops = list(master_footer_tops)
        for ph in layout.placeholders:
            ph_el = ph._element.find(f".//{{{P_NS}}}ph")
            idx_xml = int(ph_el.get("idx", "0")) if (ph_el is not None and (ph_el.get("idx") or "").isdigit()) else ph.placeholder_format.idx
            ptype = (ph_el.get("type") if ph_el is not None else None) or str(ph.placeholder_format.type)
            phs.append(
                {
                    "idx": idx_xml,
                    "type": ptype,
                    "left": int(ph.left),
                    "top": int(ph.top),
                    "width": int(ph.width),
                    "height": int(ph.height),
                }
            )
            pt_low = ptype.lower()
            if "title" in pt_low and "sub" not in pt_low:
                tb = int(ph.top + ph.height)
                title_bottom = max(title_bottom or tb, tb)
                title_left = int(ph.left) if title_left is None else min(title_left, int(ph.left))
            elif any(k in pt_low for k in ("ftr", "footer", "dt", "date", "sldnum", "slide_number")):
                footer_tops.append(int(ph.top))

        left = max(int(0.04 * w), title_left if (title_left is not None and title_left < 0.12 * w) else int(0.04 * w))
        right = int(0.96 * w)
        top = (title_bottom + int(0.025 * h)) if (title_bottom is not None and title_bottom < 0.30 * h) else int(0.16 * h)
        bottom = (min(footer_tops) - int(0.02 * h)) if footer_tops else int(0.93 * h)
        if bottom <= top + int(0.25 * h):
            top, bottom = int(0.16 * h), int(0.92 * h)

        lname = (layout.name or "").lower()
        body_phs = [p for p in phs if any(k in p["type"].lower() for k in ("body", "obj", "tbl", "chart", "pic"))]
        if "blank" in lname or len(phs) == 0:
            kind = "blank"
        elif "title only" in lname or (title_bottom and not body_phs and "sub" not in " ".join(p["type"].lower() for p in phs)):
            kind = "title_only"
        elif "section" in lname:
            kind = "section"
        elif "ctrtitle" in " ".join(p["type"].lower() for p in phs) or "title slide" in lname:
            kind = "cover"
        elif len(body_phs) >= 2:
            kind = "two_col"
        elif body_phs:
            kind = "title_body"
        else:
            kind = "other"

        layouts_info.append(
            {
                "layout_idx": li,
                "name": layout.name,
                "kind": kind,
                "placeholders": phs,
                "safe_content_rect": {
                    "left": left,
                    "top": top,
                    "width": right - left,
                    "height": bottom - top,
                },
            }
        )

    return {
        "slide_width_emu": w,
        "slide_height_emu": h,
        "slide_width_in": round(w / 914400.0, 3),
        "slide_height_in": round(h / 914400.0, 3),
        "aspect_ratio": ratio_label,
        "theme_fonts": extract_theme_fonts(prs),
        "keep_out_rects": keep_out,
        "layouts": layouts_info,
    }


_CORE_TS_RE = re.compile(
    rb"(<dcterms:(?:created|modified)[^>]*>)[^<]+(</dcterms:(?:created|modified)>)"
)


def _repack_inner_xlsx_bytes(raw_xlsx: bytes) -> bytes:
    """Deterministically normalize inner ZIP timestamps/core timestamps inside embedded .xlsx."""
    import io

    try:
        out_buf = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(raw_xlsx), "r") as zin, zipfile.ZipFile(out_buf, "w") as zout:
            names = zin.namelist()
            ordered = [p for p in ("[Content_Types].xml", "_rels/.rels") if p in names]
            ordered.extend(sorted(n for n in names if n not in ("[Content_Types].xml", "_rels/.rels")))
            for nm in ordered:
                inner = zin.read(nm)
                if nm == "docProps/core.xml":
                    inner = _CORE_TS_RE.sub(rb"\g<1>2020-01-01T00:00:00Z\g<2>", inner)
                zi = zipfile.ZipInfo(filename=nm, date_time=(2020, 1, 1, 0, 0, 0))
                zi.compress_type = zipfile.ZIP_DEFLATED
                zi.create_system = 3
                zi.external_attr = 0o644 << 16
                zout.writestr(zi, inner, compress_type=zipfile.ZIP_DEFLATED, compresslevel=6)
        return out_buf.getvalue()
    except zipfile.BadZipFile:
        return raw_xlsx


def repack_pptx_deterministic(
    src_pptx: pathlib.Path,
    dst_pptx: pathlib.Path | None = None,
    *,
    normalize_timestamps: bool = True,
) -> pathlib.Path:
    """Raw-byte deterministic ZIP repacker (R2-06). NEVER re-serializes XML via xml.etree!"""
    dst = (dst_pptx or src_pptx).resolve()
    src = src_pptx.resolve()
    fd, tmp_name = tempfile.mkstemp(prefix=".repack_", suffix=".pptx", dir=str(dst.parent))
    import os
    os.close(fd)
    tmp_path = pathlib.Path(tmp_name)
    try:
        with zipfile.ZipFile(src, "r") as zin:
            names = zin.namelist()
            ordered = []
            for priority in ("[Content_Types].xml", "_rels/.rels"):
                if priority in names:
                    ordered.append(priority)
            ordered.extend(sorted(n for n in names if n not in ("[Content_Types].xml", "_rels/.rels")))
            with zipfile.ZipFile(tmp_path, "w") as zout:
                for nm in ordered:
                    raw = zin.read(nm)
                    ext = posixpath.splitext(nm)[1].lower()
                    if normalize_timestamps:
                        if nm == "docProps/core.xml":
                            raw = _CORE_TS_RE.sub(rb"\g<1>2020-01-01T00:00:00Z\g<2>", raw)
                        elif nm.startswith("ppt/embeddings/") and ext == ".xlsx":
                            raw = _repack_inner_xlsx_bytes(raw)
                    ctype = zipfile.ZIP_STORED if ext in STORED_MEDIA_EXTS else zipfile.ZIP_DEFLATED
                    zi = zipfile.ZipInfo(filename=nm, date_time=(2020, 1, 1, 0, 0, 0))
                    zi.compress_type = ctype
                    zi.create_system = 3
                    zi.external_attr = 0o644 << 16
                    if ctype == zipfile.ZIP_DEFLATED:
                        zout.writestr(zi, raw, compress_type=ctype, compresslevel=6)
                    else:
                        zout.writestr(zi, raw, compress_type=ctype)
        data = tmp_path.read_bytes()
        atomic_write_bytes(dst, data)
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
    return dst
