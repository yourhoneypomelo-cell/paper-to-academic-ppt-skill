"""Standalone Tier-0 OPC / OOXML structural validator (10 checks, pure stdlib).

Uses xml.parsers.expat namespace stacks for default-namespace and mc:Ignorable
scope checks (NEVER ET.fromstring, which discards xmlns declarations).
Supports baseline-diffing against dirty input templates so pre-existing quirks
are classified as T2-09 rather than newly introduced T1-03 blockers.
"""

from __future__ import annotations

import pathlib
import posixpath
import xml.etree.ElementTree as ET
import xml.parsers.expat as expat
import zipfile
from typing import Any

CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"

PRES_MAIN_CT = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
SLIDE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
NOTES_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
OFFICE_DOC_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"

FILL_GROUP = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")
EFFECT_GROUP = ("effectLst", "effectDag")

# 8 canonical ECMA-376 child-element order rank maps (keyed by local container type)
def _ranks(*groups: str | tuple[str, ...]) -> dict[str, int]:
    out: dict[str, int] = {}
    for idx, g in enumerate(groups):
        if isinstance(g, tuple):
            for name in g:
                out[name] = idx
        else:
            out[g] = idx
    return out


ECMA_CHILD_ORDERS: dict[str, dict[str, int]] = {
    "tcPr": _ranks("lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", FILL_GROUP, "headers", "extLst"),
    "txBody": _ranks("bodyPr", "lstStyle", "p"),
    "p": _ranks("pPr", ("r", "br", "fld", "AlternateContent", "m"), "endParaRPr"),
    "rPr": _ranks(
        "ln", FILL_GROUP, EFFECT_GROUP, "highlight",
        ("uLnTx", "uLn"), ("uFillTx", "uFill"),
        "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst",
    ),
    "defRPr": _ranks(
        "ln", FILL_GROUP, EFFECT_GROUP, "highlight",
        ("uLnTx", "uLn"), ("uFillTx", "uFill"),
        "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst",
    ),
    "endParaRPr": _ranks(
        "ln", FILL_GROUP, EFFECT_GROUP, "highlight",
        ("uLnTx", "uLn"), ("uFillTx", "uFill"),
        "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst",
    ),
    "pPr": _ranks(
        "lnSpc", "spcBef", "spcAft",
        ("buClrTx", "buClr"), ("buSzTx", "buSzPct", "buSzPts"),
        ("buFontTx", "buFont"), ("buNone", "buAutoNum", "buChar", "buBlip"),
        "tabLst", "defRPr", "extLst",
    ),
    "tblPr": _ranks(FILL_GROUP, EFFECT_GROUP, ("tableStyle", "tableStyleId"), "extLst"),
    "spPr": _ranks("xfrm", ("custGeom", "prstGeom"), FILL_GROUP, "ln", EFFECT_GROUP, "scene3d", "sp3d", "extLst"),
    "presentation": _ranks(
        "sldMasterIdLst", "notesMasterIdLst", "handoutMasterIdLst", "sldIdLst",
        "sldSz", "notesSz", "smartTags", "embeddedFontLst", "custShowLst",
        "photoAlbum", "custDataLst", "kinsoku", "defaultTextStyle", "modifyVerifier", "extLst",
    ),
}


def _check_default_ns_expat(xml_bytes: bytes, expected_default_ns: str, part_name: str) -> list[str]:
    """Verify root element uses exact unprefixed default xmlns via expat (RV1-05)."""
    errs: list[str] = []
    seen_root = False
    root_default_ns: str | None = None
    parser = expat.ParserCreate(namespace_separator=None)

    def _start(name: str, attrs: dict[str, str]) -> None:
        nonlocal seen_root, root_default_ns
        if seen_root:
            return
        seen_root = True
        if ":" in name:
            errs.append(f"{part_name}: root element '{name}' must use default namespace (no prefix)")
        root_default_ns = attrs.get("xmlns")
        if root_default_ns != expected_default_ns:
            errs.append(f"{part_name}: default xmlns is '{root_default_ns}', expected '{expected_default_ns}'")

    parser.StartElementHandler = _start
    try:
        parser.Parse(xml_bytes, True)
    except expat.ExpatError as exc:
        errs.append(f"{part_name}: malformed XML ({exc})")
    return errs


def _check_mc_ignorable_expat(xml_bytes: bytes, part_name: str) -> list[str]:
    """Verify every prefix listed in mc:Ignorable is bound in the active XML scope via expat."""
    errs: list[str] = []
    scope_stack: list[set[str]] = []
    pending_ns: set[str] = set()
    active_counts: dict[str, int] = {}

    parser = expat.ParserCreate(namespace_separator=" ")

    def _ns_start(prefix: str | None, _uri: str) -> None:
        if prefix:
            pending_ns.add(prefix)
            active_counts[prefix] = active_counts.get(prefix, 0) + 1

    def _start(_name: str, attrs: dict[str, str]) -> None:
        nonlocal pending_ns
        scope_stack.append(pending_ns)
        pending_ns = set()
        ign = attrs.get(f"{MC_NS} Ignorable")
        if ign:
            for tok in ign.split():
                if active_counts.get(tok, 0) <= 0:
                    errs.append(f"{part_name}: mc:Ignorable token '{tok}' not declared in scope")

    def _end(_name: str) -> None:
        if scope_stack:
            popped = scope_stack.pop()
            for pref in popped:
                active_counts[pref] = max(0, active_counts.get(pref, 1) - 1)

    parser.StartNamespaceDeclHandler = _ns_start
    parser.StartElementHandler = _start
    parser.EndElementHandler = _end
    try:
        parser.Parse(xml_bytes, True)
    except expat.ExpatError as exc:
        errs.append(f"{part_name}: malformed XML ({exc})")
    return errs


def _local(tag: str) -> str:
    return tag.split("}", 1)[1] if "}" in tag else tag


def _ns(tag: str) -> str:
    return tag[1:].split("}", 1)[0] if tag.startswith("{") and "}" in tag else ""


def _check_child_orders(xml_bytes: bytes, part_name: str) -> list[str]:
    errs: list[str] = []
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError as exc:
        return [f"{part_name}: XML parse error ({exc})"]
    for el in root.iter():
        loc = _local(el.tag)
        ns = _ns(el.tag)
        if loc not in ECMA_CHILD_ORDERS:
            continue
        if loc in ("txBody", "spPr") and ns not in (P_NS, A_NS, "http://schemas.openxmlformats.org/drawingml/2006/chart"):
            continue
        if loc == "presentation" and ns != P_NS:
            continue
        if loc in ("tcPr", "p", "rPr", "defRPr", "endParaRPr", "pPr", "tblPr") and ns != A_NS:
            continue
        order = ECMA_CHILD_ORDERS[loc]
        last_rank = -1
        last_tag = ""
        for ch in el:
            cloc = _local(ch.tag)
            if cloc not in order:
                continue
            rk = order[cloc]
            if rk < last_rank:
                errs.append(f"{part_name}: <{loc}> child <{cloc}> appears after <{last_tag}> (ECMA-376 order)")
                break
            last_rank = rk
            last_tag = cloc
    return errs


def _resolve_rel_target(rels_part: str, target: str) -> str:
    clean = target.split("#", 1)[0]
    if clean.startswith("/"):
        return posixpath.normpath(clean.lstrip("/"))
    if rels_part == "_rels/.rels":
        base = ""
    else:
        # e.g. ppt/slides/_rels/slide1.xml.rels -> ppt/slides
        base = posixpath.dirname(posixpath.dirname(rels_part))
    joined = posixpath.join(base, clean) if base else clean
    return posixpath.normpath(joined)


def validate_opc_package(pptx_path: pathlib.Path, *, allow_template_main: bool = False) -> dict[str, Any]:
    """Run all 10 Tier-0 OPC/OOXML checks on a PPTX file. Pure stdlib."""
    violations: list[dict[str, str]] = []

    def _add(code: str, msg: str) -> None:
        violations.append({"code": code, "key": f"{code}:{msg}", "detail": msg})

    if not pptx_path.is_file() or pptx_path.stat().st_size == 0:
        _add("OPC-01", f"File missing or empty: {pptx_path}")
        return {"ok": False, "violation_count": len(violations), "violations": violations}

    try:
        zf = zipfile.ZipFile(pptx_path, "r")
    except zipfile.BadZipFile as exc:
        _add("OPC-01", f"BadZipFile: {exc}")
        return {"ok": False, "violation_count": len(violations), "violations": violations}

    with zf:
        # Check 1: testzip(), duplicate names, path traversal
        bad_member = zf.testzip()
        if bad_member is not None:
            _add("OPC-01", f"Corrupt ZIP CRC on member: {bad_member}")
        names = zf.namelist()
        seen: set[str] = set()
        for nm in names:
            if nm in seen:
                _add("OPC-01", f"Duplicate ZIP entry: {nm}")
            seen.add(nm)
            if nm.startswith("/") or ".." in nm.split("/") or "\\" in nm:
                _add("OPC-01", f"Unsafe ZIP path: {nm}")
        member_set = set(names)

        # Check 2: [Content_Types].xml default NS + full coverage
        overrides: dict[str, str] = {}
        defaults: dict[str, str] = {}
        if "[Content_Types].xml" not in member_set:
            _add("OPC-02", "Missing [Content_Types].xml")
        else:
            ct_bytes = zf.read("[Content_Types].xml")
            for e in _check_default_ns_expat(ct_bytes, CT_NS, "[Content_Types].xml"):
                _add("OPC-02", e)
            try:
                ct_root = ET.fromstring(ct_bytes)
                for ch in ct_root:
                    cl = _local(ch.tag)
                    if cl == "Default":
                        ext = (ch.attrib.get("Extension") or "").lower()
                        defaults[ext] = ch.attrib.get("ContentType", "")
                    elif cl == "Override":
                        pn = (ch.attrib.get("PartName") or "").lstrip("/")
                        overrides[pn] = ch.attrib.get("ContentType", "")
                        if pn not in member_set:
                            _add("OPC-02", f"Override references absent ZIP part: /{pn}")
                for nm in names:
                    if nm.endswith("/") or nm == "[Content_Types].xml" or nm.endswith(".rels"):
                        continue
                    ext = posixpath.splitext(nm)[1].lstrip(".").lower()
                    if nm not in overrides and ext not in defaults:
                        _add("OPC-02", f"Unmapped content type for part: {nm}")
            except ET.ParseError as exc:
                _add("OPC-02", f"[Content_Types].xml parse error: {exc}")

        # Check 3: All .rels default NS, unique Ids, internal targets resolve
        rels_map: dict[str, list[dict[str, str]]] = {}
        for nm in names:
            if not nm.endswith(".rels"):
                continue
            rb = zf.read(nm)
            for e in _check_default_ns_expat(rb, REL_NS, nm):
                _add("OPC-03", e)
            try:
                rroot = ET.fromstring(rb)
            except ET.ParseError as exc:
                _add("OPC-03", f"{nm}: parse error: {exc}")
                continue
            ids_seen: set[str] = set()
            entries: list[dict[str, str]] = []
            for ch in rroot:
                if _local(ch.tag) != "Relationship":
                    continue
                rid = ch.attrib.get("Id", "")
                rtype = ch.attrib.get("Type", "")
                target = ch.attrib.get("Target", "")
                tmode = ch.attrib.get("TargetMode", "Internal")
                if not rid or rid in ids_seen:
                    _add("OPC-03", f"{nm}: missing or duplicate Id '{rid}'")
                ids_seen.add(rid)
                resolved = ""
                if tmode.lower() != "external":
                    if not target:
                        _add("OPC-03", f"{nm}: empty internal Target on {rid}")
                    else:
                        resolved = _resolve_rel_target(nm, target)
                        if resolved not in member_set:
                            _add("OPC-03", f"{nm}: broken internal target {rid} -> '{resolved}'")
                entries.append({"id": rid, "type": rtype, "target": target, "resolved": resolved, "mode": tmode})
            rels_map[nm] = entries

        # Check 4: Main presentation reachable & has presentation.main+xml
        pres_part = None
        for rel in rels_map.get("_rels/.rels", []):
            if rel["type"] == OFFICE_DOC_REL_TYPE and rel["resolved"] in member_set:
                pres_part = rel["resolved"]
                break
        if not pres_part:
            _add("OPC-04", "Main presentation part not linked from _rels/.rels")
        else:
            main_ct = overrides.get(pres_part, "")
            if not allow_template_main and main_ct != PRES_MAIN_CT:
                _add("OPC-04", f"Main part '{pres_part}' has content type '{main_ct}' (expected presentation.main+xml)")

        # Check 5 & 8: Unique p:sldId/@id and @r:id + p14:sectionLst / custShowLst dangling checks
        referenced_slides: set[str] = set()
        valid_sld_ids: set[str] = set()
        valid_sld_rids: set[str] = set()
        if pres_part and pres_part in member_set:
            pres_rels_part = posixpath.join(posixpath.dirname(pres_part), "_rels", posixpath.basename(pres_part) + ".rels")
            pres_rels_by_id = {e["id"]: e for e in rels_map.get(pres_rels_part, [])}
            try:
                proot = ET.fromstring(zf.read(pres_part))
                sld_lst = proot.find(f"{{{P_NS}}}sldIdLst")
                if sld_lst is not None:
                    for sid_el in sld_lst.findall(f"{{{P_NS}}}sldId"):
                        sid = sid_el.attrib.get("id", "")
                        srid = sid_el.attrib.get(f"{{{R_NS}}}id", "")
                        if not sid or sid in valid_sld_ids:
                            _add("OPC-05", f"Duplicate or empty p:sldId/@id '{sid}'")
                        valid_sld_ids.add(sid)
                        if not srid or srid in valid_sld_rids:
                            _add("OPC-05", f"Duplicate or empty p:sldId/@r:id '{srid}'")
                        valid_sld_rids.add(srid)
                        rel = pres_rels_by_id.get(srid)
                        if not rel or rel["resolved"] not in member_set:
                            _add("OPC-05", f"p:sldId id={sid} r:id={srid} does not resolve to slide part")
                        else:
                            referenced_slides.add(rel["resolved"])
                # Check 8: p14:sectionLst & p:custShowLst
                for sec_sld in proot.iter(f"{{{P14_NS}}}sldId"):
                    ref_id = sec_sld.attrib.get("id", "")
                    if ref_id not in valid_sld_ids:
                        _add("OPC-08", f"Dangling p14:sectionLst sldId id='{ref_id}'")
                for cs in proot.iter(f"{{{P_NS}}}custShow"):
                    for cs_sld in cs.iter(f"{{{P_NS}}}sld"):
                        crid = cs_sld.attrib.get(f"{{{R_NS}}}id", "")
                        if crid not in valid_sld_rids:
                            _add("OPC-08", f"Dangling p:custShowLst sld r:id='{crid}'")
            except ET.ParseError as exc:
                _add("OPC-05", f"{pres_part}: parse error: {exc}")

        # Check 6 & 7: Zero orphan slides/notesSlides + 0..1 bidirectional slide <-> notesSlide (RV1-05)
        all_slide_parts = {
            nm for nm in names
            if nm.startswith("ppt/slides/slide") and nm.endswith(".xml") and "/_rels/" not in nm
        }
        for orphan in sorted(all_slide_parts - referenced_slides):
            _add("OPC-06", f"Orphan slide part not in p:sldIdLst: {orphan}")

        notes_owner: dict[str, str] = {}
        referenced_notes: set[str] = set()
        for sp in sorted(referenced_slides):
            srels_part = posixpath.join(posixpath.dirname(sp), "_rels", posixpath.basename(sp) + ".rels")
            n_links = [e["resolved"] for e in rels_map.get(srels_part, []) if e["type"] == NOTES_REL_TYPE and e["resolved"]]
            if len(n_links) > 1:
                _add("OPC-07", f"Slide {sp} links to multiple notesSlides: {n_links}")
            for np in n_links:
                referenced_notes.add(np)
                if np in notes_owner:
                    _add("OPC-07", f"Shared notesSlide {np} linked from both {notes_owner[np]} and {sp}")
                else:
                    notes_owner[np] = sp
                nrels_part = posixpath.join(posixpath.dirname(np), "_rels", posixpath.basename(np) + ".rels")
                back = [e["resolved"] for e in rels_map.get(nrels_part, []) if e["type"] == SLIDE_REL_TYPE]
                if sp not in back:
                    _add("OPC-07", f"Missing back-relationship from {np} to {sp}")

        all_notes_parts = {
            nm for nm in names
            if nm.startswith("ppt/notesSlides/notesSlide") and nm.endswith(".xml") and "/_rels/" not in nm
        }
        for orphan_n in sorted(all_notes_parts - referenced_notes):
            _add("OPC-06", f"Orphan notesSlide part: {orphan_n}")

        # Check 9 & 10: mc:Ignorable scope + 8-container ECMA-376 child-element order
        for nm in sorted(names):
            if not nm.endswith(".xml") or nm == "[Content_Types].xml":
                continue
            if not nm.startswith("ppt/"):
                continue
            xb = zf.read(nm)
            for e in _check_mc_ignorable_expat(xb, nm):
                _add("OPC-09", e)
            for e in _check_child_orders(xb, nm):
                _add("OPC-10", e)

    return {"ok": len(violations) == 0, "violation_count": len(violations), "violations": violations}


def diff_opc_violations(baseline_report: dict[str, Any] | None, output_report: dict[str, Any]) -> dict[str, Any]:
    """Separate pre-existing template quirks (T2-09) from newly introduced defects (T1-03)."""
    base_keys = {v["key"] for v in (baseline_report or {}).get("violations", [])}
    preexisting = [v for v in output_report.get("violations", []) if v["key"] in base_keys]
    newly_introduced = [v for v in output_report.get("violations", []) if v["key"] not in base_keys]
    return {
        "ok": len(newly_introduced) == 0,
        "new_count": len(newly_introduced),
        "preexisting_count": len(preexisting),
        "newly_introduced": newly_introduced,
        "preexisting": preexisting,
    }
