"""Stage 5 Tier-0 verification engine (100% pure Python stdlib).

Implements:
- Pure-stdlib PPTX + embedded .xlsx (incl. xl/sharedStrings.xml) content & chart reader
- Two-tier verbatim quote matcher (Tier A selective norm + dual dehyphenation; Tier B OCR fuzzy)
- Cross-language magnitude/unit canonicalizer & multilingual Fig/Table/subpanel parser
- 5-tuple numeric/unit/sign/polarity checker (6 FN guards, 6 FP exemptions, safe-AST derived_from)
- Orthogonal evidence_type (7) x attribution (3) deterministic guards
- Sentinel-masked script-aware speaker notes non-repetition checker
- Anti-overclaim modality ladder (M1-M4) & method_glossary spell checker
- Exact gate split: 1 Tier-0 OPC (10 checks) + 10 Tier-1 blockers + 9 Tier-2 advisories
- Strict 5-state top-down case_status precedence + 4-layer contract-precedence result.json
- Self-contained evidence_map.json & 8-boolean page_gold_checklist.json

ZERO top-level imports of third-party libraries (pptx/lxml/openpyxl/fitz/PIL/numpy/matplotlib).
"""

from __future__ import annotations

import ast
from collections import Counter
import difflib
import io
import math
import pathlib
import posixpath
import re
from typing import Any
import xml.etree.ElementTree as ET
import zipfile

from . import SCHEMA_RESULT_V2, VERSION, make_issue, sha256_bytes
from .opc_validate import A_NS, NOTES_REL_TYPE, P_NS, R_NS, SLIDE_REL_TYPE, diff_opc_violations, validate_opc_package
from .runtime import default_value_for_type, map_case_status_to_contract

C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
S_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

CJK_RANGE_RE = re.compile(r"[\u4e00-\u9fff]")
CJK_SEQ_RE = re.compile(r"[\u4e00-\u9fff]+")
EN_WORD_RE = re.compile(r"[A-Za-z][A-Za-z0-9_'-]*")
DIGIT_TOKEN_RE = re.compile(r"(?<![A-Za-z0-9_])[+-]?\d+(?:,\d{3})*(?:\.\d+)?(?:[eE][+-]?\d+)?")

VALID_EVIDENCE_TYPES = {
    "experimental_data",
    "table_summary",
    "schematic_diagram",
    "method_architecture",
    "equation",
    "qualitative_claim",
    "limitation",
}
VALID_ATTRIBUTIONS = {"this_paper", "prior_work", "external_baseline"}
EXEMPT_EVIDENCE_ROLES = {"cover", "section_divider", "agenda", "references", "qa"}

LIGATURE_MAP = str.maketrans(
    {
        "\ufb00": "ff",
        "\ufb01": "fi",
        "\ufb02": "fl",
        "\ufb03": "ffi",
        "\ufb04": "ffl",
        "\ufb05": "ft",
        "\ufb06": "st",
        "\u2212": "-",
        "\u2010": "-",
        "\u2011": "-",
        "\u2012": "-",
        "\u2013": "-",
        "\u2014": "-",
        "\u2015": "-",
        "\u00b5": "\u03bc",
        "\u00a0": " ",
        "\u2009": " ",
        "\u202f": " ",
        "\u3000": " ",
        "\uff0c": ",",
        "\uff0e": ".",
        "\uff1a": ":",
        "\uff1b": ";",
        "\uff08": "(",
        "\uff09": ")",
        "\uff05": "%",
        "\u3001": ",",
        "\u3002": ".",
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
    }
)

MAGNITUDE_FACTORS: dict[str, float] = {
    "k": 1e3,
    "\u5343": 1e3,
    "\u4e07": 1e4,
    "m_count": 1e6,
    "\u767e\u4e07": 1e6,
    "\u4ebf": 1e8,
    "b_count": 1e9,
    "\u5341\u4ebf": 1e9,
    "billion": 1e9,
    "million": 1e6,
    "thousand": 1e3,
}

# Maps normalized unit string -> (dimension_key, scale_to_base_unit)
UNIT_TABLE: dict[str, tuple[str, float]] = {
    "%": ("percent", 1.0),
    "percent": ("percent", 1.0),
    "pct": ("percent", 1.0),
    "pp": ("pp", 1.0),
    "percentage point": ("pp", 1.0),
    "percentage points": ("pp", 1.0),
    "pt%": ("pp", 1.0),
    "\u4e2a\u767e\u5206\u70b9": ("pp", 1.0),
    "\u767e\u5206\u70b9": ("pp", 1.0),
    "x": ("fold", 1.0),
    "\u00d7": ("fold", 1.0),
    "fold": ("fold", 1.0),
    "-fold": ("fold", 1.0),
    "times": ("fold", 1.0),
    "\u500d": ("fold", 1.0),
    # Time (base: s)
    "ns": ("time_s", 1e-9),
    "\u03bcs": ("time_s", 1e-6),
    "us": ("time_s", 1e-6),
    "ms": ("time_s", 1e-3),
    "s": ("time_s", 1.0),
    "sec": ("time_s", 1.0),
    "min": ("time_s", 60.0),
    "h": ("time_s", 3600.0),
    "hr": ("time_s", 3600.0),
    # Length (base: m)
    "nm": ("len_m", 1e-9),
    "\u03bcm": ("len_m", 1e-6),
    "um": ("len_m", 1e-6),
    "mm": ("len_m", 1e-3),
    "cm": ("len_m", 1e-2),
    "m": ("len_m", 1.0),
    "km": ("len_m", 1e3),
    # Mass (base: g)
    "ng": ("mass_g", 1e-9),
    "\u03bcg": ("mass_g", 1e-6),
    "ug": ("mass_g", 1e-6),
    "mg": ("mass_g", 1e-3),
    "g": ("mass_g", 1.0),
    "kg": ("mass_g", 1e3),
    # Concentration (base: g/L)
    "ng/l": ("conc_g_l", 1e-9),
    "\u03bcg/l": ("conc_g_l", 1e-6),
    "ug/l": ("conc_g_l", 1e-6),
    "mg/l": ("conc_g_l", 1e-3),
    "g/l": ("conc_g_l", 1.0),
    "ng/ml": ("conc_g_l", 1e-6),
    "\u03bcg/ml": ("conc_g_l", 1e-3),
    "ug/ml": ("conc_g_l", 1e-3),
    "mg/ml": ("conc_g_l", 1.0),
    "nm_mol": ("molar_m", 1e-9),
    "\u03bcm_mol": ("molar_m", 1e-6),
    "mm_mol": ("molar_m", 1e-3),
    # Compute / storage
    "flops": ("flops", 1.0),
    "mflops": ("flops", 1e6),
    "gflops": ("flops", 1e9),
    "tflops": ("flops", 1e12),
    "kb": ("bytes", 1e3),
    "mb": ("bytes", 1e6),
    "gb": ("bytes", 1e9),
    "tb": ("bytes", 1e12),
    "k_params": ("count", 1e3),
    "m_params": ("count", 1e6),
    "b_params": ("count", 1e9),
    "hz": ("freq_hz", 1.0),
    "khz": ("freq_hz", 1e3),
    "mhz": ("freq_hz", 1e6),
    "ghz": ("freq_hz", 1e9),
    "ev": ("energy_ev", 1.0),
    "kev": ("energy_ev", 1e3),
    "mev": ("energy_ev", 1e6),
    "kcal/mol": ("kcal_mol", 1.0),
    "kj/mol": ("kj_mol", 1.0),
    "k": ("temp_k", 1.0),
    "\u00b0c": ("temp_c", 1.0),
    "c": ("temp_c", 1.0),
    "": ("dimensionless", 1.0),
}

SI_GLUED_SUFFIX_RE = re.compile(
    r"^\d+(?:\.\d+)?(?:ms|ns|us|\u03bcs|mm|cm|km|nm|um|\u03bcm|mg|kg|ug|\u03bcg|ng|ml|\u03bcl|gb|mb|kb|tb|hz|khz|mhz|ghz|gflops|mflops|tflops|ev|kev|mev|%|pp)$",
    re.I,
)
ALNUM_ID_EXEMPT_RE = re.compile(
    r"^(?:CO2|H2O|O2|N2|CH4|NO2|SO2|NH3|H2O2|ResNet-?\d+|ViT-[A-Z](?:/\d+)?|GPT-?\d+(?:\.\d+)?|"
    r"BERT-?\w*|LLaMA-?\d+|CIFAR-?\d+|ImageNet-?\d+[A-Z]?|MNIST|F1|F2|R2|L[1-8]|M[1-4]|T[12]-\d+|"
    r"H3K\d+\w*|2D|3D|4D|v\d+(?:\.\d+)?|A100|H100|V100|RTX\d+|FP16|BF16|FP32|INT[48]|"
    r"Top-?[15]|S\d+-E\d+|g[12]|p\d+)$",
    re.I,
)
STRUCT_NAV_RE = re.compile(
    r"(?:(?:slide|step|stage|phase|round|part|section|sec\.|chapter|eq\.|equation|\u00a7|"
    r"\u7b2c|\u6b65\u9aa4|\u9636\u6bb5|\u7ae0\u8282)\s*\d+(?:\.\d+)*|"
    r"\b(?:19\d{2}|20[0-3]\d)\b|"
    r"\[\d+(?:[,\s-]+\d+)*\])",
    re.I,
)

NEG_VERB_RE = re.compile(
    r"\b(?:drop|drops|dropped|decrease|decreases|decreased|decreasing|reduce|reduces|reduced|reducing|"
    r"lower|lowered|decline|declines|declined|fall|falls|fell|loss|degrade|degrades|degraded|cut|cuts|faster by)\b|"
    r"(?:\u4e0b\u964d|\u964d\u4f4e|\u51cf\u5c11|\u7f29\u77ed|\u8870\u51cf|\u635f\u5931)",
    re.I,
)
POS_VERB_RE = re.compile(
    r"\b(?:increase|increases|increased|gain|gains|gained|rise|rises|rose|raise|raises|raised|"
    r"improve|improves|improved|boost|boosts|boosted|higher|outperform|outperforms|outperformed|exceed|exceeds)\b|"
    r"(?:\u4e0a\u5347|\u63d0\u5347|\u589e\u52a0|\u63d0\u9ad8|\u589e\u957f|\u4f18\u4e8e)",
    re.I,
)
NEGATION_CLAIM_RE = re.compile(
    r"\b(?:not\s+statistically\s+significant|not\s+significant|no\s+significant|insignificant|non-significant|"
    r"no\s+improvement|fails?\s+to\s+(?:improve|outperform|show|reach)|did\s+not\s+(?:improve|outperform|differ))\b|"
    r"(?:\u4e0d\u663e\u8457|\u65e0\u663e\u8457|\u672a\u89c1\u663e\u8457|\u672a\u8fbe\u5230\u663e\u8457|\u6ca1\u6709\u63d0\u5347|\u672a\u80fd\u63d0\u5347)",
    re.I,
)
SIG_CLAIM_RE = re.compile(
    r"\b(?:statistically\s+significant(?:ly)?|significantly\s+(?:outperforms?|improves?|reduces?|increases?|exceeds?|higher|lower|better))\b|"
    r"(?:\u7edf\u8ba1\u5b66\u663e\u8457|\u663e\u8457\u4f18\u4e8e|\u663e\u8457\u63d0\u5347|\u663e\u8457\u964d\u4f4e|\u663e\u8457\u6539\u5584)",
    re.I,
)
PVAL_RE = re.compile(r"\bp\s*([=<>]|<=|>=|\u2264|\u2265)\s*(0?\.\d+(?:[eE][+-]?\d+)?|1(?:\.0+)?|\d+(?:\.\d+)?[eE]-\d+)", re.I)
PCT_DIFF_EXPR_RE = re.compile(
    r"(?:from\s+(\d+(?:\.\d+)?)\s*%\s+to\s+(\d+(?:\.\d+)?)\s*%[^.;\n]{0,40}?\(([+-]?\d+(?:\.\d+)?)\s*%\)|"
    r"(\d+(?:\.\d+)?)\s*%\s*(?:-|\u2212|vs\.?)\s*(\d+(?:\.\d+)?)\s*%\s*(?:=|is)\s*([+-]?\d+(?:\.\d+)?)\s*%)",
    re.I,
)

SCHEMATIC_CAP_RE = re.compile(
    r"\b(?:schematic|overview|workflow|architecture|framework|pipeline|illustration|concept(?:ual)?\s+diagram|flowchart|graphical\s+abstract)\b|"
    r"(?:\u793a\u610f\u56fe|\u6846\u67b6\u56fe|\u67b6\u6784\u56fe|\u6d41\u7a0b\u56fe|\u603b\u89c8\u56fe|\u539f\u7406\u56fe)",
    re.I,
)
QUANT_TOKEN_RE = re.compile(
    r"(?:\bp\s*[<=>]|\bn\s*=\s*\d+|\u00b1|\+/-|\b(?:RMSE|MAE|MSE|AUC|AUROC|F1|BLEU|ROUGE|mAP|IoU|R\u00b2|SD|SEM|CI|error\s+bars?)\b|"
    r"\d+(?:\.\d+)?\s*%)",
    re.I,
)
EXT_CITE_RE = re.compile(r"(?:\bet\s+al\.?(?:\s*\[\d+\]|\s*\(\d{4}\))?|\[\d+(?:[,\s-]+\d+)*\])", re.I)
RELATED_SEC_RE = re.compile(r"(?:related\s+work|prior\s+work|literature\s+review|background|\u76f8\u5173\u5de5\u4f5c|\u6587\u732e\u7efc\u8ff0)", re.I)

REF_PATTERN = re.compile(
    r"(?P<kind>Extended\s+Data\s+Fig(?:ure)?\.?|Supplementary\s+Fig(?:ure)?\.?|Fig(?:ure)?\.?|"
    r"Extended\s+Data\s+Table|Supplementary\s+Table|Table|Scheme|Algorithm|Chart|"
    r"\u9644\u56fe|\u8865\u5145\u56fe|\u56fe|\u9644\u8868|\u8865\u5145\u8868|\u8868)"
    r"\s*(?P<num>[S]?\d+(?:\.\d+)?)"
    r"(?P<sub>(?:\s*\([a-zA-Z]\)\s*[-\u2013\u2014]\s*\([a-zA-Z]\)|"
    r"\s*\([a-zA-Z](?:\s*[-,\u2013\u2014]\s*[a-zA-Z])*\)|"
    r"[a-z](?:\s*[-,\u2013\u2014]\s*[a-z])+|[a-z](?=\b|[\s,.;:)\]])))?",
    re.I,
)

NOTES_TAG_RE = re.compile(
    r"\[(?:Opening|Transition|Emphasis|Backup\s*/\s*Q&A|Backup|Q&A|Pacing|PAUSE|POINT\s+TO:[^\]]*|TRANSITION|"
    r"\u5f00\u573a|\u8fc7\u6e21|\u5f3a\u8c03|\u5907\u9009\u95ee\u7b54|\u8282\u594f)\]\s*",
    re.I,
)
PACING_LINE_RE = re.compile(r"~?\d+\s*(?:s|sec|seconds|\u79d2)\b", re.I)

MODALITY_M2_OVER_RE = re.compile(
    r"\b(?:proves?\s+universally|completely\s+solves?|eliminates?\s+all|guarantees?\s+always|never\s+fails?)\b|"
    r"(?:\u5f7b\u5e95\u89e3\u51b3|\u5b8c\u5168\u6d88\u9664|\u7edd\u5bf9\u8bc1\u660e|\u6c38\u4e0d\u5931\u8d25)",
    re.I,
)
MODALITY_M4_OVER_RE = re.compile(
    r"\b(?:proves?\s+causally|causes?\s+directly|experimentally\s+(?:proves?|validates?|verified))\b|"
    r"(?:\u56e0\u679c\u8bc1\u660e|\u5b9e\u9a8c\u9a8c\u8bc1|\u76f4\u63a5\u5bfc\u81f4)",
    re.I,
)

A1_RE = re.compile(r"^\$?([A-Za-z]+)\$?(\d+)$")
SHEET_RNG_RE = re.compile(r"^(?:'((?:[^']|'')+)'|([^'!]+))!(\$?[A-Za-z]+\$?\d+)(?::(\$?[A-Za-z]+\$?\d+))?$")


def _local(tag: str) -> str:
    return tag.split("}", 1)[1] if "}" in tag else tag


def _col_to_idx(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def _resolve_rel(rels_part: str, target: str) -> str:
    clean = target.split("#", 1)[0]
    if clean.startswith("/"):
        return posixpath.normpath(clean.lstrip("/"))
    base = "" if rels_part == "_rels/.rels" else posixpath.dirname(posixpath.dirname(rels_part))
    return posixpath.normpath(posixpath.join(base, clean) if base else clean)


def _read_rels(zf: zipfile.ZipFile, rels_part: str) -> dict[str, dict[str, str]]:
    if rels_part not in zf.namelist():
        return {}
    out: dict[str, dict[str, str]] = {}
    try:
        root = ET.fromstring(zf.read(rels_part))
    except ET.ParseError:
        return {}
    for ch in root:
        if _local(ch.tag) != "Relationship":
            continue
        rid = ch.attrib.get("Id", "")
        mode = ch.attrib.get("TargetMode", "Internal")
        tgt = ch.attrib.get("Target", "")
        out[rid] = {
            "type": ch.attrib.get("Type", ""),
            "target": tgt,
            "mode": mode,
            "resolved": "" if mode.lower() == "external" else _resolve_rel(rels_part, tgt),
        }
    return out


# ---------------------------------------------------------------------------
# Pure-stdlib embedded .xlsx reader (handles xl/sharedStrings.xml!)
# ---------------------------------------------------------------------------

def read_xlsx_cells_stdlib(xlsx_bytes: bytes) -> dict[str, dict[tuple[int, int], Any]]:
    """Read sheets -> {(row_1based, col_1based): value} using zipfile + ElementTree."""
    sheets: dict[str, dict[tuple[int, int], Any]] = {}
    try:
        zf = zipfile.ZipFile(io.BytesIO(xlsx_bytes), "r")
    except zipfile.BadZipFile:
        return sheets
    with zf:
        names = set(zf.namelist())
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            try:
                ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
                for si in ss_root.findall(f"{{{S_NS}}}si"):
                    parts = [t.text or "" for t in si.iter(f"{{{S_NS}}}t")]
                    shared.append("".join(parts))
            except ET.ParseError:
                pass
        wb_rels = _read_rels(zf, "xl/_rels/workbook.xml.rels")
        sheet_targets: list[tuple[str, str]] = []
        if "xl/workbook.xml" in names:
            try:
                wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
                for sh_el in wb_root.iter(f"{{{S_NS}}}sheet"):
                    sname = sh_el.attrib.get("name", "Sheet1")
                    rid = sh_el.attrib.get(f"{{{R_NS}}}id", "")
                    rel = wb_rels.get(rid)
                    if rel and rel["resolved"] in names:
                        sheet_targets.append((sname, rel["resolved"]))
            except ET.ParseError:
                pass
        for sname, spath in sheet_targets:
            grid: dict[tuple[int, int], Any] = {}
            try:
                sroot = ET.fromstring(zf.read(spath))
            except ET.ParseError:
                continue
            for c_el in sroot.iter(f"{{{S_NS}}}c"):
                ref = c_el.attrib.get("r", "")
                mc = A1_RE.match(ref)
                if not mc:
                    continue
                col_i, row_i = _col_to_idx(mc.group(1)), int(mc.group(2))
                ctype = c_el.attrib.get("t", "n")
                v_el = c_el.find(f"{{{S_NS}}}v")
                is_el = c_el.find(f"{{{S_NS}}}is")
                if ctype == "s" and v_el is not None and (v_el.text or "").isdigit():
                    idx = int(v_el.text)
                    grid[(row_i, col_i)] = shared[idx] if 0 <= idx < len(shared) else ""
                elif ctype == "inlineStr" and is_el is not None:
                    grid[(row_i, col_i)] = "".join(t.text or "" for t in is_el.iter(f"{{{S_NS}}}t"))
                elif ctype in ("str", "b", "e") and v_el is not None:
                    grid[(row_i, col_i)] = v_el.text or ""
                elif v_el is not None and v_el.text is not None:
                    try:
                        grid[(row_i, col_i)] = float(v_el.text)
                    except ValueError:
                        grid[(row_i, col_i)] = v_el.text
                else:
                    grid[(row_i, col_i)] = None
            sheets[sname] = grid
    return sheets


def _parse_1d_range(formula: str) -> tuple[str, list[tuple[int, int]]] | None:
    m = SHEET_RNG_RE.match(formula.strip())
    if not m:
        return None
    sname = (m.group(1).replace("''", "'") if m.group(1) is not None else m.group(2)).strip()
    m1 = A1_RE.match(m.group(3))
    m2 = A1_RE.match(m.group(4) or m.group(3))
    if not m1 or not m2:
        return None
    c1, r1 = _col_to_idx(m1.group(1)), int(m1.group(2))
    c2, r2 = _col_to_idx(m2.group(1)), int(m2.group(2))
    if c1 == c2:
        return sname, [(r, c1) for r in range(min(r1, r2), max(r1, r2) + 1)]
    if r1 == r2:
        return sname, [(r1, c) for c in range(min(c1, c2), max(c1, c2) + 1)]
    return None


def extract_pptx_content_stdlib(pptx_path: pathlib.Path) -> dict[str, Any]:
    """Extract ordered slides, notes, tables, chart series, chart dual-store mismatches, and ppt/media hashes."""
    if not pptx_path.is_file():
        return {"ok": False, "slides": [], "media_by_sha": {}, "media_by_part": {}, "chart_mismatches": []}
    try:
        zf = zipfile.ZipFile(pptx_path, "r")
    except zipfile.BadZipFile:
        return {"ok": False, "slides": [], "media_by_sha": {}, "media_by_part": {}, "chart_mismatches": []}

    slides_out: list[dict[str, Any]] = []
    media_by_sha: dict[str, str] = {}
    media_by_part: dict[str, str] = {}
    chart_mismatches: list[dict[str, Any]] = []

    with zf:
        names = set(zf.namelist())
        for nm in sorted(names):
            if nm.startswith("ppt/media/") and not nm.endswith("/"):
                dig = sha256_bytes(zf.read(nm))
                media_by_sha.setdefault(dig, nm)
                media_by_part[nm] = dig

        if "ppt/presentation.xml" not in names:
            return {"ok": False, "slides": [], "media_by_sha": media_by_sha, "media_by_part": media_by_part, "chart_mismatches": []}
        proot = ET.fromstring(zf.read("ppt/presentation.xml"))
        prels = _read_rels(zf, "ppt/_rels/presentation.xml.rels")
        sld_lst = proot.find(f"{{{P_NS}}}sldIdLst")
        sld_els = list(sld_lst.findall(f"{{{P_NS}}}sldId")) if sld_lst is not None else []

        for sidx, sid_el in enumerate(sld_els, 1):
            sid = int(sid_el.attrib.get("id", "0") or 0)
            srid = sid_el.attrib.get(f"{{{R_NS}}}id", "")
            srel = prels.get(srid)
            spart = srel["resolved"] if srel else ""
            if not spart or spart not in names:
                continue
            sroot = ET.fromstring(zf.read(spart))
            title_text = ""
            body_paras: list[str] = []
            tables_info: list[dict[str, Any]] = []

            for sp in sroot.iter(f"{{{P_NS}}}sp"):
                ph = sp.find(f".//{{{P_NS}}}ph")
                ptype = (ph.attrib.get("type", "") if ph is not None else "").lower()
                paras = []
                for p_el in sp.findall(f".//{{{A_NS}}}p"):
                    ptxt = "".join(t.text or "" for t in p_el.iter(f"{{{A_NS}}}t")).strip()
                    if ptxt:
                        paras.append(ptxt)
                if not paras:
                    continue
                if "title" in ptype and "sub" not in ptype and not title_text:
                    title_text = " ".join(paras)
                else:
                    body_paras.extend(paras)

            for tbl_el in sroot.iter(f"{{{A_NS}}}tbl"):
                rows_txt = []
                for tr in tbl_el.findall(f"{{{A_NS}}}tr"):
                    rvals = []
                    for tc in tr.findall(f"{{{A_NS}}}tc"):
                        if (tc.attrib.get("hMerge", "").lower() in ("1", "true")) or (
                            tc.attrib.get("vMerge", "").lower() in ("1", "true")
                        ):
                            continue
                        ctxt = " ".join(t.text or "" for t in tc.iter(f"{{{A_NS}}}t")).strip()
                        rvals.append(ctxt)
                    rows_txt.append(rvals)
                if rows_txt:
                    tables_info.append({"rows": len(rows_txt), "cols": max(len(r) for r in rows_txt), "data": rows_txt})
                    body_paras.extend(" | ".join(r) for r in rows_txt)

            srels_part = posixpath.join(posixpath.dirname(spart), "_rels", posixpath.basename(spart) + ".rels")
            srels = _read_rels(zf, srels_part)
            notes_text = ""
            chart_values: list[float] = []
            for rel in srels.values():
                if rel["mode"].lower() == "external" or rel["resolved"] not in names:
                    continue
                if rel["type"] == NOTES_REL_TYPE:
                    nroot = ET.fromstring(zf.read(rel["resolved"]))
                    nt_parts = []
                    for sp in nroot.iter(f"{{{P_NS}}}sp"):
                        ph = sp.find(f".//{{{P_NS}}}ph")
                        if ph is not None and ph.attrib.get("type", "").lower() == "sldnum":
                            continue
                        for p_el in sp.findall(f".//{{{A_NS}}}p"):
                            ptxt = "".join(t.text or "" for t in p_el.iter(f"{{{A_NS}}}t")).strip()
                            if ptxt:
                                nt_parts.append(ptxt)
                    notes_text = "\n".join(nt_parts)
                elif rel["type"].endswith("/chart"):
                    cpart = rel["resolved"]
                    try:
                        croot = ET.fromstring(zf.read(cpart))
                    except ET.ParseError:
                        continue
                    crels_part = posixpath.join(posixpath.dirname(cpart), "_rels", posixpath.basename(cpart) + ".rels")
                    crels = _read_rels(zf, crels_part)
                    xlsx_part = next(
                        (cr["resolved"] for cr in crels.values() if cr["mode"].lower() != "external" and cr["type"].endswith("/package") and cr["resolved"] in names),
                        None,
                    )
                    wb_cells = read_xlsx_cells_stdlib(zf.read(xlsx_part)) if xlsx_part else {}
                    for ser_i, ser in enumerate(croot.iter(f"{{{C_NS}}}ser")):
                        nref = ser.find(f"{{{C_NS}}}val/{{{C_NS}}}numRef")
                        if nref is None:
                            nref = ser.find(f"{{{C_NS}}}yVal/{{{C_NS}}}numRef")
                        if nref is None:
                            continue
                        nc = nref.find(f"{{{C_NS}}}numCache")
                        f_el = nref.find(f"{{{C_NS}}}f")
                        pts: dict[int, float] = {}
                        if nc is not None:
                            for pt in nc.findall(f"{{{C_NS}}}pt"):
                                vel = pt.find(f"{{{C_NS}}}v")
                                if vel is not None and vel.text is not None:
                                    try:
                                        fv = float(vel.text)
                                        pts[int(pt.attrib.get("idx", "-1"))] = fv
                                        chart_values.append(fv)
                                    except ValueError:
                                        pass
                        if f_el is not None and (f_el.text or "").strip() and wb_cells:
                            pr = _parse_1d_range(f_el.text)
                            if pr and pr[0] in wb_cells:
                                grid = wb_cells[pr[0]]
                                for pi, rc in enumerate(pr[1]):
                                    xv = grid.get(rc)
                                    cv = pts.get(pi)
                                    if isinstance(xv, (int, float)) and cv is not None:
                                        if abs(float(xv) - cv) > 1e-9 + 1e-9 * max(abs(float(xv)), abs(cv)):
                                            chart_mismatches.append(
                                                {"slide_index": sidx, "chart": cpart, "series": ser_i, "idx": pi, "xlsx": float(xv), "cache": cv}
                                            )
                        # Check category strCache vs xlsx too (RV1-18)
                        sref = ser.find(f"{{{C_NS}}}cat/{{{C_NS}}}strRef")
                        if sref is not None and wb_cells:
                            sf = sref.find(f"{{{C_NS}}}f")
                            sc = sref.find(f"{{{C_NS}}}strCache")
                            if sf is not None and (sf.text or "").strip() and sc is not None:
                                prc = _parse_1d_range(sf.text)
                                if prc and prc[0] in wb_cells:
                                    grid_c = wb_cells[prc[0]]
                                    for pt in sc.findall(f"{{{C_NS}}}pt"):
                                        idx_c = int(pt.attrib.get("idx", "-1"))
                                        vel = pt.find(f"{{{C_NS}}}v")
                                        if 0 <= idx_c < len(prc[1]) and vel is not None:
                                            xv = grid_c.get(prc[1][idx_c])
                                            if xv is not None and str(xv).strip() != (vel.text or "").strip():
                                                chart_mismatches.append(
                                                    {"slide_index": sidx, "chart": cpart, "series": ser_i, "cat_idx": idx_c, "xlsx": str(xv), "cache": vel.text}
                                                )

            if not title_text and body_paras:
                title_text = body_paras[0]

            slides_out.append(
                {
                    "slide_index": sidx,
                    "slide_id": sid,
                    "part": spart,
                    "title": title_text,
                    "body_paragraphs": body_paras,
                    "all_text": "\n".join([title_text, *body_paras]).strip(),
                    "tables": tables_info,
                    "chart_values": chart_values,
                    "notes_text": notes_text,
                    "picture_count": sum(1 for _ in sroot.iter(f"{{{P_NS}}}pic")),
                }
            )
    return {
        "ok": True,
        "slides": slides_out,
        "media_by_sha": media_by_sha,
        "media_by_part": media_by_part,
        "chart_mismatches": chart_mismatches,
    }


# ---------------------------------------------------------------------------
# Selective normalization & two-tier verbatim quote matcher (R3-02)
# ---------------------------------------------------------------------------

def normalize_quote_selective(text: str, *, join_hyphen_newline: bool = True) -> str:
    """Selective norm preserving superscripts like x\u00b2 / 10\u207b\u00b3 (NEVER blind NFKC!)."""
    s = (text or "").translate(LIGATURE_MAP)
    if join_hyphen_newline:
        s = re.sub(r"([A-Za-z])-\s*\n\s*([A-Za-z])", r"\1\2", s)
    else:
        s = re.sub(r"([A-Za-z])-\s*\n\s*([A-Za-z])", r"\1-\2", s)
    # Remove spaces between adjacent CJK glyphs
    s = re.sub(r"(?<=[\u4e00-\u9fff])\s+(?=[\u4e00-\u9fff])", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def quote_meets_min_length(quote: str, *, has_table_coord: bool = False, evidence_type: str = "") -> bool:
    if has_table_coord or evidence_type == "equation":
        return bool(quote.strip()) or has_table_coord
    cjk_n = len(CJK_RANGE_RE.findall(quote))
    en_n = len(EN_WORD_RE.findall(quote))
    return en_n >= 5 or cjk_n >= 10 or (en_n + cjk_n / 2.0 >= 5.0)


def match_verbatim_quote(
    quote: str,
    source_text: str,
    *,
    allow_tier_b: bool = False,
    skip_fuzzy: bool = False,
) -> tuple[bool, str, float]:
    """Dual-candidate Tier-A exact + gated Tier-B fuzzy (>=0.92 + exact digits!)."""
    q_raw = (quote or "").strip()
    if not q_raw or not (source_text or "").strip():
        return False, "miss", 0.0

    # Tier A: check both joined and preserved hyphenation candidates
    for join_h in (True, False):
        qn = normalize_quote_selective(q_raw, join_hyphen_newline=join_h).lower()
        sn = normalize_quote_selective(source_text, join_hyphen_newline=join_h).lower()
        if qn and qn in sn:
            return True, "A_exact", 1.0

    if not allow_tier_b or skip_fuzzy:
        return False, "miss", 0.0

    # Tier B: ONLY when ocr_used or garbage_cmap_ratio > 0.01
    qn = normalize_quote_selective(q_raw, join_hyphen_newline=True).lower()
    sn = normalize_quote_selective(source_text, join_hyphen_newline=True).lower()
    q_digits = Counter(re.findall(r"\d+(?:\.\d+)?", qn))
    qlen = len(qn)
    if qlen < 8 or not sn:
        return False, "miss", 0.0

    best_ratio = 0.0
    step = max(1, qlen // 6)
    win = int(qlen * 1.15)
    for start in range(0, max(1, len(sn) - qlen // 2), step):
        seg = sn[start : start + win]
        r = difflib.SequenceMatcher(None, qn, seg, autojunk=False).quick_ratio()
        if r < 0.88:
            continue
        exact_r = difflib.SequenceMatcher(None, qn, seg, autojunk=False).ratio()
        if exact_r > best_ratio:
            best_ratio = exact_r
        if exact_r >= 0.92:
            # Refine window around matching blocks and verify EXACT digit equality
            s_digits = Counter(re.findall(r"\d+(?:\.\d+)?", seg))
            if all(s_digits.get(d, 0) >= cnt for d, cnt in q_digits.items()):
                return True, "B_fuzzy", round(exact_r, 4)
    return False, "miss", round(best_ratio, 4)


# ---------------------------------------------------------------------------
# Cross-language units, multilingual refs, safe-AST derived_from (R3-03..05)
# ---------------------------------------------------------------------------

def canonicalize_unit(unit_raw: str | None) -> tuple[str, float]:
    u = (unit_raw or "").strip().translate(LIGATURE_MAP).lower()
    u = re.sub(r"\s+", " ", u)
    if u in UNIT_TABLE:
        return UNIT_TABLE[u]
    # Check trailing magnitude prefix for bare counts (e.g., "1.2\u4e07")
    if u in MAGNITUDE_FACTORS:
        return ("count", MAGNITUDE_FACTORS[u])
    if u == "m":
        return ("len_m", 1.0)
    return (f"raw:{u}", 1.0)


def _expand_subpanels(sub_raw: str | None) -> set[str]:
    if not sub_raw:
        return set()
    s = sub_raw.translate(LIGATURE_MAP).lower()
    out: set[str] = set()
    # Ranges like (a)-(c) or a-c
    for m in re.finditer(r"\(?([a-z])\)?\s*-\s*\(?([a-z])\)?", s):
        a, b = ord(m.group(1)), ord(m.group(2))
        if a <= b and (b - a) <= 12:
            for c in range(a, b + 1):
                out.add(chr(c))
    # Individual letters inside parens or lists
    cleaned = re.sub(r"\(?[a-z]\)?\s*-\s*\(?[a-z]\)?", " ", s)
    for m in re.finditer(r"(?<![a-z])([a-z])(?![a-z])", cleaned):
        out.add(m.group(1))
    return out


def normalize_ref_kind(raw_kind: str) -> str:
    k = raw_kind.strip().lower()
    if any(t in k for t in ("table", "\u8868")):
        if "extended" in k:
            return "ext_table"
        if "supp" in k or "\u9644" in k or "\u8865\u5145" in k:
            return "supp_table"
        return "table"
    if "scheme" in k:
        return "scheme"
    if "algorithm" in k:
        return "algorithm"
    if "chart" in k:
        return "chart"
    if "extended" in k:
        return "ext_figure"
    if "supp" in k or "\u9644" in k or "\u8865\u5145" in k:
        return "supp_figure"
    return "figure"


def parse_multilingual_refs(text: str) -> list[dict[str, Any]]:
    refs: list[dict[str, Any]] = []
    for m in REF_PATTERN.finditer(text or ""):
        raw_k = m.group("kind")
        num = m.group("num").upper()
        sub = _expand_subpanels(m.group("sub"))
        kind = normalize_ref_kind(raw_k)
        # If num starts with S (e.g. Fig. S2), harmonize with supp_figure
        if num.startswith("S") and kind == "figure":
            kind = "supp_figure"
        elif num.startswith("S") and kind == "table":
            kind = "supp_table"
        refs.append({"raw": m.group(0).strip(), "kind": kind, "num": num.lstrip("S") if "supp_" in kind else num, "subpanels": sub})
    return refs


SAFE_BIN_OPS = {
    ast.Add: lambda a, b: a + b,
    ast.Sub: lambda a, b: a - b,
    ast.Mult: lambda a, b: a * b,
    ast.Div: lambda a, b: a / b,
}
SAFE_UNARY_OPS = {
    ast.UAdd: lambda a: +a,
    ast.USub: lambda a: -a,
}
SAFE_FUNCS = {
    "abs": abs,
    "round": round,
    "min": min,
    "max": max,
}
UNIVERSAL_SCALE_CONSTS = {0.0, 1.0, 2.0, 10.0, 100.0, 1000.0}


def eval_derived_from_safe(
    derived_spec: dict[str, Any],
    claimed_value: float,
    claimed_decimals: int,
    grounded_source_values: list[tuple[float, str, float]],
) -> tuple[bool, str]:
    """Safe-AST evaluator + operand provenance check (RV1 / R3-05).

    Every non-constant operand MUST be named in derived_spec['operands'] AND match a
    verified source number in grounded_source_values [(value, dim, scale)] with compatible unit.
    """
    if not isinstance(derived_spec, dict):
        return False, "derived_from must be an object"
    expr = str(derived_spec.get("expr") or "").strip()
    if not expr or len(expr) > 120:
        return False, "missing or overlong derived_from.expr (>120 chars)"
    operands_raw = derived_spec.get("operands")
    if not isinstance(operands_raw, dict) or not operands_raw:
        return False, "derived_from.operands must bind at least one grounded source operand"

    env: dict[str, float] = {}
    for var_name, ospec in operands_raw.items():
        if not re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", str(var_name)):
            return False, f"invalid operand name '{var_name}'"
        if isinstance(ospec, dict):
            oval = float(ospec["value"])
            odim, oscale = canonicalize_unit(ospec.get("unit_raw"))
        else:
            oval = float(ospec)
            odim, oscale = ("dimensionless", 1.0)
        # Verify operand matches a grounded verbatim source number with compatible unit/scale!
        matched = False
        for sval, sdim, sscale in grounded_source_values:
            same_dim = (odim == sdim) or (odim == "dimensionless") or (sdim == "dimensionless")
            if not same_dim:
                continue
            a_norm = oval * (oscale if (odim == sdim and odim != "dimensionless") else 1.0)
            b_norm = sval * (sscale if (odim == sdim and sdim != "dimensionless") else 1.0)
            tol = 1e-6 + 1e-4 * max(abs(a_norm), abs(b_norm))
            if abs(a_norm - b_norm) <= tol:
                matched = True
                break
        if not matched:
            return False, f"ungrounded derived_from operand '{var_name}={oval}' (not found in verified source numbers)"
        env[str(var_name)] = oval

    try:
        tree = ast.parse(expr, mode="eval")
    except SyntaxError as exc:
        return False, f"derived_from syntax error: {exc.msg}"

    def _eval(node: ast.AST) -> float:
        if isinstance(node, ast.Expression):
            return _eval(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)) and not isinstance(node.value, bool):
            fv = float(node.value)
            if abs(fv) not in UNIVERSAL_SCALE_CONSTS:
                raise ValueError(f"bare_ungrounded_literal:{fv}")
            return fv
        if isinstance(node, ast.Name):
            if node.id not in env:
                raise ValueError(f"unbound_operand:{node.id}")
            return env[node.id]
        if isinstance(node, ast.UnaryOp) and type(node.op) in SAFE_UNARY_OPS:
            return float(SAFE_UNARY_OPS[type(node.op)](_eval(node.operand)))
        if isinstance(node, ast.BinOp) and type(node.op) in SAFE_BIN_OPS:
            lv = _eval(node.left)
            rv = _eval(node.right)
            if isinstance(node.op, ast.Div) and abs(rv) < 1e-15:
                raise ZeroDivisionError("division by zero in derived_from")
            return float(SAFE_BIN_OPS[type(node.op)](lv, rv))
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in SAFE_FUNCS:
            args = [_eval(a) for a in node.args]
            if node.keywords:
                raise ValueError("keyword args forbidden in derived_from")
            return float(SAFE_FUNCS[node.func.id](*args))
        raise ValueError(f"disallowed_ast_node:{type(node).__name__}")

    try:
        res = _eval(tree)
    except (ValueError, ZeroDivisionError, TypeError) as exc:
        return False, str(exc)

    tol = 0.5 * (10.0 ** (-max(0, claimed_decimals))) + 1e-6
    if abs(res - claimed_value) <= tol:
        return True, f"ok (eval={res:.6g}, claimed={claimed_value:.6g})"
    return False, f"derived mismatch (eval={res:.6g}, claimed={claimed_value:.6g}, tol={tol:.3g})"


def is_exempt_number_token(token: str, surrounding_context: str = "") -> bool:
    """Apply FP exemptions #2 (alphanumeric IDs excluding glued SI units) & #3 (structural/nav)."""
    t = token.strip()
    if SI_GLUED_SUFFIX_RE.match(t):
        return False
    if ALNUM_ID_EXEMPT_RE.match(t):
        return True
    if surrounding_context and STRUCT_NAV_RE.search(surrounding_context):
        # Confirm this exact digit token sits inside a structural match
        for m in STRUCT_NAV_RE.finditer(surrounding_context):
            if t in m.group(0):
                return True
    return False


def _extract_quote_numbers(quote: str) -> list[tuple[float, str, float, int]]:
    """Return [(value, dim, scale, polarity)] extracted from a verbatim source quote."""
    qn = normalize_quote_selective(quote)
    pat = re.compile(
        r"(?P<sign>[+-])?\s*(?P<num>\d+(?:,\d{3})*(?:\.\d+)?(?:[eE][+-]?\d+)?)"
        r"(?:\s*(?P<mag>\u4e07|\u4ebf|\u767e\u4e07|\u5341\u4ebf|\u5343))?"
        r"(?:\s*(?P<unit>%|pp|percentage\s+points?|\u4e2a\u767e\u5206\u70b9|\u767e\u5206\u70b9|"
        r"gflops|mflops|tflops|flops|mg/l|ug/l|\u03bcg/l|ng/l|g/l|mg/ml|ug/ml|\u03bcg/ml|"
        r"ms|ns|us|\u03bcs|sec|min|mm|cm|km|nm|um|\u03bcm|mg|kg|ug|\u03bcg|ng|gb|mb|kb|tb|"
        r"khz|mhz|ghz|hz|kev|mev|ev|kcal/mol|kj/mol|\u00b0c|fold|-fold|\u500d|\u00d7|x(?=\b)|s(?=\b)|g(?=\b)|m(?=\b)))?",
        re.I,
    )
    out: list[tuple[float, str, float, int]] = []
    for m in pat.finditer(qn):
        raw_num = m.group("num").replace(",", "")
        try:
            val = float(raw_num)
        except ValueError:
            continue
        mag = m.group("mag")
        if mag and mag in MAGNITUDE_FACTORS:
            val *= MAGNITUDE_FACTORS[mag]
        sgn = m.group("sign")
        pol = 0
        if sgn == "-":
            val = -abs(val)
            pol = -1
        elif sgn == "+":
            pol = 1
        else:
            # Check preceding 32-char window for negative/positive verbs
            left_win = qn[max(0, m.start() - 36) : m.start()]
            if NEG_VERB_RE.search(left_win):
                pol = -1
            elif POS_VERB_RE.search(left_win):
                pol = 1
        dim, sc = canonicalize_unit(m.group("unit") or "")
        out.append((val, dim, sc, pol))
    return out


def _decimals_of(raw_str: str) -> int:
    m = re.search(r"\.(\d+)", raw_str or "")
    return len(m.group(1)) if m else 0


# ---------------------------------------------------------------------------
# Sentinel-masked script-aware notes non-repetition (R3-11)
# ---------------------------------------------------------------------------

def _build_script_shingles(text: str, glossary: list[str]) -> set[str]:
    cleaned = NOTES_TAG_RE.sub(" \x00 ", text or "")
    cleaned = PACING_LINE_RE.sub(" \x00 ", cleaned)
    # Replace protected domain anchors with boundary sentinel \x00 (NO bridging!)
    cleaned = REF_PATTERN.sub(" \x00 ", cleaned)
    cleaned = re.sub(r"[+-]?\d+(?:,\d{3})*(?:\.\d+)?(?:\s*(?:%|pp|ms|s|gflops|mg/l|\u03bcg/l|ug/l|mm|cm|kg|g|m|hz|ev))?", " \x00 ", cleaned, flags=re.I)
    for term in sorted((t for t in glossary if len(t) >= 3), key=len, reverse=True):
        cleaned = re.sub(re.escape(term), " \x00 ", cleaned, flags=re.I)
    # Split on sentinel, bullets, newlines, and clause punctuation
    segments = re.split(r"[\x00\n\r\u2022\u25aa\u25cf|;:.!?,()\[\]{}\uff0c\u3002\uff1b\uff1a\uff01\uff1f\u3001\uff08\uff09]+", cleaned)
    shingles: set[str] = set()
    for seg in segments:
        s = seg.strip()
        if not s:
            continue
        # CJK 4-grams strictly inside contiguous CJK runs
        for run in CJK_SEQ_RE.findall(s):
            if len(run) >= 4:
                for i in range(len(run) - 3):
                    shingles.add("Z:" + run[i : i + 4])
        # EN word 3-grams strictly inside same clause segment
        words = [w.lower() for w in EN_WORD_RE.findall(s)]
        if len(words) >= 3:
            for i in range(len(words) - 2):
                shingles.add("E:" + " ".join(words[i : i + 3]))
    return shingles


def audit_slide_notes(
    slide_text: str,
    notes_text: str,
    *,
    slide_role: str = "method",
    glossary: list[str] | None = None,
) -> dict[str, Any]:
    """Compute sentinel-masked copied_shingle_ratio, novel_content_ratio, and weighted length."""
    gl = list(glossary or [])
    stripped_notes = NOTES_TAG_RE.sub("", notes_text or "").strip()
    n_cjk = len(CJK_RANGE_RE.findall(stripped_notes))
    n_en = len(EN_WORD_RE.findall(stripped_notes))
    weighted_len = round(n_cjk / 1.5 + n_en, 1)
    min_len = 15.0 if slide_role in ("cover", "section_divider", "qa") else 30.0

    # Cross-language script overlap check
    s_cjk = len(CJK_RANGE_RE.findall(slide_text or ""))
    s_en = len(EN_WORD_RE.findall(slide_text or ""))
    s_tot = max(1, s_cjk + s_en)
    n_tot = max(1, n_cjk + n_en)
    cjk_share_s, cjk_share_n = s_cjk / s_tot, n_cjk / n_tot
    en_share_s, en_share_n = s_en / s_tot, n_en / n_tot
    script_overlap = min(cjk_share_s, cjk_share_n) + min(en_share_s, en_share_n)
    if script_overlap < 0.10 and (s_cjk + s_en) >= 6 and (n_cjk + n_en) >= 6:
        return {
            "status": "cross_lang_skipped",
            "weighted_len": weighted_len,
            "min_len": min_len,
            "length_ok": weighted_len >= min_len,
            "copied_shingle_ratio": None,
            "novel_content_ratio": None,
            "ok": weighted_len >= min_len,
        }

    s_sh = _build_script_shingles(slide_text or "", gl)
    n_sh = _build_script_shingles(notes_text or "", gl)
    if len(s_sh) < 6:
        return {
            "status": "sparse_slide_skipped",
            "slide_shingles": len(s_sh),
            "notes_shingles": len(n_sh),
            "weighted_len": weighted_len,
            "min_len": min_len,
            "length_ok": weighted_len >= min_len,
            "copied_shingle_ratio": 0.0,
            "novel_content_ratio": 1.0 if n_sh else 0.0,
            "ok": weighted_len >= min_len,
        }

    inter = len(s_sh & n_sh)
    copied = round(inter / max(1, len(s_sh)), 4)
    novel = round(len(n_sh - s_sh) / max(1, len(n_sh)), 4) if n_sh else 0.0
    ok = (copied <= 0.35) and (novel >= 0.65) and (weighted_len >= min_len)
    return {
        "status": "checked",
        "slide_shingles": len(s_sh),
        "notes_shingles": len(n_sh),
        "weighted_len": weighted_len,
        "min_len": min_len,
        "length_ok": weighted_len >= min_len,
        "copied_shingle_ratio": copied,
        "novel_content_ratio": novel,
        "severe_repeat": copied > 0.85,
        "high_priority": copied > 0.55 or novel < 0.45,
        "ok": ok,
    }


def _levenshtein_max2(a: str, b: str) -> int:
    """Fast exact edit distance returning 3 if > 2."""
    if abs(len(a) - len(b)) > 2:
        return 3
    if a == b:
        return 0
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        row_min = i
        for j, cb in enumerate(b, 1):
            cost = 0 if ca == cb else 1
            v = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost)
            cur.append(v)
            if v < row_min:
                row_min = v
        if row_min > 2:
            return 3
        prev = cur
    return prev[-1]


# ---------------------------------------------------------------------------
# Strict 5-state top-down case_status precedence (R6-02)
# ---------------------------------------------------------------------------

def compute_case_status(
    *,
    is_checkpoint: bool,
    has_pptx: bool,
    parse_status: str,
    build_error: dict[str, Any] | None,
    t1_failed_codes: set[str],
    core_sources_blocked: bool,
) -> str:
    """Deterministic 5-state precedence: incomplete -> failed -> blocked -> partial -> complete."""
    # 1. incomplete: explicit checkpoint, or no .pptx produced without fatal parse/build failure
    if is_checkpoint:
        return "incomplete"
    if not has_pptx and parse_status != "failed" and not build_error and not core_sources_blocked:
        return "incomplete"
    # 2. failed: Tier-0 OPC failure (T1-03), unrecoverable execution error, or parse.status == failed
    if "T1-03" in t1_failed_codes:
        return "failed"
    if parse_status == "failed" and not has_pptx:
        return "failed"
    if build_error and not has_pptx:
        reason = str(build_error.get("reason", ""))
        if reason != "missing_starting_deck":
            return "failed"
    if not has_pptx and not core_sources_blocked:
        return "failed"
    # 3. blocked: core/majority sources missing, encrypted, or scanned without OCR
    if core_sources_blocked:
        return "blocked"
    # 4. partial: .pptx passes T1-03 OPC, but one or more of T1-01/T1-04..T1-10 failed
    if t1_failed_codes - {"T1-02"}:
        return "partial"
    # 5. complete: all required fields + all 10 Tier-1 blockers passed (Tier-2 NEVER downgrades!)
    return "complete"


# ---------------------------------------------------------------------------
# Full Stage 5 verification runner
# ---------------------------------------------------------------------------

def run_full_verification(
    *,
    work_dir: pathlib.Path,
    stage_dir: pathlib.Path | None,
    contract: dict[str, Any],
    probe: dict[str, Any],
    pages_doc: dict[str, Any],
    doc_structure: dict[str, Any],
    metadata_audit: dict[str, Any],
    glossary: list[str],
    early_issues: dict[str, list[dict[str, Any]]],
    parse_summary: dict[str, Any],
    is_checkpoint: bool = False,
    skip_slow_checks: bool = False,
) -> dict[str, Any]:
    """Run all Tier-0 (10 checks) + Tier-1 (10 blockers) + Tier-2 (9 advisories)."""
    from . import read_json

    issues: dict[str, list[dict[str, Any]]] = {
        "missing_material": list(early_issues.get("missing_material") or []),
        "indeterminable": list(early_issues.get("indeterminable") or []),
        "execution_failed": list(early_issues.get("execution_failed") or []),
    }
    tier1: list[dict[str, Any]] = []
    tier2: list[dict[str, Any]] = []
    uncertainty: list[str] = []
    partial_limits: list[str] = []

    def _add_t1(code: str, msg: str, slide: int | None = None) -> None:
        tier1.append({"code": code, "slide": slide, "detail": msg})

    def _add_t2(code: str, msg: str, slide: int | None = None, *, high_priority: bool = False) -> None:
        tier2.append({"code": code, "slide": slide, "detail": msg, "high_priority": high_priority})

    filenames = contract.get("filenames") or {}
    deck_name = str(filenames.get("deck") or "presentation.pptx")
    pdf_name = str(filenames.get("pdf") or pathlib.Path(deck_name).with_suffix(".pdf").name)
    mode = str(contract.get("mode") or "create")

    build_summary = read_json(stage_dir / "build_summary.json", {}) if stage_dir else {}
    build_error = read_json(stage_dir / "build_error.json", None) if stage_dir else None
    hydrated_plan = read_json(stage_dir / "hydrated_plan.json", {}) if stage_dir else {}
    diff_report = read_json(stage_dir / "diff_report.json", None) if stage_dir else None
    render_rec = read_json(stage_dir / "render_record.json", {}) if stage_dir else {}
    baseline_opc = read_json(stage_dir / "baseline_opc.json", None) if stage_dir else None
    repro_manifest = read_json(stage_dir / "repro_manifest.json", None) if stage_dir else None
    if build_summary.get("mode"):
        mode = str(build_summary["mode"])

    pptx_path = (stage_dir / deck_name) if (stage_dir and (stage_dir / deck_name).is_file()) else None
    pdf_path = (stage_dir / pdf_name) if (stage_dir and (stage_dir / pdf_name).is_file()) else None
    has_pptx = pptx_path is not None

    if build_error and isinstance(build_error.get("issue"), dict):
        cat = build_error["issue"].get("category", "execution_failed")
        issues.setdefault(cat, []).append(build_error["issue"])
        partial_limits.append(f"build_error: {build_error.get('reason')} - {build_error.get('detail')}")

    # Core source blocked heuristic (encrypted PDFs or majority of PDF pages unreadable without OCR)
    encrypted_files = list(parse_summary.get("encrypted_files") or [])
    pdfs_list = list(pages_doc.get("pdfs") or [])
    total_pdf_pages = sum(len(p.get("pages") or []) for p in pdfs_list)
    unreadable_pages = 0
    low_conf_ocr_digits = 0
    for p in pdfs_list:
        for pg in p.get("pages") or []:
            txt_len = len(re.sub(r"\s+", "", pg.get("text") or ""))
            if txt_len < 40 and not pg.get("ocr_text"):
                unreadable_pages += 1
            low_conf_ocr_digits += len(pg.get("low_conf_digits") or [])
    missing_start = bool(build_error and build_error.get("reason") == "missing_starting_deck")
    core_sources_blocked = bool(
        missing_start
        or (encrypted_files and total_pdf_pages == 0)
        or (total_pdf_pages > 0 and unreadable_pages > total_pdf_pages * 0.5 and not (probe.get("aux_files")))
    )
    if encrypted_files:
        partial_limits.append(f"encrypted_pdf: {', '.join(encrypted_files)}")
    if total_pdf_pages > 0 and unreadable_pages > 0:
        if core_sources_blocked:
            partial_limits.append(f"unreadable_scanned_pages: {unreadable_pages}/{total_pdf_pages} pages unreadable without OCR")
        else:
            uncertainty.append(f"Partial scan coverage: {unreadable_pages}/{total_pdf_pages} non-core page(s) have <40 chars without OCR.")
            issues["indeterminable"].append(
                make_issue("VER-SCAN", "indeterminable", "low_ocr_confidence", "source_pdf", f"{unreadable_pages}/{total_pdf_pages} pages sparse/unreadable")
            )
    if low_conf_ocr_digits > 0:
        _add_t2("T2-09", f"{low_conf_ocr_digits} OCR digit token(s) below confidence 80")
        uncertainty.append(f"OCR output contains {low_conf_ocr_digits} digit token(s) with conf < 80; manual verification recommended.")

    # T1-03: Tier-0 OPC/OOXML validation (10 checks, pure stdlib, NEVER skipped!)
    opc_diff: dict[str, Any] = {"ok": False, "new_count": 0, "preexisting_count": 0, "newly_introduced": [], "preexisting": []}
    if has_pptx and pptx_path is not None:
        out_opc = validate_opc_package(pptx_path, allow_template_main=False)
        opc_diff = diff_opc_violations(baseline_opc, out_opc)
        if not opc_diff["ok"]:
            _add_t1("T1-03", f"{opc_diff['new_count']} newly introduced OPC/OOXML violation(s): {opc_diff['newly_introduced'][0]['detail']}")
            issues["execution_failed"].append(
                make_issue("VER-OPC", "execution_failed", "opc_validation_failed", deck_name, f"{opc_diff['new_count']} new OPC violations")
            )
            partial_limits.append(f"opc_validation_failed: {opc_diff['new_count']} newly introduced violation(s)")
        if opc_diff["preexisting_count"] > 0:
            _add_t2("T2-09", f"{opc_diff['preexisting_count']} pre-existing input template OPC quirk(s) preserved")
    elif not is_checkpoint:
        _add_t1("T1-01", f"Missing required editable deck '{deck_name}'")
        partial_limits.append(f"missing_deck: {deck_name} was not generated")

    # Extract PPTX structure via pure stdlib
    pptx_info = extract_pptx_content_stdlib(pptx_path) if (has_pptx and pptx_path is not None) else {"ok": False, "slides": [], "media_by_sha": {}, "media_by_part": {}, "chart_mismatches": []}
    extracted_slides = pptx_info["slides"]
    media_by_sha = pptx_info["media_by_sha"]
    media_by_part = pptx_info["media_by_part"]
    slide_count = len(extracted_slides)

    # T1-01: Required notes mandate (only fails if contract mandates notes AND 100% empty!)
    if has_pptx and slide_count > 0 and contract.get("notes_mandated"):
        non_empty_notes = sum(1 for s in extracted_slides if s["notes_text"].strip())
        if non_empty_notes == 0:
            _add_t1("T1-01", "Contract mandates speaker notes, but 100% of slides have empty notes")
            partial_limits.append("mandated_notes_empty: 0 slides contain speaker notes")

    # T1-04: Render gate (%PDF-, page count, PNG count, blank frames, CJK retention >= 0.60!)
    if has_pptx:
        r_status = render_rec.get("render_status", "unavailable")
        pdf_magic_ok = bool(pdf_path and pdf_path.is_file() and pdf_path.read_bytes()[:5] == b"%PDF-")
        pdf_pages = int(render_rec.get("pdf_page_count") or 0)
        png_count = int(render_rec.get("png_count") or 0)
        blanks = list(render_rec.get("blank_frame_slides") or [])
        cjk_exp = int(render_rec.get("cjk_expected_chars") or 0)
        cjk_ret = render_rec.get("cjk_retention_ratio")
        tofu_hits = int(render_rec.get("tofu_hits") or 0)

        if r_status != "ok" or not pdf_magic_ok:
            _add_t1("T1-04", f"PDF/PNG render not completed (status={r_status}, pdf_magic_ok={pdf_magic_ok})")
            subc = "missing_binary" if r_status == "unavailable" else "render_blank_frame"
            issues["execution_failed"].append(
                make_issue("VER-REND", "execution_failed", subc, pdf_name, f"Render status={r_status}")
            )
            partial_limits.append(f"render_incomplete: status={r_status} ({render_rec.get('renderer_error') or 'renderer unavailable or skipped'})")
        else:
            if pdf_pages != slide_count:
                _add_t1("T1-04", f"PDF page count {pdf_pages} != PPTX slide count {slide_count}")
                partial_limits.append(f"pdf_page_mismatch: {pdf_pages} vs {slide_count}")
            if png_count != slide_count:
                _add_t1("T1-04", f"Preview PNG count {png_count} != PPTX slide count {slide_count}")
                partial_limits.append(f"png_count_mismatch: {png_count} vs {slide_count}")
            if blanks:
                _add_t1("T1-04", f"Blank rendered frame(s) detected on slide(s): {blanks}")
                issues["execution_failed"].append(
                    make_issue("VER-BLANK", "execution_failed", "render_blank_frame", f"slides {blanks}", "Rendered frame matches empty layout or has zero variance")
                )
                partial_limits.append(f"blank_rendered_slides: {blanks}")
            if cjk_exp > 0 and cjk_ret is not None:
                if float(cjk_ret) < 0.60:
                    _add_t1("T1-04", f"Exported PDF CJK retention {cjk_ret:.4f} < 0.60 ({cjk_exp} expected chars)")
                    issues["execution_failed"].append(
                        make_issue("VER-CJK", "execution_failed", "render_blank_frame", pdf_name, f"Severe CJK glyph loss: retention={cjk_ret:.4f}")
                    )
                    partial_limits.append(f"cjk_glyph_loss: retention={cjk_ret:.4f} (<0.60)")
                elif float(cjk_ret) < 0.85:
                    _add_t2("T2-03", f"PDF CJK retention {cjk_ret:.4f} < 0.85", high_priority=True)
                    uncertainty.append(f"PDF CJK glyph retention dropped to {cjk_ret:.4f}; verify CJK font installation.")
                elif float(cjk_ret) < 0.98:
                    _add_t2("T2-03", f"PDF CJK retention {cjk_ret:.4f} < 0.98")
            if tofu_hits > 0:
                _add_t2("T2-03", f"{tofu_hits} tofu/PUA replacement character(s) found in exported PDF text", high_priority=True)
        sym_bullets = list(render_rec.get("bullet_symbol_font_risks") or [])
        if sym_bullets:
            _add_t2("T2-03", f"{len(sym_bullets)} Wingdings/Symbol bullet font risk(s) detected")
        if render_rec.get("renderer_missing_fonts"):
            _add_t2("T2-03", f"Renderer reported missing fonts: {render_rec['renderer_missing_fonts'][:6]}")

    # Build source text lookup by (source_file, pdf_page) and aux files
    page_text_map: dict[tuple[str, int], str] = {}
    page_ocr_map: dict[tuple[str, int], bool] = {}
    all_source_text_by_file: dict[str, str] = {}
    for p in pdfs_list:
        fn = str(p.get("file") or "paper.pdf")
        chunks = []
        for pg in p.get("pages") or []:
            pno = int(pg.get("pdf_page", 1))
            t = str(pg.get("text") or "")
            if pg.get("ocr_text"):
                t = t + "\n" + str(pg["ocr_text"])
            page_text_map[(fn, pno)] = t
            page_ocr_map[(fn, pno)] = bool(pg.get("ocr_used") or float(pg.get("garbage_cmap_ratio") or 0.0) > 0.01)
            chunks.append(t)
        all_source_text_by_file[fn] = "\n".join(chunks)
    for aux in probe.get("aux_files") or []:
        afn = str(aux.get("file") or "")
        if afn:
            all_source_text_by_file[afn] = str(aux.get("text_full") or aux.get("text_preview") or "")

    # Build known Figure/Table catalog with subpanel sets from document_structure + tables_full
    known_refs: dict[tuple[str, str], set[str]] = {}
    caption_by_ref: dict[tuple[str, str], str] = {}
    for f in doc_structure.get("figures") or []:
        lbl = str(f.get("label") or "")
        cap = str(f.get("caption") or "")
        parsed = parse_multilingual_refs(lbl + " " + cap[:60])
        subs = set(s.lower() for s in (f.get("subpanels") or [])) | _expand_subpanels(cap)
        if parsed:
            k = (parsed[0]["kind"], parsed[0]["num"])
            known_refs[k] = known_refs.get(k, set()) | subs
            caption_by_ref[k] = cap
    tables_full = list(pages_doc.get("tables_full") or [])
    tables_by_label: dict[str, dict[str, Any]] = {}
    for t in tables_full:
        lbl = str(t.get("label") or t.get("id") or "")
        cap = str(t.get("caption") or "")
        tables_by_label[lbl.strip().lower()] = t
        if t.get("id"):
            tables_by_label[str(t["id"]).strip().lower()] = t
        parsed = parse_multilingual_refs(lbl + " " + cap[:60])
        if parsed:
            k = (parsed[0]["kind"], parsed[0]["num"])
            known_refs[k] = known_refs.get(k, set())
            caption_by_ref[k] = cap

    # Primary method anchor names (for external baseline / Related Work attribution check)
    anchor_stop = {"with", "from", "that", "this", "paper", "using", "based", "toward", "towards", "into", "over", "under", "need", "your", "study", "analysis", "model", "models", "method", "methods", "neural", "network", "networks", "learning", "deep"}
    primary_anchors: set[str] = {
        w.lower() for w in EN_WORD_RE.findall(str(doc_structure.get("title") or "")) if len(w) >= 4 and w.lower() not in anchor_stop
    }
    for gt in (glossary or [])[:25]:
        gl = str(gt).strip().lower()
        if len(gl) >= 3 and gl not in anchor_stop:
            primary_anchors.add(gl)

    plan_slides_by_idx = {int(s.get("slide_index", i)): s for i, s in enumerate(hydrated_plan.get("slides") or [], 1)}
    untouched_ids = set((diff_report or {}).get("untouched_slide_ids") or [])
    ev_updates_by_idx: dict[int, list[dict[str, Any]]] = {}
    ev_updates_by_sid: dict[int, list[dict[str, Any]]] = {}
    if mode == "edit":
        # Support monolithic edit_patch.json AND merged edit_patch_part*.json, plus auto-hydration of block/figure/table handles!
        raw_eus: list[dict[str, Any]] = []
        ep_parts = sorted(work_dir.glob("edit_patch_part*.json"), key=lambda p: [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", p.name)])
        if ep_parts:
            for pf in ep_parts:
                pdata = read_json(pf, {}) or {}
                if isinstance(pdata, dict) and isinstance(pdata.get("evidence_updates"), list):
                    raw_eus.extend(pdata["evidence_updates"])
        elif (work_dir / "edit_patch.json").is_file():
            raw_eus.extend((read_json(work_dir / "edit_patch.json", {}) or {}).get("evidence_updates") or [])

        blocks_by_id: dict[str, dict[str, Any]] = {}
        page_printed: dict[tuple[str, int], str | None] = {}
        for pdf in pdfs_list:
            fname = pdf.get("file", "paper.pdf")
            for pg in pdf.get("pages", []):
                pno = int(pg.get("pdf_page", 1))
                page_printed[(fname, pno)] = pg.get("printed_page")
                for blk in pg.get("blocks", []):
                    bid = blk.get("block_id")
                    if bid and bid not in blocks_by_id:
                        blocks_by_id[bid] = {**blk, "source_file": fname}
        figs_by_id = {f["id"]: f for f in (doc_structure.get("figures") or []) if f.get("id")}
        tbls_by_id = {t["id"]: t for t in tables_full if t.get("id")}
        sections_ds = doc_structure.get("sections") or []

        def _nearest_sec(pno: int, y0_norm: float | None = None) -> str:
            last = ""
            for sec in sections_ds:
                sp = int(sec.get("pdf_page", 1))
                sy = float(sec.get("y0_norm", 0.0))
                if sp < pno or (sp == pno and (y0_norm is None or sy <= y0_norm + 0.01)):
                    last = str(sec.get("title", ""))
            return last

        for eu_raw in raw_eus:
            if not isinstance(eu_raw, dict):
                continue
            eu = dict(eu_raw)
            bid = eu.get("block_id")
            if bid and bid in blocks_by_id:
                blk = blocks_by_id[bid]
                pno = int(blk.get("pdf_page", 1))
                eu.setdefault("source_file", blk["source_file"])
                eu.setdefault("pdf_page_span", [pno, pno])
                eu.setdefault("printed_page", page_printed.get((blk["source_file"], pno)))
                eu.setdefault("bbox_norm", blk.get("bbox_norm"))
                bn_b = blk.get("bbox_norm")
                y0_b = float(bn_b[1]) if isinstance(bn_b, list) and len(bn_b) >= 2 else None
                eu.setdefault("section", str(blk.get("section") or "") or _nearest_sec(pno, y0_b))
                if not eu.get("quote"):
                    hint = (eu.get("quote_hint") or "").strip()
                    btxt = str(blk.get("text") or "")
                    if hint and hint.lower() in btxt.lower():
                        pos = btxt.lower().index(hint.lower())
                        eu["quote"] = btxt[max(0, pos - 20) : min(len(btxt), pos + len(hint) + 120)].strip()
                    else:
                        eu["quote"] = btxt[:260].strip()
            fid = eu.get("figure_id")
            if fid and fid in figs_by_id:
                fm = figs_by_id[fid]
                pno = int(fm.get("pdf_page", 1))
                eu.setdefault("source_file", fm.get("source_file", "paper.pdf"))
                eu.setdefault("pdf_page_span", [pno, pno])
                eu.setdefault("ref_label", fm.get("label", fid))
                bn_f = fm.get("bbox_norm")
                y0_f = float(bn_f[1]) if isinstance(bn_f, list) and len(bn_f) >= 2 else None
                eu.setdefault("section", _nearest_sec(pno, y0_f))
                if fm.get("crop_sha256"):
                    eu.setdefault("crop_sha256", fm["crop_sha256"])
                if not eu.get("quote"):
                    eu["quote"] = str(fm.get("caption") or "")[:280]
            tid = eu.get("table_id")
            if tid and tid in tbls_by_id:
                tm = tbls_by_id[tid]
                pno = int(tm.get("pdf_page", 1))
                eu.setdefault("source_file", tm.get("source_file", "paper.pdf"))
                eu.setdefault("pdf_page_span", [pno, max(tm.get("pdf_pages") or [pno])])
                eu.setdefault("ref_label", tm.get("label", tid))
                eu.setdefault("section", _nearest_sec(pno))
                if not eu.get("quote"):
                    eu["quote"] = str(tm.get("caption") or "")[:280]
            if eu.get("slide_id") is not None:
                ev_updates_by_sid.setdefault(int(eu["slide_id"]), []).append(eu)
            elif eu.get("slide_index") is not None:
                ev_updates_by_idx.setdefault(int(eu["slide_index"]), []).append(eu)

    evidence_map_slides: list[dict[str, Any]] = []
    gold_slides: list[dict[str, Any]] = []
    notes_audit_slides: list[dict[str, Any]] = []
    tier_a_hits = 0
    tier_b_hits = 0
    total_ev_items = 0

    for sl in extracted_slides:
        sidx = sl["slide_index"]
        sid = sl["slide_id"]
        pspec = plan_slides_by_idx.get(sidx) or {}
        role = str(pspec.get("slide_role") or ("cover" if sidx == 1 else "method"))
        is_untouched = (mode == "edit") and (sid in untouched_ids)
        ev_items = list(pspec.get("evidence_items") or ev_updates_by_sid.get(sid) or ev_updates_by_idx.get(sidx) or [])

        slide_quote_ok = True
        slide_nums_ok = True
        slide_refs_ok = True
        slide_type_attr_ok = True
        valid_anchors = 0
        grounded_vals_for_slide: list[tuple[float, str, float]] = []
        enriched_evs: list[dict[str, Any]] = []

        # Collect grounded source numbers first so derived_from can reference sibling items on same slide
        for ev in ev_items:
            q_txt = str(ev.get("quote") or "")
            if q_txt:
                for qv, qdim, qsc, _qpol in _extract_quote_numbers(q_txt):
                    grounded_vals_for_slide.append((qv, qdim, qsc))

        for ei, ev in enumerate(ev_items, 1):
            total_ev_items += 1
            ev_copy = dict(ev)
            ev_copy.setdefault("item_id", f"S{sidx}-E{ei}")
            etype = str(ev.get("evidence_type") or "")
            attr = str(ev.get("attribution") or "")
            if etype not in VALID_EVIDENCE_TYPES:
                _add_t1("T1-07", f"Slide {sidx} {ev_copy['item_id']}: invalid evidence_type '{etype}'", sidx)
                slide_type_attr_ok = False
            if attr not in VALID_ATTRIBUTIONS:
                _add_t1("T1-07", f"Slide {sidx} {ev_copy['item_id']}: invalid attribution '{attr}'", sidx)
                slide_type_attr_ok = False

            # Quote verification (Tier A / Tier B)
            q_txt = str(ev.get("quote") or "")
            sfile = str(ev.get("source_file") or (pdfs_list[0]["file"] if pdfs_list else ""))
            span = ev.get("pdf_page_span")
            tcoord = ev.get("table_coord")
            non_pdf_loc = any(ev.get(k) is not None for k in ("sheet", "cell_range", "line_span", "paragraph_idx"))

            src_window = ""
            allow_b = bool(parse_summary.get("ocr_used"))
            if isinstance(span, list) and len(span) == 2:
                p0, p1 = int(span[0]), int(span[1])
                src_window = "\n".join(page_text_map.get((sfile, p), "") for p in range(p0, p1 + 1))
                allow_b = allow_b or any(page_ocr_map.get((sfile, p), False) for p in range(p0, p1 + 1))
            if not src_window and sfile in all_source_text_by_file:
                src_window = all_source_text_by_file[sfile]
            if not src_window and all_source_text_by_file:
                src_window = "\n".join(all_source_text_by_file.values())

            len_ok = quote_meets_min_length(q_txt, has_table_coord=bool(tcoord), evidence_type=etype)
            q_hit, q_tier, q_score = match_verbatim_quote(
                q_txt,
                src_window,
                allow_tier_b=allow_b,
                skip_fuzzy=skip_slow_checks,
            )
            ev_copy["match_tier"] = q_tier
            ev_copy["match_score"] = q_score
            if q_hit and len_ok:
                valid_anchors += 1
                if q_tier == "A_exact":
                    tier_a_hits += 1
                elif q_tier == "B_fuzzy":
                    tier_b_hits += 1
                    _add_t2("T2-09", f"Slide {sidx} {ev_copy['item_id']}: Tier-B fuzzy OCR quote match ({q_score})", sidx)
            elif q_txt or non_pdf_loc:
                if not len_ok:
                    _add_t1("T1-08", f"Slide {sidx} {ev_copy['item_id']}: quote below min length (need >=5 EN words or >=10 CJK chars)", sidx)
                elif not q_hit:
                    _add_t1("T1-08", f"Slide {sidx} {ev_copy['item_id']}: quote failed verbatim match on {sfile} {span}", sidx)
                slide_quote_ok = False

            # Schematic-as-data guard (T1-07)
            ref_lbl = str(ev.get("ref_label") or "")
            cap_text = q_txt
            rp_list = parse_multilingual_refs(ref_lbl)
            if rp_list:
                rk = (rp_list[0]["kind"], rp_list[0]["num"])
                cap_text = caption_by_ref.get(rk, q_txt) or q_txt
            if etype == "experimental_data" and SCHEMATIC_CAP_RE.search(cap_text) and not QUANT_TOKEN_RE.search(cap_text):
                _add_t1("T1-07", f"Slide {sidx} {ev_copy['item_id']}: schematic/architecture figure labeled 'experimental_data'", sidx)
                slide_type_attr_ok = False

            # External baseline / Related Work attribution guard (T1-07)
            sec_name = str(ev.get("section") or "")
            q_low = q_txt.lower()
            has_primary = any(pa in q_low for pa in primary_anchors) or bool(re.search(r"\b(?:our|ours|we\s+propose|we\s+present|we\s+introduce|this\s+paper|this\s+work)\b", q_txt, re.I))
            if attr == "this_paper" and etype not in ("schematic_diagram", "equation"):
                if RELATED_SEC_RE.search(sec_name) and not has_primary:
                    _add_t1("T1-07", f"Slide {sidx} {ev_copy['item_id']}: Related Work claim without paper anchor labeled 'this_paper'", sidx)
                    slide_type_attr_ok = False
                elif EXT_CITE_RE.search(q_txt) and not has_primary:
                    _add_t1("T1-07", f"Slide {sidx} {ev_copy['item_id']}: external citation/baseline labeled 'this_paper'", sidx)
                    slide_type_attr_ok = False

            # T1-09: crop_sha256 / embedded_sha256 MUST exist in ppt/media/* inside output .pptx
            csha = ev.get("crop_sha256")
            esha = ev.get("embedded_sha256")
            if csha:
                if csha in media_by_sha:
                    ev_copy["media_part"] = media_by_sha[csha]
                elif esha and esha in media_by_sha:
                    ev_copy["media_part"] = media_by_sha[esha]
                else:
                    _add_t1("T1-09", f"Slide {sidx} {ev_copy['item_id']}: crop_sha256 {str(csha)[:12]} not found inside ppt/media/*", sidx)

            # FN Guard #1: Table (row, composite_col) verification against tables_full
            # Supports BOTH list rows ([c0, c1, ...]) and pdf_ingest dict rows ({"row_label": ..., "values": {hdr: val}}),
            # plus 'column' / 'col' / 'col_header' aliases and row-wide matching when column is omitted.
            if isinstance(tcoord, dict) and tcoord.get("table"):
                tkey = str(tcoord["table"]).strip().lower()
                trec = tables_by_label.get(tkey)
                if trec:
                    headers = [str(h).strip() for h in (trec.get("composite_headers") or trec.get("headers") or [])]
                    rows = list(trec.get("rows") or [])
                    target_row = str(tcoord.get("row") or "").strip().lower()
                    raw_col = tcoord.get("column")
                    if raw_col is None or str(raw_col).strip() == "":
                        raw_col = tcoord.get("col")
                    if raw_col is None or str(raw_col).strip() == "":
                        raw_col = tcoord.get("col_header")
                    target_col = str(raw_col).strip().lower() if raw_col is not None else ""
                    claimed_cell = str(tcoord.get("value") or "").strip()

                    def _row_label(r_obj: Any) -> str:
                        if isinstance(r_obj, dict):
                            return str(r_obj.get("row_label") or "").strip()
                        if isinstance(r_obj, (list, tuple)) and r_obj:
                            return str(r_obj[0]).strip()
                        return ""

                    def _row_cells_map(r_obj: Any) -> tuple[list[str], dict[str, str]]:
                        if isinstance(r_obj, dict):
                            vmap = r_obj.get("values")
                            if isinstance(vmap, dict):
                                cmap = {str(k).strip().lower(): str(v).strip() for k, v in vmap.items()}
                                clist = [str(vmap.get(h, "")).strip() for h in headers] if headers else [str(v).strip() for v in vmap.values()]
                                return clist, cmap
                            if isinstance(vmap, (list, tuple)):
                                clist = [str(v).strip() for v in vmap]
                                cmap = {headers[i].lower(): clist[i] for i in range(min(len(headers), len(clist)))}
                                return clist, cmap
                            return [], {}
                        if isinstance(r_obj, (list, tuple)):
                            clist = [str(v).strip() for v in r_obj]
                            cmap = {headers[i].lower(): clist[i] for i in range(min(len(headers), len(clist)))}
                            return clist, cmap
                        return [], {}

                    def _cell_matches(claimed: str, actual: str) -> bool:
                        if not claimed:
                            return True
                        if normalize_quote_selective(claimed).lower() in normalize_quote_selective(actual).lower():
                            return True
                        cn = re.findall(r"[+-]?\d+(?:\.\d+)?", claimed.replace(",", ""))
                        an = re.findall(r"[+-]?\d+(?:\.\d+)?", actual.replace(",", ""))
                        return bool(cn and an and abs(float(cn[0]) - float(an[0])) < 1e-6)

                    col_i: int | None = None
                    if target_col:
                        if target_col.isdigit() and 0 <= int(target_col) < len(headers):
                            col_i = int(target_col)
                        else:
                            col_i = next((ci for ci, h in enumerate(headers) if h.lower() == target_col), None)
                            if col_i is None:
                                col_i = next((ci for ci, h in enumerate(headers) if target_col in h.lower() or h.lower() in target_col), None)

                    if target_col and col_i is None:
                        _add_t1("T1-05", f"Slide {sidx}: table_coord column '{raw_col}' not found in {tcoord['table']}", sidx)
                        slide_nums_ok = False
                    else:
                        row_match = next((r for r in rows if target_row and target_row in _row_label(r).lower()), None)
                        if row_match is None:
                            _add_t1("T1-05", f"Slide {sidx}: table_coord row '{tcoord.get('row')}' not found in {tcoord['table']}", sidx)
                            slide_nums_ok = False
                        else:
                            clist, cmap = _row_cells_map(row_match)
                            if col_i is not None:
                                actual_cell = ""
                                if col_i < len(headers) and headers[col_i].lower() in cmap:
                                    actual_cell = cmap[headers[col_i].lower()]
                                elif col_i < len(clist):
                                    actual_cell = clist[col_i]
                                if not _cell_matches(claimed_cell, actual_cell):
                                    _add_t1("T1-05", f"Slide {sidx}: table_coord ({tcoord.get('row')}, {raw_col}) claimed '{claimed_cell}' != actual '{actual_cell}'", sidx)
                                    slide_nums_ok = False
                                else:
                                    valid_anchors += 1
                            else:
                                # Column omitted: verify claimed_cell exists in at least one cell of row_match
                                if any(_cell_matches(claimed_cell, ac) for ac in (clist + list(cmap.values()))):
                                    valid_anchors += 1
                                else:
                                    _add_t1("T1-05", f"Slide {sidx}: table_coord row '{tcoord.get('row')}' claimed '{claimed_cell}' not found in row", sidx)
                                    slide_nums_ok = False

            # 5-tuple numeric checks (FN #2 sign, FN #3 unit/scale, FP #1 format, FP #5 AST derived_from)
            q_nums = _extract_quote_numbers(q_txt)
            for nspec in ev.get("numbers") or []:
                if not isinstance(nspec, dict):
                    continue
                raw_n = str(nspec.get("raw") or "")
                if is_exempt_number_token(raw_n, sl["all_text"]):
                    continue
                try:
                    c_val = float(nspec["value"])
                except (KeyError, TypeError, ValueError):
                    continue
                c_sign = str(nspec.get("sign") or ("-" if c_val < 0 else "+"))
                if c_sign == "-" and c_val > 0:
                    c_val = -c_val
                c_dim, c_scale = canonicalize_unit(nspec.get("unit_raw") or nspec.get("unit_canon") or "")
                c_dec = _decimals_of(raw_n)

                if nspec.get("derived_from"):
                    ok_d, d_msg = eval_derived_from_safe(nspec["derived_from"], c_val, c_dec, grounded_vals_for_slide)
                    if not ok_d:
                        _add_t1("T1-05", f"Slide {sidx}: derived_from failed for '{raw_n}': {d_msg}", sidx)
                        slide_nums_ok = False
                    continue

                # Match against quote numbers respecting dimension/scale AND sign polarity!
                found_num = False
                sign_flip = False
                unit_mismatch = False
                for qv, qdim, qsc, qpol in q_nums:
                    same_mag_raw = abs(abs(c_val) - abs(qv)) <= (0.5 * (10.0 ** (-max(0, c_dec))) + 1e-6)
                    if c_dim != "dimensionless" and qdim != "dimensionless" and c_dim != qdim:
                        if same_mag_raw:
                            unit_mismatch = True
                        continue
                    c_base = abs(c_val) * (c_scale if (c_dim == qdim and c_dim != "dimensionless") else 1.0)
                    q_base = abs(qv) * (qsc if (c_dim == qdim and qdim != "dimensionless") else 1.0)
                    base_tol = 1e-6 + 1e-3 * max(c_base, q_base)
                    if abs(c_base - q_base) <= base_tol:
                        # Check sign / verb polarity (FN #2)
                        c_pol = -1 if (c_sign == "-" or c_val < 0) else (1 if (nspec.get("sign") == "+") else 0)
                        if qpol != 0 and c_pol != 0 and c_pol != qpol:
                            sign_flip = True
                            continue
                        found_num = True
                        break
                    elif same_mag_raw and c_dim == qdim and abs(c_scale - qsc) > 1e-12:
                        unit_mismatch = True
                if not found_num:
                    if sign_flip:
                        _add_t1("T1-05", f"Slide {sidx}: sign/polarity flip on '{raw_n}' vs source quote", sidx)
                    elif unit_mismatch:
                        _add_t1("T1-05", f"Slide {sidx}: unit/scale mismatch on '{raw_n}' ({nspec.get('unit_raw')}) vs source quote", sidx)
                    else:
                        _add_t1("T1-05", f"Slide {sidx}: number '{raw_n}' not grounded in cited quote", sidx)
                    slide_nums_ok = False

            # FN Guard #5 (soft T2-07): source reports +/-, CI, n=, or p= missing from slide text (exempt cover/divider/qa)
            if role not in EXEMPT_EVIDENCE_ROLES and re.search(r"(\u00b1|\+/-|\bCI\b|\bn\s*=\s*\d+|\bp\s*[<=>])", q_txt) and etype in ("experimental_data", "table_summary"):
                if not re.search(r"(\u00b1|\+/-|\bCI\b|\bn\s*=\s*\d+|\bp\s*[<=>])", sl["all_text"]):
                    _add_t2("T2-07", f"Slide {sidx}: source reports uncertainty/sample qualifier omitted on slide", sidx)

            # FN Guard #6 (T1-07): p >= 0.05 called statistically significant, or negation flip!
            pvals_src = []
            for pm in PVAL_RE.finditer(q_txt):
                op, pv = pm.group(1), float(pm.group(2))
                if op in ("=", ">", ">=", "\u2265") and pv >= 0.05:
                    pvals_src.append(pv)
            slide_has_sig = bool(SIG_CLAIM_RE.search(sl["all_text"])) and not bool(NEGATION_CLAIM_RE.search(sl["all_text"]))
            if pvals_src and slide_has_sig:
                _add_t1("T1-07", f"Slide {sidx}: claims statistical significance when source reports p={pvals_src[0]} >= 0.05", sidx)
                slide_type_attr_ok = False
            if NEGATION_CLAIM_RE.search(q_txt) and slide_has_sig:
                _add_t1("T1-07", f"Slide {sidx}: negation flip (source reports non-significant/negative result)", sidx)
                slide_type_attr_ok = False

            # Anti-overclaim modality ladder M1-M4 (T2-08)
            mod = str(ev.get("source_modality") or "")
            if mod == "M2" and MODALITY_M2_OVER_RE.search(sl["all_text"]):
                _add_t2("T2-08", f"Slide {sidx}: M2 modality escalation (universal claim)", sidx)
            elif mod == "M3" and slide_has_sig and not PVAL_RE.search(q_txt) and "CI" not in q_txt:
                _add_t2("T2-08", f"Slide {sidx}: M3 empirical trend calls result statistically significant without p/CI", sidx)
            elif mod == "M4" and MODALITY_M4_OVER_RE.search(sl["all_text"]):
                _add_t2("T2-08", f"Slide {sidx}: M4 observational/schematic overclaims causality/experimental proof", sidx)

            enriched_evs.append(ev_copy)

        # FN Guard #4 (T1-05): explicit a% - b% absolute diff labeled '%' instead of 'pp'
        if not is_untouched:
            for pm in PCT_DIFF_EXPR_RE.finditer(sl["all_text"]):
                if pm.group(1) is not None:
                    a, b, d = float(pm.group(2)), float(pm.group(1)), float(pm.group(3))
                else:
                    a, b, d = float(pm.group(4)), float(pm.group(5)), float(pm.group(6))
                if abs(abs(a - b) - abs(d)) <= 0.15 and abs(a - b) > 0.05:
                    # Relative % would differ meaningfully from absolute diff (when b not near 100)
                    if abs(b - 100.0) > 5.0:
                        _add_t1("T1-05", f"Slide {sidx}: explicit percentage-point difference '{pm.group(0)}' labeled '%' instead of 'pp'", sidx)
                        slide_nums_ok = False

        # T1-06: Multilingual figure/table references + subpanel subset check
        if known_refs and not is_untouched:
            for rf in parse_multilingual_refs(sl["all_text"]):
                rk = (rf["kind"], rf["num"])
                if rk not in known_refs:
                    _add_t1("T1-06", f"Slide {sidx}: dangling reference '{rf['raw']}' not in document catalog", sidx)
                    slide_refs_ok = False
                elif rf["subpanels"] and known_refs[rk]:
                    extra_subs = sorted(rf["subpanels"] - known_refs[rk])
                    if extra_subs:
                        _add_t1("T1-06", f"Slide {sidx}: subpanel(s) {extra_subs} on '{rf['raw']}' exceed caption subpanels {sorted(known_refs[rk])}", sidx)
                        slide_refs_ok = False

        # T1-08: Substantive body slide must have >= 1 valid verbatim anchor
        if role not in EXEMPT_EVIDENCE_ROLES and not is_untouched and pdfs_list:
            if valid_anchors == 0:
                _add_t1("T1-08", f"Slide {sidx} ({role}): substantive body slide lacks a verified verbatim source anchor", sidx)
                slide_quote_ok = False

        # T2-01: Notes non-repetition
        na = audit_slide_notes(sl["all_text"], sl["notes_text"], slide_role=role, glossary=glossary)
        na["slide_index"] = sidx
        notes_audit_slides.append(na)
        if not na["ok"] and not is_untouched:
            _add_t2(
                "T2-01",
                f"Slide {sidx}: notes ratio copied={na.get('copied_shingle_ratio')} novel={na.get('novel_content_ratio')} len={na.get('weighted_len')}/{na.get('min_len')}",
                sidx,
                high_priority=bool(na.get("high_priority")),
            )

        # T2-08: method_glossary edit-distance 1-2 spell check (ignore hyphen/underscore variants like dual-gate vs DualGate)
        if glossary and not skip_slow_checks and not is_untouched:
            gl_long = [g for g in glossary if len(g) >= 5 and re.match(r"^[A-Za-z][A-Za-z0-9_-]*$", g)]
            gl_low = {g.lower() for g in gl_long}
            gl_norm = {re.sub(r"[-_]", "", g.lower()) for g in gl_long}
            for tok in set(EN_WORD_RE.findall(sl["all_text"])):
                if len(tok) < 5 or tok.lower() in gl_low or re.sub(r"[-_]", "", tok.lower()) in gl_norm:
                    continue
                for g in gl_long:
                    if abs(len(tok) - len(g)) <= 1 and tok[0].lower() == g[0].lower() and _levenshtein_max2(tok.lower(), g.lower()) == 1:
                        _add_t2("T2-08", f"Slide {sidx}: possible glossary typo '{tok}' near '{g}'", sidx)
                        break

        # Geometry & typography checks from render_record (T2-02, T2-04, T2-06)
        r_sl = next((rs for rs in (render_rec.get("slides") or []) if int(rs.get("slide_index", 0)) == sidx), {})
        geom_ok = True
        if int(r_sl.get("overlap_count") or 0) > 0:
            _add_t2("T2-02", f"Slide {sidx}: {r_sl['overlap_count']} foreground overlap(s) IoU>0.05", sidx)
            geom_ok = False
        if int(r_sl.get("overflow_count") or 0) > 0:
            _add_t2("T2-02", f"Slide {sidx}: {r_sl['overflow_count']} text overflow risk(s)", sidx)
            geom_ok = False
        edge_px = int((r_sl.get("visual") or {}).get("edge_clip_px") or 0)
        if edge_px > 12 and role not in ("cover", "section_divider", "qa"):
            _add_t2("T2-02", f"Slide {sidx}: outer 4px edge clip ({edge_px} px)", sidx)
            geom_ok = False
        mbp = r_sl.get("min_body_pt")
        if mbp is not None and float(mbp) < 13.0:
            _add_t2("T2-04", f"Slide {sidx}: min body font {mbp}pt < 13.0pt projection floor", sidx, high_priority=float(mbp) < 11.0)
            if float(mbp) < 11.0:
                geom_ok = False
        mtp = r_sl.get("min_table_pt")
        if mtp is not None and float(mtp) < 11.5:
            _add_t2("T2-04", f"Slide {sidx}: min table font {mtp}pt < 11.5pt floor", sidx)
        for tbl_i in sl["tables"]:
            if tbl_i["cols"] > 6 or (tbl_i["rows"] - 1) > 7:
                _add_t2("T2-04", f"Slide {sidx}: table {tbl_i['rows']-1}x{tbl_i['cols']} exceeds executive 6x7 budget", sidx)
        ws_r = r_sl.get("whitespace_ratio")
        if ws_r is not None and float(ws_r) < 0.25:
            _add_t2("T2-04", f"Slide {sidx}: low whitespace ratio {ws_r:.2f} (<0.25)", sidx)
        if int(r_sl.get("wcag_warning_count") or 0) > 0:
            _add_t2("T2-04", f"Slide {sidx}: {r_sl['wcag_warning_count']} WCAG contrast warning(s)", sidx)
        for pimg in pspec.get("placed_images") or []:
            if float(pimg.get("ar_drift") or 0.0) >= 0.01:
                _add_t2("T2-06", f"Slide {sidx}: image aspect-ratio drift {pimg['ar_drift']}", sidx)
            if float(pimg.get("effective_dpi") or 300.0) < 120.0:
                _add_t2("T2-06", f"Slide {sidx}: low effective image DPI {pimg['effective_dpi']}", sidx)

        # Page-level 8-boolean gold checklist
        t_words = len(EN_WORD_RE.findall(sl["title"])) + len(CJK_RANGE_RE.findall(sl["title"])) // 2
        assertion_ok = t_words >= 4 or role in ("cover", "section_divider", "qa", "references")
        vis_ok = bool((r_sl.get("visual") or {}).get("rendered")) and not bool((r_sl.get("visual") or {}).get("blank_frame"))
        gold_slides.append(
            {
                "slide_index": sidx,
                "slide_id": sid,
                "slide_role": role,
                "checks": {
                    "assertion_title": assertion_ok,
                    "verbatim_quote_hit": slide_quote_ok,
                    "all_numbers_verified": slide_nums_ok,
                    "valid_fig_table_refs": slide_refs_ok,
                    "evidence_type_and_attribution_ok": slide_type_attr_ok,
                    "notes_non_repeating": bool(na["ok"]),
                    "typography_and_layout_ok": geom_ok,
                    "render_frame_valid": vis_ok,
                },
            }
        )
        evidence_map_slides.append(
            {
                "slide_index": sidx,
                "slide_id": sid,
                "slide_role": role,
                "claim_title": sl["title"],
                "untouched_starting_slide": is_untouched,
                "evidence_items": enriched_evs,
            }
        )

    # Severe notes repetition deck-wide advisory (>= 50% body slides > 0.85 copied -> uncertainty, NOT downgrade! D-D)
    checked_body_notes = [n for n in notes_audit_slides if n.get("status") == "checked"]
    if checked_body_notes:
        sev_n = sum(1 for n in checked_body_notes if n.get("severe_repeat"))
        if sev_n >= math.ceil(0.5 * len(checked_body_notes)):
            uncertainty.append(f"High notes repetition: {sev_n}/{len(checked_body_notes)} body slides exceed 0.85 copied_shingle_ratio; rewrite recommended.")

    # T2-05: Layout anti-monotony across plan slides
    plan_slides = list(hydrated_plan.get("slides") or [])
    if len(plan_slides) >= 2:
        archs = [str(s.get("archetype") or "") for s in plan_slides]
        for i in range(1, len(archs)):
            if archs[i] and archs[i] == archs[i - 1] and archs[i] not in ("L1",):
                _add_t2("T2-05", f"Consecutive identical archetype '{archs[i]}' on slides {i} and {i+1}", i + 1)
        distinct = {a.split("-")[0] for a in archs if a}
        if len(plan_slides) >= 12 and len(distinct) < 5:
            _add_t2("T2-05", f"Only {len(distinct)} distinct layout archetypes across {len(plan_slides)} slides (target >=5)")
        elif len(plan_slides) >= 8 and len(distinct) < 4:
            _add_t2("T2-05", f"Only {len(distinct)} distinct layout archetypes across {len(plan_slides)} slides (target >=4)")

    # T1-10: Surgical Edit integrity + dual-store chart check + wrong-domain-label zero fabrication
    if pptx_info["chart_mismatches"]:
        _add_t1("T1-10", f"{len(pptx_info['chart_mismatches'])} chart dual-store (XML cache vs .xlsx) mismatch(es)")
        partial_limits.append(f"chart_dual_store_desync: {len(pptx_info['chart_mismatches'])} mismatch(es)")
    if mode == "edit" and diff_report:
        if diff_report.get("locked_violations"):
            _add_t1("T1-10", f"Locked slide(s) violated: {diff_report['locked_violations']}")
            partial_limits.append(f"locked_slide_violation: {diff_report['locked_violations']}")
        if render_rec.get("preservation_fail_slides"):
            _add_t1("T1-10", f"Untouched slide visual preservation failed on slide(s): {render_rec['preservation_fail_slides']}")
            partial_limits.append(f"untouched_slide_drift: {render_rec['preservation_fail_slides']}")
        if diff_report.get("untouched_slide_ids"):
            _add_t2("T2-09", f"{len(diff_report['untouched_slide_ids'])} untouched starting-deck slide(s) exempted from legacy number rewrite")
        sa_mism = [s for s in (diff_report.get("smartart_audit") or []) if s.get("mismatch")]
        if sa_mism:
            _add_t2("T2-09", f"{len(sa_mism)} SmartArt diagram(s) show data*.xml vs drawing*.xml mismatch")

    meta_status = str(metadata_audit.get("verdict") or metadata_audit.get("status") or "label_absent_or_generic")
    decl_label = metadata_audit.get("declared_domain") or metadata_audit.get("declared_label")
    inf_label = metadata_audit.get("detected_domains") or metadata_audit.get("inferred_domain")
    if meta_status == "interdisciplinary_overlap":
        _add_t2("T2-09", f"Metadata label shows interdisciplinary_overlap: {decl_label}")
    elif meta_status == "conflict_detected":
        wrong_kw = [str(k).lower() for k in (metadata_audit.get("declared_domain_keywords") or []) if len(str(k)) >= 4]
        deck_low = "\n".join(s["all_text"] for s in extracted_slides).lower()
        # Reject fabricating claims echoing wrong domain label keywords NOT in source text
        src_low = "\n".join(all_source_text_by_file.values()).lower()
        fabricated = [kw for kw in wrong_kw if kw in deck_low and kw not in src_low]
        if fabricated:
            _add_t1("T1-10", f"Wrong domain label fabrication detected in deck: {fabricated[:5]}")
            partial_limits.append(f"wrong_label_fabrication: {fabricated[:5]}")
        else:
            uncertainty.append(
                f"Input metadata label conflict detected ('{decl_label}' vs inferred '{inf_label}'); relied solely on primary paper content."
            )

    # T1-02 + strict 5-state case_status precedence
    t1_codes = {x["code"] for x in tier1}
    case_status = compute_case_status(
        is_checkpoint=is_checkpoint,
        has_pptx=has_pptx,
        parse_status=str(parse_summary.get("status") or "failed"),
        build_error=build_error,
        t1_failed_codes=t1_codes,
        core_sources_blocked=core_sources_blocked,
    )
    if case_status != "complete" and not partial_limits:
        if is_checkpoint:
            partial_limits.append("checkpoint_save: intermediate verified draft; final checks pending")
        else:
            partial_limits.append(f"case_status={case_status}: " + "; ".join(x["code"] + ":" + x["detail"] for x in tier1[:4]))

    # Build 4-layer contract-precedence result.json (R1-05)
    mapped_status = map_case_status_to_contract(case_status, contract.get("status_enum"))
    result: dict[str, Any] = {"case_id": contract.get("case_id", "UNKNOWN_CASE")}
    mapped_keys = ["case_id"]
    type_adaptations: list[str] = []

    out_deck_rel = f"/app/output/{deck_name}" if has_pptx else None
    out_pdf_rel = f"/app/output/{pdf_name}" if (pdf_path and pdf_path.is_file() and render_rec.get("pdf_magic_ok")) else None
    talk_name = build_summary.get("talk_script_file")
    sources_list = [
        {"file": f.get("file"), "kind": f.get("kind"), "status": f.get("status"), "sha256": f.get("sha256")}
        for f in (parse_summary.get("files") or [])
    ]
    change_records = list((diff_report or {}).get("applied_ops") or [])
    all_exceptions = [
        *issues["missing_material"],
        *issues["indeterminable"],
        *issues["execution_failed"],
    ]
    compliance_summary = {
        "tier0_opc_ok": bool(opc_diff.get("ok")),
        "tier1_blocker_count": len(tier1),
        "tier2_advisory_count": len(tier2),
        "case_status": case_status,
        "render_status": render_rec.get("render_status"),
    }

    diff_summary_str = ""
    if mode == "edit" and diff_report:
        diff_summary_str = (
            f"Surgical edit ({slide_count} slides): applied_ops={len(change_records)}, "
            f"untouched_slides={len(untouched_ids)}, locked_preserved={not bool((diff_report or {}).get('locked_violations'))}; "
            f"full log in /app/output/diff_report.json"
        )
    elif mode == "create":
        diff_summary_str = f"Created {slide_count}-slide academic deck ({deck_name}) from source papers."

    fields = contract.get("fields") or {}
    for k, spec in fields.items():
        if k == "case_id":
            continue
        ft = str((spec or {}).get("type") or "any").lower()
        kl = k.lower()
        if kl == "status":
            result[k] = mapped_status
        elif kl in ("editable_source", "deck_path", "deck_file", "pptx_path", "pptx_file", "presentation", "presentation_path", "output_pptx", "edited_deck"):
            val = out_deck_rel or ""
            result[k] = val if ft in ("any", "string", "file") else default_value_for_type(ft)
        elif kl in ("export_artifact", "pdf_path", "pdf_file", "exported_pdf", "output_pdf"):
            val = out_pdf_rel or ""
            result[k] = val if ft in ("any", "string", "file") else default_value_for_type(ft)
        elif kl in ("preview_images", "preview_files", "slide_previews", "previews"):
            pfiles = [f"/app/output/{pf}" for pf in (render_rec.get("png_files") or [])]
            if ft in ("any", "array", "list"):
                result[k] = pfiles
            elif ft in ("string", "file"):
                result[k] = "/app/output/preview" if pfiles else ""
            else:
                result[k] = {"dir": "/app/output/preview", "files": pfiles}
        elif kl in ("content_map", "evidence_map", "slide_map", "evidence_links", "evidence_table", "citations", "provenance"):
            if ft in ("string", "file"):
                result[k] = "/app/output/evidence_map.json"
            elif ft in ("array", "list"):
                result[k] = evidence_map_slides
            else:
                result[k] = {"path": "/app/output/evidence_map.json", "slide_count": slide_count, "evidence_items": total_ev_items}
        elif kl in ("diff_summary", "edit_summary", "change_summary"):
            if ft in ("any", "string"):
                result[k] = diff_summary_str
            elif ft in ("array", "list"):
                result[k] = change_records
            else:
                result[k] = {"summary": diff_summary_str, "applied_ops": len(change_records), "diff_report_ref": "/app/output/diff_report.json"}
        elif kl in ("compliance_checks", "verification", "checks"):
            if ft in ("array", "list"):
                result[k] = [{"code": x["code"], "severity": "tier1", "detail": x["detail"]} for x in tier1]
            elif ft == "string":
                result[k] = f"tier1={len(tier1)} tier2={len(tier2)} opc_ok={opc_diff.get('ok')}"
            else:
                result[k] = compliance_summary
        elif kl in ("exceptions", "missing_information", "issues") or "missing" in kl:
            missing_vals = list(issues["missing_material"]) if "missing" in kl else all_exceptions
            if ft in ("any", "array", "list"):
                result[k] = missing_vals
            elif ft == "string":
                result[k] = "; ".join(str(x.get("detail") or x) for x in missing_vals) if missing_vals else "none"
            else:
                result[k] = {"count": len(missing_vals), "items": missing_vals}
        elif "failure" in kl or "error" in kl:
            fail_vals = list(issues["execution_failed"])
            if ft in ("any", "array", "list"):
                result[k] = fail_vals if fail_vals else list(partial_limits)
            elif ft == "string":
                result[k] = "; ".join(str(x.get("detail") or x) for x in fail_vals) or "; ".join(partial_limits) or "none"
            else:
                result[k] = {"count": len(fail_vals), "items": fail_vals, "partial_limits": partial_limits}
        elif "domain" in kl:
            dnote = f"verdict={metadata_audit.get('verdict') or metadata_audit.get('status')}; declared={metadata_audit.get('declared_domain')}; detected={metadata_audit.get('detected_domains')}; {metadata_audit.get('note', '')}".strip()
            result[k] = dnote if ft in ("any", "string") else metadata_audit
        elif "ocr" in kl:
            ocr_items = [u for u in uncertainty if "ocr" in u.lower()] + [x.get("detail", "") for x in issues["indeterminable"] if "ocr" in str(x.get("subcode", "")).lower()]
            if ft in ("any", "array", "list"):
                result[k] = ocr_items
            elif ft == "string":
                result[k] = "; ".join(ocr_items) if ocr_items else ("ocr_used=True" if parse_summary.get("ocr_used") else "ocr_not_required")
            else:
                result[k] = {"ocr_used": bool(parse_summary.get("ocr_used")), "notes": ocr_items}
        elif "claim" in kl:
            claims = [s["title"] for s in extracted_slides if s.get("title") and s.get("slide_index", 1) > 1]
            result[k] = claims if ft in ("any", "array", "list") else ("; ".join(claims) if ft == "string" else {"claims": claims})
        elif kl == "sources":
            item_t = str(((spec or {}).get("items") or {}).get("type") or "").lower() if isinstance(spec, dict) else ""
            if ft in ("any", "array", "list"):
                result[k] = [str(s.get("file") or "") for s in sources_list] if item_t == "string" else sources_list
            elif ft == "string":
                result[k] = ", ".join(str(s.get("file") or "") for s in sources_list)
            else:
                result[k] = default_value_for_type(ft)
        elif kl == "uncertainty":
            result[k] = uncertainty if ft in ("any", "array", "list") else ("; ".join(uncertainty) if ft == "string" else default_value_for_type(ft))
        elif kl in ("change_records", "changes", "changelog"):
            result[k] = change_records if ft in ("any", "array", "list") else default_value_for_type(ft)
        elif kl in ("partial_limits", "limits"):
            result[k] = partial_limits if ft in ("any", "array", "list") else ("; ".join(partial_limits) if ft == "string" else default_value_for_type(ft))
        elif kl in ("talk_script", "script_path"):
            result[k] = f"/app/output/{talk_name}" if talk_name else ""
        elif kl in ("summary", "storyline", "storyline_summary", "title"):
            result[k] = str(hydrated_plan.get("deck_title") or doc_structure.get("title") or "") if ft in ("any", "string") else default_value_for_type(ft)
        elif kl in ("slide_count", "total_slides"):
            result[k] = slide_count if ft in ("any", "integer", "int", "number") else str(slide_count)
        else:
            result[k] = default_value_for_type(ft)
            if ft not in ("any", "string"):
                type_adaptations.append(f"{k}:{ft}")
        mapped_keys.append(k)

    # Layer 3 core keys (written ONLY if non-conflicting with output_contract!)
    layer3 = {
        "status": mapped_status,
        "primary_result": {
            "deck_path": out_deck_rel,
            "pdf_path": out_pdf_rel,
            "preview_dir": "/app/output/preview" if render_rec.get("png_count") else None,
            "talk_script_path": f"/app/output/{talk_name}" if talk_name else None,
            "slide_count": slide_count,
            "mode": mode,
            "title": str(hydrated_plan.get("deck_title") or doc_structure.get("title") or ""),
            "storyline_summary": " -> ".join(s["title"][:48] for s in extracted_slides[:6]),
        },
        "sources": sources_list,
        "uncertainty": uncertainty,
        "change_records": change_records,
        "partial_limits": partial_limits,
    }
    for k, v in layer3.items():
        if k not in result:
            result[k] = v

    # Layer 4 collision-proof skill_audit namespace
    result["skill_audit"] = {
        "schema_version": SCHEMA_RESULT_V2,
        "skill_lib_version": VERSION,
        "parse": parse_summary,
        "case_status": case_status,
        "issues_by_taxonomy": issues,
        "missing_information": list(issues["missing_material"]),
        "document_structure": doc_structure,
        "input_metadata_audit": metadata_audit,
        "evidence_summary": {
            "total_items": total_ev_items,
            "tier_a_exact": tier_a_hits,
            "tier_b_fuzzy": tier_b_hits,
            "embedded_media_count": len(media_by_part),
        },
        "evidence_map_ref": "/app/output/evidence_map.json",
        "render_record_ref": "/app/output/render_record.json" if render_rec else None,
        "font_audit": {
            "declared": probe.get("deck_fonts_declared", []),
            "font_matches": probe.get("font_matches", {}),
            "renderer_missing_fonts": render_rec.get("renderer_missing_fonts", []),
            "cjk_retention_ratio": render_rec.get("cjk_retention_ratio"),
            "tofu_hits": render_rec.get("tofu_hits", 0),
        },
        "notes_audit": {
            "checked_slides": len(checked_body_notes),
            "failing_slides": [n["slide_index"] for n in notes_audit_slides if not n.get("ok")],
            "slides": notes_audit_slides,
        },
        "diff_report_ref": "/app/output/diff_report.json" if (mode == "edit" and diff_report) else None,
        "repro_manifest_ref": "/app/output/repro_manifest.json" if repro_manifest else None,
        "page_gold_checklist_ref": "/app/output/page_gold_checklist.json",
        "verification": {
            "tier0_opc": "pass" if opc_diff.get("ok") else ("pending" if not has_pptx else "fail"),
            "tier0_opc_new_violations": opc_diff.get("new_count", 0),
            "tier0_opc_preexisting_violations": opc_diff.get("preexisting_count", 0),
            "tier1_blockers": tier1,
            "tier2_advisories": tier2,
            "counts": {
                "tier1_rules_total": 10,
                "tier2_rules_total": 9,
                "tier1_failed": len(tier1),
                "tier2_flagged": len(tier2),
                "missing_material": len(issues["missing_material"]),
                "indeterminable": len(issues["indeterminable"]),
                "execution_failed": len(issues["execution_failed"]),
            },
            "skip_slow_checks": bool(skip_slow_checks),
        },
        "contract_resolution": {
            "shape": contract.get("shape"),
            "source": contract.get("source"),
            "root_keys_mapped": mapped_keys,
            "type_adaptations": type_adaptations,
        },
        "change_log": [
            {
                "repair_round": int(build_summary.get("repair_round") or 0),
                "stage_dir": str(stage_dir) if stage_dir else None,
                "deck_sha256": build_summary.get("deck_sha256"),
                "tier1_failed": len(tier1),
                "tier2_flagged": len(tier2),
            }
        ],
    }

    evidence_map = {
        "schema_version": "p2s.evidence_map.v2",
        "case_id": contract.get("case_id", "UNKNOWN_CASE"),
        "mode": mode,
        "deck_file": deck_name if has_pptx else None,
        "slides": evidence_map_slides,
    }
    page_gold = {
        "schema_version": "p2s.page_gold_checklist.v2",
        "case_id": contract.get("case_id", "UNKNOWN_CASE"),
        "criteria": [
            "assertion_title",
            "verbatim_quote_hit",
            "all_numbers_verified",
            "valid_fig_table_refs",
            "evidence_type_and_attribution_ok",
            "notes_non_repeating",
            "typography_and_layout_ok",
            "render_frame_valid",
        ],
        "slides": gold_slides,
    }
    return {
        "case_status": case_status,
        "mapped_status": mapped_status,
        "result_json": result,
        "evidence_map": evidence_map,
        "page_gold_checklist": page_gold,
        "tier1_blockers": tier1,
        "tier2_advisories": tier2,
        "opc_diff": opc_diff,
        "deck_file": deck_name if has_pptx else None,
        "pdf_file": pdf_name if (pdf_path and pdf_path.is_file() and render_rec.get("pdf_magic_ok")) else None,
        "talk_script_file": talk_name,
    }
