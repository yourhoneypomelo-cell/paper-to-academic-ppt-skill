#!/usr/bin/env python3
"""Stage 1 CLI: probe environment/inputs, resolve 5-shape output_contract,
ingest PDF/auxiliary files with 300-DPI caption-anchored figure crops, and
write the early honest `incomplete` result.json.

Invoked via:
  PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/1_ingest.py" --work /app/work --out /app/output
"""

from __future__ import annotations

import argparse
import os
import pathlib
import sys
from typing import Any

# Guard against PYTHONSAFEPATH=1 / -P
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))

from p2s_lib import atomic_write_json, atomic_write_text, make_issue, read_json, sha256_file  # noqa: E402
from p2s_lib.pdf_ingest import (  # noqa: E402
    audit_input_metadata,
    convert_svg_to_png,
    extract_method_glossary,
    ingest_pdf_file,
    parse_crop_overrides,
    read_auxiliary_file,
)
from p2s_lib.runtime import (  # noqa: E402
    build_early_result_json,
    discover_best_python,
    discover_inputs,
    format_bounded_stdout,
    probe_environment,
    query_fc_match_dual,
    resolve_output_contract,
    update_run_state,
)


def _write_ingest_digest(
    work_dir: pathlib.Path,
    contract: dict[str, Any],
    meta_audit: dict[str, Any],
    doc_structure: dict[str, Any],
    pdf_results: list[dict[str, Any]],
    aux_results: list[dict[str, Any]],
    all_tables: list[dict[str, Any]],
    glossary: list[str],
) -> pathlib.Path:
    """Write a single compact Markdown planning digest (<=14 KB) so the LLM reads all handles in 1 tool call."""
    lines: list[str] = [
        "# Stage 1 Ingest Digest (Single-Read Planning Brief)",
        "",
        "## Contract & Mode",
        f"- case_id: `{contract.get('case_id')}` | mode: `{contract.get('mode')}` | audience: `{contract.get('audience')}` | target_slides: `{contract.get('target_slide_count')}` | duration_min: `{contract.get('duration_min')}`",
        f"- filenames: `{contract.get('filenames')}` | talk_script_requested: `{contract.get('talk_script_requested')}` | locked_slides: `{contract.get('locked_slides')}`",
        f"- required_keys: `{contract.get('required_keys')}`",
        f"- metadata_audit: verdict=`{meta_audit.get('verdict')}` declared=`{meta_audit.get('declared_domain')}` detected=`{meta_audit.get('detected_domains')}` diffs=`{meta_audit.get('field_diffs')}`",
        f"- title: `{doc_structure.get('title', '')}`",
        f"- glossary (top 20): `{', '.join(glossary[:20])}`",
        "",
    ]
    figs = doc_structure.get("figures") or []
    if figs:
        lines.append("## Figures (use `figure_id` directly)")
        for f in figs[:20]:
            lines.append(
                f"- `{f['id']}` ({f.get('label')}, p.{f.get('pdf_page')}, crop=`{f.get('crop_file')}`, subpanels=`{f.get('subpanel_set')}`, warn=`{f.get('border_ink_warning')}`): {str(f.get('caption', ''))[:180]}"
            )
        lines.append("")
    if all_tables:
        lines.append("## Tables (use `table_id` + `table_coord`: `{\"table\": \"Table 1\", \"row\": \"...\", \"column\": \"...\", \"value\": \"...\"}`)")
        for t in all_tables[:12]:
            hdrs = t.get("headers") or []
            lines.append(f"- `{t['id']}` ({t.get('label')}, p.{t.get('pdf_page')}, cols={len(hdrs)}, rows={t.get('row_count')}): {str(t.get('caption', ''))[:160]}")
            if hdrs:
                lines.append(f"  - headers: `{hdrs}`")
            for rw in (t.get("rows") or [])[:12]:
                lines.append(f"  - row `{rw.get('row_label', '')}`: {rw.get('values')}")
        lines.append("")
    eqs = doc_structure.get("equations") or []
    if eqs:
        lines.append("## Equations")
        for eq in eqs[:10]:
            lines.append(f"- p.{eq.get('pdf_page')}: `{str(eq.get('text', ''))[:160]}`")
        lines.append("")
    if aux_results:
        lines.append("## Auxiliary Files")
        for a in aux_results[:8]:
            lines.append(f"- `{a.get('file')}` (status={a.get('status')}): {str(a.get('text_preview', ''))[:240]}")
        lines.append("")

    lines.append("## Source Text Blocks (`block_id` -> verbatim text for `quote_hint`)")
    budget_chars = 24000
    used_chars = 0
    total_blocks = sum(len(pg.get("blocks", [])) for pdf in pdf_results for pg in pdf.get("pages", []))
    long_doc = total_blocks > 90
    truncated = False
    for pdf in pdf_results:
        fname = pdf.get("file", "paper.pdf")
        for pg in pdf.get("pages", []):
            pno = pg.get("pdf_page", 1)
            for blk in pg.get("blocks", []):
                txt = " ".join(str(blk.get("text") or "").split())
                if not txt:
                    continue
                sec = str(blk.get("section") or "").strip()
                # Skip tiny formula fragments in long papers so later experiment/results pages fit in 1 read
                if long_doc and len(txt) < 18 and txt != sec and not any(ch.isdigit() for ch in txt):
                    continue
                sec_tag = f" | {sec[:32]}" if sec else ""
                row = f"- `{blk.get('block_id')}` [{fname} p.{pno}{sec_tag}]: {txt[:260]}"
                if used_chars + len(row) > budget_chars:
                    truncated = True
                    continue
                lines.append(row)
                used_chars += len(row)
    if truncated:
        lines.append(f"*(Digest capped at {budget_chars} chars across {total_blocks} total blocks; read `pages.json` only for later pages if needed.)*")

    out_p = work_dir / "ingest_digest.md"
    atomic_write_text(out_p, "\n".join(lines) + "\n")
    return out_p


def _profile_deck_fonts_stdlib(deck_path: pathlib.Path) -> list[str]:
    """Quick stdlib extraction of declared typeface names from a PPTX/POTX archive."""
    import re
    import zipfile

    if not deck_path.is_file() or deck_path.suffix.lower() not in (".pptx", ".potx", ".ppsx", ".pptm", ".potm", ".ppsm"):
        return []
    found: set[str] = set()
    try:
        with zipfile.ZipFile(deck_path, "r") as zf:
            for name in zf.namelist():
                if name.startswith("ppt/") and name.endswith(".xml") and any(
                    k in name for k in ("theme/", "slideMasters/", "slideLayouts/", "slides/")
                ):
                    txt = zf.read(name).decode("utf-8", errors="ignore")
                    for m in re.finditer(r'typeface="([^"]+)"', txt):
                        tf = m.group(1).strip()
                        if tf and not tf.startswith("+"):
                            found.add(tf)
    except Exception:  # noqa: BLE001
        return []
    return sorted(found)[:40]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Stage 1 ingest, probe, contract resolution, and 300-DPI cropping.")
    parser.add_argument("--input", default=None, help="Input directory (default: ordered /input, /app/input, .).")
    parser.add_argument("--work", default="/app/work", help="Working scratch directory.")
    parser.add_argument("--out", default="/app/output", help="Final output directory (receives early incomplete result.json).")
    parser.add_argument("--turn-hint", type=int, default=None, help="Estimated LLM turn count for .run_state.json.")
    parser.add_argument(
        "--crop-override",
        action="append",
        default=[],
        help="Manual normalized crop override: ID=page:x0,y0,x1,y1 (repeatable).",
    )
    parser.add_argument("--skip-ocr", action="store_true", help="Skip Tesseract OCR fallback.")
    parser.add_argument("--no-reexec", action="store_true", help="Disable os.execv switch to higher-ranked Python.")
    args = parser.parse_args(argv)

    work_dir = pathlib.Path(args.work).resolve()
    out_dir = pathlib.Path(args.out).resolve()
    work_dir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)
    (work_dir / "logs").mkdir(parents=True, exist_ok=True)
    crops_dir = work_dir / "crops"
    crops_dir.mkdir(parents=True, exist_ok=True)

    inputs = discover_inputs(pathlib.Path(args.input) if args.input else None)
    res_yaml = pathlib.Path(inputs["resources_yaml"]) if inputs.get("resources_yaml") else None

    # Probe best Python interpreter and self-reexec once if richer interpreter exists (RV1-06)
    best_py, py_scores = discover_best_python(res_yaml)
    atomic_write_text(work_dir / ".best_python", best_py + "\n")
    cur_py = str(pathlib.Path(sys.executable).resolve())
    if (
        not args.no_reexec
        and os.environ.get("P2S_REEXEC") != "1"
        and pathlib.Path(best_py).is_file()
        and best_py != cur_py
        and py_scores.get(best_py, 0) > py_scores.get(cur_py, 0)
    ):
        os.environ["P2S_REEXEC"] = "1"
        os.environ["PYTHONDONTWRITEBYTECODE"] = "1"
        os.execv(best_py, [best_py, "-B", str(pathlib.Path(__file__).resolve()), *(argv if argv is not None else sys.argv[1:])])

    # Handle --crop-override fast mode when pages.json already exists
    try:
        overrides = parse_crop_overrides(args.crop_override)
    except ValueError as exc:
        _st, footer = update_run_state(work_dir, turn_hint=args.turn_hint)
        sys.stdout.write(format_bounded_stdout([f"ERROR: {exc}"], footer))
        return 2

    env_info = probe_environment(res_yaml)
    env_info["python_candidates"] = py_scores
    env_info["best_python"] = best_py

    case_path = pathlib.Path(inputs["case_json"]) if inputs["case_json"] else None
    task_path = pathlib.Path(inputs["task_md"]) if inputs["task_md"] else None
    wo_path = pathlib.Path(inputs["workorder_json"]) if inputs["workorder_json"] else None
    case_data = read_json(case_path, {}) if case_path else {}
    wo_data = read_json(wo_path, {}) if wo_path else {}
    task_text = task_path.read_text(encoding="utf-8", errors="replace") if task_path else ""

    contract = resolve_output_contract(case_data, task_text, wo_data)
    contract["out_dir"] = str(out_dir)
    if contract["mode"] == "auto":
        contract["mode"] = "edit" if inputs["starting_deck"] else "create"

    issues: dict[str, list[dict[str, Any]]] = {
        "missing_material": [],
        "indeterminable": [],
        "execution_failed": [],
    }
    if not case_path:
        issues["missing_material"].append(
            make_issue("INP-CASE", "missing_material", "file_absent", "case.json", "case.json not found in search paths")
        )
    if not task_path:
        issues["missing_material"].append(
            make_issue("INP-TASK", "missing_material", "file_absent", "task.md", "task.md not found in search paths")
        )

    # Check expected_files listed in case.json
    inp_root = pathlib.Path(inputs["input_dir"])
    for exp in (case_data.get("expected_files") or []) if isinstance(case_data, dict) else []:
        if isinstance(exp, str) and not (inp_root / exp).is_file():
            issues["missing_material"].append(
                make_issue(
                    f"INP-MISS-{len(issues['missing_material']) + 1}",
                    "missing_material",
                    "file_absent",
                    exp,
                    f"Declared expected input file is absent: {exp}",
                )
            )

    # Ingest all discovered PDFs
    pdf_results: list[dict[str, Any]] = []
    all_figures: list[dict[str, Any]] = []
    all_tables: list[dict[str, Any]] = []
    all_equations: list[dict[str, Any]] = []
    all_sections: list[dict[str, Any]] = []
    parse_files: list[dict[str, Any]] = []
    encrypted_files: list[str] = []
    any_ocr = False
    full_text_parts: list[str] = []

    for pi, pstr in enumerate(inputs["pdfs"]):
        pp = pathlib.Path(pstr)
        res = ingest_pdf_file(
            pp,
            crops_dir,
            tess_langs=env_info["tesseract_langs"],
            skip_ocr=args.skip_ocr,
            overrides=overrides if pi == 0 else None,
        )
        pdf_results.append(res)
        for cat in ("missing_material", "indeterminable", "execution_failed"):
            issues[cat].extend(res["issues"][cat])
        if res.get("encrypted"):
            encrypted_files.append(pp.name)
        if res.get("ocr_used"):
            any_ocr = True
        parse_files.append(
            {
                "file": pp.name,
                "kind": "pdf",
                "status": res["status"],
                "page_count": res.get("page_count", 0),
                "extractor": res.get("extractor"),
                "ocr_used": res.get("ocr_used", False),
                "sha256": res.get("sha256"),
            }
        )
        for f in res.get("figures", []):
            fc = dict(f)
            fc["source_file"] = pp.name
            all_figures.append(fc)
        for t in res.get("tables", []):
            tc = dict(t)
            tc["source_file"] = pp.name
            all_tables.append(tc)
        for eq in res.get("equations", []):
            ec = dict(eq)
            ec["source_file"] = pp.name
            all_equations.append(ec)
        for sec in res.get("sections", []):
            sc = dict(sec)
            sc["source_file"] = pp.name
            all_sections.append(sc)
        for pg in res.get("pages", []):
            full_text_parts.append(pg.get("text", ""))

    # Ingest auxiliary text/table files
    aux_results = [read_auxiliary_file(pathlib.Path(a)) for a in inputs["aux_files"]]
    for a in aux_results:
        parse_files.append({"file": a["file"], "kind": "aux", "status": a["status"], "sha256": a.get("sha256")})
        if a["status"] == "failed":
            issues["execution_failed"].append(
                make_issue(f"AUX-FAIL-{a['file']}", "execution_failed", "parse_failed", a["file"], a.get("error", ""))
            )
        elif a.get("text_preview"):
            full_text_parts.append(a["text_preview"])

    # Ingest standalone images (rasterize .svg -> 300-DPI PNG)
    img_results: list[dict[str, Any]] = []
    for im_str in inputs["images"]:
        imp = pathlib.Path(im_str)
        entry: dict[str, Any] = {"file": imp.name, "path": str(imp), "sha256": sha256_file(imp), "status": "ok"}
        if imp.suffix.lower() == ".svg":
            out_png = crops_dir / f"svg_{imp.stem}.png"
            ok, note = convert_svg_to_png(imp, out_png)
            if ok:
                entry["rasterized_png"] = out_png.name
                entry["rasterized_sha256"] = sha256_file(out_png)
                entry["rasterizer"] = note
            else:
                entry["status"] = "failed"
                entry["error"] = note
                issues["execution_failed"].append(
                    make_issue(f"SVG-FAIL-{imp.name}", "execution_failed", "missing_binary", imp.name, f"Cannot insert raw SVG: {note}")
                )
        img_results.append(entry)

    # Determine overall parse.status
    usable_pdfs = [r for r in pdf_results if r["status"] in ("ok", "partial")]
    if not pdf_results and not aux_results and not inputs["starting_deck"]:
        parse_status = "failed"
    elif pdf_results and not usable_pdfs and not aux_results:
        parse_status = "failed"
    elif any(r["status"] != "ok" for r in pdf_results) or issues["missing_material"]:
        parse_status = "partial"
    else:
        parse_status = "ok"

    parse_summary = {
        "status": parse_status,
        "files": parse_files,
        "ocr_used": any_ocr,
        "encrypted_files": encrypted_files,
    }

    primary_title = next((r["title"] for r in pdf_results if r.get("title")), "")
    full_text = "\n".join(full_text_parts)
    doc_structure = {
        "title": primary_title,
        "authors": [],
        "sections": all_sections,
        "figures": all_figures,
        "tables": [{k: v for k, v in t.items() if k != "rows"} for t in all_tables],
        "equations": all_equations,
    }
    glossary = extract_method_glossary(full_text, primary_title, all_tables)
    meta_audit = audit_input_metadata(case_data, doc_structure, full_text)

    # Pre-layout font audit via dual fc-match
    deck_fonts: set[str] = set()
    for dkey in ("template", "starting_deck"):
        if inputs.get(dkey):
            deck_fonts.update(_profile_deck_fonts_stdlib(pathlib.Path(inputs[dkey])))
    req_font = case_data.get("requested_font") if isinstance(case_data, dict) else None
    if isinstance(req_font, str) and req_font.strip():
        deck_fonts.add(req_font.strip())
    font_probe = {f: query_fc_match_dual(f) for f in sorted(deck_fonts)}

    probe_payload = {
        "environment": env_info,
        "inputs": inputs,
        "deck_fonts_declared": sorted(deck_fonts),
        "font_matches": font_probe,
        "aux_files": aux_results,
        "images": img_results,
        "input_sha256": {
            k: sha256_file(pathlib.Path(inputs[k]))
            for k in ("case_json", "task_md", "material_json", "workorder_json", "template", "starting_deck")
            if inputs.get(k) and pathlib.Path(inputs[k]).is_file()
        },
    }

    atomic_write_json(work_dir / "probe.json", probe_payload)
    atomic_write_json(work_dir / "contract_resolved.json", contract)
    atomic_write_json(work_dir / "pages.json", {"pdfs": pdf_results, "aux": aux_results, "images": img_results, "tables_full": all_tables})
    atomic_write_json(work_dir / "document_structure.json", doc_structure)
    atomic_write_json(work_dir / "metadata_audit.json", meta_audit)
    atomic_write_json(work_dir / "method_glossary.json", {"terms": glossary})
    digest_path = _write_ingest_digest(work_dir, contract, meta_audit, doc_structure, pdf_results, aux_results, all_tables, glossary)

    # Write early honest `incomplete` result.json only if no verified final result.json exists yet
    early_result = build_early_result_json(contract, parse_summary, issues, doc_structure, meta_audit)
    atomic_write_json(work_dir / "early_result.json", early_result)
    out_res = out_dir / "result.json"
    if not out_res.is_file() or not overrides:
        atomic_write_json(out_res, early_result)

    _st, footer = update_run_state(work_dir, turn_hint=args.turn_hint)
    summary_lines = [
        f"INGEST_OK case_id={contract['case_id']} mode={contract['mode']} shape={contract['shape']} parse={parse_status}",
        f"DECK_OUT={contract['filenames'].get('deck')} talk_script={contract['talk_script_requested']} template={pathlib.Path(inputs['template']).name if inputs['template'] else 'none'} starting={pathlib.Path(inputs['starting_deck']).name if inputs['starting_deck'] else 'none'}",
        f"PDFS={len(pdf_results)} pages={sum(r.get('page_count',0) for r in pdf_results)} figs={len(all_figures)} crops={sum(1 for f in all_figures if f.get('crop_file'))} tables={len(all_tables)} eqs={len(all_equations)} ocr={any_ocr}",
        f"META_AUDIT verdict={meta_audit['verdict']} declared={meta_audit.get('declared_domain')} detected={meta_audit.get('detected_domains')}",
        f"TOOLS renderer={env_info['office_renderer_available']} fc_match={env_info['font_discovery_available']} tesseract={env_info['tools']['tesseract']['available']} tier1_missing={[k for k,v in env_info['python_packages']['tier1_required'].items() if not v]}",
        f"ISSUES missing={len(issues['missing_material'])} indet={len(issues['indeterminable'])} exec_fail={len(issues['execution_failed'])}",
        f"DIGEST={digest_path}",
        f"ARTIFACTS {work_dir}/{{probe,contract_resolved,pages,document_structure,metadata_audit,method_glossary}}.json early={out_res}",
    ]
    sys.stdout.write(format_bounded_stdout(summary_lines, footer))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
