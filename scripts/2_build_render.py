#!/usr/bin/env python3
"""Stage 3/4 CLI: build (Create) or surgically edit (Edit) an editable PPTX,
repack deterministically, validate Tier-0 OPC/OOXML against the input baseline,
render PPTX -> PDF -> zero-padded preview/slide-{i:02d}.png, and audit visuals.

Invoked via:
  PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/2_build_render.py" --work /app/work --stage /app/work/build_v1
"""

from __future__ import annotations

import argparse
import pathlib
import re
import sys
import zipfile
from typing import Any

# Guard against PYTHONSAFEPATH=1 / -P
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))

from p2s_lib import atomic_write_json, atomic_write_text, make_issue, read_json, sha256_bytes, sha256_file  # noqa: E402
from p2s_lib.opc_validate import A_NS, diff_opc_violations, validate_opc_package  # noqa: E402
from p2s_lib.runtime import format_bounded_stdout, update_run_state  # noqa: E402
from p2s_lib.verify_checks import VALID_ATTRIBUTIONS, VALID_EVIDENCE_TYPES  # noqa: E402


def _natural_key(path: pathlib.Path) -> list[Any]:
    return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", path.name)]


def _load_edit_patch(work_dir: pathlib.Path, explicit_patch: pathlib.Path | None) -> dict[str, Any]:
    """Load edit_patch.json or merge edit_patch_part*.json in natural filename order."""
    if explicit_patch and explicit_patch.is_file():
        return read_json(explicit_patch, {}) or {}
    parts = sorted(work_dir.glob("edit_patch_part*.json"), key=_natural_key)
    if (work_dir / "edit_patch.json").is_file() and not parts:
        return read_json(work_dir / "edit_patch.json", {}) or {}
    merged: dict[str, Any] = {
        "schema_version": "p2s.edit_patch.v2",
        "mode": "edit",
        "locked_slide_ids": [],
        "text_edits": [],
        "table_edits": [],
        "chart_edits": [],
        "notes_edits": [],
        "image_replacements": [],
        "insert_slides": [],
        "delete_slide_ids": [],
        "reorder_slides": [],
        "evidence_updates": [],
    }
    list_keys = (
        "locked_slide_ids",
        "text_edits",
        "table_edits",
        "chart_edits",
        "notes_edits",
        "image_replacements",
        "insert_slides",
        "delete_slide_ids",
        "evidence_updates",
    )
    for pf in parts:
        pdata = read_json(pf, {}) or {}
        if not isinstance(pdata, dict):
            continue
        for lk in list_keys:
            if isinstance(pdata.get(lk), list):
                merged[lk].extend(pdata[lk])
        if isinstance(pdata.get("reorder_slides"), list) and pdata["reorder_slides"]:
            merged["reorder_slides"] = list(pdata["reorder_slides"])
        if "untouched_by_default" in pdata:
            merged["untouched_by_default"] = bool(pdata["untouched_by_default"])
    return merged


def _index_media_sha256(pptx_path: pathlib.Path) -> dict[str, str]:
    """Return {sha256_hex: 'ppt/media/...'} for all embedded media parts inside a PPTX."""
    out: dict[str, str] = {}
    if not pptx_path.is_file():
        return out
    with zipfile.ZipFile(pptx_path, "r") as zf:
        for nm in sorted(zf.namelist()):
            if nm.startswith("ppt/media/") and not nm.endswith("/"):
                digest = sha256_bytes(zf.read(nm))
                out.setdefault(digest, nm)
    return out


def _index_starting_deck(prs: Any) -> dict[str, Any]:
    """Produce a compact immutable slide_id + shape_path index for Surgical Edit planning."""
    slides_idx: list[dict[str, Any]] = []

    def _walk(shapes: Any, prefix: list[int]) -> list[dict[str, Any]]:
        items: list[dict[str, Any]] = []
        for sh in shapes:
            spath = [*prefix, int(sh.shape_id)]
            entry: dict[str, Any] = {
                "shape_path": spath,
                "name": sh.name,
                "shape_type": int(sh.shape_type) if sh.shape_type is not None else -1,
            }
            if hasattr(sh, "shapes"):
                entry["kind"] = "group"
                entry["children"] = _walk(sh.shapes, spath)
            elif sh.has_table:
                tbl = sh.table
                nrows, ncols = len(tbl.rows), len(tbl.columns)
                merged_cells = []
                preview_rows = []
                for r in range(nrows):
                    prow = []
                    for c in range(ncols):
                        tc = tbl.cell(r, c)._tc
                        hm = (tc.get("hMerge") or "").lower() in ("1", "true")
                        vm = (tc.get("vMerge") or "").lower() in ("1", "true")
                        if hm or vm:
                            merged_cells.append([r, c])
                            prow.append("<MERGED>")
                        else:
                            prow.append(tbl.cell(r, c).text_frame.text.strip()[:60])
                    preview_rows.append(prow)
                entry["kind"] = "table"
                entry["rows"] = nrows
                entry["cols"] = ncols
                entry["merged_continuations"] = merged_cells
                entry["preview"] = preview_rows[:8]
            elif sh.has_chart:
                entry["kind"] = "chart"
                try:
                    ch = sh.chart
                    entry["has_title"] = bool(ch.has_title)
                    if ch.has_title:
                        entry["title"] = ch.chart_title.text_frame.text.strip()[:120]
                    entry["series_count"] = len(ch.series)
                    cats: list[str] = []
                    if ch.plots:
                        try:
                            cats = [str(c.label) for c in ch.plots[0].categories]
                        except Exception:  # noqa: BLE001
                            cats = []
                    entry["categories"] = cats[:20]
                    sers: list[dict[str, Any]] = []
                    for si, ser in enumerate(ch.series):
                        try:
                            vals = [v for v in ser.values]
                        except Exception:  # noqa: BLE001
                            vals = []
                        sers.append({"series_index": si, "name": str(ser.name or f"Series {si + 1}"), "values": vals[:20]})
                    entry["series"] = sers[:8]
                except Exception:  # noqa: BLE001
                    entry["series_count"] = 0
            elif sh.shape_type == 13:
                entry["kind"] = "picture"
            elif sh.has_text_frame:
                entry["kind"] = "text"
                p_entries = []
                for pi, p in enumerate(sh.text_frame.paragraphs):
                    if not p.text.strip():
                        continue
                    hlinks = []
                    for r_el in p._p.findall(f"{{{A_NS}}}r"):
                        hl = r_el.find(f"{{{A_NS}}}rPr/{{{A_NS}}}hlinkClick")
                        if hl is not None:
                            t_el = r_el.find(f"{{{A_NS}}}t")
                            if t_el is not None and t_el.text:
                                hlinks.append(t_el.text)
                    p_info: dict[str, Any] = {"idx": pi, "text": p.text[:220], "run_count": len(p.runs)}
                    if hlinks:
                        p_info["hyperlink_spans"] = hlinks
                    p_entries.append(p_info)
                entry["paragraphs"] = p_entries
            else:
                entry["kind"] = "other"
            items.append(entry)
        return items

    for idx, sl in enumerate(prs.slides, 1):
        has_notes = bool(sl.has_notes_slide)
        notes_preview = ""
        if has_notes and sl.notes_slide.notes_text_frame is not None:
            notes_preview = sl.notes_slide.notes_text_frame.text.strip()[:200]
        slides_idx.append(
            {
                "slide_index": idx,
                "slide_id": int(sl.slide_id),
                "layout_name": sl.slide_layout.name,
                "has_notes_slide": has_notes,
                "notes_preview": notes_preview,
                "shapes": _walk(sl.shapes, []),
            }
        )
    return {"schema_version": "p2s.starting_deck_index.v2", "slide_count": len(slides_idx), "slides": slides_idx}


def _write_edit_digest(work_dir: pathlib.Path, sd_idx: dict[str, Any], locked_indices: list[int]) -> pathlib.Path:
    """Write compact single-read work/edit_digest.md so Surgical Edit never needs XML unzipping."""
    locked_set = set(int(x) for x in locked_indices)
    locked_sids = [sl["slide_id"] for sl in sd_idx.get("slides", []) if sl["slide_index"] in locked_set]
    lines: list[str] = [
        "# Surgical Edit Digest (Single-Read Patch Reference)",
        "",
        "## Exact Patch Rules (Do NOT unzip .pptx or read scripts/p2s_lib/*.py)",
        f"- `locked_slide_ids`: `{locked_sids}` (locked 1-based indices `{sorted(locked_set)}` - NEVER edit or delete).",
        "- `text_edits`: pass full substring `old_str` -> `new_str` (segment-map automatically bridges split runs; keep `[HLINK: ...]` text outside `old_str` unless `allow_hlink_merge: true`).",
        "- `table_edits`: use `slide_id`, `shape_path`, `row`, `col`, `old_str`, `new_str` (never target `<MERGED>` cells).",
        "- `chart_edits`: use `slide_id`, `shape_path`, `series_index`, `values`, `categories`, `series_name` (syncs XML + embedded `.xlsx` automatically).",
        "- `notes_edits`: `[{\"slide_id\": ID, \"slide_index\": N, \"notes\": {\"transition\": ..., \"emphasis\": ..., \"backup_qa\": ..., \"pacing_sec\": 55}}]`.",
        "- `evidence_updates`: accepts `slide_id` (preferred!) OR post-edit `slide_index`, and AUTO-HYDRATES `block_id`/`figure_id`/`table_id`/`quote_hint` from `pages.json` inside `3_verify.py`!",
        "- Completeness check: update EVERY affected cell in modified table rows (e.g. BOTH primary accuracy AND latency/secondary metrics), keep visible slide/table values 100% consistent with speaker notes, and resolve or delete any non-locked legacy placeholder/preliminary slides (e.g. 'Preliminary Topic' or off-domain filler) to match `target_slide_count`.",
        "- Contract & finalize: `3_verify.py` auto-populates top-level `output_contract` fields and writes `output/result.json` — do NOT write ad-hoc post-verify `fill_contract.py` scripts.",
        "",
    ]

    def _fmt_shapes(shapes: list[dict[str, Any]], indent: str = "  ") -> None:
        for sh in shapes:
            kind = sh.get("kind")
            sp = sh.get("shape_path")
            nm = sh.get("name", "")
            if kind == "group":
                lines.append(f"{indent}- GROUP `shape_path={sp}` ({nm})")
                _fmt_shapes(sh.get("children") or [], indent + "  ")
            elif kind == "text":
                lines.append(f"{indent}- TEXT `shape_path={sp}` ({nm}):")
                for p in sh.get("paragraphs") or []:
                    hl = f" [HLINK: {p['hyperlink_spans']}]" if p.get("hyperlink_spans") else ""
                    lines.append(f"{indent}  - p[{p['idx']}] (runs={p['run_count']}){hl}: `{p['text']}`")
            elif kind == "table":
                lines.append(f"{indent}- TABLE `shape_path={sp}` ({sh.get('rows')}x{sh.get('cols')}, merged={sh.get('merged_continuations')}):")
                for ri, row in enumerate(sh.get("preview") or []):
                    lines.append(f"{indent}  - row {ri}: `{row}`")
            elif kind == "chart":
                lines.append(
                    f"{indent}- CHART `shape_path={sp}` title=`{sh.get('title', '')}` categories=`{sh.get('categories')}` series=`{sh.get('series')}`"
                )
            else:
                lines.append(f"{indent}- {str(kind).upper()} `shape_path={sp}` ({nm})")

    for sl in sd_idx.get("slides", []):
        tag = " [LOCKED - DO NOT EDIT OR DELETE]" if sl["slide_index"] in locked_set else ""
        lines.append(f"## Slide {sl['slide_index']} (slide_id={sl['slide_id']}, layout=`{sl.get('layout_name')}`){tag}")
        if sl.get("notes_preview"):
            lines.append(f"  - existing_notes: `{sl['notes_preview']}`")
        _fmt_shapes(sl.get("shapes") or [])
        lines.append("")

    out_p = work_dir / "edit_digest.md"
    atomic_write_text(out_p, "\n".join(lines))
    return out_p


def _pptx_visual_digest(pptx_path: pathlib.Path) -> str:
    """Hash all PPTX visual parts (excluding notesSlides and docProps) for safe --skip-render reuse."""
    import hashlib

    h = hashlib.sha256()
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            for nm in sorted(zf.namelist()):
                if nm.startswith(("ppt/notesSlides/", "docProps/")):
                    continue
                h.update(nm.encode("utf-8", errors="ignore"))
                h.update(b"\x00")
                h.update(zf.read(nm))
    except Exception:  # noqa: BLE001
        return ""
    return h.hexdigest()


def _try_reuse_prior_render(
    work_dir: pathlib.Path,
    stage_dir: pathlib.Path,
    out_pptx: pathlib.Path,
    pdf_filename: str,
    visual_digest: str,
) -> dict[str, Any] | None:
    """When --skip-render is used for notes/evidence-only updates, reuse matching valid PDF/PNG."""
    import shutil

    if not visual_digest:
        return None
    cands: list[pathlib.Path] = [stage_dir]
    for bv in sorted(work_dir.glob("build_v*"), key=_natural_key, reverse=True):
        if bv.is_dir() and bv.resolve() != stage_dir.resolve():
            cands.append(bv.resolve())
    for cand in cands:
        rr = read_json(cand / "render_record.json", None)
        if not isinstance(rr, dict) or rr.get("render_status") != "ok":
            continue
        cpdf = cand / pdf_filename
        cprev = cand / "preview"
        if not (cpdf.is_file() and cpdf.read_bytes()[:5] == b"%PDF-" and cprev.is_dir()):
            continue
        pngs = sorted(cprev.glob("slide-*.png"), key=_natural_key)
        expected_n = int(rr.get("slide_count") or 0)
        if expected_n <= 0 or len(pngs) != expected_n:
            continue
        prior_vdig = str(rr.get("visual_digest") or "")
        if not prior_vdig and cand.resolve() != stage_dir.resolve() and (cand / out_pptx.name).is_file():
            prior_vdig = _pptx_visual_digest(cand / out_pptx.name)
        if prior_vdig != visual_digest:
            continue
        if cand.resolve() != stage_dir.resolve():
            shutil.copy2(str(cpdf), str(stage_dir / pdf_filename))
            dst_prev = stage_dir / "preview"
            dst_prev.mkdir(parents=True, exist_ok=True)
            for old_p in dst_prev.glob("slide-*.png"):
                old_p.unlink()
            for sp in pngs:
                shutil.copy2(str(sp), str(dst_prev / sp.name))
            cs_src = cand / "contact_sheet.png"
            if cs_src.is_file():
                shutil.copy2(str(cs_src), str(stage_dir / "contact_sheet.png"))
        reused = dict(rr)
        reused["pptx_sha256"] = sha256_file(out_pptx)
        reused["visual_digest"] = visual_digest
        reused["reused_render_from"] = cand.name
        return reused
    return None


def _resolve_stage_dir(work_dir: pathlib.Path, explicit_stage: str | None, *, render_only: bool) -> pathlib.Path:
    if explicit_stage:
        return pathlib.Path(explicit_stage).resolve()
    existing = sorted(work_dir.glob("build_v*"), key=_natural_key)
    if render_only and existing:
        return existing[-1].resolve()
    return (work_dir / "build_v1").resolve()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Stage 3/4 PPTX builder (Create & Surgical Edit), OPC validator, and LibreOffice render auditor."
    )
    parser.add_argument("--work", default="/app/work", help="Working scratch directory from Stage 1.")
    parser.add_argument("--stage", default=None, help="Staging output directory (default: <work>/build_v1).")
    parser.add_argument(
        "--mode",
        choices=("auto", "create", "edit"),
        default="auto",
        help="Execution mode (default: auto from contract_resolved.json / starting_deck).",
    )
    parser.add_argument("--plan", default=None, help="Explicit slide_plan.json path (Create mode).")
    parser.add_argument("--patch", default=None, help="Explicit edit_patch.json path (Edit mode).")
    parser.add_argument("--template", default=None, help="Optional override path for template or starting deck.")
    parser.add_argument("--aspect-ratio", default="16:9", help="Fallback canvas ratio when no template is supplied.")
    parser.add_argument("--skip-render", action="store_true", help="Skip LibreOffice PDF/PNG rendering.")
    parser.add_argument("--render-only", action="store_true", help="Re-render existing staged PPTX without rebuilding.")
    parser.add_argument("--slides", default=None, help="Optional comma-separated 1-based slide indices for targeted focus.")
    parser.add_argument("--profile-template-only", action="store_true", help="Write template_profile.json / starting_deck_index.json and exit.")
    parser.add_argument("--turn-hint", type=int, default=None, help="Estimated LLM turn count for .run_state.json.")
    parser.add_argument("--repair-round", type=int, default=0, help="Visual/content repair round index (0 = initial build).")
    args = parser.parse_args(argv)

    raw_cli = list(argv) if argv is not None else list(sys.argv[1:])
    work_dir = pathlib.Path(args.work).resolve()
    stage_dir = _resolve_stage_dir(work_dir, args.stage, render_only=args.render_only)
    work_dir.mkdir(parents=True, exist_ok=True)
    stage_dir.mkdir(parents=True, exist_ok=True)
    eq_dir = stage_dir / "_eq"

    probe = read_json(work_dir / "probe.json", {}) or {}
    contract = read_json(work_dir / "contract_resolved.json", {}) or {}
    inputs = probe.get("inputs") or {}

    filenames = contract.get("filenames") or {}
    deck_filename = str(filenames.get("deck") or "presentation.pptx")
    pdf_filename = str(filenames.get("pdf") or pathlib.Path(deck_filename).with_suffix(".pdf").name)
    out_pptx = stage_dir / deck_filename
    out_pdf = stage_dir / pdf_filename

    mode = args.mode
    if mode == "auto":
        cm = str(contract.get("mode") or "auto").lower()
        if cm in ("create", "edit"):
            mode = cm
        else:
            mode = "edit" if inputs.get("starting_deck") else "create"

    # Guard optional Tier-1 imports cleanly so missing packages never dump raw tracebacks
    try:
        from pptx import Presentation

        from p2s_lib.ooxml_core import (
            delete_slides,
            normalize_deck_input,
            profile_template_layouts,
            repack_pptx_deterministic,
        )
        from p2s_lib.ooxml_edit import (
            apply_edit_patch,
            audit_and_patch_chart,
            audit_smartart_dual,
            build_slide_from_spec,
            detect_dark_template,
            hydrate_slide_plan,
            write_talk_script_md,
        )
        from p2s_lib.render_audit import build_repro_manifest, render_and_audit_deck
    except ImportError as exc:
        err_payload = {
            "schema_version": "p2s.build_error.v2",
            "status": "failed",
            "reason": "missing_dependency",
            "detail": str(exc),
            "issue": make_issue("BLD-DEP", "execution_failed", "missing_dependency", "2_build_render.py", str(exc)),
        }
        atomic_write_json(stage_dir / "build_error.json", err_payload)
        atomic_write_text(work_dir / "latest_stage.txt", str(stage_dir) + "\n")
        _st, footer = update_run_state(work_dir, turn_hint=args.turn_hint, repair_round=args.repair_round)
        sys.stdout.write(
            format_bounded_stdout(
                [
                    "BUILD_STATUS=failed reason=missing_dependency",
                    f"DETAIL={exc}",
                    f"ERROR_FILE={stage_dir / 'build_error.json'}",
                ],
                footer,
            )
        )
        return 0

    src_deck_str = args.template or (inputs.get("starting_deck") if mode == "edit" else inputs.get("template"))
    src_deck_path = pathlib.Path(src_deck_str) if src_deck_str else None
    norm_dir = work_dir / "_norm_decks"

    # Handle --profile-template-only fast inspection path for Stage 2 LLM planning
    if args.profile_template_only:
        norm_path, norm_info = normalize_deck_input(src_deck_path, norm_dir, aspect_ratio=args.aspect_ratio)
        if norm_path is None:
            atomic_write_json(
                work_dir / "template_profile.json",
                {"status": "failed", "normalization": norm_info},
            )
            _st, footer = update_run_state(work_dir, turn_hint=args.turn_hint)
            sys.stdout.write(format_bounded_stdout([f"PROFILE_STATUS=failed info={norm_info}"], footer))
            return 0
        prs_p = Presentation(str(norm_path))
        prof = profile_template_layouts(prs_p)
        prof["dark_theme"] = detect_dark_template(prs_p)
        prof["normalization"] = norm_info
        prof["example_slide_count"] = len(prs_p.slides)
        atomic_write_json(work_dir / "template_profile.json", prof)
        lines = [
            f"PROFILE_STATUS=ok mode={mode} canvas={prof['aspect_ratio']} layouts={len(prof['layouts'])} dark={prof['dark_theme']} slides={len(prs_p.slides)}",
        ]
        if mode == "edit" or inputs.get("starting_deck"):
            sd_str = args.template or inputs.get("starting_deck")
            sd_norm, _ = normalize_deck_input(pathlib.Path(sd_str), norm_dir, aspect_ratio=args.aspect_ratio) if sd_str else (norm_path, norm_info)
            if sd_norm and sd_norm.is_file():
                sd_idx = _index_starting_deck(Presentation(str(sd_norm)))
                atomic_write_json(work_dir / "starting_deck_index.json", sd_idx)
                locked_idx = [int(x) for x in (contract.get("locked_slides") or []) if str(x).isdigit()]
                ed_digest = _write_edit_digest(work_dir, sd_idx, locked_idx)
                lines.append(f"STARTING_DECK_INDEX={work_dir / 'starting_deck_index.json'} slides={sd_idx['slide_count']}")
                lines.append(f"EDIT_DIGEST={ed_digest}")
        _st, footer = update_run_state(work_dir, turn_hint=args.turn_hint)
        sys.stdout.write(format_bounded_stdout(lines, footer))
        return 0

    norm_path: pathlib.Path | None = None
    norm_info: dict[str, Any] = {"action": "render_only"}
    baseline_opc: dict[str, Any] | None = read_json(stage_dir / "baseline_opc.json", None)
    diff_report: dict[str, Any] | None = read_json(stage_dir / "diff_report.json", None)
    slide_roles: dict[int, str] = {}
    canvas_info: dict[str, Any] = {}
    talk_script_path: pathlib.Path | None = None
    build_meta_slides: list[dict[str, Any]] = []
    build_issues: list[dict[str, Any]] = []
    plan_schema_warns: list[str] = []

    if not args.render_only:
        if mode == "edit" and (src_deck_path is None or not src_deck_path.is_file()):
            err_payload = {
                "schema_version": "p2s.build_error.v2",
                "status": "failed",
                "reason": "missing_starting_deck",
                "detail": "Edit mode requested but no starting_deck file was found.",
                "issue": make_issue("BLD-NO-START", "missing_material", "file_absent", "starting_deck", "Edit mode requires a starting deck"),
            }
            atomic_write_json(stage_dir / "build_error.json", err_payload)
            atomic_write_text(work_dir / "latest_stage.txt", str(stage_dir) + "\n")
            _st, footer = update_run_state(work_dir, turn_hint=args.turn_hint, repair_round=args.repair_round)
            sys.stdout.write(format_bounded_stdout(["BUILD_STATUS=failed reason=missing_starting_deck"], footer))
            return 0

        norm_path, norm_info = normalize_deck_input(src_deck_path, norm_dir, aspect_ratio=args.aspect_ratio)
        if norm_path is None or not norm_path.is_file():
            err_payload = {
                "schema_version": "p2s.build_error.v2",
                "status": "failed",
                "reason": "deck_normalization_failed",
                "detail": str(norm_info),
                "issue": make_issue("BLD-NORM", "execution_failed", "conversion_failed", str(src_deck_path), str(norm_info)),
            }
            atomic_write_json(stage_dir / "build_error.json", err_payload)
            atomic_write_text(work_dir / "latest_stage.txt", str(stage_dir) + "\n")
            _st, footer = update_run_state(work_dir, turn_hint=args.turn_hint, repair_round=args.repair_round)
            sys.stdout.write(format_bounded_stdout([f"BUILD_STATUS=failed reason=deck_normalization_failed info={norm_info}"], footer))
            return 0

        # Baseline OPC scan on normalized input deck so pre-existing quirks become T2-09 (not T1-03!)
        baseline_opc = validate_opc_package(norm_path, allow_template_main=True)
        atomic_write_json(stage_dir / "baseline_opc.json", baseline_opc)

        prs = Presentation(str(norm_path))
        canvas_info = profile_template_layouts(prs)
        dark_theme = detect_dark_template(prs)
        canvas_info["dark_theme"] = dark_theme
        canvas_info["normalization"] = norm_info
        atomic_write_json(work_dir / "template_profile.json", canvas_info)

        if mode == "create":
            # Transactionally remove all example slides shipped inside the template
            existing_ids = {s.slide_id for s in prs.slides}
            if existing_ids:
                delete_slides(prs, existing_ids)

            explicit_plan = pathlib.Path(args.plan).resolve() if args.plan else None
            plan = hydrate_slide_plan(work_dir, explicit_plan=explicit_plan)
            slides_spec = list(plan.get("slides") or [])
            bad_et = 0
            bad_at = 0
            for _sl in slides_spec:
                for _ev in _sl.get("evidence_items") or []:
                    if str(_ev.get("evidence_type") or "") not in VALID_EVIDENCE_TYPES:
                        bad_et += 1
                    if str(_ev.get("attribution") or "") not in VALID_ATTRIBUTIONS:
                        bad_at += 1
            if bad_et or bad_at:
                plan_schema_warns.append(
                    f"PLAN_SCHEMA_WARN invalid_evidence_type={bad_et} invalid_attribution={bad_at} "
                    f"(valid evidence_type: {'|'.join(sorted(VALID_EVIDENCE_TYPES))}; attribution: {'|'.join(sorted(VALID_ATTRIBUTIONS))})"
                )
            if not slides_spec:
                err_payload = {
                    "schema_version": "p2s.build_error.v2",
                    "status": "failed",
                    "reason": "empty_slide_plan",
                    "detail": "No slides found in slide_plan.json / slide_plan_part*.json.",
                    "issue": make_issue("BLD-NO-PLAN", "execution_failed", "invalid_plan", "slide_plan.json", "Empty or missing slide plan"),
                }
                atomic_write_json(stage_dir / "build_error.json", err_payload)
                atomic_write_text(work_dir / "latest_stage.txt", str(stage_dir) + "\n")
                _st, footer = update_run_state(work_dir, turn_hint=args.turn_hint, repair_round=args.repair_round)
                sys.stdout.write(format_bounded_stdout(["BUILD_STATUS=failed reason=empty_slide_plan"], footer))
                return 0

            for sl_spec in slides_spec:
                sidx = int(sl_spec.get("slide_index", len(prs.slides) + 1))
                slide_roles[sidx] = str(sl_spec.get("slide_role", "method"))
                _sl_obj, smeta = build_slide_from_spec(
                    prs,
                    canvas_info,
                    sl_spec,
                    dark_theme=dark_theme,
                    eq_dir=eq_dir,
                )
                build_meta_slides.append(smeta)
                if smeta.get("notes_placeholder_missing"):
                    build_issues.append(
                        make_issue(
                            f"BLD-NOTES-S{sidx}",
                            "execution_failed",
                            "notes_placeholder_missing",
                            f"slide {sidx}",
                            "Template notesMaster lacked a body text frame for speaker notes",
                        )
                    )

            prs.save(str(out_pptx))
            repack_pptx_deterministic(out_pptx)

            # Map embedded ppt/media/* hashes back onto hydrated_plan.json for self-contained evidence_map.json
            media_by_sha = _index_media_sha256(out_pptx)
            for sl_spec, smeta in zip(slides_spec, build_meta_slides):
                placed = smeta.get("placed_images") or []
                for pinfo in placed:
                    emb_sha = pinfo.get("embedded_sha256")
                    if emb_sha and emb_sha in media_by_sha:
                        pinfo["media_part"] = media_by_sha[emb_sha]
                sl_spec["placed_images"] = placed
                sl_spec["slide_id"] = smeta.get("slide_id")
                sl_spec["layout_idx"] = smeta.get("layout_idx")
                sl_spec["notes_placeholder_missing"] = bool(smeta.get("notes_placeholder_missing"))
                for ev in sl_spec.get("evidence_items") or []:
                    csha = ev.get("crop_sha256")
                    if csha and csha in media_by_sha:
                        ev["media_part"] = media_by_sha[csha]
                    elif csha:
                        for pinfo in placed:
                            if pinfo.get("orig_sha256") == csha and pinfo.get("media_part"):
                                ev["media_part"] = pinfo["media_part"]
                                ev["embedded_sha256"] = pinfo.get("embedded_sha256")
                                break

            plan["mode"] = "create"
            plan["normalization"] = norm_info
            plan["media_sha256_index"] = media_by_sha
            atomic_write_json(stage_dir / "hydrated_plan.json", plan)

            if contract.get("talk_script_requested"):
                ts_name = str(filenames.get("talk_script") or "talk_script.md")
                talk_script_path = stage_dir / ts_name
                write_talk_script_md(plan, talk_script_path)

        else:  # Surgical Edit mode
            sd_idx = _index_starting_deck(prs)
            atomic_write_json(work_dir / "starting_deck_index.json", sd_idx)
            explicit_patch = pathlib.Path(args.patch).resolve() if args.patch else None
            patch = _load_edit_patch(work_dir, explicit_patch)
            locked_indices = [int(x) for x in (contract.get("locked_slides") or []) if str(x).isdigit()]
            diff_report = apply_edit_patch(
                prs,
                patch,
                locked_slide_indices=locked_indices,
                eq_dir=eq_dir,
            )
            diff_report["normalization"] = norm_info
            diff_report["orig_starting_deck"] = str(norm_path)

            # Audit ALL surviving native charts for dual-store consistency
            all_chart_audits: list[dict[str, Any]] = []
            for s_pos, sl in enumerate(prs.slides, 1):
                for sh in sl.shapes:
                    if sh.has_chart:
                        ca = audit_and_patch_chart(sh, None)
                        ca["slide_index"] = s_pos
                        ca["slide_id"] = int(sl.slide_id)
                        ca["shape_id"] = int(sh.shape_id)
                        all_chart_audits.append(ca)
            diff_report["all_chart_audits"] = all_chart_audits

            prs.save(str(out_pptx))
            repack_pptx_deterministic(out_pptx)

            diff_report["smartart_audit"] = audit_smartart_dual(out_pptx)
            diff_report["output_pptx_sha256"] = sha256_file(out_pptx)
            diff_report["media_sha256_index"] = _index_media_sha256(out_pptx)
            atomic_write_json(stage_dir / "diff_report.json", diff_report)
    else:
        if not out_pptx.is_file():
            _st, footer = update_run_state(work_dir, turn_hint=args.turn_hint, repair_round=args.repair_round)
            sys.stdout.write(format_bounded_stdout([f"BUILD_STATUS=failed reason=missing_staged_pptx path={out_pptx}"], footer))
            return 0
        prs_r = Presentation(str(out_pptx))
        canvas_info = profile_template_layouts(prs_r)
        if mode == "edit" and diff_report and diff_report.get("orig_starting_deck"):
            cand = pathlib.Path(diff_report["orig_starting_deck"])
            if cand.is_file():
                norm_path = cand
        hplan = read_json(stage_dir / "hydrated_plan.json", {}) or {}
        for sl_spec in hplan.get("slides") or []:
            slide_roles[int(sl_spec.get("slide_index", 1))] = str(sl_spec.get("slide_role", "method"))

    # Remove stale build_error.json if this build succeeded
    stale_err = stage_dir / "build_error.json"
    if stale_err.is_file():
        stale_err.unlink()

    # Tier-0 OPC/OOXML structural validation + baseline diff
    output_opc = validate_opc_package(out_pptx, allow_template_main=False)
    opc_diff = diff_opc_violations(baseline_opc, output_opc)
    opc_report = {
        "schema_version": "p2s.opc_report.v2",
        "output": output_opc,
        "diff": opc_diff,
    }
    atomic_write_json(stage_dir / "opc_report.json", opc_report)

    # Render PPTX -> PDF -> zero-padded PNGs + split absdiff audit (RV1-01!)
    untouched_ids = list((diff_report or {}).get("untouched_slide_ids") or []) if mode == "edit" else None
    orig_deck_for_diff = norm_path if (mode == "edit" and norm_path and norm_path.is_file()) else None
    cur_state = read_json(work_dir / ".run_state.json", {}) or {}
    est_elapsed = int(cur_state.get("elapsed_s") or 0)
    cur_vdig = _pptx_visual_digest(out_pptx)
    reused_rec = (
        _try_reuse_prior_render(work_dir, stage_dir, out_pptx, pdf_filename, cur_vdig)
        if args.skip_render
        else None
    )
    if reused_rec is not None:
        render_rec = reused_rec
    else:
        render_rec = render_and_audit_deck(
            out_pptx,
            stage_dir,
            pdf_filename=pdf_filename,
            font_matches=probe.get("font_matches") or {},
            orig_starting_deck=orig_deck_for_diff,
            untouched_slide_ids=untouched_ids,
            slide_roles=slide_roles,
            skip_render=args.skip_render,
            empty_ref_cache_dir=work_dir / "_empty_layout_cache",
            orig_ref_cache_dir=work_dir / "_orig_deck_cache",
            skip_orig_render=(est_elapsed >= 720),
        )
        render_rec["visual_digest"] = cur_vdig
    if args.slides:
        render_rec["focus_slides_arg"] = args.slides
    atomic_write_json(stage_dir / "render_record.json", render_rec)

    # Runtime reproducibility manifest
    repro = build_repro_manifest(
        probe,
        {**contract, "mode": mode},
        out_pptx,
        out_pdf if render_rec.get("pdf_magic_ok") else None,
        stage_dir,
        raw_cli,
        canvas_info,
    )
    atomic_write_json(stage_dir / "repro_manifest.json", repro)

    # Persist build summary + latest_stage pointer
    build_summary = {
        "schema_version": "p2s.build_summary.v2",
        "mode": mode,
        "stage_dir": str(stage_dir),
        "deck_file": out_pptx.name,
        "deck_sha256": render_rec["pptx_sha256"],
        "slide_count": render_rec["slide_count"],
        "pdf_file": render_rec.get("pdf_file"),
        "talk_script_file": talk_script_path.name if talk_script_path else None,
        "repair_round": args.repair_round,
        "normalization": norm_info,
        "opc_new_violations": opc_diff["new_count"],
        "opc_preexisting_violations": opc_diff["preexisting_count"],
        "render_status": render_rec["render_status"],
        "build_issues": build_issues,
    }
    atomic_write_json(stage_dir / "build_summary.json", build_summary)
    atomic_write_text(work_dir / "latest_stage.txt", str(stage_dir) + "\n")

    _st, footer = update_run_state(
        work_dir,
        first_pptx_saved=True,
        turn_hint=args.turn_hint,
        repair_round=args.repair_round,
    )

    lines = [
        f"BUILD_STATUS=ok mode={mode} slides={render_rec['slide_count']} pptx={out_pptx.name} sha256={render_rec['pptx_sha256'][:12]}",
        f"OPC new={opc_diff['new_count']} preexisting={opc_diff['preexisting_count']} ok={opc_diff['ok']}",
        f"RENDER status={render_rec['render_status']} backend={render_rec.get('renderer_backend')} pdf_pages={render_rec['pdf_page_count']} pngs={render_rec['png_count']} blank={render_rec['blank_frame_slides']} pres_fail={render_rec['preservation_fail_slides']}",
        f"TEXT cjk_ret={render_rec['cjk_retention_ratio']} tofu={render_rec['tofu_hits']} sym_bullets={len(render_rec['bullet_symbol_font_risks'])}",
    ]
    if diff_report:
        lines.append(
            f"EDIT applied={len(diff_report['applied_ops'])} blocked={len(diff_report['blocked_ops'])} untouched={len(diff_report['untouched_slide_ids'])} locked_viol={diff_report['locked_violations']}"
        )
    if talk_script_path:
        lines.append(f"TALK_SCRIPT={talk_script_path.name}")
    if render_rec.get("contact_sheet"):
        lines.append(f"CONTACT_SHEET={stage_dir / render_rec['contact_sheet']}")
    for pw in plan_schema_warns:
        lines.append(pw)
    overlaps_total = sum(s["overlap_count"] for s in render_rec["slides"])
    overflows_total = sum(s["overflow_count"] for s in render_rec["slides"])
    lines.append(f"GEOM overlaps={overlaps_total} overflows={overflows_total} stage={stage_dir}")
    sys.stdout.write(format_bounded_stdout(lines, footer))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
