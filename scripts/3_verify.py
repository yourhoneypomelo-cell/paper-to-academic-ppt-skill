#!/usr/bin/env python3
"""Stage 5 CLI (Tier-0 pure Python stdlib): run Tier-0 OPC + Tier-1 (10) +
Tier-2 (9) verification gates, compute deterministic 5-state case_status,
write evidence_map.json & page_gold_checklist.json, atomically promote staged
artifacts via <out>/.promote_tmp/ (full-replacing preview/slide-*.png), and
promote result.json LAST.

Invoked via:
  PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/3_verify.py" --work /app/work --out /app/output
"""

from __future__ import annotations

import argparse
import os
import pathlib
import re
import shutil
import sys
from typing import Any

# Guard against PYTHONSAFEPATH=1 / -P
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))

from p2s_lib import atomic_write_json, read_json  # noqa: E402
from p2s_lib.runtime import format_bounded_stdout, update_run_state  # noqa: E402
from p2s_lib.verify_checks import run_full_verification  # noqa: E402


def _natural_key(path: pathlib.Path) -> list[Any]:
    return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", path.name)]


def _resolve_stage(work_dir: pathlib.Path, explicit_stage: str | None) -> pathlib.Path | None:
    if explicit_stage:
        p = pathlib.Path(explicit_stage).resolve()
        return p if p.is_dir() else None
    latest_ptr = work_dir / "latest_stage.txt"
    if latest_ptr.is_file():
        txt = latest_ptr.read_text(encoding="utf-8", errors="replace").strip()
        if txt and pathlib.Path(txt).is_dir():
            return pathlib.Path(txt).resolve()
    cands = sorted(work_dir.glob("build_v*"), key=_natural_key)
    return cands[-1].resolve() if cands else None


def _atomic_promote(
    out_dir: pathlib.Path,
    stage_dir: pathlib.Path | None,
    ver: dict[str, Any],
) -> list[str]:
    """Promote artifacts through <out>/.promote_tmp/, full-replacing preview/slide-*.png,
    writing result.json LAST, and cleaning .promote_tmp/ (R1-08 / RV1-11)."""
    out_dir.mkdir(parents=True, exist_ok=True)
    tmp_dir = out_dir / ".promote_tmp"
    if tmp_dir.exists():
        shutil.rmtree(tmp_dir, ignore_errors=True)
    tmp_dir.mkdir(parents=True, exist_ok=True)

    promoted: list[str] = []
    try:
        # 1. Stage binary & JSON companion artifacts inside .promote_tmp
        to_copy: list[tuple[pathlib.Path, str]] = []
        if stage_dir and stage_dir.is_dir():
            for fname in (
                ver.get("deck_file"),
                ver.get("pdf_file"),
                ver.get("talk_script_file"),
                "render_record.json",
                "repro_manifest.json",
                "diff_report.json",
                "opc_report.json",
            ):
                if fname and (stage_dir / fname).is_file():
                    to_copy.append((stage_dir / fname, fname))

        for src_p, dst_name in to_copy:
            tmp_p = tmp_dir / dst_name
            shutil.copy2(str(src_p), str(tmp_p))
            os.replace(str(tmp_p), str(out_dir / dst_name))
            promoted.append(dst_name)

        # 2. Full-replace preview/slide-*.png with exact zero-padded set from stage_dir/preview
        # (Guard: if stage used --skip-render and left no PNGs, preserve valid existing output PNGs rather than wiping!)
        stage_rr = read_json(stage_dir / "render_record.json", {}) if stage_dir else {}
        render_skipped = str((stage_rr or {}).get("render_status") or "") == "skipped"
        dst_prev = out_dir / "preview"
        src_prev = (stage_dir / "preview") if stage_dir else None
        raw_pngs = sorted(src_prev.glob("slide-*.png"), key=_natural_key) if (src_prev and src_prev.is_dir()) else []
        if raw_pngs:
            tmp_prev = tmp_dir / "preview"
            tmp_prev.mkdir(parents=True, exist_ok=True)
            new_names: list[str] = []
            for idx, sp in enumerate(raw_pngs, 1):
                zname = f"slide-{idx:02d}.png"
                shutil.copy2(str(sp), str(tmp_prev / zname))
                new_names.append(zname)
            dst_prev.mkdir(parents=True, exist_ok=True)
            # Remove ALL prior slide-*.png (prevents stale slide-07..12 or unpadded slide-1..9!)
            for old_png in dst_prev.glob("slide-*.png"):
                if old_png.name not in new_names:
                    old_png.unlink()
            for zname in new_names:
                os.replace(str(tmp_prev / zname), str(dst_prev / zname))
            promoted.append(f"preview/({len(new_names)} pngs)")
        elif dst_prev.is_dir() and not render_skipped:
            for old_png in dst_prev.glob("slide-*.png"):
                old_png.unlink()

        # 3. Write evidence_map.json & page_gold_checklist.json via .promote_tmp
        for jname, payload in (
            ("evidence_map.json", ver["evidence_map"]),
            ("page_gold_checklist.json", ver["page_gold_checklist"]),
        ):
            tp = tmp_dir / jname
            atomic_write_json(tp, payload)
            os.replace(str(tp), str(out_dir / jname))
            promoted.append(jname)

        # 4. Promote result.json STRICTLY LAST (atomic os.replace)
        res_tmp = tmp_dir / "result.json"
        atomic_write_json(res_tmp, ver["result_json"])
        os.replace(str(res_tmp), str(out_dir / "result.json"))
        promoted.append("result.json")
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    return promoted


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Stage 5 pure-stdlib verifier: Tier-0 OPC, Tier-1(10)/Tier-2(9) gates, and atomic promote."
    )
    parser.add_argument("--work", default="/app/work", help="Working scratch directory from Stage 1.")
    parser.add_argument("--stage", default=None, help="Staging build directory (default: latest build_v*).")
    parser.add_argument("--out", default=None, help="Final output directory for atomic promotion (default: contract out_dir or /app/output).")
    parser.add_argument(
        "--checkpoint",
        action="store_true",
        help="Write intermediate honest incomplete checkpoint without clearing future repair state.",
    )
    parser.add_argument(
        "--skip-slow-checks",
        action="store_true",
        help="Emergency mode: skip slow Tier-2 heuristics (fuzzy OCR/edit-dist). NEVER skips Tier-0 or Tier-1!",
    )
    parser.add_argument("--turn-hint", type=int, default=None, help="Estimated LLM turn count for .run_state.json.")
    args = parser.parse_args(argv)

    work_dir = pathlib.Path(args.work).resolve()
    work_dir.mkdir(parents=True, exist_ok=True)
    stage_dir = _resolve_stage(work_dir, args.stage)

    contract = read_json(work_dir / "contract_resolved.json", {"case_id": "UNKNOWN_CASE", "fields": {}, "filenames": {"deck": "presentation.pptx", "pdf": "presentation.pdf"}}) or {}
    out_dir = pathlib.Path(args.out or contract.get("out_dir") or "/app/output").resolve()
    probe = read_json(work_dir / "probe.json", {}) or {}
    pages_doc = read_json(work_dir / "pages.json", {}) or {}
    doc_structure = read_json(work_dir / "document_structure.json", {}) or {}
    metadata_audit = read_json(work_dir / "metadata_audit.json", {"status": "label_absent_or_generic"}) or {}
    glossary_doc = read_json(work_dir / "method_glossary.json", [])
    if isinstance(glossary_doc, dict):
        glossary = list(glossary_doc.get("terms") or [])
    elif isinstance(glossary_doc, list):
        glossary = [str(x) for x in glossary_doc]
    else:
        glossary = []

    early_res = read_json(work_dir / "early_result.json", None)
    if early_res is None:
        early_res = read_json(out_dir / "result.json", {}) or {}
    early_audit = early_res.get("skill_audit") or {}
    early_issues = read_json(work_dir / "stage1_issues.json", None)
    if early_issues is None:
        early_issues = early_audit.get("issues_by_taxonomy") or {
            "missing_material": [],
            "indeterminable": [],
            "execution_failed": [],
        }
    parse_summary = read_json(work_dir / "parse_summary.json", None)
    if parse_summary is None:
        parse_summary = early_audit.get("parse") or {"status": "ok" if pages_doc.get("pdfs") else "failed", "files": [], "ocr_used": False, "encrypted_files": []}

    ver = run_full_verification(
        work_dir=work_dir,
        stage_dir=stage_dir,
        contract=contract,
        probe=probe,
        pages_doc=pages_doc,
        doc_structure=doc_structure,
        metadata_audit=metadata_audit,
        glossary=glossary,
        early_issues=early_issues,
        parse_summary=parse_summary,
        is_checkpoint=args.checkpoint,
        skip_slow_checks=args.skip_slow_checks,
    )

    # Persist full gate diagnostics in work/verify_report.json so repair rounds see every blocker in 1 read
    atomic_write_json(
        work_dir / "verify_report.json",
        {
            "case_status": ver["case_status"],
            "mapped_status": ver["mapped_status"],
            "opc_diff": ver["opc_diff"],
            "tier1_blockers": ver["tier1_blockers"],
            "tier2_advisories": ver["tier2_advisories"],
            "out_dir": str(out_dir),
        },
    )

    promoted = _atomic_promote(out_dir, stage_dir, ver)
    _st, footer = update_run_state(work_dir, turn_hint=args.turn_hint)

    t1 = ver["tier1_blockers"]
    t2 = ver["tier2_advisories"]
    lines = [
        f"VERIFY_STATUS case_status={ver['case_status']} contract_status={ver['mapped_status']} opc_new={ver['opc_diff'].get('new_count', 0)}",
        f"GATES tier1_failed={len(t1)} tier2_flagged={len(t2)} checkpoint={args.checkpoint} skip_slow={args.skip_slow_checks}",
        f"PROMOTED {', '.join(promoted)}",
    ]
    for b in t1[:5]:
        lines.append(f"T1 {b['code']}: {b['detail'][:160]}")
    for a in t2[:3]:
        lines.append(f"T2 {a['code']}: {a['detail'][:140]}")
    sys.stdout.write(format_bounded_stdout(lines, footer))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
