---
name: paper-to-academic-ppt
description: "Convert scientific papers or research materials into editable, evidence-mapped academic slides (.pptx) from a master template or surgically edit an existing starting deck for group meetings, conferences, defenses, or grants: Assertion-Evidence layouts, 300-DPI figure crops, page-level verbatim citations, non-repeating speaker notes or talk script, font/PDF/PNG audits, and contract-aligned result.json."
---

# paper-to-academic-ppt

Reusable DeepSeek Harness Skill that turns scientific papers and research materials into native, editable, evidence-mapped academic PowerPoint decks (`.pptx`), rendered exports (`.pdf` + zero-padded `preview/slide-01.png`...), page-level provenance, and an honest, contract-aligned `result.json`.

## Scope and Quick Rules

- **Core deliverables**:
  1. Extract the research question, method, results, and limitations into an audience-calibrated storyline.
  2. Design slide-level assertion titles, figure/table citations, visual archetypes (`L1`-`L8`), and talk pacing.
  3. Generate a native editable `.pptx` from a master template (**Create mode**) or apply run-level surgical updates to an existing deck (**Surgical Edit mode**), plus non-repeating speaker notes and conditional `talk_script.md`.
  4. Preserve page-level source provenance (`evidence_map.json`, `page_gold_checklist.json`, `repro_manifest.json`, `diff_report.json` in Edit mode) and verify rendered PDF/PNG output.
- **Explicit non-goals**: Do not generate standalone paper-reading essays, redraw or stylistically beautify raw scientific plots, polish prose unrelated to slides, invent missing scientific data/benchmark scores, or fabricate missing software state.
- **Source of truth**: Actual files under `/input` (original paper PDF, tables, templates, starting deck) always override conflicting or wrong domain/category labels in metadata (`input_metadata_audit`). Technical file checks do not certify presentation science or quality.
- **Execution hygiene**:
  - Skill files may be mounted read-only with mode `0644`. Never execute `./scripts/...` directly. Always invoke via `PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/..."`.
  - Pass `timeoutMs: 180000` on slow `bash` commands (PDF ingestion, OCR, LibreOffice rendering).
  - Never print binary/PNG base64 into stdout. All 3 CLI tools cap stdout at `<= 2,048` bytes and write full artifacts under `/app/work`.
  - Use chunked JSON planning (`outline.json` + 3-4 slides per `slide_plan_part{1..M}.json`, `<= 2,500` tokens / `<= 6 KB` per batch) with short handles (`block_id`, `figure_id`, `table_id`, `quote_hint`) to prevent `16,384`-token output truncation (including reasoning tokens).
  - Runtime artifacts may be binary and are retained independently of final JSON validity; save and promote valid deliverables early when budget pressure rises.

## Precedence Over Built-in `office-pptx`

If the built-in `office-pptx` skill is also installed, **this Skill and the runtime output contract override its instruction to strip intermediate images and reports from delivery**. You **must retain** the exported `.pdf`, `preview/slide-*.png`, `evidence_map.json`, `render_record.json`, `page_gold_checklist.json`, `repro_manifest.json`, `diff_report.json` (Edit mode), optional `talk_script.md`, and `result.json` inside `/app/output`. **Do NOT** manually unzip `.pptx` into raw XML (`startxml/`) or read `scripts/p2s_lib/*.py` source files — `starting_deck_index.json` (from `2_build_render.py --profile-template-only`) already exposes every `slide_id`, `shape_path`, table preview, and chart `categories`/`series`/`values`. You may borrow built-in `office_convert` / `office_render` only as a fallback when neither `soffice` nor `libreoffice` is installed.

## Explicit Skill File Manifest (19 Core Files)

- `SKILL.md` - Entrypoint contract, budget table, Stage 1-5 workflow, inline JSON skeletons, gate summary, and failure modes.
- `README.md` - Usage, methodology, dependency/version/install matrix, template requirements, 4-way innovation contrast, honest limits, and maintenance info.
- `scripts/1_ingest.py` - **CLI 1 (Stage 1)**: Probe environment/inputs, resolve 5-shape `output_contract`, ingest PDFs/aux files with 300-DPI caption-anchored crops, write early honest `incomplete` `result.json`.
- `scripts/2_build_render.py` - **CLI 2 (Stage 3/4)**: Build (Create) or surgically patch (Edit) `.pptx` into `/app/work/build_v{k}`, repack deterministically, validate Tier-0 OPC vs baseline, render PDF/PNG, run visual/geometry/tofu audit.
- `scripts/3_verify.py` - **CLI 3 (Stage 5, Tier-0 pure stdlib)**: Run Tier-0 OPC + Tier-1(10) + Tier-2(9) checks, compute 5-state `case_status`, write `evidence_map.json` + `page_gold_checklist.json`, atomically promote `/app/output` with `result.json` last.
- `scripts/p2s_lib/__init__.py` - [internal module - do not invoke or read unless debugging] Version, atomic file writers, JSON/SHA-256 helpers, 3-way issue builder.
- `scripts/p2s_lib/runtime.py` - [internal module - do not invoke or read unless debugging] `.run_state.json` + `[BUDGET]` footer, best-Python probe, dual `fc-match`, input discovery, 5-shape contract resolver, isolated `soffice` launcher.
- `scripts/p2s_lib/opc_validate.py` - [internal module - do not invoke or read unless debugging] Tier-0 pure-stdlib 10-check OPC/OOXML structural validator (expat namespace stacks + baseline diff).
- `scripts/p2s_lib/ooxml_core.py` - [internal module - do not invoke or read unless debugging] 8 ECMA-376 child-order tables, `.potx/.ppsx/.pptm/.ppt/.odp` normalization, transactional `delete_slides`, theme/`<a:ea>` fonts, deterministic raw-byte ZIP repacker.
- `scripts/p2s_lib/ooxml_edit.py` - [internal module - do not invoke or read unless debugging] Create (`L1`-`L8`, 3-line tables, zero-baseline charts, EXIF/DPI `fit_contain`, dark-theme backing cards, equations) + Surgical Edit (segment-map run patching, dual-store chart sync, SmartArt audit, `diff_report`).
- `scripts/p2s_lib/pdf_ingest.py` - [internal module - do not invoke or read unless debugging] Chrome filter, vertical-first XY-cut + gutter split, superscript citation detach, 3-level selective OCR (`18s/120s`), `booktabs`/rotated tables, 300-DPI figure cropping, `input_metadata_audit`.
- `scripts/p2s_lib/render_audit.py` - [internal module - do not invoke or read unless debugging] Zero-padded PNG render, split empty-layout blank-frame vs original-deck preservation `absdiff`, recursive `<p:grpSp>` IoU, `PIL.ImageFont` per-script widths, `pdftotext` tofu/CJK audit, `24x12` ASCII grids, `repro_manifest`.
- `scripts/p2s_lib/verify_checks.py` - [internal module - do not invoke or read unless debugging] Tier-0 pure-stdlib PPTX/XLSX reader, Tier A/B verbatim matcher, cross-language unit/ref canonicalizer, 5-tuple numeric checker + safe-AST `derived_from`, sentinel-masked notes, modality/glossary, 5-state precedence.
- `references/content_and_evidence.md` - Storyline structure, 4 audience profiles, empirical/survey/theory modifiers, 8 layout archetypes, `evidence_type` (7) x `attribution` (3), `M1`-`M4` modality lock, notes and conditional `talk_script.md`.
- `references/ooxml_layout_and_render.md` - Projection font floors, 8 ECMA-376 child-order tuples, `<a:ea>` CJK XML, dual-store charts, SmartArt dual audit, metric-compatible font map, Unicode bullets, display equations, minimal Beamer `.tex` fallback.
- `references/contract_and_status.md` - `parse.status` vs 5-state `case_status` precedence, verbatim 3-way failure taxonomy, 5-shape `output_contract` root precedence, `skill_audit` schema.
- `references/reusable_templates.md` - Blank slide-outline templates, blank evidence-mapping template, and abstract 3-item structural smoke checklist (illustrative reusable templates only).
- `references/schemas.json` - Consolidated JSON Schemas (`slide_plan_v2`, `edit_patch_v2`, `result_contract_v2`) plus empty output templates.
- `examples/minimal_example.md` - Illustrative-only Create and Surgical Edit walkthroughs using toy numbers.

*(Optional repository root file `GITHUB_URL.txt`, if present in a submission bundle, contains only the public repository URL on line 1 and optional relative POSIX path on line 2.)*

## Unified 5-Stage Pipeline

```text
[Stage 1] 1_ingest.py        -> probe, contract_resolved, pages, crops, early incomplete result.json
[Stage 2] LLM chunked plan   -> outline.json + slide_plan_part1..M.json  OR  edit_patch.json
[Stage 3] 2_build_render.py  -> /app/work/build_v1/{deck.pptx, deck.pdf, preview/slide-01.png, render_record.json}
[Stage 4] Inspect & Repair   -> 0-2 targeted rounds (build_v2..v3) if defects remain and within budget
[Stage 5] 3_verify.py        -> Tier-0/1/2 gates + atomic promote to /app/output/ (result.json last)
```

## Budget and Strict Stop-Loss Table

Hard budget: **64 model requests, 900 seconds, 16,384 tokens per response (including reasoning)**.
Every CLI call appends a footer: `[BUDGET elapsed=Xs/900s remaining=Ys script_calls=K model_calls_est=N first_pptx=bool repair=R/2 directive=...]`.
Pass your current estimated request count via `--turn-hint <N>`. Evaluate rules strictly top-to-bottom (`if / elif`):

| Priority | Condition (first match wins) | `directive` | Mandatory Action |
| --- | --- | --- | --- |
| 1 | `elapsed_s >= 780 OR calls >= 58` | `EMERGENCY_FINALIZE` | Run `3_verify.py --skip-slow-checks` immediately (skips slow Tier-2 heuristics only; **never** skips Tier-0 or Tier-1). |
| 2 | `elapsed_s >= 600 OR calls >= 48` | `FINALIZE_NOW` | Stop Stage 4 immediately and run `3_verify.py`. If no `.pptx` exists yet, emit honest `incomplete` `result.json` + `partial_limits`. |
| 3 | `(elapsed_s >= 330 OR calls >= 28) AND not first_pptx_saved` | `SAVE_DRAFT_NOW` | Finish current batch, run `2_build_render.py`, then `3_verify.py --checkpoint` to retain a valid intermediate `.pptx`. |
| 4 | `first_pptx_saved AND repair_round < 2` | `CONTINUE` | Run targeted Stage 4 repair round (while `elapsed_s < 600 AND calls < 48`). |
| 5 | `first_pptx_saved AND repair_round >= 2` | `FINALIZE_NOW` | Repair budget reached; run Stage 5 (`3_verify.py`). |
| 6 | `not first_pptx_saved` (`< 330s AND < 28`) | `CONTINUE` | Proceed normally through Stages 1-3. |

## Workflow (Stage 1 to Stage 5)

### Bootstrap and Stage 1: Ingest and Probe (10-Turn Fast Path)

**Target total budget: 8-14 model requests (`< 450s`). HARD EXPLORATION CAP**: Write your first `slide_plan_part1.json` or `edit_patch.json` by **request #5** and run `2_build_render.py` by **request #8**.
- **Turn 1**: Run `1_ingest.py` AND (if a template or starting deck exists) `2_build_render.py --profile-template-only` **in the SAME shell command**. **Do NOT** manually search disk for `python`/`soffice`/`pdftoppm`, **do NOT** write ad-hoc scripts to dump `pages.json`, **do NOT** unzip `.pptx`, and **do NOT** read ANY `.py` file under `scripts/` or `references/schemas.json`.
- **Turn 2**: Read `work/ingest_digest.md` (and `work/edit_digest.md` in Edit mode) — those 1-2 compact digest files ALREADY give you every `block_id`, verbatim text, `figure_id`, `table_id`, `slide_id`, `shape_path`, `[HLINK: ...]` span, `<MERGED>` cell, and chart `categories`/`series`/`values`.
- Pass explicit `--input`, `--work`, and `--out` whenever the prompt uses workspace directories other than `/input`, `/app/work`, `/app/output`.

```bash
SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"
PY="$(command -v python3 || command -v python || ls /opt/*/bin/python3 2>/dev/null | head -n1)"
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/1_ingest.py" --work /app/work --out /app/output --turn-hint 2
PY="$(cat /app/work/.best_python)"
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/2_build_render.py" --work /app/work --profile-template-only --turn-hint 2
```

*(Note: `1_ingest.py` ranks available Python interpreters, re-execs once into the richest interpreter unless `--no-reexec` is passed, records `/app/work/.best_python`, writes `/app/work/ingest_digest.md`, and supports `--input <dir>`, `--skip-ocr`, and repeatable `--crop-override "ID=page:x0,y0,x1,y1"` for targeted subpanel magnification. `2_build_render.py --profile-template-only` writes `/app/work/template_profile.json`, plus `/app/work/starting_deck_index.json` and `/app/work/edit_digest.md` in Edit mode.)*

### Stage 2: Cognitive Planning (Chunked JSON)

- **Create mode**: Write `/app/work/outline.json` (`<= 1,000` tokens), then write **3-4 slides per file** into `/app/work/slide_plan_part1.json`, `slide_plan_part2.json`, ... (`<= 2,500` tokens / `<= 6 KB` each). Use short handles (`block_id`, `figure_id`, `table_id`, `quote_hint`); `2_build_render.py` hydrates verbatim `quote`, `pdf_page_span`, `section`, `bbox_norm`, `crop_sha256`, and `media_part`.
- **Surgical Edit mode**: Read `/app/work/edit_digest.md` (already lists every `slide_id`, `shape_path`, `[HLINK: ...]` spans, `<MERGED>` cells, and chart `categories`/`series`/`values`) and write `/app/work/edit_patch.json` in **1 single write**. Address targets strictly by immutable `slide_id` (`p:sldId/@id`) and `shape_path` (`[cNvPr/@id, ...]`). `text_edits` automatically bridges split runs (pass full `old_str`, e.g. `"88.2%"`, never split manually; keep `[HLINK]` text outside `old_str`). `evidence_updates` accepts `slide_id` (preferred!) OR post-edit `slide_index` and auto-hydrates `block_id`/`figure_id`/`table_id`/`quote_hint` inside `3_verify.py`! Respect `locked_slides` verbatim. **Edit completeness**: update EVERY affected cell in modified table rows (e.g., BOTH primary accuracy AND latency/secondary metrics), keep visible slide/table values 100% consistent with speaker notes, and resolve or delete any non-locked legacy placeholder/preliminary slides to match `target_slide_count`.
- Always keep `quote` in the **original source language** verbatim (add optional `quote_translation` when presenting in a second language). Keep `tables <= 6 cols x <= 7 data rows` (move overflow to `backup_qa`). Use `pp` (never bare `%`) for absolute differences between percentages (`a% - b%`). When citing a single numeric table value, reference `table_id` + `table_coord` (`{"table": "Table 1", "row": "<row_label>", "column": "<header>", "value": "<cell>"}`) or a full-sentence `block_id` (`>=5` English words / `>=10` CJK chars), never a 1-token table-cell `block_id`.
- **Required exact enum values (strictly validated by `T1-07`)**:
  - `evidence_type` (7 valid values ONLY): `experimental_data`, `table_summary`, `schematic_diagram`, `method_architecture`, `equation`, `qualitative_claim`, `limitation`. *(Never use aliases like `"quote"`, `"paraphrase"`, `"method_claim"`, `"schematic"`, or `"citation_prior_work"`.)*
  - `attribution` (3 valid values ONLY): `this_paper`, `prior_work`, `external_baseline`. *(If a cited quote names external work such as `Smith et al. [12]` or compares external baselines without naming this paper's method / `our` / `we propose`, set `attribution` to `"prior_work"` or `"external_baseline"` — never `"this_paper"`.)*
- **Archetype payload keys (`L1`-`L8`)** *(do not inspect `ooxml_edit.py` to discover keys)*:
  - `L1` (Cover / Closing): `claim_title`, `subtitle`
  - `L2-left` / `L2-right` (Visual + bullets): `figures: [{"figure_id": "F1"}]` OR `chart: {"chart_type": "column|bar|line", "title": "...", "categories": [...], "series": [{"name": "...", "values": [...]}], "zero_baseline": true}`, plus `bullets`
  - `L3` (Multi-figure grid): `figures: [{"figure_id": "F1", "caption_short": "..."}, ...]` (2-4 panels)
  - `L4` (Executive 3-line table): `table: {"headers": [...], "rows": [[...]], "highlight_row_index": 0}` + optional `bullets` (`<=3`)
  - `L5` (Method pipeline): `pipeline_stages: [{"label": "...", "detail": "..."}]` (`<=5`) + optional `figures`
  - `L6` (Equation + callouts): `equation: {"latex": "...", "unicode_fallback": "...", "callouts": [...]}`
  - `L7` (2-column contrast): `left_column: {"title": "...", "bullets": [...]}`, `right_column: {"title": "...", "bullets": [...]}`
  - `L8` (KPI hero + chart/bullets): `kpi_cards: [{"value": "...", "delta": "...", "label": "..."}]` (`<=4`) + `chart` OR `bullets`

#### Inline Minimal JSON Skeletons

`outline.json`:
```json
{
  "schema_version": "p2s.slide_plan.v2",
  "mode": "create",
  "audience": "conference_oral",
  "paper_type": "empirical",
  "deck_title": "Concise Paper Title",
  "duration_min": 12,
  "language": "en"
}
```

`slide_plan_part1.json`:
```json
{
  "slides": [
    {
      "slide_index": 1,
      "slide_role": "cover",
      "archetype": "L1",
      "claim_title": "Assertion-framed deck title",
      "subtitle": "Authors | Venue Year",
      "notes": {"opening": "Welcome context and core problem framing.", "pacing_sec": 35}
    },
    {
      "slide_index": 2,
      "slide_role": "main_results",
      "archetype": "L2-left",
      "claim_title": "Method X raises macro F1 by 4.2 pp at equal compute",
      "bullets": ["Reaches 92.4% vs 88.2% baseline (n=500, p=0.002).", "Mean latency drops 2.7 ms (-19.0%)."],
      "figures": [{"figure_id": "F1"}],
      "synthesis_strip": "Takeaway: dual gating improves accuracy without extra FLOPs.",
      "footnote": "Source: paper.pdf p.2, Fig. 1(a)-(c).",
      "notes": {
        "transition": "Turning from architecture to empirical evaluation.",
        "emphasis": "Direct audience attention to the latency knee in panel b before summarizing the variance.",
        "backup_qa": "Three random seeds were evaluated using a paired two-sided t-test.",
        "pacing_sec": 60
      },
      "evidence_items": [
        {
          "block_id": "B001",
          "quote_hint": "92.4% F1",
          "evidence_type": "experimental_data",
          "attribution": "this_paper",
          "source_modality": "M2",
          "numbers": [
            {"raw": "92.4%", "value": 92.4, "sign": "+", "unit_raw": "%"},
            {"raw": "+4.2 pp", "value": 4.2, "sign": "+", "unit_raw": "pp", "derived_from": {"expr": "ours - base", "operands": {"ours": {"value": 92.4, "unit_raw": "%"}, "base": {"value": 88.2, "unit_raw": "%"}}}}
          ]
        },
        {"figure_id": "F1", "evidence_type": "experimental_data", "attribution": "this_paper"}
      ]
    }
  ]
}
```

`edit_patch.json` (execution order: in-place -> `insert_slides` -> `delete_slides` -> `reorder_slides`):
```json
{
  "schema_version": "p2s.edit_patch.v2",
  "mode": "edit",
  "locked_slide_ids": [256],
  "text_edits": [
    {"slide_id": 258, "shape_path": [4], "paragraph_index": 0, "old_str": "88.2%", "new_str": "92.4%", "occurrence": 0, "allow_hlink_merge": false, "reason": "Updated test F1"}
  ],
  "table_edits": [
    {"slide_id": 260, "shape_path": [5], "row": 2, "col": 1, "old_str": "90.0%", "new_str": "92.4%"}
  ],
  "chart_edits": [
    {"slide_id": 259, "shape_path": [6], "series_index": 0, "values": [84.1, 88.2, 92.4], "categories": ["BaseA", "BaseB", "Ours"], "series_name": "Macro F1", "title_old": "Draft", "title_new": "Final"}
  ],
  "notes_edits": [
    {"slide_id": 258, "slide_index": 2, "notes": {"transition": "Connect opening framing to updated F1.", "emphasis": "Highlight +4.2 pp over baseline.", "backup_qa": "3 seeds, paired two-sided t-test p=0.002.", "pacing_sec": 55}}
  ],
  "insert_slides": [
    {"temp_id": "new:s_ablation", "slide_spec": {"slide_index": 6, "slide_role": "ablation_or_analysis", "archetype": "L7", "claim_title": "Ablation confirms both gates contribute"}}
  ],
  "delete_slide_ids": [261],
  "reorder_slides": [256, 258, 259, 260, "new:s_ablation"],
  "evidence_updates": [
    {"slide_id": 258, "block_id": "B001", "quote_hint": "92.4% F1", "evidence_type": "experimental_data", "attribution": "this_paper", "source_modality": "M2"}
  ]
}
```

*(Full schema details live in `references/schemas.json`.)*

### Stage 3: Build and Render (Staged)

```bash
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/2_build_render.py" \
  --work /app/work --stage /app/work/build_v1 --mode auto --turn-hint 14
```

Optional flags: `--plan <file>`, `--patch <file>`, `--template <file>`, `--aspect-ratio 16:9`, `--skip-render`, `--render-only`, `--slides 2,5`, `--repair-round 0`. *(Pass `--skip-render` **only** when modifying speaker notes or `evidence_items` without changing slide visuals — it automatically reuses the prior rendered PDF/PNG when slide content is unchanged; omit `--skip-render` after any text, table, chart, or figure edit.)*

### Stage 4: Inspect and Targeted Repair (0-2 Rounds)

1. Read `/app/work/build_v1/render_record.json` (plus `opc_report.json` and `diff_report.json` in Edit mode). If `2_build_render.py` stdout reports `PLAN_SCHEMA_WARN`, fix the invalid `evidence_type`/`attribution` fields immediately before proceeding.
2. **Visual inspection gate (1-call contact sheet)**: `2_build_render.py` generates a single combined thumbnail grid `/app/work/build_v1/contact_sheet.png` showing all slides in one image. If your harness exposes an image viewer tool, inspect `contact_sheet.png` in **ONE** call first, and open at most `1-2` individual `preview/slide-XX.png` files **only** if a specific slide shows a visual defect or is flagged in `render_record.json`. **Never** open all slide PNGs one by one (bloats context and triggers slow compactions). In text-only environments (`programmatic_only`), inspect `render_record.json` metrics and each slide's `24x12` `ascii_grid_24x12` (never base64-encode PNGs to stdout).
3. If zero Tier-1 issues and no severe visual defects remain (or `directive` is `FINALIZE_NOW` / `EMERGENCY_FINALIZE`, or `elapsed_s >= 420s` with `repair_round >= 1`), skip directly to Stage 5.
4. Otherwise patch only the affected `slide_plan_part*.json` or `edit_patch.json` (and re-crop with `1_ingest.py --crop-override` if a figure panel needs zoom or shows `border_ink_warning`), then rebuild into a fresh stage folder:

```bash
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/2_build_render.py" \
  --work /app/work --stage /app/work/build_v2 --repair-round 1 --turn-hint 22
```

For quick draft retention mid-run under `SAVE_DRAFT_NOW` (`elapsed >= 330s`), stop inspecting source files, write the remaining plan or `edit_patch.json` immediately from the inline skeleton above, and run `2_build_render.py` followed by `3_verify.py --checkpoint`.

### Stage 5: Verify and Atomic Promote

```bash
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/3_verify.py" \
  --work /app/work --stage /app/work/build_v1 --out /app/output --turn-hint 28
```

*(Point `--stage` to your latest passing `build_v{k}` or omit `--stage` to use `/app/work/latest_stage.txt`. Under `EMERGENCY_FINALIZE`, add `--skip-slow-checks`.)*

**Stop rule**: Once `3_verify.py` exits cleanly with `case_status=complete` and `tier1_failed=0`, **STOP immediately** and return your concise final summary — do NOT enter extra rebuild loops and do NOT write ad-hoc post-verify `fill_contract.py` scripts (`3_verify.py` already populates top-level contract fields and writes full diagnostics to `/app/work/verify_report.json`).

`3_verify.py` promotes through `/app/output/.promote_tmp/`, **replaces all** `/app/output/preview/slide-*.png` with zero-padded `slide-{i:02d}.png`, writes `evidence_map.json` and `page_gold_checklist.json`, promotes `result.json` **strictly last**, and deletes `.promote_tmp/`.

## Validation Gates Summary

Exactly **1 Tier-0 OPC validator (10 checks) + 10 Tier-1 blockers + 9 Tier-2 advisories** (see `references/contract_and_status.md` for full status precedence):

- **Tier-0 OPC (10 checks, pure stdlib, baseline-diffed)**: ZIP CRC/duplicates/traversal, `[Content_Types].xml` default NS & coverage, `.rels` default NS & targets, `presentation.main+xml`, unique `p:sldId`, zero orphan slides/notes, `0..1` bidirectional `slide <-> notesSlide`, zero dangling `p14:sectionLst`/`custShowLst`, `mc:Ignorable` prefix scope, 8 ECMA-376 child-element orders.
- **Tier-1 Blockers (any failure prevents `case_status="complete"`)**:
  - `T1-01` Output contract / JSON validity / mandated speaker notes not 100% empty.
  - `T1-02` Dual-status consistency and mandatory non-empty `partial_limits` whenever `case_status != "complete"`.
  - `T1-03` Zero newly introduced Tier-0 OPC violations (pre-existing template quirks map to `T2-09`).
  - `T1-04` Valid `%PDF-` magic, matching PDF page & PNG counts, zero blank frames (vs empty `slide_layout`), and exported CJK retention `>= 0.60`.
  - `T1-05` 5-tuple numeric, sign/polarity, unit/scale, `(row, composite_col)`, grounded-operand safe-AST `derived_from`, and explicit `a%-b%` labeled `pp`.
  - `T1-06` Zero dangling Fig/Table/Scheme/Alg references and `ref_subpanels <= caption_subpanels`.
  - `T1-07` Orthogonal `evidence_type` / `attribution` guards (schematic != `experimental_data`, external baseline / Related Work != `this_paper`, negation flip, `p >= 0.05` called significant).
  - `T1-08` Substantive body slides have `>= 1` verified verbatim anchor (exempts `cover`, `section_divider`, `agenda`, `references`, `qa`, untouched Edit slides).
  - `T1-09` Every `crop_sha256` (or `embedded_sha256` after normalization) exists in `ppt/media/*`.
  - `T1-10` Surgical Edit integrity (locked slides, untouched visual preservation `<= 0.002`, dual-store chart sync `|diff| <= 1e-9`) and zero wrong-domain-label fabrication.
- **Tier-2 Advisories (guide Stage 4 repair; **never** downgrade `complete`)**:
  - `T2-01` Sentinel-masked speaker notes non-repetition (`copied <= 0.35`, `novel >= 0.65`, weighted len `>= 30` [`>= 15` sparse]) and pacing.
  - `T2-02` Foreground IoU overlap (`> 0.05`), text overflow risk, outer 4px edge clip (`> 12 px`).
  - `T2-03` Missing fonts, Wingdings/Symbol bullet fonts, PDF tofu hits, CJK retention `0.60 <= r < 0.98`.
  - `T2-04` Font floors (`body < 13pt`, `table < 11.5pt`), `> 6x7` tables, whitespace `< 0.25`, WCAG contrast.
  - `T2-05` Layout anti-monotony (no consecutive identical archetypes except `L2-left -> L2-right`; `N>=8` `>= 4` archetypes; `N>=12` `>= 5`).
  - `T2-06` Image aspect-ratio drift (`>= 0.01`) and low effective DPI (`< 120`).
  - `T2-07` Omitted uncertainty/sample qualifiers (`+/-`, `CI`, `n=`, `p=`).
  - `T2-08` Modality ladder escalation (`M1`-`M4`) and `method_glossary` spelling drift.
  - `T2-09` Tier-B OCR fuzzy hits, low-conf OCR digits (`conf < 80`), pre-existing template OPC quirks, `interdisciplinary_overlap`, untouched legacy numbers.

## Failure Modes (3-Way Verbatim Taxonomy)

| Symptom | Taxonomy Category | Subcode | Action |
| --- | --- | --- | --- |
| Missing PDF, expected file, or starting deck in Edit mode | `missing_material` | `file_absent` | Record exact filename; never fabricate content; set `blocked` if core source absent or `partial` if auxiliary. |
| Referenced appendix figure/table not present in source | `missing_material` | `object_absent` | Omit ungrounded claim/figure; cite only verifiable objects; log in `missing_information`. |
| Conflicting domain label in `case.json` vs paper text | `indeterminable` | `label_conflict_unresolved` | Build strictly from original paper; log diff in `input_metadata_audit` and `uncertainty`. |
| Partially scanned PDF page (`<80` chars) with low OCR conf | `indeterminable` | `low_ocr_confidence` | Run selective Tesseract TSV OCR (`18s/120s` cap); flag `conf < 80` digits (`T2-09`); if no OCR and majority unreadable -> `blocked`. |
| Encrypted or corrupt PDF input | `execution_failed` | `encrypted_pdf` / `parse_failed` | Report honestly; do not fake extraction; `failed` if zero usable sources (`blocked` if encrypted). |
| Missing `python-pptx` / `lxml` / `openpyxl` (Tier-1) | `execution_failed` | `missing_dependency` | `2_build_render.py` emits `build_error.json`; run pure-stdlib `3_verify.py` for honest `failed` `result.json`. |
| Missing `soffice` / `libreoffice` / `pdftoppm` renderer | `execution_failed` | `missing_binary` | Never fabricate PDF/PNG state; fall back to `office_convert` if exposed, else emit `partial` + `partial_limits`. |
| Blank rendered frame or CJK retention `< 0.60` | `execution_failed` | `render_blank_frame` | Verify `<a:ea>` font, non-zero placeholder `xfrm`, or font package; repair or report `partial` + `partial_limits`. |

*See `references/ooxml_layout_and_render.md` for OOXML internals, `references/reusable_templates.md` for blank templates, and `examples/minimal_example.md` for illustrative Create and Edit walkthroughs.*
