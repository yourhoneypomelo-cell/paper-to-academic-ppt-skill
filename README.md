# paper-to-academic-ppt (DeepSeek Harness Skill)

A reusable, evidence-grounded DeepSeek Harness Skill for converting scientific papers and research materials into native, editable academic PowerPoint presentations (`.pptx`), rendered exports (`.pdf` and zero-padded `preview/slide-01.png`...), page-level source provenance (`evidence_map.json`), slide-level gold checklists (`page_gold_checklist.json`), reproducibility manifests (`repro_manifest.json`), and contract-aligned dual-status `result.json`.

## 1. Quick Start

All scripts are invoked via an explicit Python interpreter with bytecode disabled (`-B`) so the Skill directory can be mounted read-only (`0644`):

```bash
SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"
PY="$(command -v python3 || command -v python)"

# Stage 1: Probe environment, resolve output_contract, extract text/tables/300-DPI figure crops
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/1_ingest.py" \
  --input /input --work /app/work --out /app/output --turn-hint 3
PY="$(cat /app/work/.best_python)"

# Optional Stage 1b: Profile master template layouts or starting-deck slide_id/shape_path map
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/2_build_render.py" \
  --work /app/work --profile-template-only --turn-hint 4

# Stage 2: Write chunked outline.json + slide_plan_part{1..M}.json (Create) OR edit_patch.json (Edit)

# Stage 3: Build/edit staged PPTX, repack deterministically, run Tier-0 OPC + LibreOffice render audit
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/2_build_render.py" \
  --work /app/work --stage /app/work/build_v1 --mode auto --turn-hint 14

# Stage 4 (optional 0-2 rounds): Targeted fix into build_v2 / build_v3 (+ optional --crop-override)

# Stage 5: Tier-0/1/2 verification and atomic promotion to /app/output (result.json written last)
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/3_verify.py" \
  --work /app/work --stage /app/work/build_v1 --out /app/output --turn-hint 28
```

Windows PowerShell equivalent replaces the environment assignment with `$env:PYTHONDONTWRITEBYTECODE='1'; & $PY -B ...`.

## 2. Methodology

The Skill separates **LLM cognitive design** (scientific storyline, assertion titles, audience adaptation, non-repeating speaker notes, visual judgment) from **deterministic Python verification and OOXML mechanics**:

1. **Layout-aware PDF ingestion (`1_ingest.py`)**: Filters repeating headers/footers, narrow-strip margin line numbers, and rotated preprint stamps into `chrome`; performs vertical-first recursive XY-cut with gutter line splitting (never `pdftotext -layout`); detaches numeric superscript citations while preserving math/unit exponents (`x^2`, `m^2`, `10^-3`, `R^2`); runs 3-level selective Tesseract TSV OCR capped at `18s/page, 120s total`; extracts caption-anchored 300-DPI vector/raster figure crops with a 2px border-ink test; and audits input domain metadata (`consistent | interdisciplinary_overlap | conflict_detected | label_absent_or_generic`).
2. **Chunked cognitive planning (`references/content_and_evidence.md`)**: Adapts slide pacing and depth across 4 audience profiles (`group_meeting`, `conference_oral`, `thesis_defense`, `grant_cross_disc`) and 3 paper types (`empirical`, `survey`, `theory`). Uses Assertion-Evidence titles, 8 visual archetypes (`L1`-`L8`) with anti-monotony rules, executive 3-line tables (`<= 6 cols x <= 7 data rows`), and short handles hydrated deterministically in Stage 3 to stay inside `16,384` response tokens (including reasoning).
3. **Dual-mode OOXML engine (`2_build_render.py`)**:
   - *Create mode*: Normalizes `.potx/.ppsx/.pptm/.potm/.ppsm/.ppt/.odp` (stripping `vbaProject.bin`, its `<Override>`, and `.rels` entry), transactionally removes template example slides, enforces 8 ECMA-376 child-element order maps, writes explicit `<a:latin>`/`<a:ea>`/`<a:cs>` font elements, strips default `python-pptx` table striping, sets zero baseline on non-negative bar/column charts, applies EXIF transpose + anisotropic DPI normalization in `fit_contain`, adds white backing cards on dark masters, and repacks ZIP archives deterministically at raw-byte level (including embedded `.xlsx` timestamps).
   - *Surgical Edit mode*: Applies changes in strict 4-step order (in-place -> `insert_slides` with `temp_id` aliases -> transactional `delete_slides` cleaning `p14:sectionLst`, `p:custShowLst`, `hlinksldjump`, and `notesSlide` back-rels -> `reorder_slides`). Uses segment-map split-run replacement protecting `<a:fld>`, `<a:br>`, OMML, and `<a:hlinkClick>`; guards `hMerge`/`vMerge` continuation cells; patches chart `<c:numCache>`, `<c:strCache>`, and embedded `.xlsx` in place (never `Chart.replace_data()`); and emits `diff_report.json` with dual SmartArt audit.
4. **Isolated rendering and visual audit (`2_build_render.py`)**: Invokes `soffice -env:UserInstallation=<fresh_uri>` while **preserving `HOME`** (avoiding `fontconfig` cold-scan stalls) with ASCII temp copies, POSIX `SAL_USE_VCLPLUGIN=svp`, process-group timeout kills, and `@deepseek-ai/libreoffice-kit` CLI fallback. Splits `absdiff` into two distinct checks: blank-frame detection always diffs against an empty `slide_layout` PNG, while untouched-slide preservation diffs separately against the original starting-deck PNG (`<= 0.002`). Computes recursive `<p:grpSp>` IoU, per-character Latin/CJK `PIL.ImageFont` width estimates (honoring `.ttc` font index), `pdftotext` round-trip CJK retention and tofu counts, WCAG 2.1 contrast, and compact `24x12` ASCII occupancy grids.
5. **Tiered pure-stdlib verification and atomic promotion (`3_verify.py`)**: Zero third-party runtime imports. Enforces **1 Tier-0 OPC validator (10 checks) + 10 Tier-1 blockers + 9 Tier-2 advisories**, strict 5-state `case_status` precedence (`incomplete -> failed -> blocked -> partial -> complete`), 4-layer `output_contract` root precedence (`case_id` -> exact contract keys -> non-conflicting core keys -> `skill_audit`), and verbatim 3-way failure taxonomy (`missing_material`, `indeterminable`, `execution_failed`).

## 3. Dependency, Version, Path, and Installation Matrix

| Tier | Component | Tested Version / Target | Discovery / Default Path | Install Hint (if absent) | Fallback When Absent |
| --- | --- | --- | --- | --- | --- |
| **Tier 0** | Python standard library | Python `>= 3.10` (tested `3.11.2`) | `command -v python3` / `python` / `/opt/*/bin/python3` | System package or container image | None (required for all 3 CLIs; `3_verify.py` & `opc_validate.py` run on Tier 0 alone) |
| **Tier 1** | `python-pptx` | `1.0.2` (`>= 0.6.23`) | Python `site-packages` | `pip install python-pptx` | `2_build_render.py` writes `build_error.json` (`missing_dependency`); never writes raw XML `.pptx` with `xml.etree` |
| **Tier 1** | `lxml` | `6.1.1` (`>= 4.9`) | Python `site-packages` | `pip install lxml` | Same as `python-pptx` (`execution_failed`) |
| **Tier 1** | `openpyxl` | `3.1.5` (`>= 3.1`) | Python `site-packages` | `pip install openpyxl` | Required for Edit-mode embedded chart `.xlsx` patching (`3_verify.py` reads `.xlsx` with stdlib `zipfile`+ET) |
| **Tier 2** | `PyMuPDF` (`fitz`) | `1.27.2.3` (`>= 1.23`) | Python `site-packages` | `pip install pymupdf` | Falls back to `pdftotext -bbox-layout` -> `pdfplumber` -> `pypdf` -> OCR |
| **Tier 2** | `pdfplumber` | `0.11.9` (`>= 0.10`) | Python `site-packages` | `pip install pdfplumber` | Falls back to `pypdf` / horizontal-line heuristics |
| **Tier 2** | `pypdf` | `3.17.4` (`>= 3.15`) | Python `site-packages` | `pip install pypdf` | Falls back to `pdftotext` or OCR |
| **Tier 2** | `Pillow` (`PIL`) | `10.4.0` (`>= 9.5`) | Python `site-packages` | `pip install pillow` | Uses heuristic char-width model & raw image sizing |
| **Tier 2** | `numpy` | `2.4.6` (`>= 1.24`) | Python `site-packages` | `pip install numpy` | Skips pixel `absdiff`; records audit warning honestly |
| **Tier 2** | `matplotlib` | `3.10.9` (`>= 3.7`) | Python `site-packages` | `pip install matplotlib` | Falls back to Unicode equation block when `xelatex` also absent |
| **Tool** | `pdftotext`, `pdftoppm`, `pdfinfo`, `pdffonts` | `poppler-utils` | `PATH` (`shutil.which`) | `apt-get install poppler-utils` | `fitz` renders PNGs; if absent, `render_status=unavailable` |
| **Tool** | `tesseract` | `tesseract-ocr` (`eng`, `chi_sim`) | `PATH` (`--list-langs`) | `apt-get install tesseract-ocr tesseract-ocr-chi-sim` | Scanned pages stay flagged `indeterminable` (`partial`/`blocked`) |
| **Tool** | `soffice` / `libreoffice` | LibreOffice headless (or bundled `libreoffice-kit` CLI via `node`) | `PATH` or `@deepseek-ai/libreoffice-kit/lib/cli.js` | `apt-get install libreoffice-impress` | `office_convert` tool if available, else `render_status=unavailable` -> `partial` |
| **Tool** | `fc-match` / `fc-list` | `fontconfig` | `PATH` (`shutil.which`) | `apt-get install fontconfig` | `font_audit_status=unavailable` + conservative width fallback |
| **Tool** | `xelatex` (optional) | TeX Live `standalone` + `amsmath` | `PATH` (`shutil.which`) | `apt-get install texlive-xetex` | `matplotlib.mathtext` -> Unicode equation text |
| **Tool** | `rsvg-convert` / `inkscape` (optional) | SVG rasterizer | `PATH` (`shutil.which`) | `apt-get install librsvg2-bin` | Logs `execution_failed` (`missing_binary`) for raw `.svg` inputs |

## 4. Template Requirements

When supplying a custom master template (`target-template.pptx` or `.potx/.ppsx/.pptm/.potm/.ppsm/.ppt/.odp`) or a starting deck (`starting-deck.pptx`):

- **Supported aspect ratios**: `16:9` (`13.333 x 7.5 in`, default), `4:3` (`10.0 x 7.5 in`), `16:10` (`12.0 x 7.5 in`), `A4` (`11.693 x 8.268 in`), or custom dimensions auto-detected from `<p:sldSz>`.
- **Recommended layouts**: At least one cover/title layout (`ctrTitle`), one `Title Only` layout, and one `Blank` layout. Sparse `<p:ph idx="...">` numbering is indexed directly from XML (never assumed dense `0..N-1`).
- **Macros and template content types**: `.potx` / `.ppsx` / `.pptm` / `.potm` / `.ppsm` are normalized safely to `presentation.main+xml`; embedded `ppt/vbaProject.bin` macros are stripped to satisfy clean `.pptx` OPC validation. Legacy `.ppt` / `.odp` require `soffice` conversion.
- **Fonts**: Declare real Latin fonts in `<a:majorFont>/<a:minorFont><a:latin>` and CJK fonts in `<a:ea>` (or `<a:font script="Hans">`). Avoid `Wingdings` / `Symbol` / `Webdings` bullet fonts that render inconsistently on Linux LibreOffice.
- **Speaker notes placeholder**: `notesMaster` should retain a body placeholder (`notes_text_frame`); if absent, the Skill logs `notes_placeholder_missing` honestly instead of crashing.
- **Master chrome and dark themes**: Edge logos covering `< 12%` of canvas area are registered in `keep_out_rects`. Dark masters (`L < 0.35`) automatically trigger opaque `#FFFFFF` backing cards behind transparent or white-corner scientific figures.
- **Starting deck hygiene (Edit mode)**: Pre-existing OPC quirks are baseline-scanned and isolated as `T2-09` advisories so only *newly introduced* defects trigger `T1-03`. SmartArt is audited across both `data*.xml` and `drawing*.xml` in read-only fidelity mode.

## 5. Innovation Boundary Comparison (4-Way)

| Capability | Manual PowerPoint Workflow | Generic AI PPT Generators | Built-in `office-pptx` Skill | `paper-to-academic-ppt` (This Skill) |
| --- | --- | --- | --- | --- |
| Scientific storyline & audience calibration | High (author effort, 4-10 hrs) | Shallow generic bullets | None (format-only tool tips) | 4 audience profiles x 3 paper types, Assertion-Evidence titles, chunked `outline` + batch plans |
| PDF ingestion & figure cropping | Manual screenshots (inconsistent DPI) | Often drops vector plots or invents visuals | Not included | Vertical-first XY-cut + gutter split, chrome filter, 3-level selective OCR, 300-DPI caption-anchored crops + `--crop-override` |
| Page-level evidence & numeric verification | Manual spot-checking | High hallucination risk, no verbatim links | Not included | Tier A/B verbatim quotes, 5-tuple numeric/unit/sign check, safe-AST `derived_from`, `evidence_type` x `attribution` guards, `crop_sha256` in `ppt/media/*` |
| Template inheritance & Surgical Edit | Native full control | Usually overwrites whole deck | Basic `python-pptx` guidance | Dual mode: transactional `delete_slides`, segment-map split-run edit (`<a:fld>`/`hlinkClick` safe), dual-store chart sync, `diff_report.json` |
| Render & glyph fidelity verification | Visual eye check on author's OS | Usually skipped | Basic render hint; strips intermediate reports | Isolated `soffice` (keeps `HOME`), split empty-layout vs orig-deck `absdiff`, `<a:ea>` CJK + `pdftotext` tofu/retention audit, `24x12` ASCII grid |
| Failure honesty & contract compliance | Informal | Often returns optimistic success text | No `result.json` state machine | Tier-0(10)/Tier-1(10)/Tier-2(9) split, 5-state `case_status`, 5-shape `output_contract` precedence, verbatim 3-way taxonomy |

## 6. Known Limitations (Honest Disclosure)

- **SmartArt layout reflow**: SmartArt diagrams in Edit mode are audited read-only across `data*.xml` and `drawing*.xml`; automatic SmartArt node reflow is not implemented in `v2.1`.
- **Complex chart edits**: Adding/removing chart series, modifying formula-driven workbook cells, or editing external linked workbooks is intentionally refused with `chart_edit_unsupported_complex` rather than calling destructive `Chart.replace_data()`.
- **Non-native fonts**: Font metrics depend on fonts actually installed in the execution container. When a proprietary font is missing and lacks a metric-compatible substitute, LibreOffice reflows text; `render_record.json` reports missing fonts and `cjk_retention_ratio` transparently.
- **OCR accuracy**: Selective Tesseract OCR is bounded to `18s/page, 120s total` and flags low-confidence numeric tokens (`conf < 80`) as `T2-09`; severely degraded scans without `tesseract` produce `partial` or `blocked` status rather than guessed numbers.
- **Technical checks != scientific judgment**: Passing Tier-0/1/2 checks confirms structural integrity, provenance linking, and render visibility; it does not substitute for human peer review of scientific argumentation.

## 7. Local Fair-Comparison Rerun Guide

No formal leaderboard or hidden-case benchmark scores are embedded in this package. To run a symmetric local comparison between a baseline agent (no Skill) and a loaded agent (this Skill mounted at `/skills/weekly-skill`):

1. Provide identical model ID, prompt (zero Skill-name hints), budget (`64` requests / `900s` / `16,384` response tokens), built-in office tools, and input directory containing `/input/case.json`, `task.md`, source PDF(s), and optional `.pptx`/`.potx` template or starting deck.
2. Repeat `n >= 3` independent cold-start runs per case across both synthetic adversarial cases (two-column PDF, starting-deck edit, conflicting domain label, schematic-vs-data, partial scan, missing attachment) and open-access real PDFs (keeping at least one frozen holdout PDF untouched during tuning).
3. Grade both conditions with the exact same schema-agnostic rubric (checking exact key names only for keys mandated by `output_contract`), pair-wise position-swapped blind judging (`(Base, Loaded)` and `(Loaded, Base)`), and manual visual inspection of rendered `preview/slide-*.png` files.
4. Inspect `repro_manifest.json` in `/app/output/` to verify identical inputs, tool paths, font SHA-256 digests, canvas dimensions, and replay arguments.

## 8. Maintenance & Versioning

- **Skill name**: `paper-to-academic-ppt`
- **Version**: `2.1.0` (`p2s.result.v2`, `p2s.slide_plan.v2`, `p2s.edit_patch.v2`, `p2s.evidence_map.v2`, `p2s.page_gold_checklist.v2`, `p2s.repro_manifest.v2`)
- **Structure**: 19 canonical core UTF-8 LF ASCII-path files (`.md`, `.py`, `.json`), strictly zero binaries or prepared test answers.
- **Change discipline**: Every CLI flag added or removed in `scripts/{1_ingest,2_build_render,3_verify}.py` must stay synchronized with `SKILL.md` and `README.md`. Keep `scripts/3_verify.py` and `scripts/p2s_lib/{__init__,runtime,opc_validate,verify_checks}.py` strictly Tier-0 pure Python stdlib.
- **License / reuse**: Reusable workflow and templates; inspect actual source paper licenses when redistributing cropped figures generated at runtime.
