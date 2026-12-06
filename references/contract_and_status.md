# Contract Resolution, Dual-Status State Machine, and Failure Taxonomy

Reference for `scripts/1_ingest.py` (`resolve_output_contract`) and `scripts/3_verify.py` (`compute_case_status`, `run_full_verification`).

## 1. Five Supported `output_contract` Shapes

Stage 1 resolves `/input/case.json`, `artifacts/slide-workorder.json`, and `task.md` into `/app/work/contract_resolved.json`:

1. **`1_flat_list`**: Flat JSON list of required root field names (e.g., `["case_id", "status", "editable_source", "export_artifact", "content_map", "compliance_checks", "exceptions"]`).
2. **`2_flat_dict`**: Flat `{key: description}` dictionary.
3. **`3_json_schema`**: JSON Schema object (`type: "object"`, `properties`, `required`, optional `enum` on `status`).
4. **`4_nested_dict`**: Nested object containing `files` (exact target filenames) and/or `fields` with per-field `type`, `required`, and `enum`.
5. **`5_markdown_table`**: Markdown contract table inside `task.md` listing field names, types, and explicit output filenames (e.g., `presentation.pptx`, `talk_script.md`).

If no explicit deck filename is declared, the default editable deliverable is `/app/output/presentation.pptx` and the rendered export is `/app/output/presentation.pdf`.

## 2. Four-Layer Root Precedence in `/app/output/result.json`

To prevent collisions with unknown contract field types or schemas, `3_verify.py` builds `result.json` in strict layer order:

1. **Layer 1 (Required)**: `case_id` copied verbatim from `case.json` (or `slide-workorder.json`).
2. **Layer 2 (`output_contract` highest root priority)**: Every key declared in `output_contract` is written at the top level using the exact requested JSON type and status enum. Internal keys never overwrite a Layer 2 key.
3. **Layer 3 (Core keys when non-conflicting with Layer 2)**:
   - `status`: Mapped from `case_status` into the contract's `status` enum (default: `success | partial | incomplete | blocked | failed`; falls back to nearest enum member when a custom enum is specified).
   - `primary_result`: `{deck_path, pdf_path, preview_dir, talk_script_path, slide_count, mode, title, storyline_summary}`.
   - `sources`: List of ingested files (`{file, kind, status, sha256}`).
   - `uncertainty`: Honest list of caveats (e.g., OCR low-confidence digits, metadata label conflict, font fallback, unresolved severe notes repetition).
   - `change_records`: Structural edit operations applied (empty list in Create mode).
   - `partial_limits`: **Mandatory non-empty array whenever `case_status != "complete"`**, enumerating concrete unresolved blockers or missing artifacts.
4. **Layer 4 (`skill_audit` collision-proof namespace)**:
   - `schema_version` (`"p2s.result.v2"`), `skill_lib_version`, `parse`, `case_status`, `issues_by_taxonomy`, `missing_information`, `document_structure` (including `figures[].caption`), `input_metadata_audit`, `evidence_summary`, `evidence_map_ref`, `render_record_ref`, `font_audit`, `notes_audit`, `diff_report_ref` (`null` in Create mode, `"/app/output/diff_report.json"` in Edit mode), `repro_manifest_ref`, `page_gold_checklist_ref`, `verification` (`tier0_opc`, `tier1_blockers`, `tier2_advisories`, `counts`), `contract_resolution`, and `change_log`.

## 3. Dual-Status Separation and 5-State Precedence

Never conflate input readability with deliverable completion:

- **`parse.status`** (`ok | partial | failed`): Reflects **input ingestion readability only**.
- **`case_status`** (`incomplete | failed | blocked | partial | complete`): Computed deterministically by `3_verify.py` using strict **top-down precedence**:

| Priority | `case_status` | Exact Trigger Condition | Default `status` | `partial_limits` |
| --- | --- | --- | --- | --- |
| 1 | `incomplete` | Stage 1 early skeleton, `3_verify.py --checkpoint`, or stop-loss triggered before any `.pptx` exists (without fatal parse/build failure) | `incomplete` *(or `partial` if enum lacks it)* | Mandatory non-empty |
| 2 | `failed` | Output `.pptx` fails Tier-0 OPC (`T1-03`), unrecoverable build/execution failure (`build_error.json`), or `parse.status == "failed"` with zero usable inputs | `failed` | Mandatory non-empty |
| 3 | `blocked` | Core/majority required inputs are absent, encrypted, or scanned without OCR (or missing `starting_deck` in Edit mode); single non-core scanned page does **not** trigger `blocked` | `blocked` *(or nearest enum)* | Mandatory non-empty |
| 4 | `partial` | `.pptx` passes `T1-03` OPC, **and** any of `T1-01` or `T1-04..T1-10` fails (including unavailable renderer, CJK retention `< 0.60`, or missing auxiliary file) | `partial` | Mandatory non-empty |
| 5 | `complete` | All required contract keys present **and** all **10 Tier-1 blockers** pass | `success` *(or `completed`/`complete` per enum)* | Empty `[]` |

**Invariant**: Tier-2 advisories (`T2-01..T2-09`) guide optional Stage 4 repairs and are logged in `skill_audit.verification.tier2_advisories` and `uncertainty`; they **never** downgrade `case_status="complete"`.

## 4. Verbatim 3-Way Failure Taxonomy (`issues_by_taxonomy`)

Every issue entry carries `{id, category, subcode, field_or_slide, detail, evidence_ref, mitigation}` under exactly one of three arrays:

1. **`missing_material`**:
   - `file_absent`: Declared input PDF, expected file, or Edit-mode starting deck missing.
   - `object_absent`: Cited supplementary figure/table absent from source package.
   - `not_reported_in_source`: Requested metric or parameter not reported in paper.
   - `template_absent`: Explicit custom template missing (synthesized fallback used).
2. **`indeterminable`**:
   - `ambiguous_source` / `conflicting_source`: Source text contains unresolved ambiguity.
   - `low_ocr_confidence`: Scanned/garbled page unreadable or OCR digits with `conf < 80`.
   - `unreadable_visual_formula`: Image-only equation could not be transcribed reliably.
   - `label_conflict_unresolved`: Input metadata domain tag conflicts with paper text (`conflict_detected`).
3. **`execution_failed`**:
   - `parse_failed` / `encrypted_pdf`: Corrupt or password-protected input file.
   - `missing_binary` / `missing_dependency`: Absent `soffice`, `pdftoppm`, `rsvg-convert`, or Tier-1 Python package.
   - `render_blank_frame`: Blank rendered slide or exported PDF CJK retention `< 0.60`.
   - `subprocess_timeout` / `opc_validation_failed` / `budget_exhausted` / `conversion_failed` / `notes_placeholder_missing`.

## 5. Atomic Staging and Promotion Protocol

- Stage 3/4 writes exclusively to `/app/work/build_v{k}/` (`k = 1, 2, 3`).
- Rendered previews are always zero-padded `preview/slide-{i:02d}.png`.
- Stage 5 (`3_verify.py`) stages files into `/app/output/.promote_tmp/`, **replaces** the entire `/app/output/preview/slide-*.png` set (removing stale higher-numbered or unpadded PNGs), promotes companion JSON/PDF/PPTX via `os.replace`, promotes `/app/output/result.json` **strictly last**, and removes `/app/output/.promote_tmp/`.
