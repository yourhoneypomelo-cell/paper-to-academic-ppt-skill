# Reusable Blank Templates and Abstract Structural Smoke Checklist

> **COMPLIANCE NOTICE (REUSABLE BLANK TEMPLATES ONLY)**: This file contains **only** generic blank outline templates, a blank evidence-mapping template, and an abstract structural smoke checklist. It contains **zero** real papers, **zero** hidden test cases, **zero** prepared formal answers, and **zero** benchmark scores. Always populate runtime deliverables strictly from actual files under `/input`.

## 1. Blank Slide-Outline Templates (By Audience Profile)

### 1A. Conference Oral (10-12 Slides, `conference_oral`, 10-15 min)

| Slide | `slide_role` | Suggested Archetype | Target Content |
| --- | --- | --- | --- |
| 1 | `cover` | `L1` | Assertion-framed title, authors, venue/date |
| 2 | `motivation_problem` | `L7` | Concrete gap vs status quo (2-column contrast) |
| 3 | `key_idea_overview` | `L5` | Core mechanism in 3-4 numbered stages |
| 4 | `method` | `L2-left` | Main architecture/workflow figure crop + 3 design points |
| 5 | `method_formulation` | `L6` | Key display equation + `<= 4` variable role callouts |
| 6 | `experimental_setup` | `L4` | Compact dataset/metric/baseline summary (`<= 6x7`) |
| 7 | `main_results` | `L2-right` | Primary result plot crop + quantitative delta bullets (`pp`/`%`) |
| 8 | `main_results` | `L4` | Executive 3-line comparison table with verified `Delta` column |
| 9 | `ablation_or_analysis` | `L3` | 2-panel or `2x2` magnified subpanel comparison |
| 10 | `limitations_threats` | `L7` | Strengths vs honest failure modes and boundary conditions |
| 11 | `conclusion_takeaways` | `L8` | 2-3 KPI hero cards + actionable takeaway summary |
| 12 *(opt)* | `backup_qa` | `L4` | Overflow table rows / hyperparameter appendix |

### 1B. Group Meeting (12-16 Slides, `group_meeting`, 20-30 min)

Add deeper derivation (`L6`), full ablation grid (`L3`), reproduction/hyperparameter table (`L4`), and failure-case breakdown (`L2-left`).

### 1C. Thesis Defense (`thesis_defense`) & Grant / Cross-Disciplinary (`grant_cross_disc`)

- **Defense**: Add explicit `agenda` (`L1`), hypothesis-to-evidence traceability slide (`L7`), and dedicated threats-to-validity slide (`L7`).
- **Grant / Cross-Disciplinary**: Allocate 25-30% to problem stakes and intuitive mechanism (`L2-left`, `L5`), expand every acronym on first mention, and close with concrete milestones/limitations (`L8`).

## 2. Blank Page-Level Evidence Mapping Template

```json
{
  "slide_index": 0,
  "slide_role": "<role>",
  "claim_title": "<assertion title with >= 4 content words>",
  "evidence_items": [
    {
      "item_id": "S<slide>-E1",
      "evidence_type": "<experimental_data|table_summary|schematic_diagram|method_architecture|equation|qualitative_claim|limitation>",
      "attribution": "<this_paper|prior_work|external_baseline>",
      "source_modality": "<M1|M2|M3|M4>",
      "source_file": "<exact filename under /input>",
      "pdf_page_span": [0, 0],
      "printed_page": null,
      "section": "<section heading>",
      "ref_label": "<Fig. N / Table N / empty>",
      "quote": "<verbatim source-language quote >= 5 EN words or >= 10 CJK chars>",
      "quote_translation": null,
      "table_coord": null,
      "numbers": [
        {
          "raw": "<verbatim value + unit>",
          "entity": "<method or cohort>",
          "metric": "<composite metric header>",
          "value": 0.0,
          "sign": "+",
          "unit_raw": "<%|pp|ms|...>",
          "derived_from": null
        }
      ],
      "media_part": null,
      "crop_sha256": null,
      "bbox_norm": null
    }
  ]
}
```

## 3. Abstract 3-Item Structural Smoke Checklist (Pre-Delivery Self-Check)

Use this domain-agnostic checklist to smoke-test any newly generated or surgically edited deck before calling `3_verify.py`:

1. **Structural & Contract Integrity**:
   - Does `/app/work/contract_resolved.json` capture every required key, type, enum, and filename from `case.json` and `task.md`?
   - Does `opc_report.json` report `new_count == 0` newly introduced OPC/OOXML violations against the input baseline?
   - In Edit mode, are all `locked_slides` unchanged (`locked_violations == []`, `preservation_fail_slides == []`), and are all native charts synchronized (`mismatches == []`)?
2. **Evidence & Quantitative Grounding**:
   - Does every substantive body slide carry at least one verbatim source-language `quote` (`A_exact`, or `B_fuzzy` only on OCR/garbled pages) and valid Fig/Table/subpanel references?
   - Are `evidence_type` and `attribution` strictly isolated (zero schematics marked `experimental_data`, zero `Related Work` / external citations marked `this_paper`, zero `p >= 0.05` called significant)?
   - Are percentage-point deltas labeled `pp` (not bare `%`), SI units preserved, and every `derived_from` operand grounded?
3. **Visual & Render Fidelity**:
   - Did LibreOffice export a valid `%PDF-` with `pdf_page_count == slide_count`, exact zero-padded `preview/slide-{i:02d}.png` count, zero blank frames, and `cjk_retention_ratio >= 0.98` (hard floor `>= 0.60`)?
   - Are speaker notes non-repeating (`copied <= 0.35`, `novel >= 0.65`) and free of raw bullet copy-pasting, and are `partial_limits` populated honestly if any Tier-1 gate did not pass?
