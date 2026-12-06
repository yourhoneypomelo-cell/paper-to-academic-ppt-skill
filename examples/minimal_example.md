# Minimal Invocation Examples

> **[ILLUSTRATIVE EXAMPLE ONLY]** All paper titles, metrics, numbers, and outputs below are fabricated toy examples demonstrating CLI invocations and JSON shapes. They are **not** real papers, formal test answers, or benchmark scores.

## Example 1: Create Mode From Paper PDF + Master Template

### Toy Inputs under `/input`
- `case.json`: `{"case_id": "TOY-CREATE-01", "audience": "conference_oral", "target_slide_count": 8, "output_contract": ["case_id", "status", "editable_source", "export_artifact", "content_map", "compliance_checks", "exceptions"]}`
- `task.md`: Requests an 8-slide conference deck from `paper.pdf` inheriting `target-template.pptx`.
- `paper.pdf`: Synthetic toy paper *"ToyNet: Sparse Pooling for Fast Sorting"* containing Figure 1 (a)-(b) and Table 1.

### Commands Executed

```bash
SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"
PY="$(command -v python3 || command -v python)"

# Stage 1: Ingest and probe (writes early incomplete /app/output/result.json)
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/1_ingest.py" \
  --input /input --work /app/work --out /app/output --turn-hint 3
PY="$(cat /app/work/.best_python)"

# Profile template layouts before planning
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/2_build_render.py" \
  --work /app/work --profile-template-only --turn-hint 4

# Stage 2: Write /app/work/outline.json + /app/work/slide_plan_part1.json + slide_plan_part2.json

# Stage 3: Build staged PPTX and render PDF/PNG previews
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/2_build_render.py" \
  --work /app/work --stage /app/work/build_v1 --mode create --turn-hint 12

# Stage 5: Verify Tier-0/1/2 gates and atomically promote /app/output/
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/3_verify.py" \
  --work /app/work --stage /app/work/build_v1 --out /app/output --turn-hint 16
```

### Condensed Expected Output Snippets (Illustrative)

Note that table evidence items reference `Table 1` with `media_part: null`, while cropped figure items reference `Fig. 1` with `media_part: "ppt/media/image1.png"` matching `crop_sha256` inside `presentation.pptx`:

```json
{
  "case_id": "TOY-CREATE-01",
  "status": "success",
  "editable_source": "/app/output/presentation.pptx",
  "export_artifact": "/app/output/presentation.pdf",
  "content_map": {"path": "/app/output/evidence_map.json", "slide_count": 8, "evidence_items": 10},
  "compliance_checks": {"tier0_opc_ok": true, "tier1_blocker_count": 0, "tier2_advisory_count": 0, "case_status": "complete", "render_status": "ok"},
  "exceptions": [],
  "primary_result": {"deck_path": "/app/output/presentation.pptx", "pdf_path": "/app/output/presentation.pdf", "slide_count": 8, "mode": "create"},
  "partial_limits": [],
  "skill_audit": {"schema_version": "p2s.result.v2", "case_status": "complete"}
}
```

---

## Example 2: Surgical Edit Mode on an Existing Starting Deck

### Toy Inputs under `/input`
- `case.json`: `{"case_id": "TOY-EDIT-02", "mode": "edit", "locked_slides": [1, 6], "output_contract": {"case_id": "id", "status": "st", "deck_path": "pptx"}}`
- `starting-deck.pptx`: 6-slide draft where Slide 1 (cover) and Slide 6 (ethics) are locked, Slide 3 has split runs `"81."` + `"0%"` next to an immutable `<a:fld>` slide number, and Slide 4 embeds a native column chart.

### Commands Executed

```bash
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/1_ingest.py" \
  --input /input --work /app/work --out /app/output --turn-hint 3
PY="$(cat /app/work/.best_python)"

# Extract immutable slide_id and shape_path map (starting_deck_index.json)
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/2_build_render.py" \
  --work /app/work --profile-template-only --turn-hint 4

# Stage 2: Write /app/work/edit_patch.json addressing exact slide_id & shape_path

# Stage 3: Apply 4-step surgical patch, audit chart dual-store & SmartArt, run split absdiff render
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/2_build_render.py" \
  --work /app/work --stage /app/work/build_v1 --mode edit --turn-hint 10

# Stage 5: Verify and promote (includes /app/output/diff_report.json)
PYTHONDONTWRITEBYTECODE=1 "$PY" -B "$SKILL_DIR/scripts/3_verify.py" \
  --work /app/work --stage /app/work/build_v1 --out /app/output --turn-hint 14
```

### Practical Lessons Illustrated
1. Always inspect `starting_deck_index.json` before authoring `edit_patch.json` so every edit targets immutable `p:sldId/@id` and avoids merged continuation table cells.
2. In Edit mode, untouched locked slides pass two distinct visual checks: non-blank against their empty `slide_layout` AND pixel-preserved (`diff <= 0.002`) against the original `starting-deck.pptx`.
3. If `render_record.json` reports a figure `border_ink_warning` or tiny subplot labels, run `1_ingest.py --crop-override "F1b=2:0.50,0.12,0.94,0.48"` and rebuild into `/app/work/build_v2 --repair-round 1`.
