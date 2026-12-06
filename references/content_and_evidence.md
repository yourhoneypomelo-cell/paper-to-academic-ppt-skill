# Content, Storyline, and Evidence Design Reference

This reference governs Stage 2 cognitive planning (`outline.json`, `slide_plan_part{1..M}.json`, and `edit_patch.json`).

## 1. Six Core Storyline Elements

Every Create-mode deck covers six traceable scientific elements (scaled by target slide count and audience):

1. **Research Context & Gap** (`motivation_problem`): Why existing work falls short; concrete problem statement.
2. **Core Idea & Contributions** (`key_idea_overview`): High-level mechanism and 2-3 falsifiable claims.
3. **Method & Formulation** (`method`, `method_formulation`): Pipeline stages, key mathematical formulation, design choices.
4. **Experimental Setup** (`experimental_setup`): Datasets, splits, sample size `n`, baselines, metrics, hardware/statistical tests.
5. **Main Results & Analysis** (`main_results`, `ablation_or_analysis`): Primary quantitative comparisons, ablations, error/sensitivity analysis.
6. **Limitations & Takeaways** (`limitations_threats`, `conclusion_takeaways`): Failure modes, validity threats, actionable conclusions, optional `backup_qa` and `references`.

## 2. Four Audience Profiles

| Profile (`audience`) | Pacing (`min/slide`) | Allocation (Prob / Method / Results / Limits) | Adaptation Guidance |
| --- | --- | --- | --- |
| `group_meeting` | `1.5 - 2.5` | `15% / 35% / 35% / 15%` | Include derivation steps, hyperparameters, negative/ablation results, reproduction details. |
| `conference_oral` *(default)* | `0.8 - 1.2` | `20% / 25% / 40% / 15%` | Tight Assertion-Evidence flow; highlight main delta early; move large tables to `backup_qa`. |
| `thesis_defense` | `1.0 - 1.5` | `20% / 25% / 35% / 20%` | Complete hypothesis-to-evidence chain, threats to validity, explicit comparison with prior literature. |
| `grant_cross_disc` | `1.0 - 1.3` | `30% / 20% / 30% / 20%` | Expand all domain abbreviations on first use; add intuitive analogies and broader impact boundaries. |

## 3. Paper-Type Modifiers (`paper_type`)

- **`empirical` *(default)***: Standard problem -> method -> setup -> main results -> ablation -> limitations flow.
- **`survey`**: Map method slides to taxonomy and chronological evolution (`L5`/`L7`); map main results to cross-study synthesis matrix (`L4`); map ablation to open challenges and benchmark gaps.
- **`theory`**: Map main results to main theorem statements and proof sketches (`L6` + `L5`); map ablation to tight bounds, special cases, assumptions, and asymptotic complexity comparisons (`L4`/`L7`).

## 4. Eight Visual Archetypes (`L1`-`L8`) and Anti-Monotony Rules

All content fits strictly inside the template's `safe_content_rect` (avoiding master `keep_out_rects` edge logos):

| Code | Archetype | Structure | Typical Roles |
| --- | --- | --- | --- |
| `L1` | Cover / Section Hero | Accent bar + hero title + subtitle (`<= 3` text blocks) | `cover`, `section_divider`, `qa` |
| `L2-left` / `L2-right` | Asymmetric Figure + Synthesis | `60%` 300-DPI figure (or chart) + `40%` 3-4 concise bullets | `motivation_problem`, `method`, `main_results` |
| `L3` | Multi-Figure Grid | 2-up (`48%/48%`) or `2x2` magnified subpanels + aligned micro-headers | `ablation_or_analysis`, qualitative comparison |
| `L4` | Executive 3-Line Table | Top `72-78%` table (`<= 6 cols x <= 7 data rows`) + compact takeaway bullets | `main_results`, `experimental_setup` |
| `L5` | Horizontal Pipeline / Architecture | 3-5 numbered stage cards (+ optional cropped diagram beneath) | `key_idea_overview`, `method` |
| `L6` | Display Equation + Callouts | Left `54%` 300-DPI rendered equation + right variable role bullets (`<= 5`) | `method_formulation`, theory theorems |
| `L7` | Two-Column Contrast / Matrix | `48%/48%` side-by-side cards (Problem vs Method, Strengths vs Limits) | `motivation_problem`, `limitations_threats` |
| `L8` | KPI Hero + Chart / Synthesis | Top 2-4 large KPI cards (`28pt`) + zero-baseline chart or 3 bullets | `conclusion_takeaways`, executive summary |

### Anti-Monotony Rules (`T2-05`)
- Never stack consecutive identical archetypes (except flipping `L2-left` -> `L2-right` across at most 2 adjacent slides).
- For decks with `N >= 8` slides, use at least **4** distinct archetypes (`L1`-`L8`); for `N >= 12`, use at least **5**.
- Keep pure text-only body slides `<= 25%` of body slides.
- Write **Assertion-Evidence titles** (`>= 4` content words expressing a takeaway, e.g., *"DualGate raises CIFAR-10 macro F1 by 4.2 pp at equal compute"*) rather than bare topic labels (*"Results"*).
- Include a concise bottom `synthesis_strip` ("So-What" takeaway) on dense `method`, `main_results`, and `ablation_or_analysis` slides.

## 5. Orthogonal Evidence Classification (`T1-07`)

Every `evidence_items[]` entry must declare both orthogonal fields:

- **`evidence_type` (7 allowed values)**:
  `experimental_data` | `table_summary` | `schematic_diagram` | `method_architecture` | `equation` | `qualitative_claim` | `limitation`
- **`attribution` (3 allowed values)**:
  `this_paper` | `prior_work` | `external_baseline`

### Deterministic Isolation Guards
1. **Schematic guard**: If a figure caption matches schematic/overview/workflow/architecture/diagram wording without quantitative tokens (`p<`, `n=`, `+/-`, `RMSE`, `F1`, `AUC`, `%`), labeling it `experimental_data` is a **Tier-1 blocker (`T1-07`)**. Use `schematic_diagram` or `method_architecture`.
2. **Attribution guard**: Results mentioning external author citations (`et al. [N]`) or extracted from `Related Work` / `Background` without anchoring to this paper's method cannot be labeled `this_paper` (**`T1-07`**). Use `prior_work` or `external_baseline`.
3. **Source-language verbatim quotes**: Keep `quote` verbatim in the source paper's language (even when slides are written in another language); store translated glosses in `quote_translation`. Minimum quote length is `>= 5` English words or `>= 10` CJK characters (exempt for `table_coord` and `equation`).

## 6. Numeric and Derived-Value Fidelity (`T1-05`)

- Always distinguish relative percentage change (`%`), absolute percentage-point difference (`pp`), and fold ratios (`x` / `fold`). Explicit differences `a% - b%` (e.g., `88.2%` to `92.4%` = `+4.2 pp`) must be labeled `pp`, never `%`.
- Preserve SI unit scale (`ug/L` != `mg/L`, `ms` != `s`) and negative-verb polarity (`drops 2.7 ms` -> sign `-`).
- For executive tables (`<= 6x7`), keep `Ours`, the top 2 strongest baselines, and key reference rows; move remaining rows to `backup_qa` with footnote `"Excerpt of Table X (k of M rows; p.Y)"`.
- For computed deltas (`derived_from`), supply an explicit safe arithmetic expression (`+ - * / abs round min max`, `<= 120` chars) where **every non-constant operand** is bound in `operands` to a grounded source number with compatible unit/scale. Bare ungrounded numeric literals fail `T1-05`.
- Preserve uncertainty qualifiers (`+/- SD`, `CI`, `n=`, `p=`) when reported in the source (`T2-07`).

## 7. Anti-Overclaim Modality Ladder (`M1`-`M4`)

| Level | Evidence Strength | Permitted Claim Verbs | Prohibited Escalations |
| --- | --- | --- | --- |
| `M1` | Formal mathematical proof | `proves` (with exact hypotheses retained) | Dropping boundary conditions or assumptions |
| `M2` | Controlled experiment w/ significance | `demonstrates`, `outperforms`, `reduces` | `proves universally`, `completely solves`, `eliminates all` (`T2-08`) |
| `M3` | Empirical trend without `p`/CI | `improves on split`, `shows higher mean` | Calling it `statistically significant` without `p`/CI (`T2-08`) |
| `M4` | Observational or schematic | `correlates with`, `illustrates`, `suggests` | `proves causally`, `experimentally validated` (`T2-08`) |

Calling a result statistically significant when the source reports `p >= 0.05` or a direct negation (`not significant`, `no improvement`) triggers a **Tier-1 blocker (`T1-07`)**.

## 8. Non-Repeating Speaker Notes and Conditional `talk_script.md`

- Structure slide notes with 4 compact tags:
  - Slide 1: `[Opening]` (instead of `[Transition]`)
  - Body slides: `[Transition]`, `[Emphasis]`, `[Backup / Q&A]`, `[Pacing] ~Ns`
- Notes must **add value** (intuition, transitions, pointing cues, anticipated questions) instead of reading bullet text aloud.
- **Sentinel-masked script-aware audit (`T2-01`, advisory only)**: Strips structural tags, replaces protected anchors (numbers+units, Fig/Table refs, `method_glossary` terms) with boundary sentinel `\x00` (preventing flanking words from bridging into false n-grams), splits on punctuation/bullets, builds `CJK_4grams | EN_word_3grams`:
  - Targets: `copied_shingle_ratio <= 0.35`, `novel_content_ratio >= 0.65`, weighted length `cjk_chars/1.5 + en_words >= 30` (`>= 15` on `cover`/`section_divider`/`qa`).
  - Cross-language pairs (`< 10%` script overlap) skip shingle overlap and verify length only.
- **Conditional `talk_script.md`**: Generated automatically by `2_build_render.py` **only** when `task.md` or `output_contract` explicitly requests a standalone talk script / transcript (paced to `~125-145` EN words/min or `~210-240` CJK chars/min).
