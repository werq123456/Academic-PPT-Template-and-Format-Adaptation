---
name: academic-ppt-template-forge
description: Author source-grounded academic PPTX decks directly on supplied PPTX/POTX master layouts OR migrate existing editable decks onto new institutional/conference templates with intact charts, tables, notes, whole-deck batch consistency, font auditing, and verified PDF/PNG previews.
---

# Academic PPT Template & Format Adaptation (`academic-ppt-template-forge`)

Use this skill whenever tasked with applying a real PowerPoint template (`.pptx` / `.potx`), migrating an existing deck across templates or aspect ratios (e.g., 4:3 → 16:9), enforcing whole-deck typography/color/layout batch consistency, or converting a scientific paper into a template-compliant editable presentation with rendered PDF/PNG verification.

## 0. Setup & Non-Negotiable Rules

```bash
export SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"
[ -d "$SKILL_DIR/scripts" ] || export SKILL_DIR="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")" && pwd)"
mkdir -p /app/work /app/output
```

### Hard Rules
1. **Primary Materials & Real Templates Are Ground Truth**: Read `/input/case.json`, `task.md`, full PDF text/tables, and inspect every supplied `.pptx`/`.potx` template or starting deck. Never guess layout indices, fabricate metrics/units, or override paper facts with noisy metadata labels.
2. **True Master/Layout/Placeholder Inheritance Across ALL Slides**: Never paste text onto blank slides while ignoring the template master, and never fix only the cover + first 3 slides while leaving remaining slides on an old master. Map **every** slide to a real layout/placeholder so theme fonts, theme colors, logos, margins, and footers are inherited uniformly.
3. **Proportional Figures & Zero Crowding**: Fit figures and cropped PDF panels proportionally (never stretch or distort); shorten crowded bullet wording or switch to a two-column layout before shrinking type below 14 pt. Explicitly distinguish `experimental_data` vs `schematic_diagram` vs `prior_work`.
4. **Complementary Speaker Notes & Page-Level Evidence**: Preserve exact source locators (PDF page, figure/table/section) on every slide and write complementary speaker notes (interpretation, figure reading, transitions, caveats, Q&A) — never copy-paste slide bullets verbatim.
5. **Early-Save & Visual Batch Audit**: Produce an editable `.pptx`, rendered `.pdf`, per-slide `.png` + `contact_sheet.png`, evidence/conformance report, and `/app/output/result.json` early, then visually inspect `contact_sheet.png` to verify cross-slide alignment, fonts, and zero overlaps.

---

## 1. Execution Workflow

### Step 1 — Evidence-First Intake & Template/Font Inventory

```bash
python3 "$SKILL_DIR/scripts/paper_intake.py" inspect \
  --input-dir /input \
  --work-dir /app/work
```

Inspect `/app/work/intake_summary.md`, `/app/work/template_inventory.json`, and `/app/work/pdf_text_*.json`:
- Record `case_id`, `output_contract`, required audience/duration/slide count, and template `theme_fonts` vs container installed `fonts` (`fc-list`).
- Check exact `layouts[]` indices/names, placeholder `idx` + `box_inches`, and (when a starting deck is present) existing slide numbers and `shape_id` values.
- Use `extracted_figures/` or crop exact vector figure panels cleanly with:
  ```bash
  python3 "$SKILL_DIR/scripts/paper_intake.py" crop /input/paper.pdf /app/work/crops/fig.png \
    --page 4 --rect X0 Y0 X1 Y1 --dpi 240 --report /app/work/crops/fig.json
  ```

### Step 2 — Choose Mode (Can Chain Mode B → Mode A `edit` When Both Migrating & Revising)

#### Mode A — Author New Deck on Supplied Template OR Edit Starting Deck (`build_deck.py`)
Consult `$SKILL_DIR/references/slide_plan_guide.md` and `$SKILL_DIR/references/audience_profiles.json`:
- Use `mode: "new"` with `template: "/input/template.potx"` (or `.pptx`) to build fresh slides directly inside real template layouts while verifying all `slideMasters`/`slideLayouts`/`theme` XML parts stay byte-identical.
- Use `mode: "edit"` with `starting_deck` for targeted cross-run text edits, `keep_slides` shortening/reordering, or adding new slides while keeping untouched slides unmodified.

```bash
python3 "$SKILL_DIR/scripts/build_deck.py" build \
  /app/work/slide_plan.json /app/output/presentation.pptx \
  --out-map /app/output/slide_evidence_map.json \
  --out-notes /app/output/speaker_notes.md
cp /app/work/slide_plan.json /app/output/slide_plan.json
```

#### Mode B — Whole-Deck / Scoped Template & Aspect-Ratio Migration (`adapt_template.py`)
When adapting an existing `starting_deck.pptx` onto a **different** supplied `target_template.pptx`/`.potx` (including 4:3 → 16:9 migration), consult `$SKILL_DIR/references/template_adaptation_guide.md`:
- Set `"scope": "all"` for whole-deck migration and `"resize_to_template": true` if canvas dimensions differ.
- Imports the target master/layout/theme graph natively, re-binds placeholders with `inherit_text: true` so theme fonts/colors apply cleanly, fits pictures proportionally, and preserves native charts, tables, and speaker notes!

```bash
python3 "$SKILL_DIR/scripts/adapt_template.py" \
  /input/starting_deck.pptx /input/target_template.potx \
  /app/work/adapt_plan.json /app/output/presentation.pptx \
  --report /app/output/adaptation_conformance.json
```
*(If content edits or slide shortening are also required after migration, chain `build_deck.py build` in `mode: "edit"` on the adapted PPTX into a separate final `.pptx` path.)*

### Step 3 — Native Render, Contact Sheet & Batch-Consistency Audit

```bash
python3 "$SKILL_DIR/scripts/render_and_audit.py" \
  /app/output/presentation.pptx /app/output/preview \
  --dpi 150 \
  --out-report /app/output/render_audit.json
```

Inspect `/app/output/render_audit.json` and `/app/output/preview/contact_sheet.png`:
- Verify `verdict != "FAIL"`, exact slide count, `batch_consistency.single_master_coverage_pct == 100.0` (for whole-deck adaptation), low `content_title_top_spread_in`, zero blank slides, zero severe `shape_overlaps`, and check `template_theme_fonts` vs `exported_pdf_fonts` (log any container font substitution transparently in `uncertainties`).
- Fix any crowding or overlap in the plan, rebuild, and re-render.

### Step 4 — Assemble & Verify `/app/output/result.json`

```bash
python3 "$SKILL_DIR/scripts/build_result.py" \
  --case-json /input/case.json \
  --status completed \
  --summary "Concise factual summary of template adaptation, whole-deck consistency, evidence mapping, and verified PDF/PNG previews." \
  --pptx /app/output/presentation.pptx \
  --pdf /app/output/preview/presentation.pdf \
  --preview-dir /app/output/preview \
  --evidence-map /app/output/slide_evidence_map.json \
  --notes-md /app/output/speaker_notes.md \
  --render-audit /app/output/render_audit.json \
  --intake-json /app/work/intake_report.json \
  --out /app/output/result.json
```

Check `contract_check.all_verified == true`. Consult `$SKILL_DIR/references/troubleshooting.md` for scanned/encrypted PDFs, missing fonts, placeholder shortages, or renderer fallbacks.
