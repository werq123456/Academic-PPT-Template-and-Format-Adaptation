---
name: academic-ppt-template-forge
description: Author source-grounded academic PPTX decks directly on supplied PPTX/POTX master layouts OR migrate existing editable decks onto new institutional/conference templates with intact charts, tables, notes, whole-deck batch consistency, font auditing, and verified PDF/PNG previews.
---

# Academic PPT Template & Format Adaptation (`academic-ppt-template-forge`)

Start with /input/case.json and task.md. Identify the target template, actual starting slides, requested edits, protected pages, audience, timing, slide count and exact output_contract. Keep original materials intact. Use /app/work for drafts and /app/output for final deliverables.

## Identify the layouts

```bash
S=/skills/weekly-skill/scripts
W=/app/work
O=/app/output
mkdir -p "$W" "$O"
python3 "$S/paper_intake.py" inspect --input-dir /input --work-dir "$W"
python3 "$S/build_deck.py" inspect /input/target_template.potx --report "$W/template.json"
```

Use real paths. Inspect a supplied starting PPTX separately with the same inspect command. Inventory canvas, master, layout, theme, slots, logo, protected regions and footers. Decide which pages must change. Map title to title and pair body, picture and chart placeholders by purpose. Distinguish a placeholder index from a shape ID. Observe repeated layout families across the deck.

## Migrate existing slides to a new template

Use [migration plan and options](references/template_adaptation_guide.md). Prepare one mapping per affected page, using actual source positions.

```json
{"scope":"selected","slides":[{"slide":2,"layout":{"master":0,"index":1},"source_locator":"Original page 2","placeholder_map":{"0":0,"1":1}}]}
```

Substitute real indices. Use scope all and resize_to_template true for an aspect change. Use scope selected only on a compatible canvas. Prefer native slots and retain aspect ratios. Give a reason for manual boxes. Set inherit_text false on a mapped object if the original color or emphasis encodes scientific meaning. Preserve units, superscripts and legends.

```bash
python3 "$S/adapt_template.py" /input/starting_deck.pptx /input/target_template.potx "$W/adapt_plan.json" "$O/presentation.pptx" --report "$O/adaptation_conformance.json" --out-map "$O/slide_evidence_map.json" --out-notes "$O/speaker_notes.md"
```

Compare the source and saved deck page by page. Check actual master_part and layout_part, placeholder IDs, new overlaps, free objects, charts, workbooks, table cells, original text and notes. Inspect unchanged pages as well. The migration report can itself serve as --evidence-map. Extracted notes reflect the original. Add new speaker material only when requested.

## Build on a template or revise content

Use the [authoring guide](references/slide_plan_guide.md) and [synthetic plan](examples/sample_slide_plan.json). In new mode reference the supplied template. In edit mode set starting_deck and use exact before/after values. For a combined task migrate first into the work directory, then edit the migrated copy. Retain both change records. Supply the map and notes for the final version.

Choose claims from actual paper sections, captions, methods and data. Preserve provenance for each assertion, figure, sample size, uncertainty and limitation. Keep charts and tables native if source values exist. Crop genuine source imagery without losing scale bars or panel labels. Match the audience and time limit and use complementary presenter notes.

```bash
python3 "$S/build_deck.py" build "$O/slide_plan.json" "$O/presentation.pptx" --out-map "$O/slide_evidence_map.json" --out-notes "$O/speaker_notes.md"
```

## Validate the final deck

```bash
python3 "$S/render_and_audit.py" "$O/presentation.pptx" "$O/preview" --dpi 150 --out-report "$O/render_audit.json"
python3 "$S/build_result.py" --case-json /input/case.json --pptx "$O/presentation.pptx" --pdf "$O/preview/presentation.pdf" --preview-dir "$O/preview" --evidence-map "$O/slide_evidence_map.json" --notes-md "$O/speaker_notes.md" --render-audit "$O/render_audit.json" --intake-json "$W/intake_report.json" --out "$O/result.json"
```

Inspect the contact sheet and each dense page. Check cropped labels, fonts, contrast, logo clearance, alignment, missing symbols and legend meaning. Multiple target masters can be deliberate. Compare against the requested template and scope. Correct the source and re-render after changes. Reopen result.json and verify exact case_id, all contract keys, types, paths and nonempty page evidence. Supply custom fields with --extra-fields. If rendering or evidence is incomplete, keep usable work with honest partial status. See [troubleshooting](references/troubleshooting.md).
