---
name: academic-ppt-template-adaptation
description: Generate a source-grounded academic PPTX on real native template layouts or adapt an existing editable deck to a supplied PPTX/POTX master. Use when template, layout, placeholder, per-page consistency and verified PDF/PNG output matter.
---

# Academic presentation template adaptation

Use the supplied PowerPoint template to produce an editable academic talk, with page-level links between the source evidence, native layout, speaker notes and actual render.

## Read the case and plan the whole deck

- In Harbor read `/input/case.json`, the case task, actual scientific materials, supplied PPTX/POTX and any starting deck. Read the environment's resource manifest. Use `/app/work` for drafts and `/app/output` for requested deliverables. Resolve scripts relative to this file under `/skills/weekly-skill`. Capture the exact `case_id`, requested artifacts and names, and `output_contract` fields and types before building. Maintain a provisional result with real status as artifacts become available.
- Run `python scripts/deck.py inspect INPUT --report INVENTORY.json` for each native input. Review the template's reference slides or masters visually when available. Match each page to a real layout and slot using the inventory, the intended content role and the case scope. A whole-deck migration needs a target layout for each page even when the canvas size stays the same.
- Make the page plan from the complete source and the required audience, duration and slide count. Carry question, method, results, limitations and conclusion through the narrative as the case requires. For each sourced assertion or figure keep the document, page/section/figure panel or data columns and rows, along with conditions, units and uncertainty. Keep a visible source line for important claims and figures when the case calls for it, and put the full locator and interpretation in native notes. Use `scripts/paper.py` to index pages or crop exact source panels.

## Produce a native editable result

- **Author from the supplied template.** Use [the slide plan](references/slide-plan.md) and `scripts/deck.py build` for inherited title/body text and native charts and tables in compatible slots. Fit the wording and choose better layouts or panels before shrinking type. Rebuild charts only from traceable data with matching categories, axes, units, precision and uncertainty. Otherwise retain the proportional source panel and its original caption, with the slide annotations editable.
- **Adapt the supplied starting deck.** Use [native adaptation](references/adaptation.md) and `scripts/adapt.py` to transfer the target master's dependency graph, remap real slide/placeholder relationships and preserve editable objects and notes. Set `scope: all` for whole-deck conversion. Use an explicit fallback rectangle and record the reason if the target layout has no compatible slot. For a scoped content change, edit the named starting objects. Review the source and final decks for unchanged facts and any unrequested changes.

## Deliver and verify

- Export the final deck with `scripts/preview.py` or the case's native office tool. Use [the render checks](references/source-and-render.md) to link the build/adaptation report to the exact PPTX and verify each page's notes, editable objects, PDF anchor positions, readable type, fonts and PNG. For the anchors, use content that catches consequential loss: the real result and units, required figure labels/citations and inherited recurring footer. Compare all PNGs visually with the intended template and the source evidence. Fix clipped text, misleading crops and layout deviations in the PPTX, then export the corrected file again.
- Finalize `/app/output/result.json` in the case's original schema. Point to actual editable and rendered files, page-level source/notes and conformance records, and unresolved deviations. Retain completed artifacts if a required input, renderer or feature is unavailable, and state exactly which checks could run. A technical check does not establish scientific correctness.

[Offline setup and example](README.md). The bundled scripts use Python 3.9+, python-pptx, lxml, Pillow and PyMuPDF. PDF export uses installed LibreOffice or PowerPoint with pywin32.
