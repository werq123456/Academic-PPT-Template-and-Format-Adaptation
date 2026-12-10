---
name: academic-ppt-template-adaptation
description: Generate a source-grounded academic PPTX on real native template layouts or adapt an existing editable deck to a supplied PPTX/POTX master. Use when template, layout, placeholder, per-page consistency and verified PDF/PNG output matter.
---

# Academic presentation template adaptation

Apply the actual template to the actual research content. Keep the source facts, native editability and scoped changes auditable.

## Inspect inputs and template constraints

- In Harbor read `/input/case.json`, `task.md`, the source materials, the real native template/starting deck, and `environment/resources.yaml` when available. Use `/app/work` for drafts and `/app/output` for real artifacts. Resolve bundled scripts relative to this `SKILL.md` under `/skills/weekly-skill`. Keep the original `case_id` and all fields and types requested by `output_contract`. Save an honest provisional result early.
- Inventory the template and any starting deck with `scripts/deck.py inspect`. Record exact canvas, target master and layout, placeholder indices and geometry, fonts/theme, required footers/logos and limits on content. Inspect rendered originals when adapting. Check whether the work order calls for a fresh deck, scoped edit or a change to the overall master and canvas. Use actual files rather than layout names alone.
- Build a page plan for the required audience, duration and slide count. Each claim, data value, figure or source citation needs its original paper/table position and version. Inspect the actual PDF and figure/caption. `scripts/paper.py` can index pages and crop original panels. Keep figures proportional, preserve scales/units and distinguish evidence from implications. Retain original uncertainty.

## Produce a native editable result

- **From the template.** Use [the slide plan](references/slide-plan.md) and `scripts/deck.py` to populate native placeholders and actual layout slots. Fit content through wording, the required layout and figure composition before reducing text size. Keep true master/theme inheritance and native charts, notes and text. Use actual data or retain a labeled original source figure where redrawing would misrepresent it.
- **From a starting deck.** Read [native template adaptation](references/adaptation.md). `scripts/adapt.py` copies the supplied master/layout/theme dependency graph, binds selected real slides to actual layout parts, maps native placeholders and preserves source objects and speaker notes. Map all slides for a canvas change. Use explicit target boxes for charts/tables or other free objects when the new design needs them. Retain source image aspect and crop intent. For highly custom assets or an ambiguous geometric mapping, use the compatible native editor and record each verified change.
- **Check every page.** Use a native renderer, such as `scripts/preview.py` with installed LibreOffice or PowerPoint. Inspect actual PDF and PNG previews alongside editable PPTX. Verify inherited logos/footer, chart labels, font substitution, text sizing/clipping, and canvas and slot geometry. Keep figure and table labels legible. If a font or linked asset cannot be resolved, record the exact missing item and the resulting deviation.

## Deliver and verify

Finish `/app/output/result.json` with the actual case identity and original contract fields. Link native PPTX, real outputs, slide evidence and notes, template/version hashes, per-page format deviations and measured checks. Reopen each artifact and confirm the required native relationships, visuals and source meaning. Distinguish missing input, unresolved scientific interpretation and an execution failure. Keep completed work where a required part remains partial.

[Offline setup and example](README.md) · [Source and rendering guide](references/source-and-render.md). Python 3.9+, python-pptx, lxml, Pillow and PyMuPDF support the included scripts. Native Office rendering uses installed LibreOffice or PowerPoint with pywin32.
