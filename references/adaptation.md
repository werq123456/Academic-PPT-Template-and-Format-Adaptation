# Native template adapter

## Map the original file to actual layout slots

Use `python scripts/deck.py inspect starting.pptx --report before.json` and repeat with the target PPTX/POTX. Use actual IDs, indices and canvas from those reports. `scripts/adapt.py` retains beginning slide order, real source objects and notes. It copies the template's master, layout, theme and internal dependencies into the editable package. It remaps relationship paths so each adapted slide points at the imported layout and that layout points at the imported master.

```bash
python scripts/adapt.py starting.pptx target.pptx adaptation.json adapted.pptx --report conformance.json
```

| Field | Meaning |
|---|---|
| `slide_count` | Optional exact required slide count. |
| `scope` | Use `all` for a whole-deck template migration. Every slide needs a mapping even if dimensions stay the same. Use `selected` for a scoped operation. |
| `resize_to_template` | Required when actual canvas sizes differ. In that case map every starting slide. With equal canvas sizes you can map only requested slides. |
| `slides` | `[{slide,layout,source_locator,placeholder_map?,objects?,inherit_text?,keep_slide_background?}]`. Use the one-based starting slide index and the precise source or work order locator. |
| `layout` | Actual layout name, zero-based index, or `{master,index/name}`. Use `deck.py inspect`. |
| `placeholder_map` | Object whose string keys are source placeholder indices and numeric values are target placeholder indices. Explicit assignments are reserved first. An occupied source placeholder can use a compatible same-index target. When the index differs, a single remaining source and target of the exact same type can be paired automatically. The report labels each assignment; if there are several candidates, choose the intended slot explicitly. |
| `objects` | Entries with top-level `shape_id` and exactly one of `placeholder` or `box_inches:[left,top,width,height]`. For populated source placeholders with no compatible target slot, an explicit box and `fallback_reason` preserve the editable object on the new native layout. Its detached status is recorded and its typography must be checked visually. |
| `inherit_text` | Defaults true for mapped native text placeholders. Removes local font/size/fill overrides so layout styling can apply. Emphasis and scientific content remain. Set false for intentional local overrides that must be preserved. |
| `keep_slide_background` | Defaults false, allowing the target master to supply background and master shapes instead of a source slide override. Set true when the requested scope keeps the original override and verify its visual effect. |

Mapped placeholder text adopts real target geometry. Photos and plots placed into new picture rectangles fit at their actual aspect. Existing deliberate cropping is kept. Unmapped free shapes keep geometry for equal canvas sizes or receive uniform centered scaling for different sizes. Review each one because a scientific figure may need a more appropriate explicit slot. Empty source placeholders are omitted. Template selection is explicit when several layouts share a name.

## Interpret the report and verify rendering

The conformance report has exact source and result hashes, before/after canvas sizes, each slide's real imported layout/master part, reopened placeholder IDs and geometry, and any unmapped pages. Original chart/workbook, sources and notes remain in the file. The adapter reopens the PPTX, validates target relationships and compares original text and speaker notes. The supplied template bodies are checked against the imported parts. The master layout identifiers are rekeyed where needed to avoid collisions, and their changes are recorded. The original masters can remain in the package for unadapted pages. Any external template relationships are noted and need separate verification.

Render both files in the desired native editor. Use `--expect-font PAGE=FAMILY` to check a required PDF font family on a particular page. Compare every required page at the intended reading size. Check visible master content, correct crop and units, chart editability, font/character coverage, required notes, and no clipped or newly overlapping elements. The structural tests cannot determine scientific accuracy or whether a retained decoration should have been remapped. Complex groups, multi-level charts, animation-heavy masters or nonstandard documents can require use of the target native editor.
