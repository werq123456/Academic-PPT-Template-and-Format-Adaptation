# Native Template Migration Guide (`adapt_template.py`)

Use `scripts/adapt_template.py` whenever a case supplies **both** an existing `starting_deck.pptx` AND a new target `template.pptx` / `template.potx` master (including 4:3 → 16:9 canvas migration or whole-deck institutional restyling).

## Command

```bash
python3 "$SKILL_DIR/scripts/adapt_template.py" \
  /input/starting_deck.pptx /input/target_template.potx \
  /app/work/adapt_plan.json /app/output/adapted.pptx \
  --report /app/output/adaptation_conformance.json
```

## Plan JSON Fields

| Field | Description |
|---|---|
| `scope` | `"all"` for whole-deck migration (every starting slide gets a target layout so no old-template slides remain!) or `"selected"` for scoped pages only. |
| `resize_to_template` | `true` when source & target canvas dimensions differ (e.g., 4:3 -> 16:9); scales unmapped free shapes proportionally and fits images without stretching. |
| `slides` | Array of `{ "slide": 1, "layout": 0, "source_locator": "...", "placeholder_map": {"0": 0, "1": 1}, "objects": [...], "inherit_text": true, "keep_slide_background": false }`. |
| `layout` | Target layout integer index, exact name, or `{"master": 0, "index": 1}` from `template_inventory.json`. |
| `placeholder_map` | Optional explicit `{"<old_idx>": <new_idx>}`. Otherwise auto-resolves via same-index -> unique same-type -> deterministic compatible slot. |
| `objects` | Optional per-shape overrides: `[{"shape_id": 5, "placeholder": 2}]` or `[{"shape_id": 6, "box_inches": [6.8, 1.7, 5.8, 4.6], "fallback_reason": "Two-column visual slot"}]`. |
| `inherit_text` | Default `true`: strips local hardcoded font/color overrides on mapped text placeholders so the target template's theme fonts & colors apply cleanly across the whole deck! |

## Minimal Copy-Paste Example (4:3 -> 16:9 Whole-Deck Migration)

```json
{
  "scope": "all",
  "resize_to_template": true,
  "slides": [
    { "slide": 1, "layout": 0, "source_locator": "starting_deck slide 1 (Title)", "inherit_text": true },
    { "slide": 2, "layout": 1, "source_locator": "starting_deck slide 2 (Method)", "inherit_text": true },
    { "slide": 3, "layout": 5, "source_locator": "starting_deck slide 3 (Results Chart + Table)", "inherit_text": true }
  ]
}
```

After running `adapt_template.py`, if you also need targeted text edits, shortening (`keep_slides`), or updated notes on the adapted deck, run `build_deck.py build` in `mode: "edit"` on `/app/output/adapted.pptx` (writing to a new output filename), then verify the entire deck with `render_and_audit.py`.
