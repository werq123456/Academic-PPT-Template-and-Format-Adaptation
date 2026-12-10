# Source preparation and rendering

## Extract and map paper evidence

```bash
python scripts/paper.py extract paper.pdf --report extracted-pages.json
python scripts/paper.py crop paper.pdf figure.png --page 5 \
  --rect 62 120 523 406 --dpi 240 --report figure-crop.json
```

The page index starts at one and is distinct from the printed page label. Crop coordinates are PDF points from the top-left of the rendered page. View the PDF page and check the figure panel, axes, units, sample conditions, legend and caption before attaching a citation. Use actual data files when rebuilding a chart. Retain the original figure for complex published encodings when a redraw would lose evidence. In that case keep the slide text and its figure placement editable, and identify the crop as a source image. Verify math signs, italic symbols, intervals and equation numbering against the paper. Scans and encrypted files require the existing OCR tools or an authorized readable copy, respectively.

Write one short presenter cue per idea, with a transition or qualifying point. Time the slides against the audience and the allowed slot. If an item is only for Q&A, use the notes or a permitted appendix while honoring slide count. The rendered slide should include enough source identification to distinguish the paper's results from context or other authors.

## Export and verify a native PPTX

```bash
python scripts/preview.py talk.pptx rendered --dpi 144 \
  --layout-report slide-map.json --report rendering.json
```

`--backend libreoffice` or `--backend powerpoint` selects an installed native renderer. If the case prescribes its own office exporter, pass the actual final exported PDF using `--existing-pdf PATH --renderer "Actual renderer and version"`. The script compares native and PDF page counts and dimensions, writes one reopening-tested RGB PNG per page, and hashes the actual files. `--layout-report` accepts the report from `deck.py build` or `adapt.py`, checks the final file hash and reopened layout/master paths, and fills the page source locators from the original plan. It also records whether the native title was found in the extracted PDF text, an observation to inspect if the title is outlined. A stale report is rejected before export.

Add `--review review.json` for additional case-specific page checks using [the fictional review plan](../examples/review.json). Make one row for each page:

| Field | What to enter |
|---|---|
| `page` | One-based page number in the delivered PPTX. |
| `evidence` | Nonempty list of exact document/figure/table locators or an explicit uncertainty description. Record each important claim in the case's evidence mapping as well. |
| `notes_required` | True if that page must have native speaker notes. |
| `min_objects` | Minimum counts of native `native_charts`, `native_tables`, `text_objects` or `picture_objects` as required. |
| `anchors` | Important visible text, which can include a number with its unit, source label, slide title or recurring footer. Optionally supply `box_inches:[left,top,width,height]` and `min_pt` from the template or case. With a box, position and size are checked against the text inside that box. PDF text positions and measured font sizes are written into the report. |

Use `--expect PAGE=TEXT` for additional phrase checks and `--expect-font PAGE=FAMILY` for fonts explicitly required on that page. An anchor may need a shorter excerpt when PDF text is split or vectorized. Inspect that PDF to resolve the cause and state any visual-only verification. The script writes failed per-page checks before exiting unsuccessfully. Check all PNGs for label/axis legibility, intentional overlays, contrast, correct source crop, recurring template graphics and missing glyphs. Compare the actual beginning and ending slides on an edit. PDF text coordinates and native object counts are measured checks, while evidence meaning and visual quality need review.

Use the case's requested naming and paths. Include the editable PPTX, the rendered exports, the slide evidence map, and notes/presenter script when requested. Include versions, uncertainty and the change record in the case's own `result.json` schema.
