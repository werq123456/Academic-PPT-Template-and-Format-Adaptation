# `academic-ppt-template-forge` — Academic PPT Template & Format Adaptation Skill

A deterministic, tool-backed Agent Skill for **template-grounded academic PPTX authoring, native OOXML whole-deck template/aspect-ratio migration (4:3 ↔ 16:9), whole-deck batch consistency verification, and native Office PDF/PNG rendering**.

## Workflow Pipeline

```
Paper PDF / Tables + Target PPTX/POTX Template (+ optional Starting PPTX)
   │
   ▼  [1] paper_intake.py inspect     ──► SHA-256 hashes, PDF text/anchors/figures,
   │                                      PPTX/POTX master/layout/theme-font inventory
   │
   ├──► Mode A: build_deck.py build   ──► Author new deck on real POTX/PPTX master (C14N verified)
   │                                      OR surgical edit (keep_slides + cross-run text patches)
   │
   ├──► Mode B: adapt_template.py     ──► Native OOXML whole-deck / scoped master & 4:3->16:9 migration
   │                                      (preserves native charts, tables, images & speaker notes)
   │
   ▼  [2] render_and_audit.py         ──► LibreOffice/PowerPoint PDF + slide PNGs + contact_sheet.png
   │                                      + batch_consistency (master %, title alignment, theme vs PDF fonts)
   │
   ▼  [3] build_result.py             ──► Dynamic /input/case.json output_contract -> result.json
```

## Quick Start & Self-Verification

```bash
pip install -r requirements.txt
python3 scripts/self_test.py
```

## Dependencies & Scope

- Python `3.9+` with `python-pptx`, `PyMuPDF`, `Pillow`, `lxml`.
- Native PDF rendering via LibreOffice Impress (`soffice`/`libreoffice`) or Microsoft PowerPoint COM (`win32com` on Windows).
- **In Scope**: Real master/layout inheritance, whole-deck template/aspect-ratio migration, proportional figure fitting, font/layout batch consistency, complementary speaker notes, and PDF/PNG verification.
- **Out of Scope**: Statistical modeling, artistic illustration, and manuscript prose editing.
