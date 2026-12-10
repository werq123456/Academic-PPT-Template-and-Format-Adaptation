# Academic PPT Template and Format Adaptation

A native PowerPoint Skill for applying an actual template and verifying the whole deck. Its adapter transfers the target master, layouts, theme and dependencies into an editable copy of a starting deck. The slide planner can also fill an original template with new source-grounded content.

## Quickstart

Read [SKILL.md](SKILL.md) and the supplied work order. On a standalone machine use Python 3.9+ and `python -m pip install -r requirements.txt`. Use installed LibreOffice or Microsoft PowerPoint to generate the PDF and PNG. In Harbor keep the case's original contracts and write deliverables under `/app/output`.

### Fictional native adaptation

[Source brief](examples/brief.md) · [Explicit page mapping](examples/adapt.json) · [Observed example output](examples/example-output.md)

```bash
python examples/make_fixture.py out
python scripts/deck.py inspect out/target.pptx --report out/template-map.json
python scripts/adapt.py out/starting.pptx out/target.pptx examples/adapt.json out/adapted.pptx --report out/conformance.json
python scripts/preview.py out/adapted.pptx out/rendered --dpi 108 --layout-report out/conformance.json --report out/rendering.json
```

This example creates a two-slide, 4:3 starting PPTX and an unrelated 16:9 native template. The adapted slides inherit the target background, footer, logo and layout geometry. The starting chart and speaker notes remain editable. The rendering report carries the page source locators directly from the conformance report. Add `--review examples/review.json` to verify the example's explicit font-size and text-position checks. See [native adaptation](references/adaptation.md), [the slide plan](references/slide-plan.md) or [source and export checks](references/source-and-render.md) for case-specific settings.

Version 1.2.0. Native build, PDF and preview helpers reuse code from the companion Academic PPT Creation and Editing Skill. The template graph adapter is specific to real master and layout transfer. Both workflows run offline with actual files. For undocumented template extensions or unsupported complex shapes, use a compatible native editor and document the result.
