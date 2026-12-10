#!/usr/bin/env python3
"""Build the two unrelated native packages for the synthetic example."""

import argparse
from copy import deepcopy
from io import BytesIO
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE
from pptx.util import Inches, Pt

R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def save_footer(prs, text, color, logo):
    master = prs.slide_masters[0]
    donor = prs.slides.add_slide(prs.slide_layouts[6])
    box = donor.shapes.add_textbox(Inches(0.72), Inches(7.02), Inches(7), Inches(0.30))
    box.text_frame.margin_left = 0
    box.text_frame.margin_top = 0
    p = box.text_frame.paragraphs[0]
    p.text = text
    p.font.size = Pt(11)
    p.font.color.rgb = RGBColor.from_string(color)
    native = deepcopy(box._element)
    next(node for node in native.iter() if node.tag.endswith("}cNvPr")).set("id", "900")
    master.shapes._spTree.append(native)
    if logo:
        image = Image.new("RGB", (48, 48), "#256b57")
        d = ImageDraw.Draw(image)
        d.rectangle((11, 11, 36, 36), outline="#ffffff", width=3)
        b = BytesIO()
        image.save(b, format="PNG")
        b.seek(0)
        picture = donor.shapes.add_picture(b, Inches(12), Inches(6.98), width=Inches(.31), height=Inches(.31))
        atom = deepcopy(picture._element)
        next(node for node in atom.iter() if node.tag.endswith("}cNvPr")).set("id", "901")
        blip = next(node for node in atom.iter() if node.tag.endswith("}blip"))
        img = donor.part.related_part(blip.get(f"{{{R}}}embed"))
        blip.set(f"{{{R}}}embed", master.part.relate_to(img, RELATIONSHIP_TYPE.IMAGE))
        master.shapes._spTree.append(atom)
    ref = prs.slides._sldIdLst[0]
    prs.part.drop_rel(ref.rId)
    prs.slides._sldIdLst.remove(ref)


def fixture(output):
    start = Presentation()
    start.slide_width, start.slide_height = Inches(10), Inches(7.5)
    save_footer(start, "Initial seminar format", "466182", False)
    slide = start.slides.add_slide(start.slide_layouts[1])
    slide.shapes.title.text = "Two offsets on one calibration strip"
    slide.placeholders[1].text = "Use the same calibration strip\nCompare the two recorded positions"
    run = slide.shapes.title.text_frame.paragraphs[0].runs[0]
    run.font.size = Pt(30)
    run.font.color.rgb = RGBColor.from_string("293e56")
    slide.notes_slide.notes_text_frame.text = "Describe the same strip before comparing cells. Source: fictional evidence, Setup."
    raster = Image.new("RGB", (600, 260), "#edf1f7")
    ink = ImageDraw.Draw(raster)
    ink.rectangle((36, 90, 564, 170), fill="#71889b")
    ink.rectangle((145, 60, 166, 199), fill="#215b91")
    ink.rectangle((401, 60, 422, 199), fill="#ab5e37")
    stream = BytesIO()
    raster.save(stream, format="PNG")
    stream.seek(0)
    slide.shapes.add_picture(stream, Inches(1.03), Inches(4.45), width=Inches(5.21))
    slide = start.slides.add_slide(start.slide_layouts[5])
    slide.shapes.title.text = "The second recorded offset was 4 mm"
    values = CategoryChartData()
    values.categories = ["First mark", "Second mark"]
    values.add_series("Offset", [2, 4])
    chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.55), Inches(8),
                                   Inches(4.56), values).chart
    chart.value_axis.has_title = True
    chart.value_axis.axis_title.text_frame.text = "Recorded offset (mm)"
    slide.notes_slide.notes_text_frame.text = "Read both values and units. These are two fictional positions. Source: Table 1."
    output.mkdir(parents=True, exist_ok=True)
    start.save(output/"starting.pptx")

    template = Presentation()
    template.slide_width, template.slide_height = Inches(13.333333), Inches(7.5)
    master = template.slide_masters[0]
    master.background.fill.solid()
    master.background.fill.fore_color.rgb = RGBColor.from_string("F4F8F4")
    for idx in (1, 5):
        layout = template.slide_layouts[idx]
        title = layout.placeholders.get(idx=0)
        title.left, title.top, title.width, title.height = map(Inches, (0.75, 0.55, 11.8, 0.85))
        if idx == 1:
            body = layout.placeholders.get(idx=1)
            body.left, body.top, body.width, body.height = map(Inches, (0.9, 1.76, 11.1, 2.0))
            body._element.ph.idx = 7
    save_footer(template, "Fictional workshop template", "275f4c", True)
    template.save(output/"target.pptx")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("out", type=Path)
    args = parser.parse_args()
    fixture(args.out)


if __name__ == "__main__":
    main()
