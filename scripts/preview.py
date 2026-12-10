#!/usr/bin/env python3
"""Render the native PPTX and verify actual PDF pages, raster previews and editable objects."""

import argparse
from hashlib import sha256
import json
import math
import os
from pathlib import Path
import shutil
import subprocess
import tempfile
from zipfile import ZipFile

import fitz
from pptx import Presentation
from pptx.oxml.ns import qn

from deck import all_shapes, require


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def libreoffice_export(soffice, pptx, pdf):
    with tempfile.TemporaryDirectory(prefix="ppt-proof-") as directory:
        work = Path(directory)
        run = subprocess.run([soffice, f"-env:UserInstallation={(work/'profile').as_uri()}",
                              "--headless", "--convert-to", "pdf:impress_pdf_Export",
                              "--outdir", str(work), str(pptx)],
                             capture_output=True, text=True, timeout=120)
        export = work/f"{pptx.stem}.pdf"
        if run.returncode or not export.is_file():
            raise ValueError((run.stderr or run.stdout).strip() or "LibreOffice produced no PDF")
        shutil.copyfile(export, pdf)


def powerpoint_export(pptx, pdf):
    import win32com.client

    application = win32com.client.Dispatch("PowerPoint.Application")
    prior = application.Presentations.Count
    deck = None
    try:
        # Read-only and without a presentation window. Export does not modify the input.
        deck = application.Presentations.Open(str(pptx), True, False, False)
        version = str(application.Version)
        deck.SaveAs(str(pdf), 32)
        return version
    finally:
        if deck is not None:
            deck.Close()
        if prior == 0 and application.Presentations.Count == 0:
            application.Quit()


def export(pptx, pdf, backend):
    failures = []
    if backend in {"auto", "libreoffice"}:
        exe = shutil.which("soffice") or shutil.which("libreoffice")
        if exe:
            try:
                libreoffice_export(exe, pptx, pdf)
                return "LibreOffice Impress", failures
            except (ValueError, OSError, subprocess.TimeoutExpired) as error:
                failures.append(f"LibreOffice: {error}")
        else:
            failures.append("LibreOffice executable unavailable")
    if backend in {"auto", "powerpoint"} and os.name == "nt":
        try:
            version = powerpoint_export(pptx, pdf)
            if pdf.is_file():
                return f"Microsoft PowerPoint {version}", failures
            failures.append("Microsoft PowerPoint produced no PDF")
        except Exception as error:
            failures.append(f"Microsoft PowerPoint: {error}")
    raise ValueError("No working native PPTX renderer. " + " | ".join(failures))


def phrase_check(page, phrases):
    normalized = [" ".join(page.get_text(sort=order).split()) for order in (False, True)]
    normalized.extend(" ".join(block[4].split()) for block in page.get_text("blocks") if block[6] == 0)
    return {phrase: any(" ".join(phrase.split()) in text for text in normalized) for phrase in phrases}


def native_objects(slide):
    notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    shapes = list(all_shapes(slide.shapes))
    return {"title": slide.shapes.title.text if slide.shapes.title else None,
            "layout": slide.slide_layout.name,
            "layout_part": str(slide.slide_layout.part.partname).lstrip("/"),
            "master_part": str(slide.slide_layout.slide_master.part.partname).lstrip("/"),
            "text_objects": sum(s.has_text_frame and bool(s.text.strip()) for s in shapes),
            "native_charts": sum(s.has_chart for s in shapes),
            "native_tables": sum(s.has_table for s in shapes),
            "picture_objects": sum(s._element.tag == qn("p:pic") for s in shapes),
            "native_speaker_notes_present": bool(notes and notes.text.strip())}


def pages_by_number(records, field, total):
    pages = {}
    for record in records:
        page = record[field]
        require(type(page) is int and 1 <= page <= total and page not in pages,
                f"Invalid or repeated {field} number in the review: {page!r}")
        pages[page] = record
    return pages


def read_review(path, total):
    if path is None:
        return {}
    settings = json.loads(path.read_text(encoding="utf-8-sig"))
    pages = pages_by_number(settings["pages"], "page", total)
    require(len(pages) == total, "Review needs one entry for every page of the delivered deck")
    for number, record in pages.items():
        evidence = record["evidence"]
        require(isinstance(evidence, list) and evidence and all(
            isinstance(locator, str) and locator.strip() for locator in evidence),
            f"Page {number}: supply evidence locators or an explicit uncertainty explanation")
        require(type(record.get("notes_required", False)) is bool, f"Page {number}: invalid notes requirement")
        for kind, count in record.get("min_objects", {}).items():
            require(kind in {"text_objects", "native_charts", "native_tables", "picture_objects"}
                    and type(count) is int and count >= 0, f"Page {number}: invalid editable object check")
        for anchor in record.get("anchors", []):
            require(isinstance(anchor["text"], str) and anchor["text"].strip(),
                    f"Page {number}: expected a nonempty visible anchor")
            minimum = anchor.get("min_pt", 0)
            require(type(minimum) in {float, int} and math.isfinite(minimum) and minimum >= 0,
                    f"Page {number}: invalid minimum font size")
            if "box_inches" in anchor:
                box = anchor["box_inches"]
                require(isinstance(box, list) and len(box) == 4
                        and all(type(v) in {int, float} and math.isfinite(v) for v in box)
                        and min(box) >= 0 and min(box[2:]) > 0, f"Page {number}: invalid source anchor box")
    return pages


def read_layout_report(path, fingerprint, total):
    if path is None:
        return {}, {}, None
    source = json.loads(path.read_text(encoding="utf-8-sig"))
    require((source.get("output_sha256") or source.get("pptx_sha256")) == fingerprint,
            "Layout report describes a different PPTX. Regenerate it from the actual delivered file.")
    if "page_map" in source:
        records = pages_by_number(source["page_map"], "slide", total)
        layouts = {number: {"layout_part": entry["target_layout_output"],
                            "master_part": entry["target_master_output"],
                            "layout_review": entry.get("layout_review", [])} for number, entry in records.items()}
        evidence = {number: {"source_locators": [entry["source_locator"]]} for number, entry in records.items()}
    else:
        records = pages_by_number(source["slide_map"], "page", total)
        layouts = {number: {k: entry[k] for k in ("layout_part", "master_part") if k in entry}
                   for number, entry in records.items()}
        locators = {item["id"]: f"{item['file']} · {item['locator']}" for item in source.get("sources", [])}
        evidence = {number: {"source_locators": [locators[key] for key in entry.get("evidence", [])],
                             "uncertainty": entry.get("uncertainty")} for number, entry in records.items()}
    require(layouts, "Layout report contains no mapped pages")
    unmapped = sorted(set(range(1, total+1)) - layouts.keys())
    require(source.get("scope") != "all" or not unmapped, "Whole-deck layout report omits slides")
    return layouts, evidence, {"file": str(path.resolve()), "sha256": digest(path), "unmapped_pages": unmapped}


def anchor_checks(page, anchors):
    if not anchors:
        return []
    spans = [(fitz.Rect(span["bbox"]), span["size"])
             for block in page.get_text("dict", flags=fitz.TEXTFLAGS_TEXT)["blocks"]
             for line in block.get("lines", []) for span in line["spans"]]
    checks = []
    for anchor in anchors:
        matches = page.search_for(anchor["text"])
        found = bool(matches)
        inside = None
        if "box_inches" in anchor:
            left, top, width, height = (v*72 for v in anchor["box_inches"])
            expected = fitz.Rect(left-2, top-2, left+width+2, top+height+2)
            matches = page.search_for(anchor["text"], clip=expected) if found else []
            inside = bool(matches)
        sizes = [size for span, size in spans if any(
            (span & hit).get_area() >= 0.5*min(span.get_area(), hit.get_area())
            and (span & hit).get_area() > 0 for hit in matches)]
        minimum = anchor.get("min_pt", 0)
        size_ok = not minimum or (bool(sizes) and min(sizes)+0.05 >= minimum)
        checks.append({"text": anchor["text"], "found": found, "inside_expected_box": inside,
                       "minimum_pdf_pt": round(min(sizes), 2) if sizes else None,
                       "required_minimum_pt": minimum or None,
                       "pdf_rectangles_pt": [list(hit) for hit in matches],
                       "passed": bool(matches) and size_ok})
    return checks


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("output_dir", type=Path)
    parser.add_argument("--backend", choices=["auto", "libreoffice", "powerpoint"], default="auto")
    parser.add_argument("--existing-pdf", type=Path, help="Use a real PDF already exported from this PPTX")
    parser.add_argument("--renderer", help="Renderer/version used for --existing-pdf")
    parser.add_argument("--dpi", type=int, default=144)
    parser.add_argument("--expect", action="append", default=[], metavar="PAGE=TEXT")
    parser.add_argument("--expect-font", action="append", default=[], metavar="PAGE=FAMILY")
    parser.add_argument("--review", type=Path, help="Per-page source evidence and rendered anchor checks")
    parser.add_argument("--layout-report", type=Path, help="Build/adapt report for the exact final PPTX")
    parser.add_argument("--report", type=Path, required=True)
    args = parser.parse_args()
    try:
        if not 72 <= args.dpi <= 300:
            raise ValueError("Choose 72–300 DPI for slide review")
        if args.existing_pdf and not args.renderer:
            raise ValueError("Document the native renderer used for an existing PDF")
        src = args.pptx.resolve()
        output = args.output_dir.resolve()
        pdf = output/f"{src.stem}.pdf"
        report_path = args.report.resolve()
        protected = {src, pdf}
        if args.existing_pdf:
            protected.add(args.existing_pdf.resolve())
        protected.update(path.resolve() for path in (args.review, args.layout_report) if path)
        if any(report_path == path or (report_path.exists() and path.exists() and report_path.samefile(path))
               for path in protected):
            raise ValueError("Keep the report path distinct from the deck and PDF")
        with ZipFile(src) as package:
            bad = package.testzip()
            if bad:
                raise ValueError(f"Damaged PPTX package entry: {bad}")
        prs = Presentation(str(src))
        png_paths = {output/f"slide-{index:02d}.png" for index in range(1, len(prs.slides)+1)}
        if report_path in png_paths or protected & png_paths:
            raise ValueError("Keep input and report paths distinct from the PNG previews")
        pptx_hash = digest(src)
        reviews = read_review(args.review, len(prs.slides))
        mappings, evidence_map, layout_summary = read_layout_report(args.layout_report, pptx_hash, len(prs.slides))
        expected = {}
        for phrase in args.expect:
            index, value = phrase.split("=", 1)
            page = int(index)
            if not 1 <= page <= len(prs.slides) or not value.strip():
                raise ValueError(f"Invalid expected content {phrase!r}")
            expected.setdefault(page, []).append(value)
        expected_fonts = {}
        for requested in args.expect_font:
            number, family = requested.split("=", 1)
            page = int(number)
            if not 1 <= page <= len(prs.slides) or not family.strip():
                raise ValueError(f"Invalid expected font {requested!r}")
            expected_fonts.setdefault(page, []).append(family.strip())
        output.mkdir(parents=True, exist_ok=True)
        if args.existing_pdf:
            if args.existing_pdf.resolve() != pdf:
                shutil.copyfile(args.existing_pdf, pdf)
            engine, failures = args.renderer, []
        else:
            with tempfile.TemporaryDirectory(prefix="slide-render-") as folder:
                fresh = Path(folder)/pdf.name
                engine, failures = export(src, fresh, args.backend)
                shutil.copyfile(fresh, pdf)
        reports, text_issues = [], []
        with fitz.open(str(pdf)) as doc:
            if not doc.is_pdf or len(doc) != len(prs.slides):
                raise ValueError(f"Native output has {len(doc)} PDF pages for {len(prs.slides)} PPTX slides")
            expected_points = [prs.slide_width/12700, prs.slide_height/12700]
            for index, (page, slide) in enumerate(zip(doc, prs.slides), start=1):
                size = [round(page.rect.width, 3), round(page.rect.height, 3)]
                same_size = all(abs(a-b) <= 1.5 for a, b in zip(size, expected_points))
                pixels = page.get_pixmap(dpi=args.dpi, alpha=False)
                if not page.get_contents() or pixels.is_unicolor:
                    text_issues.append(f"page {index} appears blank")
                path = output/f"slide-{index:02d}.png"
                pixels.save(str(path))
                with fitz.open(str(path)) as check:
                    if check.page_count != 1:
                        raise ValueError(f"Could not reopen {path}")
                native = native_objects(slide)
                title = " ".join((native["title"] or "").split())
                required_text = expected.get(index, [])
                phrases = phrase_check(page, [*required_text, title] if title else required_text)
                text_checks = {phrase: phrases[phrase] for phrase in required_text}
                if not same_size:
                    text_issues.append(f"page {index} dimensions differ from the native canvas")
                if not all(text_checks.values()):
                    text_issues.append(f"page {index} expected PDF text missing: "+
                                       ", ".join(p for p in text_checks if not text_checks[p]))
                fonts = page.get_fonts()
                names = sorted({font[3] for font in fonts})
                font_checks = {expected: any(expected.casefold() in family.split("+")[-1].casefold()
                                             for family in names)
                               for expected in expected_fonts.get(index, [])}
                if not all(font_checks.values()):
                    text_issues.append(f"page {index} required PDF font missing: {font_checks}; found {names}")
                mapping = mappings.get(index)
                if mapping:
                    for field in ("layout_part", "master_part"):
                        if field in mapping and native[field] != mapping[field]:
                            text_issues.append(f"page {index} reopened {field} differs from the layout report")
                review = reviews.get(index, {})
                evidence = evidence_map.get(index, {})
                locators = list(dict.fromkeys([*evidence.get("source_locators", []), *review.get("evidence", [])]))
                anchor_results = anchor_checks(page, review.get("anchors", []))
                for anchor in anchor_results:
                    if not anchor["passed"]:
                        text_issues.append(f"page {index} missing, clipped or undersized anchor: {anchor['text']}")
                if review.get("notes_required") and not native["native_speaker_notes_present"]:
                    text_issues.append(f"page {index} is missing required native notes")
                for kind, minimum in review.get("min_objects", {}).items():
                    if native[kind] < minimum:
                        text_issues.append(f"page {index} contains {native[kind]} {kind}, expected {minimum}")
                reports.append({"page": index, **native, "pdf_points": size,
                                "size_matches_native": same_size, "vector_paths": len(page.get_drawings()),
                                "pdf_fonts": names, "font_checks": font_checks,
                                "embedded_fonts": sorted({f[3] for f in fonts if f[0] and doc.extract_font(f[0])[-1]}),
                                "text_checks": text_checks, "layout_mapping": mapping,
                                "native_title_found_in_pdf_text": phrases.get(title),
                                "source_locators": locators, "uncertainty": evidence.get("uncertainty"),
                                "rendered_anchors": anchor_results,
                                "png": str(path),
                                "pixel_size": [pixels.width, pixels.height], "png_sha256": digest(path)})
        report = {"pptx": str(src), "pptx_sha256": pptx_hash, "pdf": str(pdf),
                  "pdf_sha256": digest(pdf), "renderer": engine, "renderer_fallbacks": failures,
                  "layout_report": layout_summary, "review_sha256": digest(args.review) if args.review else None,
                  "pages": len(reports), "dpi": args.dpi, "color": "RGB", "checks": reports, "issues": text_issues}
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(report, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")
        if text_issues:
            raise ValueError(" | ".join(text_issues))
    except (ValueError, KeyError, TypeError, AttributeError, OSError, RuntimeError) as error:
        parser.exit(1, f"preview: {error}\n")


if __name__ == "__main__":
    main()
