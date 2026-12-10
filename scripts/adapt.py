#!/usr/bin/env python3
"""Import a real PowerPoint master graph and bind existing slides to its layouts."""

import argparse
from collections import Counter
from copy import copy, deepcopy
from hashlib import sha256
import json
import math
from pathlib import Path
import posixpath
import re
import tempfile
from itertools import combinations
from zipfile import BadZipFile, ZipFile

from lxml import etree
from pptx import Presentation

from deck import SLOT_TYPES, load_powerpoint, maybe_layout

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = {"p": P, "a": A, "r": R, "rel": REL, "ct": CT}
PRES = "ppt/presentation.xml"
CONTENT = "[Content_Types].xml"
EMU = 914400


def need(ok, reason):
    if not ok:
        raise ValueError(reason)


def q(ns, name):
    return f"{{{ns}}}{name}"


def x(root, path, **values):
    return etree._Element.xpath(root, path, namespaces=NS, **values)


def one(elements, subject):
    need(len(elements) == 1, f"{subject}: expected one match, got {len(elements)}")
    return elements[0]


def parse(raw):
    return etree.fromstring(raw, parser=etree.XMLParser(no_network=True, resolve_entities=False))


def serialize(node):
    return etree.tostring(node, encoding="UTF-8", xml_declaration=True, standalone=True)


def checksum(data):
    return sha256(data).hexdigest()


def rpath(owner):
    directory, leaf = posixpath.split(owner)
    return posixpath.join(directory, "_rels", leaf+".rels")


def target(owner, relationship):
    value = relationship.get("Target")
    need(value, f"{owner}: relationship target missing")
    absolute = posixpath.normpath(posixpath.join(posixpath.dirname(owner), value)).lstrip("/")
    need(absolute != ".." and not absolute.startswith("../"), "Invalid internal relationship")
    return absolute


class Archive:
    """Read source parts without flattening a native presentation."""
    def __init__(self, archive):
        self.zip = archive
        self.names = set(archive.namelist())
        need(len(self.names) == len(archive.namelist()), "Duplicate Office package member")
        manifest = parse(archive.read(CONTENT))
        self.types = {node.get("PartName").lstrip("/"): node.get("ContentType")
                      for node in x(manifest, "./ct:Override")}
        self.defaults = {node.get("Extension").lower(): node.get("ContentType")
                         for node in x(manifest, "./ct:Default")}

    def tree(self, name):
        return parse(self.zip.read(name))

    def relationships(self, owner):
        name = rpath(owner)
        return self.tree(name) if name in self.names else None

    def type_for(self, name):
        return self.types.get(name) or self.defaults.get(name.rsplit(".", 1)[-1].lower())


class Imported:
    """Copy and relink the template graph into unoccupied package paths."""
    def __init__(self, source, original):
        self.source = source
        self.used = set(original.names)
        self.graph = {}
        self.parts = {}
        self.types = {}
        self.external = []

    def unique(self, name):
        stem, extension = posixpath.splitext(name)
        prefix = re.sub(r"\d+$", "", stem)
        if prefix == stem:
            prefix += "Imported"
        i = 1
        while f"{prefix}{i}{extension}" in self.used:
            i += 1
        path = f"{prefix}{i}{extension}"
        self.used.add(path)
        return path

    def add(self, original_name):
        if original_name in self.graph:
            return self.graph[original_name]
        need(original_name != PRES and not original_name.startswith("ppt/slides/"),
             "Template master graph unexpectedly references a presentation or slide")
        need(original_name in self.source.names, f"Template dependency is missing: {original_name}")
        content_type = self.source.type_for(original_name)
        need(content_type, f"Template member has no content type: {original_name}")
        new_name = self.unique(original_name)
        self.graph[original_name] = new_name
        self.parts[new_name] = self.source.zip.read(original_name)
        self.types[new_name] = content_type
        relations = self.source.relationships(original_name)
        if relations is not None:
            for relation in x(relations, "./rel:Relationship"):
                if relation.get("TargetMode") == "External":
                    self.external.append({"part": original_name, "relation": relation.get("Id")})
                else:
                    related = self.add(target(original_name, relation))
                    relation.set("Target", posixpath.relpath(related, posixpath.dirname(new_name)))
            self.parts[rpath(new_name)] = serialize(relations)
        return new_name


def partname(native):
    return str(native.part.partname).lstrip("/")


def rel_for(relations, kind):
    return one([rel for rel in x(relations, "./rel:Relationship")
                if rel.get("Type", "").endswith("/"+kind)], kind+" relationship")


def free_rid(relations):
    known = {rel.get("Id") for rel in x(relations, "./rel:Relationship")}
    n = 1
    while f"rId{n}" in known:
        n += 1
    return f"rId{n}"


def add_master(presentation, relations, master, id_value):
    registry = one(x(presentation, "./p:sldMasterIdLst"), "slide master registry")
    rid = free_rid(relations)
    etree.SubElement(registry, q(P, "sldMasterId"), {"id": str(id_value), q(R, "id"): rid})
    etree.SubElement(relations, q(REL, "Relationship"), {
        "Id": rid, "Type": R+"/slideMaster", "Target": posixpath.relpath(master, "ppt")})


def actual_bounds(shape):
    bounds = tuple(getattr(shape, k) for k in ("left", "top", "width", "height"))
    need(all(isinstance(v, int) for v in bounds), f"{shape.name}: layout does not define complete geometry")
    return bounds


def as_inches(rect):
    return [round(v/EMU, 4) for v in rect]


def base_shape_xml(root, ident):
    matches = x(root, "./p:cSld/p:spTree/*[p:nvSpPr/p:cNvPr[@id=$id] or p:nvPicPr/p:cNvPr[@id=$id] "
               "or p:nvGraphicFramePr/p:cNvPr[@id=$id] or p:nvCxnSpPr/p:cNvPr[@id=$id] "
               "or p:nvGrpSpPr/p:cNvPr[@id=$id]]", id=str(ident))
    return one(matches, f"Native top-level shape {ident}")


def transform(node, create=False):
    existing = x(node, "./p:spPr/a:xfrm | ./p:xfrm | ./p:grpSpPr/a:xfrm")
    if existing or not create:
        return existing[0] if existing else None
    if node.tag == q(P, "graphicFrame"):
        result = etree.Element(q(P, "xfrm"))
        node.insert(1, result)
    else:
        parent = one(x(node, "./p:spPr | ./p:grpSpPr"), "native shape transform owner")
        result = etree.Element(q(A, "xfrm"))
        parent.insert(0, result)
    etree.SubElement(result, q(A, "off"))
    etree.SubElement(result, q(A, "ext"))
    return result


def resize_node(node, rect):
    shape_transform = transform(node, True)
    off = one(x(shape_transform, "./a:off"), "shape offset")
    ext = one(x(shape_transform, "./a:ext"), "shape extent")
    for key, value, parent in zip(("x", "y", "cx", "cy"), rect, (off, off, ext, ext)):
        parent.set(key, str(int(value)))


def contains(outer, aspect):
    left, top, width, height = outer
    a = min(width, round(height*aspect))
    b = min(height, round(width/aspect))
    return left+(width-a)//2, top+(height-b)//2, a, b


def placeholder_marker(node, target_shape):
    actual = one(x(target_shape._element, "./*/p:nvPr/p:ph"), "template placeholder")
    nv = one(x(node, "./*/p:nvPr"), "native object placeholder owner")
    prior = x(nv, "./p:ph")
    if prior:
        nv.replace(prior[0], deepcopy(actual))
    else:
        nv.insert(0, deepcopy(actual))


def inherit_text(node):
    for run in x(node, ".//a:rPr | .//a:defRPr | .//a:endParaRPr"):
        for key in ("sz", "kern", "spc"):
            run.attrib.pop(key, None)
        for child in list(run):
            if child.tag in {q(A, tag) for tag in ("latin", "ea", "cs", "solidFill", "gradFill", "pattFill",
                                                     "blipFill", "noFill", "grpFill")}:
                run.remove(child)


def is_empty_placeholder(shape):
    return shape.has_text_frame and not shape.text.strip() and not shape.has_chart and not shape.has_table \
        and shape._element.tag == q(P, "sp")


def numeric_box(item, canvas):
    provided = item["box_inches"]
    need(isinstance(provided, list) and len(provided) == 4 and all(type(i) in {int,float} and math.isfinite(i) for i in provided),
         "Object box must be four finite inch values")
    rect = tuple(round(z*EMU) for z in provided)
    check_rect(rect, canvas, "new object box")
    return rect


def check_rect(rect, canvas, message):
    left, top, width, height = rect
    need(min(left, top) >= 0 and width > 0 and height > 0 and left+width <= canvas[0]+2 and top+height <= canvas[1]+2,
         f"{message}: geometry is outside the chosen canvas")


def picture_aspect(native, bounds):
    clip = x(native._element, "./p:blipFill/a:srcRect")
    if clip and any(float(v) for v in clip[0].attrib.values()):
        return bounds[2]/bounds[3]
    pixels = native.image.size
    return pixels[0]/pixels[1]


def shape_content_kind(shape):
    if shape.has_chart:
        return "chart"
    if shape.has_table:
        return "table"
    if shape._element.tag == q(P, "pic"):
        return "image"
    if shape.has_text_frame:
        return "text"
    return None


def compatible_slot(shape, slot):
    kind = shape_content_kind(shape)
    slot_type = slot.placeholder_format.type
    return (not kind or slot_type in SLOT_TYPES[kind]
            or (shape.is_placeholder and shape.placeholder_format.type == slot_type))


def assign_slots(shapes, placements, explicit, slots):
    """Resolve explicit assignments first, then safe defaults for occupied placeholders."""
    assigned, used, pending = {}, set(), []

    def bind(shape, idx, method):
        need(type(idx) is int and idx in slots and idx not in used,
             f"{shape.name}: target placeholder {idx!r} is missing or already assigned")
        need(compatible_slot(shape, slots[idx]),
             f"{shape.name}: target placeholder {idx} cannot hold this object; use another slot or an explicit box")
        assigned[shape.shape_id] = (idx, method)
        used.add(idx)

    for shape in shapes.values():
        placement = placements.get(shape.shape_id)
        if placement is not None:
            if "placeholder" in placement:
                bind(shape, placement["placeholder"], "explicit")
            continue
        if not shape.is_placeholder or is_empty_placeholder(shape):
            continue
        old_idx = shape.placeholder_format.idx
        if str(old_idx) in explicit:
            bind(shape, explicit[str(old_idx)], "explicit")
        else:
            pending.append(shape)

    unresolved = []
    for shape in pending:
        idx = shape.placeholder_format.idx
        if idx in slots and idx not in used and compatible_slot(shape, slots[idx]):
            bind(shape, idx, "same_index")
        else:
            unresolved.append(shape)

    unmapped_types = Counter(shape.placeholder_format.type for shape in unresolved)
    for shape in unresolved:
        original = shape.placeholder_format
        candidates = [idx for idx, slot in slots.items()
                      if idx not in used and slot.placeholder_format.type == original.type]
        need(len(candidates) == 1 and unmapped_types[original.type] == 1,
             f"{shape.name} (shape {shape.shape_id}, source placeholder {original.idx}): "
             f"map explicitly or provide a fallback box; available same-type targets: {candidates}")
        bind(shape, candidates[0], "unique_type")
    return assigned


def adapt_shapes(root, slide, layout, spec, old_canvas, new_canvas):
    slots = {shape.placeholder_format.idx: shape for shape in layout.placeholders}
    by_id = {shape.shape_id: shape for shape in slide.shapes}
    slot_map = spec.get("placeholder_map", {})
    shape_targets = {}
    for item in spec.get("objects", []):
        shape_id = item["shape_id"]
        need(type(shape_id) is int and shape_id in by_id and shape_id not in shape_targets, "Unknown or duplicate top-level shape target")
        need(("placeholder" in item) != ("box_inches" in item), "Specify a template placeholder or an explicit box")
        shape_targets[shape_id] = item
    assigned = assign_slots(by_id, shape_targets, slot_map, slots)
    condition = bool(spec.get("inherit_text", True))
    uniform = min(new_canvas[0]/old_canvas[0], new_canvas[1]/old_canvas[1])
    pad = ((new_canvas[0]-old_canvas[0]*uniform)/2, (new_canvas[1]-old_canvas[1]*uniform)/2)
    records, omitted = [], []
    for idx, shape in by_id.items():
        placement = shape_targets.get(idx)
        old_placeholder = shape.placeholder_format.idx if shape.is_placeholder else None
        if not placement and old_placeholder is not None and is_empty_placeholder(shape):
            element = base_shape_xml(root, idx)
            element.getparent().remove(element)
            omitted.append(idx)
            continue
        node = base_shape_xml(root, idx)
        box_old = actual_bounds(shape)
        target_slot, match = assigned.get(idx, (None, None))
        fallback = None
        if target_slot is not None:
            native_slot = slots[target_slot]
            placeholder_marker(node, native_slot)
            box = actual_bounds(native_slot)
            check_rect(box, new_canvas, shape.name)
            if node.tag == q(P, "sp"):
                current = transform(node)
                if current is not None:
                    current.getparent().remove(current)
            elif node.tag == q(P, "pic"):
                box = contains(box, picture_aspect(shape, box_old))
                resize_node(node, box)
            else:
                resize_node(node, box)
            if condition and node.tag == q(P, "sp"):
                inherit_text(node)
            status = "target_placeholder"
        elif placement is not None:
            if old_placeholder is not None:
                fallback = placement.get("fallback_reason")
                need(isinstance(fallback, str) and fallback.strip(),
                     f"{shape.name}: record why this placeholder requires a fallback box")
                marker = one(x(node, "./*/p:nvPr/p:ph"), "source placeholder to detach")
                marker.getparent().remove(marker)
            box = numeric_box(placement, new_canvas)
            if node.tag == q(P, "pic"):
                box = contains(box, picture_aspect(shape, box_old))
            resize_node(node, box)
            status = "fallback_box" if fallback else "explicit_target_box"
        elif old_canvas != new_canvas:
            left, top, width, height = box_old
            box = tuple(round(v) for v in (pad[0]+left*uniform, pad[1]+top*uniform, width*uniform, height*uniform))
            check_rect(box, new_canvas, shape.name)
            resize_node(node, box)
            status = "proportional_canvas_fit"
        else:
            box = box_old
            status = "retained_object"
        records.append({"id": idx, "source_placeholder": old_placeholder, "target_placeholder": target_slot,
                        "placement": status, "slot_match": match, "fallback_reason": fallback,
                        "old_box_inches": as_inches(box_old),
                        "new_box_inches": as_inches(box)})
    return records, omitted


def part_inventory(package):
    return {name: checksum(package.zip.read(name)) for name in package.names}


def notes_signature(slide):
    notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    return notes.text if notes is not None else None


def visible_text(slide):
    return {shape.shape_id: shape.text for shape in slide.shapes if shape.has_text_frame and shape.text.strip()}


def overlaps(a, b):
    return (a[0] < b[0]+b[2] and b[0] < a[0]+a[2] and
            a[1] < b[1]+b[3] and b[1] < a[1]+a[3])


def check_geometry(record, page):
    shapes = {shape.shape_id: shape for shape in page.shapes}
    objects = record["objects"]
    warnings = []
    for item in objects:
        shape = shapes[item["id"]]
        actual = as_inches(actual_bounds(shape))
        item["reopened_box_inches"] = actual
        idx = shape.placeholder_format.idx if shape.is_placeholder else None
        need(idx == item["target_placeholder"],
             f"Slide {record['slide']} shape {item['id']}: reopened placeholder differs from the plan")
        expected = item["new_box_inches"]
        need(all(abs(a-b) < 0.015 for a,b in zip(actual,expected)),
             f"Slide {record['slide']} shape {item['id']}: native geometry did not match the plan")
    for a, b in combinations(objects, 2):
        if overlaps(a["reopened_box_inches"], b["reopened_box_inches"]) and \
                not overlaps(a["old_box_inches"], b["old_box_inches"]):
            warnings.append(f"New overlap between shapes {a['id']} and {b['id']}; inspect the render")
    record["layout_review"] = warnings


def adapt(source, template, plan, destination):
    old = Presentation(str(source))
    target_prs = load_powerpoint(template)
    existing = (old.slide_width, old.slide_height)
    required = (target_prs.slide_width, target_prs.slide_height)
    chosen = {}
    for item in plan["slides"]:
        page = item["slide"]
        need(type(page) is int and 1 <= page <= len(old.slides) and page not in chosen,
             "The mapping requires distinct real starting slide numbers")
        need(isinstance(item.get("source_locator"), str) and item["source_locator"].strip(),
             f"Slide {page}: preserve a source locator or work-order change reference")
        chosen[page] = (item, maybe_layout(target_prs, item["layout"]))
    need(chosen, "No slides in the requested adaptation")
    if "slide_count" in plan:
        need(len(old.slides) == plan["slide_count"], "Starting slide count conflicts with the work order")
    scope = plan.get("scope", "selected")
    need(scope in {"all", "selected"}, "Scope must be all or selected")
    if scope == "all":
        need(len(chosen) == len(old.slides), "Whole-deck adaptation requires a layout for every starting slide")
    if existing != required:
        need(plan.get("resize_to_template") is True and len(chosen) == len(old.slides),
             "For a different canvas, explicitly resize and map every starting slide")
    dest = destination.resolve()
    dest.parent.mkdir(parents=True, exist_ok=True)
    original_hash, template_hash = (checksum(p.read_bytes()) for p in (source, template))
    with ZipFile(source) as src, ZipFile(template) as tpl, tempfile.TemporaryDirectory(dir=dest.parent) as folder:
        old_package, tpl_package = Archive(src), Archive(tpl)
        inventory = part_inventory(old_package)
        copied = Imported(tpl_package, old_package)
        manifest = old_package.tree(CONTENT)
        presentation = old_package.tree(PRES)
        presentation_rels = old_package.relationships(PRES)
        allocated = [2147483647, *map(int, x(presentation, "./p:sldMasterIdLst/p:sldMasterId/@id"))]
        for current in (old, target_prs):
            for master in current.slide_masters:
                allocated.extend(map(int, x(master._element, "./p:sldLayoutIdLst/p:sldLayoutId/@id")))
        next_id = max(allocated)+1
        imported_masters = {}
        rekeyed_layout_ids = {}
        report = []
        replacements = {}
        for page, (item, layout) in sorted(chosen.items()):
            master_original = partname(layout.slide_master)
            if master_original not in imported_masters:
                master_name = copied.add(master_original)
                imported_masters[master_original] = master_name
                add_master(presentation, presentation_rels, master_name, next_id)
                next_id += 1
                root_master = parse(copied.parts[master_name])
                id_changes = {}
                for entry in x(root_master, "./p:sldLayoutIdLst/p:sldLayoutId"):
                    id_changes[str(next_id)] = entry.get("id")
                    entry.set("id", str(next_id))
                    next_id += 1
                if id_changes:
                    copied.parts[master_name] = serialize(root_master)
                    rekeyed_layout_ids[master_name] = id_changes
            new_layout = copied.graph[partname(layout)]
            slide = old.slides[page-1]
            old_slide_part = partname(slide)
            root = old_package.tree(old_slide_part)
            if not item.get("keep_slide_background"):
                for element in x(root, "./p:cSld/p:bg | ./p:clrMapOvr"):
                    element.getparent().remove(element)
                root.attrib.pop("showMasterSp", None)
            records, omitted = adapt_shapes(root, slide, layout, item, existing, required)
            links = old_package.relationships(old_slide_part)
            rel_for(links, "slideLayout").set("Target", posixpath.relpath(new_layout, posixpath.dirname(old_slide_part)))
            replacements[old_slide_part] = serialize(root)
            replacements[rpath(old_slide_part)] = serialize(links)
            report.append({"slide": page, "source_locator": item["source_locator"],
                           "starting_layout": slide.slide_layout.name, "target_layout": layout.name,
                           "target_layout_source": partname(layout), "target_layout_output": new_layout,
                           "target_master_source": master_original, "target_master_output": imported_masters[master_original],
                           "objects": records, "discarded_unfilled_placeholder_ids": omitted})
        for name, kind in copied.types.items():
            etree.SubElement(manifest, q(CT, "Override"), {"PartName": "/"+name, "ContentType": kind})
        if existing != required:
            node = one(x(presentation, "./p:sldSz"), "presentation canvas")
            node.set("cx", str(required[0]))
            node.set("cy", str(required[1]))
            incoming = one(x(tpl_package.tree(PRES), "./p:sldSz"), "template canvas")
            if incoming.get("type"):
                node.set("type", incoming.get("type"))
            else:
                node.attrib.pop("type", None)
        replacements.update({CONTENT: serialize(manifest), PRES: serialize(presentation),
                             rpath(PRES): serialize(presentation_rels)})
        out = Path(folder)/"candidate.pptx"
        with ZipFile(out, "w") as archive:
            for member in src.infolist():
                value = replacements[member.filename] if member.filename in replacements else src.read(member.filename)
                archive.writestr(copy(member), value)
            for name, value in copied.parts.items():
                archive.writestr(name, value)
        reopened = Presentation(str(out))
        need(len(reopened.slides) == len(old.slides), "Slide count changed after native reopening")
        need((reopened.slide_width,reopened.slide_height) == required, "Output physical canvas differs from template")
        for i, (before, after) in enumerate(zip(old.slides, reopened.slides), start=1):
            need(visible_text(before) == visible_text(after) and notes_signature(before) == notes_signature(after),
                 f"Slide {i}: text or speaker notes changed")
        for record in report:
            after = reopened.slides[record["slide"]-1]
            need(partname(after.slide_layout) == record["target_layout_output"] and
                 partname(after.slide_layout.slide_master) == record["target_master_output"],
                 f"Slide {record['slide']}: target layout/master relationships did not survive reopening")
            check_geometry(record, after)
        with ZipFile(out) as exported:
            need(exported.testzip() is None, "The output ZIP has a damaged package member")
            unchanged = [name for name in inventory if name not in replacements]
            need(all(checksum(exported.read(name)) == inventory[name] for name in unchanged),
                 "Unexpected native source asset changes")
            for original, output in copied.graph.items():
                actual, expected = exported.read(output), tpl.read(original)
                if output in rekeyed_layout_ids:
                    restored = parse(actual)
                    ids = rekeyed_layout_ids[output]
                    for entry in x(restored, "./p:sldLayoutIdLst/p:sldLayoutId"):
                        entry.set("id", ids[entry.get("id")])
                    actual = etree.tostring(restored, method="c14n")
                    expected = etree.tostring(parse(expected), method="c14n")
                need(actual == expected, f"Imported template part body differs from {original}")
        out.replace(dest)
    return {"starting_deck": str(source), "starting_sha256": original_hash, "template": str(template),
            "template_sha256": template_hash, "output": str(dest), "output_sha256": checksum(dest.read_bytes()),
            "source_canvas_inches": [round(v/EMU,4) for v in existing], "target_canvas_inches": [round(v/EMU,4) for v in required],
            "slide_count": len(old.slides), "scope": scope, "page_map": report,
            "unmapped_pages": sorted(set(range(1, len(old.slides)+1)) - chosen.keys()), "imported_template_parts": copied.graph,
            "external_template_dependencies": copied.external, "layout_id_remapping": rekeyed_layout_ids,
            "unchanged_original_part_count": len(unchanged),
            "verification": "Original slide text and notes retained. Native master and layout links verified after reopening."}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("starting_deck", type=Path)
    parser.add_argument("template", type=Path)
    parser.add_argument("plan", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--report", type=Path, required=True)
    args = parser.parse_args()
    paths = [p.resolve() for p in vars(args).values()]
    if len(set(paths)) != len(paths) or any(a.exists() and b.exists() and a.samefile(b)
                                            for i, a in enumerate(paths) for b in paths[i+1:]):
        parser.error("Keep all inputs and outputs as separate files")
    try:
        need(args.starting_deck.suffix.lower() == args.output.suffix.lower() == ".pptx",
             "Supply editable PPTX starting and output paths")
        need(args.template.suffix.lower() in {".pptx", ".potx"}, "Supply a native PPTX or POTX template")
        plan = json.loads(args.plan.read_text(encoding="utf-8-sig"))
        report = adapt(args.starting_deck, args.template, plan, args.output)
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(report, ensure_ascii=False, indent=2)+"\n", encoding="utf-8")
    except (ValueError, KeyError, TypeError, AttributeError, IndexError, OSError, BadZipFile, etree.Error) as error:
        parser.exit(1, f"adapt: {error}\n")


if __name__ == "__main__":
    main()
