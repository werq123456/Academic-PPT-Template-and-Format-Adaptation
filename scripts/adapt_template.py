#!/usr/bin/env python3
"""Native OOXML Template Master/Layout/Theme Migrator for Existing Academic PPTX Decks.

Imports a real target PowerPoint (.pptx / .potx) master, layout, and theme graph directly
into an existing editable PPTX package, remaps slide relationships to real target layouts,
re-binds placeholders cleanly (preserving charts, tables, pictures, text & speaker notes),
supports 4:3 <-> 16:9 canvas adaptation, and verifies round-trip integrity on reopen.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import posixpath
import re
import sys
import tempfile
from collections import Counter
from copy import copy, deepcopy
from itertools import combinations
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from zipfile import BadZipFile, ZipFile

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER as PH

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))
from build_deck import resolve_layout  # noqa: E402
from paper_intake import load_pptx_or_potx  # noqa: E402

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = {"p": P, "a": A, "r": R, "rel": REL, "ct": CT}
PRES = "ppt/presentation.xml"
CONTENT = "[Content_Types].xml"
EMU = 914400

SLOT_TYPES = {
    "image": {PH.PICTURE, PH.BITMAP, PH.OBJECT},
    "chart": {PH.CHART, PH.OBJECT},
    "table": {PH.TABLE, PH.OBJECT},
    "text": {
        PH.TITLE,
        PH.CENTER_TITLE,
        PH.SUBTITLE,
        PH.BODY,
        PH.OBJECT,
        PH.VERTICAL_TITLE,
        PH.VERTICAL_BODY,
        PH.VERTICAL_OBJECT,
    },
}


def need(ok: bool, reason: str) -> None:
    if not ok:
        raise ValueError(reason)


def q(ns: str, name: str) -> str:
    return f"{{{ns}}}{name}"


def xp(root: Any, path: str, **vals: Any) -> List[Any]:
    return etree._Element.xpath(root, path, namespaces=NS, **vals)


def one(elements: List[Any], subject: str) -> Any:
    need(len(elements) == 1, f"{subject}: expected 1 match, got {len(elements)}")
    return elements[0]


def parse_xml(raw: bytes) -> Any:
    return etree.fromstring(raw, parser=etree.XMLParser(no_network=True, resolve_entities=False))


def dump_xml(node: Any) -> bytes:
    return etree.tostring(node, encoding="UTF-8", xml_declaration=True, standalone=True)


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def rpath(owner: str) -> str:
    d, leaf = posixpath.split(owner)
    return posixpath.join(d, "_rels", leaf + ".rels")


def rel_target(owner: str, rel: Any) -> str:
    val = rel.get("Target")
    need(bool(val), f"{owner}: relationship Target missing")
    abspath = posixpath.normpath(posixpath.join(posixpath.dirname(owner), val)).lstrip("/")
    need(abspath != ".." and not abspath.startswith("../"), f"Invalid internal relationship: {val}")
    return abspath


class Archive:
    def __init__(self, zf: ZipFile):
        self.zip = zf
        names = zf.namelist()
        self.names = set(names)
        need(len(self.names) == len(names), "Duplicate Office ZIP package member")
        manifest = parse_xml(zf.read(CONTENT))
        self.types = {n.get("PartName").lstrip("/"): n.get("ContentType") for n in xp(manifest, "./ct:Override")}
        self.defaults = {n.get("Extension").lower(): n.get("ContentType") for n in xp(manifest, "./ct:Default")}

    def tree(self, name: str) -> Any:
        return parse_xml(self.zip.read(name))

    def relationships(self, owner: str) -> Optional[Any]:
        rp = rpath(owner)
        return self.tree(rp) if rp in self.names else None

    def type_for(self, name: str) -> Optional[str]:
        return self.types.get(name) or self.defaults.get(name.rsplit(".", 1)[-1].lower())


class ImportedGraph:
    """Copy a template master/layout/theme/media subgraph into non-colliding package paths."""

    def __init__(self, source: Archive, original: Archive):
        self.source = source
        self.used = set(original.names)
        self.graph: Dict[str, str] = {}
        self.parts: Dict[str, bytes] = {}
        self.types: Dict[str, str] = {}
        self.external: List[Dict[str, Any]] = []

    def unique(self, name: str) -> str:
        stem, ext = posixpath.splitext(name)
        prefix = re.sub(r"\d+$", "", stem)
        if prefix == stem:
            prefix += "Imported"
        i = 1
        while f"{prefix}{i}{ext}" in self.used:
            i += 1
        out = f"{prefix}{i}{ext}"
        self.used.add(out)
        return out

    def add(self, orig_name: str) -> str:
        if orig_name in self.graph:
            return self.graph[orig_name]
        need(orig_name != PRES and not orig_name.startswith("ppt/slides/"), f"Unexpected template ref: {orig_name}")
        need(orig_name in self.source.names, f"Missing template dependency: {orig_name}")
        ctype = self.source.type_for(orig_name)
        need(bool(ctype), f"Template part lacks ContentType: {orig_name}")
        new_name = self.unique(orig_name)
        self.graph[orig_name] = new_name
        self.parts[new_name] = self.source.zip.read(orig_name)
        self.types[new_name] = str(ctype)
        rels = self.source.relationships(orig_name)
        if rels is not None:
            for rel in xp(rels, "./rel:Relationship"):
                if rel.get("TargetMode") == "External":
                    self.external.append({"part": orig_name, "relation": rel.get("Id")})
                else:
                    child = self.add(rel_target(orig_name, rel))
                    rel.set("Target", posixpath.relpath(child, posixpath.dirname(new_name)))
            self.parts[rpath(new_name)] = dump_xml(rels)
        return new_name


def partname(native: Any) -> str:
    return str(native.part.partname).lstrip("/")


def rel_for(rels: Any, kind: str) -> Any:
    return one([r for r in xp(rels, "./rel:Relationship") if r.get("Type", "").endswith("/" + kind)], kind + " rel")


def free_rid(rels: Any) -> str:
    used = {r.get("Id") for r in xp(rels, "./rel:Relationship")}
    n = 1
    while f"rId{n}" in used:
        n += 1
    return f"rId{n}"


def add_master(presentation: Any, pres_rels: Any, master_path: str, id_val: int) -> None:
    reg = one(xp(presentation, "./p:sldMasterIdLst"), "sldMasterIdLst")
    rid = free_rid(pres_rels)
    etree.SubElement(reg, q(P, "sldMasterId"), {"id": str(id_val), q(R, "id"): rid})
    etree.SubElement(
        pres_rels,
        q(REL, "Relationship"),
        {"Id": rid, "Type": R + "/slideMaster", "Target": posixpath.relpath(master_path, "ppt")},
    )


def safe_bounds(shape: Any, fallback_canvas: Tuple[int, int]) -> Tuple[int, int, int, int]:
    """Read geometry safely even when a layout placeholder inherits xfrm from its SlideMaster."""
    vals = [getattr(shape, k, None) for k in ("left", "top", "width", "height")]
    if all(isinstance(v, int) and v >= 0 for v in vals) and vals[2] > 0 and vals[3] > 0:
        return (vals[0], vals[1], vals[2], vals[3])
    # Try inheriting from base placeholder on slide layout / master
    base = getattr(shape, "_base_placeholder", None)
    if base is not None and base is not shape:
        bvals = [getattr(base, k, None) for k in ("left", "top", "width", "height")]
        if all(isinstance(v, int) and v >= 0 for v in bvals) and bvals[2] > 0 and bvals[3] > 0:
            return (bvals[0], bvals[1], bvals[2], bvals[3])
    # Fallback safe margin rectangle inside target canvas (never crash!)
    cw, ch = fallback_canvas
    return (int(cw * 0.05), int(ch * 0.18), int(cw * 0.90), int(ch * 0.68))


def as_inches(rect: Tuple[int, int, int, int]) -> List[float]:
    return [round(v / EMU, 4) for v in rect]


def base_shape_xml(root: Any, ident: int) -> Any:
    matches = xp(
        root,
        "./p:cSld/p:spTree/*[p:nvSpPr/p:cNvPr[@id=$id] or p:nvPicPr/p:cNvPr[@id=$id] "
        "or p:nvGraphicFramePr/p:cNvPr[@id=$id] or p:nvCxnSpPr/p:cNvPr[@id=$id] "
        "or p:nvGrpSpPr/p:cNvPr[@id=$id]]",
        id=str(ident),
    )
    return one(matches, f"top-level shape {ident}")


def get_transform(node: Any, create: bool = False) -> Optional[Any]:
    existing = xp(node, "./p:spPr/a:xfrm | ./p:xfrm | ./p:grpSpPr/a:xfrm")
    if existing or not create:
        return existing[0] if existing else None
    if node.tag == q(P, "graphicFrame"):
        res = etree.Element(q(P, "xfrm"))
        node.insert(1, res)
    else:
        parent = one(xp(node, "./p:spPr | ./p:grpSpPr"), "shape transform owner")
        res = etree.Element(q(A, "xfrm"))
        parent.insert(0, res)
    etree.SubElement(res, q(A, "off"))
    etree.SubElement(res, q(A, "ext"))
    return res


def resize_node(node: Any, rect: Tuple[int, int, int, int]) -> None:
    xf = get_transform(node, True)
    off = one(xp(xf, "./a:off"), "a:off")
    ext = one(xp(xf, "./a:ext"), "a:ext")
    for key, val, parent in zip(("x", "y", "cx", "cy"), rect, (off, off, ext, ext)):
        parent.set(key, str(max(0, int(val))))


def fit_aspect(outer: Tuple[int, int, int, int], aspect: float) -> Tuple[int, int, int, int]:
    l, t, w, h = outer
    nw = min(w, round(h * aspect))
    nh = min(h, round(w / max(1e-6, aspect)))
    return (l + (w - nw) // 2, t + (h - nh) // 2, max(1, nw), max(1, nh))


def set_placeholder_marker(node: Any, target_slot: Any) -> None:
    actual = one(xp(target_slot._element, "./*/p:nvPr/p:ph"), "target placeholder p:ph")
    nv = one(xp(node, "./*/p:nvPr"), "shape p:nvPr")
    prior = xp(nv, "./p:ph")
    if prior:
        nv.replace(prior[0], deepcopy(actual))
    else:
        nv.insert(0, deepcopy(actual))


def strip_local_text_overrides(node: Any) -> None:
    """Allow target layout/theme fonts, sizes, and colors to flow cleanly onto migrated text."""
    for rpr in xp(node, ".//a:rPr | .//a:defRPr | .//a:endParaRPr"):
        for k in ("sz", "kern", "spc"):
            rpr.attrib.pop(k, None)
        for ch in list(rpr):
            if ch.tag in {q(A, tag) for tag in ("latin", "ea", "cs", "solidFill", "gradFill", "pattFill", "blipFill", "noFill", "grpFill")}:
                rpr.remove(ch)


def is_empty_placeholder(shape: Any) -> bool:
    return shape.has_text_frame and not shape.text.strip() and not shape.has_chart and not shape.has_table and shape._element.tag == q(P, "sp")


def shape_kind(shape: Any) -> Optional[str]:
    if shape.has_chart:
        return "chart"
    if shape.has_table:
        return "table"
    if shape._element.tag == q(P, "pic"):
        return "image"
    if shape.has_text_frame:
        return "text"
    return None


def compatible_slot(shape: Any, slot_obj: Any) -> bool:
    sk = shape_kind(shape)
    st = slot_obj.placeholder_format.type
    return (not sk) or (st in SLOT_TYPES[sk]) or (shape.is_placeholder and shape.placeholder_format.type == st)


def picture_aspect(shape: Any, bounds: Tuple[int, int, int, int]) -> float:
    clip = xp(shape._element, "./p:blipFill/a:srcRect")
    if clip and any(float(v) for v in clip[0].attrib.values()):
        return bounds[2] / max(1, bounds[3])
    pw, ph = shape.image.size
    return pw / max(1, ph)


def assign_slots(
    shapes: Dict[int, Any],
    placements: Dict[int, Dict[str, Any]],
    explicit: Dict[str, int],
    slots: Dict[int, Any],
    warnings: List[str],
) -> Dict[int, Tuple[int, str]]:
    """Assign source placeholders to target layout slots (explicit -> same_index -> unique_type -> deterministic compatible)."""
    assigned: Dict[int, Tuple[int, str]] = {}
    used: set = set()
    pending: List[Any] = []

    def bind(sh: Any, idx: int, method: str) -> None:
        need(isinstance(idx, int) and idx in slots and idx not in used, f"{sh.name}: target placeholder {idx!r} missing or already assigned")
        need(compatible_slot(sh, slots[idx]), f"{sh.name}: target placeholder {idx} incompatible with content kind")
        assigned[sh.shape_id] = (idx, method)
        used.add(idx)

    for sh in shapes.values():
        pl = placements.get(sh.shape_id)
        if pl is not None:
            if "placeholder" in pl:
                bind(sh, int(pl["placeholder"]), "explicit")
            continue
        if not sh.is_placeholder or is_empty_placeholder(sh):
            continue
        old_idx = sh.placeholder_format.idx
        if str(old_idx) in explicit:
            bind(sh, int(explicit[str(old_idx)]), "explicit")
        else:
            pending.append(sh)

    unresolved = []
    def auto_slot(shape, slot):
        if shape_kind(shape) == "text" and shape.is_placeholder:
            title_types = {PH.TITLE, PH.CENTER_TITLE, PH.VERTICAL_TITLE}
            if (shape.placeholder_format.type in title_types) != (slot.placeholder_format.type in title_types):
                return False
        return compatible_slot(shape, slot)

    for sh in pending:
        idx = sh.placeholder_format.idx
        if idx in slots and idx not in used and auto_slot(sh, slots[idx]):
            bind(sh, idx, "same_index")
        else:
            unresolved.append(sh)

    type_counts = Counter(sh.placeholder_format.type for sh in unresolved)
    still_left = []
    for sh in unresolved:
        orig_t = sh.placeholder_format.type
        cands = [idx for idx, sl in slots.items() if idx not in used and sl.placeholder_format.type == orig_t]
        if len(cands) == 1 and type_counts[orig_t] == 1:
            bind(sh, cands[0], "unique_type")
        else:
            still_left.append(sh)

    # Graceful deterministic fallback for multi-column / compatible body slots instead of hard crash!
    for sh in still_left:
        cands = sorted(idx for idx, sl in slots.items() if idx not in used and auto_slot(sh, sl))
        if cands:
            bind(sh, cands[0], "auto_compatible_fallback")
            warnings.append(f"Shape {sh.shape_id} ({sh.name}, old ph={sh.placeholder_format.idx}) auto-mapped to compatible slot idx={cands[0]}; verify visually.")
        else:
            warnings.append(f"Shape {sh.shape_id} ({sh.name}) had no remaining compatible placeholder; retained as free editable object.")
    return assigned


def adapt_shapes(
    root: Any,
    slide: Any,
    layout: Any,
    spec: Dict[str, Any],
    old_canvas: Tuple[int, int],
    new_canvas: Tuple[int, int],
    warnings: List[str],
) -> Tuple[List[Dict[str, Any]], List[int]]:
    slots = {sh.placeholder_format.idx: sh for sh in layout.placeholders}
    by_id = {sh.shape_id: sh for sh in slide.shapes}
    slot_map = spec.get("placeholder_map") or {}
    shape_targets: Dict[int, Dict[str, Any]] = {}
    for item in spec.get("objects") or []:
        sid = item["shape_id"]
        need(isinstance(sid, int) and sid in by_id and sid not in shape_targets, f"Unknown or duplicate shape_id {sid}")
        need(("placeholder" in item) != ("box_inches" in item), f"Object {sid}: provide either 'placeholder' or 'box_inches'")
        shape_targets[sid] = item

    assigned = assign_slots(by_id, shape_targets, slot_map, slots, warnings)
    inherit_txt = bool(spec.get("inherit_text", True))
    uniform = min(new_canvas[0] / max(1, old_canvas[0]), new_canvas[1] / max(1, old_canvas[1]))
    pad = ((new_canvas[0] - old_canvas[0] * uniform) / 2.0, (new_canvas[1] - old_canvas[1] * uniform) / 2.0)

    records: List[Dict[str, Any]] = []
    omitted: List[int] = []

    for sid, sh in by_id.items():
        pl = shape_targets.get(sid)
        old_ph = sh.placeholder_format.idx if sh.is_placeholder else None
        if not pl and old_ph is not None and is_empty_placeholder(sh):
            el = base_shape_xml(root, sid)
            el.getparent().remove(el)
            omitted.append(sid)
            continue

        node = base_shape_xml(root, sid)
        box_old = safe_bounds(sh, old_canvas)
        target_slot, match_method = assigned.get(sid, (None, None))
        fallback_reason = None

        if target_slot is not None:
            native_slot = slots[target_slot]
            set_placeholder_marker(node, native_slot)
            box = safe_bounds(native_slot, new_canvas)
            if node.tag == q(P, "sp"):
                cur_xf = get_transform(node)
                if cur_xf is not None:
                    cur_xf.getparent().remove(cur_xf)
            elif node.tag == q(P, "pic"):
                box = fit_aspect(box, picture_aspect(sh, box_old))
                resize_node(node, box)
            else:
                resize_node(node, box)
            if (pl or {}).get("inherit_text", inherit_txt) and node.tag == q(P, "sp"):
                strip_local_text_overrides(node)
            status = "target_placeholder"
        elif pl is not None:
            if old_ph is not None:
                fallback_reason = str(pl.get("fallback_reason") or "explicit_box_override")
                ph_el = xp(node, "./*/p:nvPr/p:ph")
                if ph_el:
                    ph_el[0].getparent().remove(ph_el[0])
            raw_b = pl["box_inches"]
            need(isinstance(raw_b, list) and len(raw_b) == 4 and all(isinstance(v, (int, float)) and math.isfinite(v) for v in raw_b), "Invalid box_inches")
            box = tuple(round(float(v) * EMU) for v in raw_b)
            if node.tag == q(P, "pic"):
                box = fit_aspect(box, picture_aspect(sh, box_old))
            resize_node(node, box)
            status = "fallback_box" if fallback_reason else "explicit_target_box"
        else:
            # Detach dangling old placeholder marker if unmapped so PowerPoint doesn't misbind it to new layout
            if old_ph is not None:
                ph_el = xp(node, "./*/p:nvPr/p:ph")
                if ph_el:
                    ph_el[0].getparent().remove(ph_el[0])
            if old_canvas != new_canvas:
                l, t, w, h = box_old
                box = tuple(round(v) for v in (pad[0] + l * uniform, pad[1] + t * uniform, w * uniform, h * uniform))
                resize_node(node, box)
                status = "proportional_canvas_fit"
            else:
                box = box_old
                status = "retained_object"

        records.append(
            {
                "shape_id": sid,
                "source_placeholder": old_ph,
                "target_placeholder": target_slot,
                "placement": status,
                "text_inheritance": bool((pl or {}).get("inherit_text", inherit_txt)) if target_slot is not None and node.tag == q(P, "sp") else None,
                "slot_match": match_method,
                "fallback_reason": fallback_reason,
                "old_box_inches": as_inches(box_old),
                "new_box_inches": as_inches(box),
            }
        )
    return records, omitted


def notes_text(slide: Any) -> Optional[str]:
    nf = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    return nf.text if nf is not None else None


def visible_texts(slide: Any) -> Dict[int, str]:
    return {s.shape_id: s.text for s in slide.shapes if s.has_text_frame and s.text.strip()}


def boxes_overlap(a: List[float], b: List[float]) -> bool:
    ox = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    oy = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return ox > 0.12 and oy > 0.12


def adapt_deck(source: Path, template: Path, plan: Dict[str, Any], dest: Path) -> Dict[str, Any]:
    old = Presentation(str(source))
    target_prs = load_pptx_or_potx(template)
    old_canvas = (int(old.slide_width), int(old.slide_height))
    new_canvas = (int(target_prs.slide_width), int(target_prs.slide_height))

    chosen: Dict[int, Tuple[Dict[str, Any], Any]] = {}
    for item in plan.get("slides") or []:
        pno = item["slide"]
        need(isinstance(pno, int) and 1 <= pno <= len(old.slides) and pno not in chosen, f"Invalid or duplicate slide index {pno}")
        chosen[pno] = (item, resolve_layout(target_prs, item["layout"]))
    need(bool(chosen), "Adaptation plan must map at least one slide")

    scope = str(plan.get("scope", "all" if len(chosen) == len(old.slides) else "selected")).lower()
    need(scope in ("all", "selected"), "scope must be 'all' or 'selected'")
    if scope == "all":
        need(len(chosen) == len(old.slides), f"scope='all' requires mapping all {len(old.slides)} starting slides (got {len(chosen)})")
    if old_canvas != new_canvas:
        need(bool(plan.get("resize_to_template", True)) and len(chosen) == len(old.slides), "Canvas size differs: map all starting slides with resize_to_template=true")

    dest = dest.resolve()
    dest.parent.mkdir(parents=True, exist_ok=True)
    orig_hash = sha256_bytes(source.read_bytes())
    tpl_hash = sha256_bytes(template.read_bytes())
    warnings: List[str] = []

    with ZipFile(source) as src_zf, ZipFile(template) as tpl_zf, tempfile.TemporaryDirectory(dir=dest.parent) as td:
        old_pkg, tpl_pkg = Archive(src_zf), Archive(tpl_zf)
        orig_inventory = {n: sha256_bytes(src_zf.read(n)) for n in old_pkg.names}
        copied = ImportedGraph(tpl_pkg, old_pkg)
        manifest = old_pkg.tree(CONTENT)
        pres_xml = old_pkg.tree(PRES)
        pres_rels = old_pkg.relationships(PRES)

        used_ids = [2147483647, *[int(v) for v in xp(pres_xml, "./p:sldMasterIdLst/p:sldMasterId/@id")]]
        for p_obj in (old, target_prs):
            for m in p_obj.slide_masters:
                used_ids.extend(int(v) for v in xp(m._element, "./p:sldLayoutIdLst/p:sldLayoutId/@id"))
        next_id = max(used_ids) + 1

        imported_masters: Dict[str, str] = {}
        rekeyed_ids: Dict[str, Dict[str, str]] = {}
        replacements: Dict[str, bytes] = {}
        page_reports: List[Dict[str, Any]] = []

        for pno, (item, layout) in sorted(chosen.items()):
            m_orig = partname(layout.slide_master)
            if m_orig not in imported_masters:
                m_new = copied.add(m_orig)
                imported_masters[m_orig] = m_new
                add_master(pres_xml, pres_rels, m_new, next_id)
                next_id += 1
                m_root = parse_xml(copied.parts[m_new])
                id_map = {}
                for ent in xp(m_root, "./p:sldLayoutIdLst/p:sldLayoutId"):
                    id_map[str(next_id)] = ent.get("id")
                    ent.set("id", str(next_id))
                    next_id += 1
                if id_map:
                    copied.parts[m_new] = dump_xml(m_root)
                    rekeyed_ids[m_new] = id_map

            new_layout = copied.graph[partname(layout)]
            slide = old.slides[pno - 1]
            s_part = partname(slide)
            s_root = old_pkg.tree(s_part)
            if not item.get("keep_slide_background", False):
                for bg in xp(s_root, "./p:cSld/p:bg | ./p:clrMapOvr"):
                    bg.getparent().remove(bg)
                s_root.attrib.pop("showMasterSp", None)

            recs, omitted = adapt_shapes(s_root, slide, layout, item, old_canvas, new_canvas, warnings)
            s_rels = old_pkg.relationships(s_part)
            rel_for(s_rels, "slideLayout").set("Target", posixpath.relpath(new_layout, posixpath.dirname(s_part)))
            replacements[s_part] = dump_xml(s_root)
            replacements[rpath(s_part)] = dump_xml(s_rels)
            page_reports.append(
                {
                    "slide": pno,
                    "source_locator": item.get("source_locator", f"starting_deck slide {pno}"),
                    "starting_layout": slide.slide_layout.name,
                    "target_layout": layout.name,
                    "target_layout_output": new_layout,
                    "target_master_output": imported_masters[m_orig],
                    "objects": recs,
                    "discarded_empty_placeholders": omitted,
                }
            )

        for name, ctype in copied.types.items():
            etree.SubElement(manifest, q(CT, "Override"), {"PartName": "/" + name, "ContentType": ctype})

        if old_canvas != new_canvas:
            sz = one(xp(pres_xml, "./p:sldSz"), "p:sldSz")
            sz.set("cx", str(new_canvas[0]))
            sz.set("cy", str(new_canvas[1]))
            inc = one(xp(tpl_pkg.tree(PRES), "./p:sldSz"), "template p:sldSz")
            if inc.get("type"):
                sz.set("type", inc.get("type"))
            else:
                sz.attrib.pop("type", None)

        replacements.update({CONTENT: dump_xml(manifest), PRES: dump_xml(pres_xml), rpath(PRES): dump_xml(pres_rels)})

        cand = Path(td) / "adapted.pptx"
        with ZipFile(cand, "w") as out_zf:
            for member in src_zf.infolist():
                out_zf.writestr(copy(member), replacements[member.filename] if member.filename in replacements else src_zf.read(member.filename))
            for name, payload in copied.parts.items():
                out_zf.writestr(name, payload)

        # Round-trip verification
        reopened = Presentation(str(cand))
        need(len(reopened.slides) == len(old.slides), "Reopened slide count mismatch")
        need((int(reopened.slide_width), int(reopened.slide_height)) == new_canvas, "Reopened canvas mismatch")
        for i, (b_sl, a_sl) in enumerate(zip(old.slides, reopened.slides), start=1):
            if visible_texts(b_sl) != visible_texts(a_sl):
                warnings.append(f"Slide {i}: visible text changed slightly during migration; verify.")
            if notes_text(b_sl) != notes_text(a_sl):
                warnings.append(f"Slide {i}: speaker notes changed during migration; verify.")

        for rec in page_reports:
            a_sl = reopened.slides[rec["slide"] - 1]
            need(partname(a_sl.slide_layout.slide_master) == rec["target_master_output"], f"Slide {rec['slide']}: target master link missing")
            need(partname(a_sl.slide_layout) == rec["target_layout_output"], f"Slide {rec['slide']}: layout link lost on reopen")
            shapes_after = {s.shape_id: s for s in a_sl.shapes}
            ov_warns = []
            for obj in rec["objects"]:
                if obj["shape_id"] in shapes_after:
                    obj["reopened_box_inches"] = as_inches(safe_bounds(shapes_after[obj["shape_id"]], new_canvas))
            for a, b in combinations(rec["objects"], 2):
                ra, rb = a.get("reopened_box_inches"), b.get("reopened_box_inches")
                if ra and rb and boxes_overlap(ra, rb) and not boxes_overlap(a["old_box_inches"], b["old_box_inches"]):
                    ov_warns.append(f"New overlap between shapes {a['shape_id']} and {b['shape_id']}")
            rec["layout_warnings"] = ov_warns
            warnings.extend([f"Slide {rec['slide']}: {w}" for w in ov_warns])

        with ZipFile(cand) as exp_zf:
            need(exp_zf.testzip() is None, "Adapted ZIP contains corrupted entry")
            unchanged = [n for n in orig_inventory if n not in replacements]
            need(all(sha256_bytes(exp_zf.read(n)) == orig_inventory[n] for n in unchanged), "Untouched original asset changed")

        cand.replace(dest)

    # Compare the saved presentation with the real input, including out-of-scope pages.
    evidence = []
    migrated = {p["slide"]:p for p in page_reports}
    for i, (before, after) in enumerate(zip(old.slides, reopened.slides),1):
        changed = migrated.get(i)
        title = after.shapes.title
        text_ok = visible_texts(before) == visible_texts(after)
        notes_ok = notes_text(before) == notes_text(after)
        if not changed:
            need(partname(before.slide_layout)==partname(after.slide_layout), f"Untargeted slide {i}: layout changed")
        locators = [dict(id="deck", file=str(source), sha256=orig_hash,
                         locator=changed["source_locator"] if changed else f"starting_deck slide {i}")]
        edits = []
        if changed:
            locators.append(dict(id="template", file=str(template), sha256=tpl_hash,
                                 locator=changed["target_layout"]))
            edits.append({"action":"adapt_layout", "from":changed["starting_layout"],
                          "to":changed["target_layout"], "object_count":len(changed["objects"])})
        evidence.append(dict(page=i, id=f"slide-{i}", original_slide_number=i,
                             title=title.text if title is not None else "", role="adapted" if changed else "preserved",
                             layout=after.slide_layout.name, layout_part=partname(after.slide_layout),
                             master_part=partname(after.slide_layout.slide_master),
                             evidence_locators=locators, edits=edits, text_preserved=text_ok,
                             notes_preserved=notes_ok, has_notes=bool(notes_text(after)),
                             uncertainty=None if notes_ok and text_ok else "Review text or notes difference"))
    return {
        "status": "ok" if all(x["notes_preserved"] and x["text_preserved"] for x in evidence) else "partial",
        "mode":"adapt",
        "pptx":str(dest), "pptx_sha256":sha256_bytes(dest.read_bytes()),
        "sources":[dict(id="deck",file=str(source),sha256=orig_hash,locator="original slides"),
                   dict(id="template",file=str(template),sha256=tpl_hash,locator="master and layout parts")],
        "slides":evidence,
        "starting_deck": str(source),
        "starting_sha256": orig_hash,
        "template": str(template),
        "template_sha256": tpl_hash,
        "output": str(dest),
        "output_sha256": sha256_bytes(dest.read_bytes()),
        "source_canvas_inches": as_inches((0, 0, old_canvas[0], old_canvas[1]))[2:],
        "target_canvas_inches": as_inches((0, 0, new_canvas[0], new_canvas[1]))[2:],
        "slides_total": len(old.slides),
        "slides_adapted": len(page_reports),
        "scope": scope,
        "whole_deck_migrated": len(page_reports) == len(old.slides),
        "imported_template_parts_count": len(copied.graph),
        "unchanged_original_parts_count": len(unchanged),
        "page_map": page_reports,
        "warnings": warnings,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("starting_deck", type=Path)
    ap.add_argument("template", type=Path)
    ap.add_argument("plan", type=Path)
    ap.add_argument("output", type=Path)
    ap.add_argument("--report", "--out-report", dest="report", type=Path, required=True)
    ap.add_argument("--out-map", type=Path, help="Standalone evidence map for the result builder")
    ap.add_argument("--out-notes", type=Path, help="Extract original notes from the migrated slides")
    args = ap.parse_args()

    try:
        need(args.starting_deck.suffix.lower() == args.output.suffix.lower() == ".pptx", "Starting and output files must be .pptx")
        need(args.template.suffix.lower() in (".pptx", ".potx"), "Template must be .pptx or .potx")
        need(args.starting_deck.resolve() != args.output.resolve(), "Output must not overwrite starting_deck")
        paths = [p.resolve() for p in (args.starting_deck,args.template,args.plan,args.output,args.report,args.out_map,args.out_notes) if p]
        need(len(set(paths)) == len(paths), "Use distinct input, output and report paths")
        plan = json.loads(args.plan.read_text(encoding="utf-8-sig"))
        rep = adapt_deck(args.starting_deck, args.template, plan, args.output)
        if args.out_notes:
            native = Presentation(str(args.output))
            lines = ["# Speaker notes", ""]
            for row, slide in zip(rep["slides"], native.slides):
                lines += [f"## {row['page']}  {row['title']}", "", notes_text(slide) or "_No notes in the source slide._", ""]
            args.out_notes.parent.mkdir(parents=True,exist_ok=True)
            args.out_notes.write_text("\n".join(lines), encoding="utf-8")
            rep["notes_sha256"] = sha256_bytes(args.out_notes.read_bytes())
        if args.out_map:
            args.out_map.parent.mkdir(parents=True,exist_ok=True)
            args.out_map.write_text(json.dumps({k:v for k,v in rep.items() if k!="page_map"},ensure_ascii=False,indent=2)+"\n",encoding="utf-8")
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(rep, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(
            json.dumps(
                {
                    "status": rep["status"],
                    "output": rep["output"],
                    "slides_adapted": rep["slides_adapted"],
                    "target_canvas_inches": rep["target_canvas_inches"],
                    "warnings_count": len(rep["warnings"]),
                    "report": str(args.report),
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return 0
    except Exception as exc:
        print(f"adapt_template error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
