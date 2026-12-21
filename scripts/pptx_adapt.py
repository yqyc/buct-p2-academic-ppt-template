#!/usr/bin/env python3
"""Dependency-light PPTX template adaptation with explicit page plans.

The script verifies OOXML structure and requested edits. It does not judge
scientific accuracy, visual quality, font availability, or rendered overflow.
"""

from __future__ import annotations

import argparse
import copy
import hashlib
import io
import json
import os
import posixpath
import re
import struct
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from xml.sax.saxutils import quoteattr

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
XML = "http://www.w3.org/XML/1998/namespace"
RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
RT_SLIDE = RT + "slide"
RT_LAYOUT = RT + "slideLayout"
RT_MASTER = RT + "slideMaster"
RT_NOTES = RT + "notesSlide"
RT_NOTES_MASTER = RT + "notesMaster"
RT_IMAGE = RT + "image"
RT_COMMENT = RT + "comment"
SLIDE_MIME = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
NOTES_MIME = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"
PREFIXES: dict[str, str] = {}

for prefix, uri in {
    "p": P,
    "a": A,
    "r": R,
    "mc": MC,
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "p15": "http://schemas.microsoft.com/office/powerpoint/2012/main",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
}.items():
    ET.register_namespace(prefix, uri)
    PREFIXES[prefix] = uri


def q(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


SHAPE_TAGS = {q(P, "sp"), q(P, "pic"), q(P, "graphicFrame"), q(P, "cxnSp"), q(P, "grpSp")}


class PptxError(Exception):
    def __init__(self, code: str, message: str, details: dict | None = None):
        super().__init__(message)
        self.code = code
        self.message = message
        self.details = details or {}


def fail(code: str, message: str, **details) -> None:
    raise PptxError(code, message, details)


def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def parse_xml(data: bytes) -> ET.Element:
    try:
        for _, item in ET.iterparse(io.BytesIO(data), events=("start-ns",)):
            prefix, uri = item
            if prefix:
                PREFIXES[prefix] = uri
                if not re.fullmatch(r"ns\d+", prefix):
                    try:
                        ET.register_namespace(prefix, uri)
                    except ValueError:
                        pass
        return ET.fromstring(data)
    except (ET.ParseError, ValueError) as exc:
        fail("INVALID_XML", str(exc))


def xml_bytes(root: ET.Element) -> bytes:
    if root.tag == q(REL, "Relationships"):
        ET.register_namespace("", REL)
    elif root.tag == q(CT, "Types"):
        ET.register_namespace("", CT)
    text = ET.tostring(root, encoding="utf-8").decode("utf-8")
    for attribute in (q(MC, "Ignorable"), q(MC, "Required")):
        tokens = root.get(attribute, "").split()
        for prefix in tokens:
            uri = PREFIXES.get(prefix)
            if not uri or re.search(rf"xmlns:{re.escape(prefix)}\s*=", text):
                continue
            match = re.search(r"<[A-Za-z_][^>]*>", text)
            if match:
                tag = match.group(0)
                replacement = tag[:-1] + f" xmlns:{prefix}={quoteattr(uri)}>"
                text = text[: match.start()] + replacement + text[match.end() :]
    return ("<?xml version='1.0' encoding='UTF-8' standalone='yes'?>\n" + text).encode("utf-8")


def rels_name(part: str) -> str:
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def resolve_target(part: str, target: str) -> str:
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def relative_target(from_part: str, to_part: str) -> str:
    return posixpath.relpath(to_part, posixpath.dirname(from_part))


def new_relationships() -> ET.Element:
    return ET.Element(q(REL, "Relationships"))


def relationship_map(root: ET.Element) -> dict[str, ET.Element]:
    return {item.get("Id", ""): item for item in root.findall(q(REL, "Relationship"))}


def next_rid(root: ET.Element) -> str:
    used = set(relationship_map(root))
    numbers = [int(match.group(1)) for rid in used if (match := re.fullmatch(r"rId(\d+)", rid))]
    candidate = max(numbers, default=0) + 1
    while f"rId{candidate}" in used:
        candidate += 1
    return f"rId{candidate}"


def add_relationship(root: ET.Element, rel_type: str, target: str, rid: str | None = None) -> str:
    rid = rid or next_rid(root)
    if rid in relationship_map(root):
        fail("DUPLICATE_RELATIONSHIP_ID", rid)
    ET.SubElement(root, q(REL, "Relationship"), {"Id": rid, "Type": rel_type, "Target": target})
    return rid


def first_target(entries: dict[str, bytes], part: str, rel_type: str) -> str | None:
    name = rels_name(part)
    if name not in entries:
        return None
    root = parse_xml(entries[name])
    for rel in root.findall(q(REL, "Relationship")):
        if rel.get("Type") == rel_type and rel.get("TargetMode") != "External":
            target = resolve_target(part, rel.get("Target", ""))
            if target not in entries:
                fail("MISSING_RELATIONSHIP_TARGET", "Relationship target is absent", source=part, target=target)
            return target
    return None


def relationship_ids_in_markup(root: ET.Element) -> set[str]:
    prefix = "{" + R + "}"
    return {value for element in root.iter() for key, value in element.attrib.items() if key.startswith(prefix)}


def prune_slide_image_relationships(entries: dict[str, bytes], slide_part: str) -> None:
    rel_name = rels_name(slide_part)
    if rel_name not in entries:
        return
    slide_root = parse_xml(entries[slide_part])
    rel_root = parse_xml(entries[rel_name])
    used = relationship_ids_in_markup(slide_root)
    for rel in list(rel_root.findall(q(REL, "Relationship"))):
        if rel.get("Type") == RT_IMAGE and rel.get("Id") not in used:
            rel_root.remove(rel)
    entries[rel_name] = xml_bytes(rel_root)


def referenced_internal_parts(entries: dict[str, bytes]) -> set[str]:
    referenced = set()
    for rel_name, data in entries.items():
        if not rel_name.endswith(".rels"):
            continue
        if rel_name == "_rels/.rels":
            source_part = ""
        else:
            match = re.fullmatch(r"(.+)/_rels/([^/]+)\.rels", rel_name)
            if not match:
                continue
            source_part = match.group(1) + "/" + match.group(2)
        rel_root = parse_xml(data)
        for rel in rel_root.findall(q(REL, "Relationship")):
            if rel.get("TargetMode") != "External":
                referenced.add(resolve_target(source_part, rel.get("Target", "")))
    return referenced


def prune_unreferenced_media(entries: dict[str, bytes], content_types: ET.Element) -> list[str]:
    referenced = referenced_internal_parts(entries)
    removed = sorted(name for name in entries if name.startswith("ppt/media/") and name not in referenced)
    for name in removed:
        entries.pop(name, None)
        content_type_override(content_types, name, None)
    return removed


def read_package(path: Path) -> tuple[dict[str, bytes], list[str]]:
    if not path.is_file():
        fail("INPUT_NOT_FOUND", "PPTX input does not exist", path=str(path))
    entries: dict[str, bytes] = {}
    try:
        with zipfile.ZipFile(path) as archive:
            bad = archive.testzip()
            if bad:
                fail("ZIP_CRC_FAILURE", "PPTX ZIP CRC failed", entry=bad)
            for info in archive.infolist():
                if info.is_dir():
                    continue
                if info.filename in entries:
                    fail("DUPLICATE_ZIP_ENTRY", "Duplicate ZIP entry", entry=info.filename)
                entries[info.filename] = archive.read(info.filename)
            order = [info.filename for info in archive.infolist() if not info.is_dir()]
    except (zipfile.BadZipFile, RuntimeError, NotImplementedError) as exc:
        fail("INVALID_PPTX_ZIP", str(exc), path=str(path))
    for required in ("[Content_Types].xml", "ppt/presentation.xml", rels_name("ppt/presentation.xml")):
        if required not in entries:
            fail("MISSING_PACKAGE_PART", "Required PPTX part is absent", part=required)
    if any(name.startswith("_xmlsignatures/") for name in entries):
        fail("SIGNED_DECK_UNSUPPORTED", "Signed decks are not modified because editing invalidates signatures")
    content_types = parse_xml(entries["[Content_Types].xml"])
    presentation_mime = next((item.get("ContentType") for item in content_types.findall(q(CT, "Override")) if item.get("PartName") == "/ppt/presentation.xml"), None)
    if presentation_mime != "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml":
        fail("UNSUPPORTED_PRESENTATION_TYPE", "Only standard .pptx presentations are supported; macro, slideshow, and template packages need an explicit conversion", content_type=presentation_mime)
    for name, data in entries.items():
        if name.endswith(".xml") or name.endswith(".rels"):
            try:
                parse_xml(data)
            except PptxError as exc:
                fail("INVALID_XML", "Package XML part cannot be parsed", part=name, cause=exc.message)
    return entries, order


def write_package(entries: dict[str, bytes], order: list[str], destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    names = [name for name in order if name in entries]
    names.extend(sorted(set(entries) - set(names)))
    fd, temp_name = tempfile.mkstemp(prefix=destination.name + ".", suffix=".tmp", dir=destination.parent)
    os.close(fd)
    try:
        with zipfile.ZipFile(temp_name, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as archive:
            for name in names:
                info = zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
                info.compress_type = zipfile.ZIP_DEFLATED
                info.external_attr = 0o600 << 16
                archive.writestr(info, entries[name])
        os.replace(temp_name, destination)
    finally:
        if os.path.exists(temp_name):
            os.unlink(temp_name)


def write_json(path: Path, value: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    data = (json.dumps(value, ensure_ascii=False, indent=2, sort_keys=True) + "\n").encode("utf-8")
    fd, temp_name = tempfile.mkstemp(prefix=path.name + ".", suffix=".tmp", dir=path.parent)
    try:
        with os.fdopen(fd, "wb") as handle:
            handle.write(data)
        os.replace(temp_name, path)
    finally:
        if os.path.exists(temp_name):
            os.unlink(temp_name)


def load_json(path: Path) -> dict:
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        fail("PLAN_NOT_FOUND", "JSON input does not exist", path=str(path))
    except (json.JSONDecodeError, UnicodeError) as exc:
        fail("INVALID_JSON", str(exc), path=str(path))
    if not isinstance(value, dict):
        fail("INVALID_JSON_ROOT", "JSON root must be an object")
    return value


def text_of(shape: ET.Element) -> str:
    return "".join(node.text or "" for node in shape.findall(".//" + q(A, "t")))


def shape_parts(shape: ET.Element) -> tuple[ET.Element | None, ET.Element | None, ET.Element | None]:
    if shape.tag == q(P, "sp"):
        prefix = "p:nvSpPr/"
    elif shape.tag == q(P, "pic"):
        prefix = "p:nvPicPr/"
    elif shape.tag == q(P, "graphicFrame"):
        prefix = "p:nvGraphicFramePr/"
    elif shape.tag == q(P, "cxnSp"):
        prefix = "p:nvCxnSpPr/"
    elif shape.tag == q(P, "grpSp"):
        prefix = "p:nvGrpSpPr/"
    else:
        return None, None, None
    c_nv_pr = shape.find(prefix + "p:cNvPr", {"p": P})
    nv_pr = shape.find(prefix + "p:nvPr", {"p": P})
    ph = nv_pr.find("p:ph", {"p": P}) if nv_pr is not None else None
    return c_nv_pr, nv_pr, ph


def placeholder(shape: ET.Element) -> tuple[str, str]:
    _, _, ph = shape_parts(shape)
    return (ph.get("type", "body"), ph.get("idx", "0")) if ph is not None else ("", "")


def shape_record(shape: ET.Element, layout_root: ET.Element | None = None,
                 master_root: ET.Element | None = None) -> dict:
    c_nv_pr, _, ph = shape_parts(shape)
    ph_type, ph_idx = placeholder(shape)
    body_pr = shape.find("p:txBody/a:bodyPr", {"p": P, "a": A})
    autofit = "unspecified"
    if body_pr is not None:
        for tag in ("noAutofit", "normAutofit", "spAutoFit"):
            if body_pr.find("a:" + tag, {"a": A}) is not None:
                autofit = tag
                break
    font_sizes = sorted({
        round(int(node.get("sz")) / 100, 3)
        for node in shape.findall(".//a:rPr", {"a": A}) + shape.findall(".//a:defRPr", {"a": A})
        if node.get("sz", "").isdigit()
    })
    image_rids = [
        node.get(q(R, "embed")) for node in shape.findall(".//a:blip", {"a": A})
        if node.get(q(R, "embed"))
    ]
    graphic_data = shape.find(".//a:graphicData", {"a": A})
    record = {
        "element": shape.tag.split("}")[-1],
        "id": int(c_nv_pr.get("id", "0")) if c_nv_pr is not None else None,
        "name": c_nv_pr.get("name", "") if c_nv_pr is not None else "",
        "placeholder_type": ph_type or None,
        "placeholder_idx": int(ph_idx) if ph is not None and ph_idx.isdigit() else None,
        "text": text_of(shape),
        "image_relationship_ids": image_rids,
        "graphic_data_uri": graphic_data.get("uri") if graphic_data is not None else None,
        "explicit_font_sizes_pt": font_sizes,
        "autofit": autofit,
        "text_margins_emu": {
            key: int(body_pr.get(key)) for key in ("lIns", "rIns", "tIns", "bIns")
            if body_pr is not None and body_pr.get(key, "").lstrip("-").isdigit()
        },
        "geometry": inspect_geometry(shape, layout_root, master_root),
    }
    return record


def select_shape(root: ET.Element, selector: str) -> ET.Element:
    tree = root.find("p:cSld/p:spTree", {"p": P})
    if tree is None:
        fail("MISSING_SHAPE_TREE", "Slide or layout has no shape tree")
    candidates = [item for item in tree if item.tag in SHAPE_TAGS]
    matches = []
    for shape in candidates:
        c_nv_pr, _, _ = shape_parts(shape)
        ph_type, ph_idx = placeholder(shape)
        matched = False
        if selector.startswith("idx:"):
            matched = ph_idx == selector[4:]
        elif selector.startswith("id:"):
            matched = c_nv_pr is not None and c_nv_pr.get("id") == selector[3:]
        elif selector.startswith("name:"):
            matched = c_nv_pr is not None and c_nv_pr.get("name") == selector[5:]
        elif selector == "title":
            matched = ph_type in {"title", "ctrTitle"}
        elif selector == "subtitle":
            matched = ph_type == "subTitle"
        else:
            matched = ph_type == selector
        if matched:
            matches.append(shape)
    available = [{k: v for k, v in shape_record(shape).items() if k != "element"} for shape in candidates]
    if not matches:
        fail("PLACEHOLDER_NOT_FOUND", "No shape matches selector", selector=selector, available=available)
    if len(matches) != 1:
        fail("AMBIGUOUS_SELECTOR", "Selector matches multiple shapes; use idx:N or name:VALUE", selector=selector, matches=[shape_record(item) for item in matches])
    return matches[0]


def clone_placeholder_from_layout(slide_root: ET.Element, layout_root: ET.Element, selector: str) -> ET.Element:
    source = select_shape(layout_root, selector)
    shape = copy.deepcopy(source)
    tree = slide_root.find("p:cSld/p:spTree", {"p": P})
    if tree is None:
        fail("MISSING_SHAPE_TREE", "Target slide has no shape tree")
    used = []
    for item in tree.iter():
        if item.tag == q(P, "cNvPr") and item.get("id", "").isdigit():
            used.append(int(item.get("id")))
    c_nv_pr, _, _ = shape_parts(shape)
    if c_nv_pr is not None:
        c_nv_pr.set("id", str(max(used, default=0) + 1))
    ext_list = tree.find("p:extLst", {"p": P})
    if ext_list is not None:
        tree.insert(list(tree).index(ext_list), shape)
    else:
        tree.append(shape)
    return shape


def normalize_paragraphs(value: object) -> tuple[list[dict], dict]:
    options: dict = {}
    if isinstance(value, dict) and "paragraphs" in value:
        options = {key: item for key, item in value.items() if key != "paragraphs"}
        raw = value["paragraphs"]
    elif isinstance(value, dict) and "text" in value:
        options = {key: item for key, item in value.items() if key != "text"}
        raw = [value]
    else:
        raw = value
    if isinstance(raw, str):
        raw = [raw]
    if not isinstance(raw, list):
        fail("INVALID_TEXT_VALUE", "Text must be a string, paragraph list, or object with paragraphs")
    paragraphs = []
    for item in raw:
        spec = {"text": item} if isinstance(item, str) else item
        if not isinstance(spec, dict) or not isinstance(spec.get("text"), str):
            fail("INVALID_PARAGRAPH", "Each paragraph needs a string text field")
        unknown_spec = set(spec) - {"text", "level", "font_size_pt", "bold", "italic"}
        if unknown_spec:
            fail("UNKNOWN_PARAGRAPH_OPTION", "Unsupported paragraph options", options=sorted(unknown_spec))
        text = spec["text"]
        if "\n" in text or "\r" in text:
            fail("TEXT_NEWLINE_USE_PARAGRAPHS", "Use separate paragraph objects instead of embedded newlines")
        level = spec.get("level", options.get("level"))
        if level is not None and (not isinstance(level, int) or not 0 <= level <= 8):
            fail("INVALID_PARAGRAPH_LEVEL", "Paragraph level must be an integer from 0 through 8")
        paragraphs.append(spec)
    allowed = {"font_size_pt", "bold", "italic", "level"}
    unknown = set(options) - allowed
    if unknown:
        fail("UNKNOWN_TEXT_OPTION", "Unsupported text options", options=sorted(unknown))
    return paragraphs, options


def apply_run_style(r_pr: ET.Element, spec: dict, options: dict) -> None:
    merged = dict(options)
    merged.update({key: spec[key] for key in ("font_size_pt", "bold", "italic") if key in spec})
    if "font_size_pt" in merged:
        size = merged["font_size_pt"]
        if not isinstance(size, (int, float)) or isinstance(size, bool) or not 6 <= size <= 96:
            fail("INVALID_FONT_SIZE", "font_size_pt must be between 6 and 96")
        r_pr.set("sz", str(int(round(float(size) * 100))))
    for key, attribute in (("bold", "b"), ("italic", "i")):
        if key in merged:
            if not isinstance(merged[key], bool):
                fail("INVALID_RUN_STYLE", f"{key} must be boolean")
            r_pr.set(attribute, "1" if merged[key] else "0")


def set_text(shape: ET.Element, value: object) -> None:
    tx_body = shape.find("p:txBody", {"p": P})
    if tx_body is None:
        fail("TARGET_HAS_NO_TEXT_BODY", "Selected shape is not a text shape", shape=shape_record(shape))
    paragraphs, options = normalize_paragraphs(value)
    old_paragraphs = tx_body.findall("a:p", {"a": A})
    template_p_pr = None
    template_r_pr = None
    for paragraph in old_paragraphs:
        if template_p_pr is None:
            p_pr = paragraph.find("a:pPr", {"a": A})
            if p_pr is not None:
                template_p_pr = copy.deepcopy(p_pr)
        run_pr = paragraph.find("a:r/a:rPr", {"a": A})
        if run_pr is not None:
            template_r_pr = copy.deepcopy(run_pr)
            break
    for paragraph in old_paragraphs:
        tx_body.remove(paragraph)
    if not paragraphs:
        paragraphs = [{"text": ""}]
    for spec in paragraphs:
        paragraph = ET.SubElement(tx_body, q(A, "p"))
        p_pr = copy.deepcopy(template_p_pr) if template_p_pr is not None else None
        level = spec.get("level", options.get("level"))
        if level is not None:
            if p_pr is None:
                p_pr = ET.Element(q(A, "pPr"))
            p_pr.set("lvl", str(level))
        if p_pr is not None:
            paragraph.append(p_pr)
        if spec["text"]:
            run = ET.SubElement(paragraph, q(A, "r"))
            r_pr = copy.deepcopy(template_r_pr) if template_r_pr is not None else ET.Element(q(A, "rPr"))
            apply_run_style(r_pr, spec, options)
            run.append(r_pr)
            text_node = ET.SubElement(run, q(A, "t"))
            text_node.text = spec["text"]
            if spec["text"] != spec["text"].strip():
                text_node.set(q(XML, "space"), "preserve")
        end_pr = copy.deepcopy(template_r_pr) if template_r_pr is not None else ET.Element(q(A, "endParaRPr"))
        if end_pr.tag != q(A, "endParaRPr"):
            end_pr.tag = q(A, "endParaRPr")
        apply_run_style(end_pr, spec, options)
        paragraph.append(end_pr)


def paragraphs_of(shape: ET.Element) -> list[str]:
    tx_body = shape.find("p:txBody", {"p": P})
    if tx_body is None:
        return []
    return ["".join(node.text or "" for node in paragraph.findall(".//" + q(A, "t"))) for paragraph in tx_body.findall("a:p", {"a": A})]


def direct_xfrm(shape: ET.Element) -> ET.Element | None:
    if shape.tag in {q(P, "sp"), q(P, "pic"), q(P, "cxnSp")}:
        return shape.find("p:spPr/a:xfrm", {"p": P, "a": A})
    if shape.tag == q(P, "graphicFrame"):
        return shape.find("p:xfrm", {"p": P})
    if shape.tag == q(P, "grpSp"):
        return shape.find("p:grpSpPr/a:xfrm", {"p": P, "a": A})
    return None


def inherited_xfrm(shape: ET.Element, layout_root: ET.Element) -> ET.Element:
    existing = direct_xfrm(shape)
    if existing is not None:
        return existing
    ph_type, ph_idx = placeholder(shape)
    if not ph_type:
        fail("MISSING_SHAPE_GEOMETRY", "Shape has no geometry or placeholder inheritance")
    selector = "idx:" + ph_idx if ph_idx else ph_type
    try:
        layout_shape = select_shape(layout_root, selector)
    except PptxError:
        layout_shape = select_shape(layout_root, ph_type)
    source = direct_xfrm(layout_shape)
    if source is None:
        fail("MISSING_SHAPE_GEOMETRY", "No geometry is available on slide or layout")
    sp_pr = shape.find("p:spPr", {"p": P})
    if sp_pr is None:
        sp_pr = ET.SubElement(shape, q(P, "spPr"))
    copied = copy.deepcopy(source)
    sp_pr.insert(0, copied)
    return copied


def inspect_geometry(shape: ET.Element, layout_root: ET.Element | None,
                     master_root: ET.Element | None) -> dict:
    xfrm = direct_xfrm(shape)
    source = "slide" if xfrm is not None else None
    ph_type, ph_idx = placeholder(shape)
    selector = "idx:" + ph_idx if ph_idx else ph_type
    if xfrm is None and layout_root is not None and ph_type:
        try:
            layout_shape = select_shape(layout_root, selector)
        except PptxError:
            try:
                layout_shape = select_shape(layout_root, ph_type)
            except PptxError:
                layout_shape = None
        if layout_shape is not None:
            xfrm = direct_xfrm(layout_shape)
            source = "layout" if xfrm is not None else None
    if xfrm is None and master_root is not None and ph_type:
        try:
            master_shape = select_shape(master_root, selector)
        except PptxError:
            try:
                master_shape = select_shape(master_root, ph_type)
            except PptxError:
                master_shape = None
        if master_shape is not None:
            xfrm = direct_xfrm(master_shape)
            source = "master" if xfrm is not None else None
    if xfrm is None:
        return {"status": "unknown", "source": None, "units": "EMU"}
    off = xfrm.find("a:off", {"a": A})
    ext = xfrm.find("a:ext", {"a": A})
    if off is None or ext is None:
        return {"status": "incomplete", "source": source, "units": "EMU"}
    try:
        x, y = int(off.get("x", "0")), int(off.get("y", "0"))
        width, height = int(ext.get("cx", "0")), int(ext.get("cy", "0"))
    except ValueError:
        return {"status": "invalid", "source": source, "units": "EMU"}
    return {
        "status": "resolved" if width > 0 and height > 0 else "invalid",
        "source": source,
        "units": "EMU",
        "x": x, "y": y, "width": width, "height": height,
        "aspect_ratio": round(width / height, 6) if width > 0 and height > 0 else None,
    }


def image_info(data: bytes, extension: str) -> tuple[int, int, str, str]:
    ext = extension.lower()
    if ext == ".png" and data.startswith(b"\x89PNG\r\n\x1a\n") and len(data) >= 24:
        width, height = struct.unpack(">II", data[16:24])
        mime = "image/png"
    elif ext in {".jpg", ".jpeg"} and data.startswith(b"\xff\xd8"):
        mime = "image/jpeg"
        width = height = 0
        stream = io.BytesIO(data[2:])
        while True:
            marker_start = stream.read(1)
            if not marker_start:
                break
            if marker_start != b"\xff":
                continue
            marker = stream.read(1)
            while marker == b"\xff":
                marker = stream.read(1)
            if not marker or marker in {b"\xd8", b"\xd9"}:
                continue
            length_bytes = stream.read(2)
            if len(length_bytes) != 2:
                break
            length = struct.unpack(">H", length_bytes)[0]
            if marker[0] in set(range(0xC0, 0xC4)) | set(range(0xC5, 0xC8)) | set(range(0xC9, 0xCC)) | set(range(0xCD, 0xD0)):
                payload = stream.read(5)
                if len(payload) == 5:
                    height, width = struct.unpack(">HH", payload[1:5])
                break
            stream.seek(max(0, length - 2), io.SEEK_CUR)
    else:
        fail("UNSUPPORTED_IMAGE", "Only real PNG and JPEG images are supported", extension=extension)
    if width <= 0 or height <= 0:
        fail("INVALID_IMAGE_DIMENSIONS", "Could not read positive image dimensions")
    return width, height, mime, ext


def set_picture(entries: dict[str, bytes], slide_part: str, slide_root: ET.Element, rel_root: ET.Element,
                shape: ET.Element, spec: object, plan_dir: Path, layout_root: ET.Element,
                content_types: ET.Element) -> None:
    if not isinstance(spec, dict) or not isinstance(spec.get("path"), str):
        fail("INVALID_IMAGE_SPEC", "Image value needs path and optional fit=contain|cover")
    fit = spec.get("fit", "contain")
    if fit not in {"contain", "cover"}:
        fail("UNSUPPORTED_IMAGE_FIT", "Image fit must be contain or cover; stretch is intentionally unsupported")
    path = Path(spec["path"])
    if not path.is_absolute():
        path = (plan_dir / path).resolve()
    if not path.is_file():
        fail("IMAGE_NOT_FOUND", "Image does not exist", path=str(path))
    data = path.read_bytes()
    width, height, mime, ext = image_info(data, path.suffix)
    content_type_default(content_types, ext, mime)
    xfrm = inherited_xfrm(shape, layout_root)
    off = xfrm.find("a:off", {"a": A})
    ext_node = xfrm.find("a:ext", {"a": A})
    if off is None or ext_node is None:
        fail("MISSING_SHAPE_GEOMETRY", "Picture container needs a:off and a:ext")
    x, y = int(off.get("x", "0")), int(off.get("y", "0"))
    cx, cy = int(ext_node.get("cx", "0")), int(ext_node.get("cy", "0"))
    if cx <= 0 or cy <= 0:
        fail("INVALID_SHAPE_GEOMETRY", "Picture container dimensions must be positive")
    media_numbers = []
    for name in entries:
        match = re.fullmatch(r"ppt/media/image(\d+)\.[^.]+", name)
        if match:
            media_numbers.append(int(match.group(1)))
    media_part = f"ppt/media/image{max(media_numbers, default=0) + 1}{ext}"
    entries[media_part] = data
    rid = add_relationship(rel_root, RT_IMAGE, relative_target(slide_part, media_part))
    src_rect_values = {}
    if fit == "contain":
        scale = min(cx / width, cy / height)
        new_cx, new_cy = int(round(width * scale)), int(round(height * scale))
        off.set("x", str(x + (cx - new_cx) // 2))
        off.set("y", str(y + (cy - new_cy) // 2))
        ext_node.set("cx", str(new_cx))
        ext_node.set("cy", str(new_cy))
    else:
        image_ratio = width / height
        box_ratio = cx / cy
        if image_ratio > box_ratio:
            crop = int(round((1 - box_ratio / image_ratio) * 50000))
            src_rect_values = {"l": str(crop), "r": str(crop)}
        elif image_ratio < box_ratio:
            crop = int(round((1 - image_ratio / box_ratio) * 50000))
            src_rect_values = {"t": str(crop), "b": str(crop)}
    if shape.tag == q(P, "sp"):
        tree = slide_root.find("p:cSld/p:spTree", {"p": P})
        c_nv_pr, nv_pr, _ = shape_parts(shape)
        pic = ET.Element(q(P, "pic"))
        nv_pic_pr = ET.SubElement(pic, q(P, "nvPicPr"))
        nv_pic_pr.append(copy.deepcopy(c_nv_pr) if c_nv_pr is not None else ET.Element(q(P, "cNvPr"), {"id": "0", "name": "Picture"}))
        c_nv_pic_pr = ET.SubElement(nv_pic_pr, q(P, "cNvPicPr"))
        ET.SubElement(c_nv_pic_pr, q(A, "picLocks"), {"noChangeAspect": "1"})
        nv_pic_pr.append(copy.deepcopy(nv_pr) if nv_pr is not None else ET.Element(q(P, "nvPr")))
        blip_fill = ET.SubElement(pic, q(P, "blipFill"))
        blip = ET.SubElement(blip_fill, q(A, "blip"), {q(R, "embed"): rid})
        if src_rect_values:
            ET.SubElement(blip_fill, q(A, "srcRect"), src_rect_values)
        stretch = ET.SubElement(blip_fill, q(A, "stretch"))
        ET.SubElement(stretch, q(A, "fillRect"))
        sp_pr = ET.SubElement(pic, q(P, "spPr"))
        sp_pr.append(copy.deepcopy(xfrm))
        geometry = ET.SubElement(sp_pr, q(A, "prstGeom"), {"prst": "rect"})
        ET.SubElement(geometry, q(A, "avLst"))
        position = list(tree).index(shape)
        tree.remove(shape)
        tree.insert(position, pic)
    elif shape.tag == q(P, "pic"):
        blip = shape.find("p:blipFill/a:blip", {"p": P, "a": A})
        if blip is None:
            fail("MISSING_PICTURE_BLIP", "Existing picture has no a:blip")
        blip.set(q(R, "embed"), rid)
        blip.attrib.pop(q(R, "link"), None)
        blip_fill = shape.find("p:blipFill", {"p": P})
        old_rect = blip_fill.find("a:srcRect", {"a": A})
        if old_rect is not None:
            blip_fill.remove(old_rect)
        if src_rect_values:
            blip_fill.insert(1, ET.Element(q(A, "srcRect"), src_rect_values))
    else:
        fail("IMAGE_TARGET_NOT_SHAPE", "Images require a picture or placeholder shape")


class Deck:
    def __init__(self, path: Path):
        self.path = path
        self.entries, self.order = read_package(path)
        self.presentation = parse_xml(self.entries["ppt/presentation.xml"])
        self.pres_rels = parse_xml(self.entries[rels_name("ppt/presentation.xml")])
        self.content_types = parse_xml(self.entries["[Content_Types].xml"])

    def slide_paths(self) -> list[str]:
        rels = relationship_map(self.pres_rels)
        paths = []
        for slide_id in self.presentation.findall("p:sldIdLst/p:sldId", {"p": P}):
            rid = slide_id.get(q(R, "id"), "")
            rel = rels.get(rid)
            if rel is None or rel.get("Type") != RT_SLIDE:
                fail("INVALID_PRESENTATION_SLIDE_REL", "Slide ID has no slide relationship", rid=rid)
            path = resolve_target("ppt/presentation.xml", rel.get("Target", ""))
            if path not in self.entries:
                fail("MISSING_SLIDE", "Presentation references an absent slide", part=path)
            paths.append(path)
        return paths

    def layout_for(self, slide_part: str) -> str:
        layout = first_target(self.entries, slide_part, RT_LAYOUT)
        if layout is None:
            fail("MISSING_SLIDE_LAYOUT", "Slide has no slideLayout relationship", slide=slide_part)
        return layout

    def notes_for(self, slide_part: str) -> str | None:
        return first_target(self.entries, slide_part, RT_NOTES)

    def layout_record(self, layout_part: str) -> dict:
        root = parse_xml(self.entries[layout_part])
        master = first_target(self.entries, layout_part, RT_MASTER)
        master_root = parse_xml(self.entries[master]) if master in self.entries else None
        tree = root.find("p:cSld/p:spTree", {"p": P})
        return {
            "part": layout_part,
            "name": root.find("p:cSld", {"p": P}).get("name", ""),
            "master_part": master,
            "placeholders": [shape_record(item, root, master_root) for item in tree if item.tag in SHAPE_TAGS] if tree is not None else [],
        }

    def inspect(self) -> dict:
        size = self.presentation.find("p:sldSz", {"p": P})
        slides = []
        for index, part in enumerate(self.slide_paths(), 1):
            root = parse_xml(self.entries[part])
            layout = self.layout_for(part)
            layout_root = parse_xml(self.entries[layout])
            master = first_target(self.entries, layout, RT_MASTER)
            master_root = parse_xml(self.entries[master]) if master in self.entries else None
            notes = self.notes_for(part)
            tree = root.find("p:cSld/p:spTree", {"p": P})
            slides.append({
                "index": index,
                "part": part,
                "name": root.find("p:cSld", {"p": P}).get("name", ""),
                "layout": self.layout_record(layout),
                "notes_part": notes,
                "has_notes_text": bool(notes and notes_text(parse_xml(self.entries[notes])).strip()),
                "shapes": [shape_record(item, layout_root, master_root) for item in tree if item.tag in SHAPE_TAGS] if tree is not None else [],
            })
        layouts = sorted(name for name in self.entries if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", name))
        unsupported_features = []
        custom_shows = self.presentation.findall("p:custShowLst/p:custShow", {"p": P})
        if custom_shows:
            unsupported_features.append({"feature": "custom_shows", "count": len(custom_shows), "parts": ["ppt/presentation.xml"]})
        sections = [node for node in self.presentation.iter() if node.tag == q(P14, "section")]
        if sections:
            unsupported_features.append({"feature": "sections", "count": len(sections), "parts": ["ppt/presentation.xml"]})
        comments = sorted(name for name in self.entries if name.startswith("ppt/comments/") or name.startswith("ppt/commentAuthors"))
        if comments:
            unsupported_features.append({"feature": "comments", "count": len(comments), "parts": comments})
        return {
            "schema_version": "academic-ppt-template-inspection/v1",
            "deck_sha256": sha256(self.path.read_bytes()),
            "slide_size_emu": {"cx": int(size.get("cx")), "cy": int(size.get("cy"))} if size is not None else None,
            "slide_count": len(slides),
            "slides": slides,
            "available_layouts": [self.layout_record(part) for part in layouts],
            "unsupported_features": unsupported_features,
            "feature_review_required": bool(unsupported_features),
            "technical_scope": "OOXML structure only; scientific and visual review remain required",
        }


def notes_body(root: ET.Element) -> ET.Element:
    tree = root.find("p:cSld/p:spTree", {"p": P})
    if tree is not None:
        for shape in tree.findall("p:sp", {"p": P}):
            if placeholder(shape)[0] == "body":
                return shape
    fail("NOTES_BODY_MISSING", "Notes page has no body placeholder")


def notes_text(root: ET.Element) -> str:
    try:
        return "\n".join(paragraphs_of(notes_body(root)))
    except PptxError:
        return ""


def generic_notes() -> ET.Element:
    notes = ET.Element(q(P, "notes"))
    c_sld = ET.SubElement(notes, q(P, "cSld"))
    tree = ET.SubElement(c_sld, q(P, "spTree"))
    nv_group = ET.SubElement(tree, q(P, "nvGrpSpPr"))
    ET.SubElement(nv_group, q(P, "cNvPr"), {"id": "1", "name": ""})
    ET.SubElement(nv_group, q(P, "cNvGrpSpPr"))
    ET.SubElement(nv_group, q(P, "nvPr"))
    group_pr = ET.SubElement(tree, q(P, "grpSpPr"))
    xfrm = ET.SubElement(group_pr, q(A, "xfrm"))
    for tag, attrs in (("off", {"x": "0", "y": "0"}), ("ext", {"cx": "0", "cy": "0"}),
                       ("chOff", {"x": "0", "y": "0"}), ("chExt", {"cx": "0", "cy": "0"})):
        ET.SubElement(xfrm, q(A, tag), attrs)
    slide_image = ET.SubElement(tree, q(P, "sp"))
    nv = ET.SubElement(slide_image, q(P, "nvSpPr"))
    ET.SubElement(nv, q(P, "cNvPr"), {"id": "2", "name": "Slide Image Placeholder"})
    c_nv_sp = ET.SubElement(nv, q(P, "cNvSpPr"))
    ET.SubElement(c_nv_sp, q(A, "spLocks"), {"noGrp": "1", "noRot": "1", "noChangeAspect": "1"})
    nv_pr = ET.SubElement(nv, q(P, "nvPr"))
    ET.SubElement(nv_pr, q(P, "ph"), {"type": "sldImg"})
    ET.SubElement(slide_image, q(P, "spPr"))
    shape = ET.SubElement(tree, q(P, "sp"))
    nv = ET.SubElement(shape, q(P, "nvSpPr"))
    ET.SubElement(nv, q(P, "cNvPr"), {"id": "3", "name": "Notes Placeholder"})
    c_nv_sp = ET.SubElement(nv, q(P, "cNvSpPr"))
    ET.SubElement(c_nv_sp, q(A, "spLocks"), {"noGrp": "1"})
    nv_pr = ET.SubElement(nv, q(P, "nvPr"))
    ET.SubElement(nv_pr, q(P, "ph"), {"type": "body", "idx": "1"})
    ET.SubElement(shape, q(P, "spPr"))
    tx = ET.SubElement(shape, q(P, "txBody"))
    ET.SubElement(tx, q(A, "bodyPr"))
    ET.SubElement(tx, q(A, "lstStyle"))
    ET.SubElement(tx, q(A, "p"))
    number = ET.SubElement(tree, q(P, "sp"))
    nv = ET.SubElement(number, q(P, "nvSpPr"))
    ET.SubElement(nv, q(P, "cNvPr"), {"id": "4", "name": "Slide Number Placeholder"})
    c_nv_sp = ET.SubElement(nv, q(P, "cNvSpPr"))
    ET.SubElement(c_nv_sp, q(A, "spLocks"), {"noGrp": "1"})
    nv_pr = ET.SubElement(nv, q(P, "nvPr"))
    ET.SubElement(nv_pr, q(P, "ph"), {"type": "sldNum", "sz": "quarter", "idx": "5"})
    ET.SubElement(number, q(P, "spPr"))
    tx = ET.SubElement(number, q(P, "txBody"))
    ET.SubElement(tx, q(A, "bodyPr"))
    ET.SubElement(tx, q(A, "lstStyle"))
    ET.SubElement(tx, q(A, "p"))
    clr = ET.SubElement(notes, q(P, "clrMapOvr"))
    ET.SubElement(clr, q(A, "masterClrMapping"))
    return notes


def notes_from_master(master_root: ET.Element) -> ET.Element:
    notes = generic_notes()
    target_tree = notes.find("p:cSld/p:spTree", {"p": P})
    source_tree = master_root.find("p:cSld/p:spTree", {"p": P})
    if target_tree is None or source_tree is None:
        return notes
    for tag in (q(P, "nvGrpSpPr"), q(P, "grpSpPr")):
        source = source_tree.find(q(P, tag.split("}")[-1]))
        target = target_tree.find(q(P, tag.split("}")[-1]))
        if source is not None and target is not None:
            position = list(target_tree).index(target)
            target_tree.remove(target)
            target_tree.insert(position, copy.deepcopy(source))
    for target in list(target_tree.findall("p:sp", {"p": P})):
        target_type = placeholder(target)[0]
        source = next((shape for shape in source_tree.findall("p:sp", {"p": P}) if placeholder(shape)[0] == target_type), None)
        if source is not None:
            copied = copy.deepcopy(source)
            for element in copied.iter():
                for attribute in list(element.attrib):
                    if attribute.startswith("{" + R + "}"):
                        del element.attrib[attribute]
            position = list(target_tree).index(target)
            target_tree.remove(target)
            target_tree.insert(position, copied)
    return notes


def content_type_default(root: ET.Element, extension: str, mime: str) -> None:
    normalized = extension.lstrip(".").lower()
    for item in root.findall(q(CT, "Default")):
        if item.get("Extension", "").lower() == normalized:
            if item.get("ContentType") != mime:
                fail("CONFLICTING_MEDIA_CONTENT_TYPE", "Existing image extension has another content type", extension=normalized)
            return
    default = ET.Element(q(CT, "Default"), {"Extension": normalized, "ContentType": mime})
    overrides = root.findall(q(CT, "Override"))
    if overrides:
        root.insert(list(root).index(overrides[0]), default)
    else:
        root.append(default)


def content_type_override(root: ET.Element, part: str, mime: str | None) -> None:
    part_name = "/" + part
    for item in list(root.findall(q(CT, "Override"))):
        if item.get("PartName") == part_name:
            root.remove(item)
    if mime:
        ET.SubElement(root, q(CT, "Override"), {"PartName": part_name, "ContentType": mime})


def validate_plan(plan: dict) -> None:
    if plan.get("schema_version") != "academic-ppt-template/v1":
        fail("UNSUPPORTED_PLAN_SCHEMA", "Expected schema_version=academic-ppt-template/v1")
    if not isinstance(plan.get("base_deck"), str) or not plan["base_deck"]:
        fail("BASE_DECK_REQUIRED", "Plan needs a base_deck path")
    if "review_cloned_content" in plan and not isinstance(plan["review_cloned_content"], bool):
        fail("INVALID_CONTENT_REVIEW", "review_cloned_content must be boolean")
    slides = plan.get("slides")
    if not isinstance(slides, list) or not slides:
        fail("SLIDE_PLAN_REQUIRED", "Plan needs a nonempty slides array")
    seen = set()
    for index, slide in enumerate(slides, 1):
        if not isinstance(slide, dict):
            fail("INVALID_SLIDE_PLAN", "Each slide plan must be an object", index=index)
        slide_id = slide.get("slide_id")
        if not isinstance(slide_id, str) or not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9_-]{0,63}", slide_id):
            fail("INVALID_SLIDE_ID", "slide_id must be a short portable identifier", index=index)
        if slide_id in seen:
            fail("DUPLICATE_SLIDE_ID", slide_id)
        seen.add(slide_id)
        if not isinstance(slide.get("source_slide"), int) or isinstance(slide.get("source_slide"), bool):
            fail("SOURCE_SLIDE_REQUIRED", "source_slide must be a 1-based integer", slide_id=slide_id)
        evidence = slide.get("evidence")
        if not isinstance(evidence, list) or not evidence:
            fail("EVIDENCE_REQUIRED", "Every slide needs at least one source locator", slide_id=slide_id)
        for item in evidence:
            if not isinstance(item, dict) or not isinstance(item.get("source"), str) or not item["source"].strip() \
                    or not isinstance(item.get("locator"), str) or not item["locator"].strip() \
                    or not isinstance(item.get("supports"), str) or not item["supports"].strip():
                fail("INVALID_EVIDENCE", "Evidence needs source, locator, and supports", slide_id=slide_id)
        for group in ("text", "images"):
            if group in slide and not isinstance(slide[group], dict):
                fail("INVALID_SLIDE_GROUP", f"{group} must be an object keyed by selectors", slide_id=slide_id)
        for group in ("clear_text", "remove"):
            if group in slide and (not isinstance(slide[group], list) or any(not isinstance(item, str) or not item.strip() for item in slide[group])):
                fail("INVALID_CONTENT_REVIEW", f"{group} must be an array of nonempty selectors", slide_id=slide_id)
        if "preserve" in slide:
            preserve = slide["preserve"]
            if not isinstance(preserve, dict) or any(not isinstance(key, str) or not key.strip() or not isinstance(reason, str) or not reason.strip() for key, reason in preserve.items()):
                fail("INVALID_CONTENT_REVIEW", "preserve must map selectors to nonempty reasons", slide_id=slide_id)
        if "notes" in slide and not isinstance(slide["notes"], str):
            fail("INVALID_NOTES", "notes must be a string; newlines separate paragraphs", slide_id=slide_id)


def apply_plan(plan_path: Path, output: Path, audit_path: Path | None = None) -> dict:
    plan = load_json(plan_path)
    plan_bytes = plan_path.read_bytes()
    validate_plan(plan)
    plan_dir = plan_path.resolve().parent
    base = Path(plan["base_deck"])
    if not base.is_absolute():
        base = (plan_dir / base).resolve()
    paths = {"plan": plan_path.resolve(), "base_deck": base.resolve(), "output": output.resolve()}
    if audit_path is not None:
        paths["audit"] = audit_path.resolve()
    reverse = {}
    for label, path in paths.items():
        if path in reverse:
            code = "INPLACE_EDIT_FORBIDDEN" if {label, reverse[path]} == {"base_deck", "output"} else "OUTPUT_PATH_COLLISION"
            fail(code, "Input and output paths must be distinct", paths=[reverse[path], label], path=str(path))
        reverse[path] = label
    deck = Deck(base)
    custom_shows = deck.presentation.find("p:custShowLst", {"p": P})
    if custom_shows is not None and list(custom_shows):
        fail("CUSTOM_SHOWS_UNSUPPORTED", "Custom shows contain slide-specific references; preserve the deck and request a simplified copy")
    if any(element.get("firstSlideId") is not None for element in deck.presentation.iter()):
        fail("SECTIONED_DECK_UNSUPPORTED", "Section firstSlideId references require manual remapping; use a copy without sections")
    if any(re.fullmatch(r"ppt/comments/comment\d+\.xml", name) for name in deck.entries):
        fail("COMMENTS_UNSUPPORTED", "Comment preservation requires review; use a copy with comments accepted or removed explicitly")
    source_paths = deck.slide_paths()
    if not source_paths:
        fail("NO_SOURCE_SLIDES", "The base deck has no slides to clone")
    source_roots = {part: parse_xml(deck.entries[part]) for part in source_paths}
    source_rel_roots = {part: parse_xml(deck.entries[rels_name(part)]) if rels_name(part) in deck.entries else new_relationships() for part in source_paths}
    original_notes = {part: deck.notes_for(part) for part in source_paths}
    notes_master = first_target(deck.entries, "ppt/presentation.xml", RT_NOTES_MASTER)
    original_slide_set = set(source_paths)
    original_notes_set = {part for part in deck.entries if re.fullmatch(r"ppt/notesSlides/notesSlide\d+\.xml", part)}
    fallback_notes_part = next((part for part in sorted(original_notes_set) if rels_name(part) in deck.entries), None)
    slide_numbers = [int(match.group(1)) for name in deck.entries if (match := re.fullmatch(r"ppt/slides/slide(\d+)\.xml", name))]
    notes_numbers = [int(match.group(1)) for name in deck.entries if (match := re.fullmatch(r"ppt/notesSlides/notesSlide(\d+)\.xml", name))]
    slide_counter = max(slide_numbers, default=0)
    notes_counter = max(notes_numbers, default=0)
    existing_ids = [int(item.get("id")) for item in deck.presentation.findall("p:sldIdLst/p:sldId", {"p": P}) if item.get("id", "").isdigit()]
    next_slide_id = max(existing_ids + [255]) + 1
    slide_id_list = deck.presentation.find("p:sldIdLst", {"p": P})
    if slide_id_list is None:
        fail("MISSING_SLIDE_ID_LIST", "Presentation has no slide ID list")
    for item in list(slide_id_list):
        slide_id_list.remove(item)
    for rid, rel in list(relationship_map(deck.pres_rels).items()):
        if rel.get("Type") == RT_SLIDE:
            deck.pres_rels.remove(rel)
    new_parts = []
    for spec in plan["slides"]:
        source_index = spec["source_slide"]
        if not 1 <= source_index <= len(source_paths):
            fail("SOURCE_SLIDE_OUT_OF_RANGE", "source_slide exceeds base deck", slide_id=spec["slide_id"], slide_count=len(source_paths))
        source_part = source_paths[source_index - 1]
        slide_counter += 1
        new_part = f"ppt/slides/slide{slide_counter}.xml"
        root = copy.deepcopy(source_roots[source_part])
        root.find("p:cSld", {"p": P}).set("name", spec["slide_id"])
        rel_root = copy.deepcopy(source_rel_roots[source_part])
        for rel in list(rel_root.findall(q(REL, "Relationship"))):
            if rel.get("Type") in {RT_NOTES, RT_COMMENT}:
                rel_root.remove(rel)
        deck.entries[new_part] = xml_bytes(root)
        deck.entries[rels_name(new_part)] = xml_bytes(rel_root)
        layout_part = deck.layout_for(new_part)
        layout_root = parse_xml(deck.entries[layout_part])
        expected = spec.get("expected_layout")
        if expected is not None and expected not in {layout_part, layout_root.find("p:cSld", {"p": P}).get("name", "")}:
            fail("LAYOUT_MISMATCH", "Source slide does not use expected layout", slide_id=spec["slide_id"], expected=expected, actual=layout_part)
        for selector, raw_value in spec.get("text", {}).items():
            create = isinstance(raw_value, dict) and raw_value.get("create_from_layout") is True
            value = dict(raw_value) if isinstance(raw_value, dict) else raw_value
            if isinstance(value, dict):
                value.pop("create_from_layout", None)
            try:
                shape = select_shape(root, selector)
            except PptxError as exc:
                if exc.code == "PLACEHOLDER_NOT_FOUND" and create:
                    shape = clone_placeholder_from_layout(root, layout_root, selector)
                else:
                    raise
            set_text(shape, value)
        for selector, value in spec.get("images", {}).items():
            try:
                shape = select_shape(root, selector)
            except PptxError as exc:
                create = isinstance(value, dict) and value.get("create_from_layout") is True
                if exc.code == "PLACEHOLDER_NOT_FOUND" and create:
                    value = dict(value)
                    value.pop("create_from_layout")
                    shape = clone_placeholder_from_layout(root, layout_root, selector)
                else:
                    raise
            set_picture(deck.entries, new_part, root, rel_root, shape, value, plan_dir, layout_root, deck.content_types)
        for selector in spec.get("clear_text", []):
            set_text(select_shape(root, selector), "")
        for selector in spec.get("remove", []):
            shape = select_shape(root, selector)
            tree = root.find("p:cSld/p:spTree", {"p": P})
            if tree is None:
                fail("MISSING_SHAPE_TREE", "Cannot remove content without a shape tree", slide_id=spec["slide_id"])
            tree.remove(shape)
        if "notes" in spec or original_notes.get(source_part) in deck.entries:
            if notes_master is None:
                fail("NOTES_MASTER_MISSING", "Cannot create standards-compliant notes without a notes master", slide_id=spec["slide_id"])
            notes_counter += 1
            notes_part = f"ppt/notesSlides/notesSlide{notes_counter}.xml"
            source_notes = original_notes.get(source_part) or fallback_notes_part
            if source_notes in deck.entries and rels_name(source_notes) in deck.entries:
                notes_root = copy.deepcopy(parse_xml(deck.entries[source_notes]))
                notes_rels = copy.deepcopy(parse_xml(deck.entries[rels_name(source_notes)]))
                for rel in list(notes_rels.findall(q(REL, "Relationship"))):
                    if rel.get("Type") in {RT_SLIDE, RT_NOTES_MASTER}:
                        notes_rels.remove(rel)
            else:
                notes_root = notes_from_master(parse_xml(deck.entries[notes_master]))
                notes_rels = new_relationships()
            if "notes" in spec:
                note_lines = spec["notes"].replace("\r\n", "\n").replace("\r", "\n").split("\n")
                set_text(notes_body(notes_root), note_lines)
            # With no notes field, the cloned source notes XML remains unchanged.
            add_relationship(notes_rels, RT_NOTES_MASTER, relative_target(notes_part, notes_master))
            add_relationship(notes_rels, RT_SLIDE, relative_target(notes_part, new_part))
            add_relationship(rel_root, RT_NOTES, relative_target(new_part, notes_part))
            deck.entries[notes_part] = xml_bytes(notes_root)
            deck.entries[rels_name(notes_part)] = xml_bytes(notes_rels)
            content_type_override(deck.content_types, notes_part, NOTES_MIME)
        rid = add_relationship(deck.pres_rels, RT_SLIDE, relative_target("ppt/presentation.xml", new_part))
        ET.SubElement(slide_id_list, q(P, "sldId"), {"id": str(next_slide_id), q(R, "id"): rid})
        next_slide_id += 1
        content_type_override(deck.content_types, new_part, SLIDE_MIME)
        deck.entries[new_part] = xml_bytes(root)
        deck.entries[rels_name(new_part)] = xml_bytes(rel_root)
        new_parts.append(new_part)
    for part in original_slide_set | original_notes_set:
        deck.entries.pop(part, None)
        deck.entries.pop(rels_name(part), None)
        content_type_override(deck.content_types, part, None)
    for part in new_parts:
        prune_slide_image_relationships(deck.entries, part)
    prune_unreferenced_media(deck.entries, deck.content_types)
    deck.entries["ppt/presentation.xml"] = xml_bytes(deck.presentation)
    deck.entries[rels_name("ppt/presentation.xml")] = xml_bytes(deck.pres_rels)
    deck.entries["[Content_Types].xml"] = xml_bytes(deck.content_types)
    output.parent.mkdir(parents=True, exist_ok=True)
    fd, candidate_name = tempfile.mkstemp(prefix=output.name + ".", suffix=".candidate", dir=output.parent)
    os.close(fd)
    candidate = Path(candidate_name)
    try:
        write_package(deck.entries, deck.order, candidate)
        audit = audit_deck(candidate, plan_path)
        if audit["status"] != "pass":
            write_json(output.with_suffix(".audit.failed.json"), audit)
            fail("POST_WRITE_AUDIT_FAILED", "Candidate failed structural audit; previous output was not replaced", failure_audit=str(output.with_suffix(".audit.failed.json")))
        os.replace(candidate, output)
        audit["output_file"] = output.name
        return audit
    finally:
        if candidate.exists():
            candidate.unlink()


def expected_paragraphs(value: object) -> list[str]:
    paragraphs, _ = normalize_paragraphs(value)
    return [item["text"] for item in paragraphs] if paragraphs else [""]


def meaningful_shapes(root: ET.Element) -> list[dict]:
    tree = root.find("p:cSld/p:spTree", {"p": P})
    records = []
    for shape in tree if tree is not None else []:
        if shape.tag not in SHAPE_TAGS:
            continue
        record = shape_record(shape)
        if record["text"].strip() or record["image_relationship_ids"] or record["graphic_data_uri"]:
            records.append(record)
    return records


def optional_shape(root: ET.Element, selector: str) -> ET.Element | None:
    try:
        return select_shape(root, selector)
    except PptxError as exc:
        if exc.code == "PLACEHOLDER_NOT_FOUND":
            return None
        raise


def strict_content_errors(source_root: ET.Element | None, output_root: ET.Element,
                          spec: dict, source_notes: str, actual_notes: str | None) -> list[dict]:
    if source_root is None:
        return [{"issue": "source_slide_unavailable"}]
    actions = []
    for kind in ("text", "images"):
        actions.extend((kind, selector) for selector in spec.get(kind, {}))
    actions.extend(("clear_text", selector) for selector in spec.get("clear_text", []))
    actions.extend(("remove", selector) for selector in spec.get("remove", []))
    actions.extend(("preserve", selector) for selector in spec.get("preserve", {}) if selector != "notes")
    reviewed_source = set()
    reviewed_output = set()
    action_ids = {}
    errors = []
    for kind, selector in actions:
        source_shape = optional_shape(source_root, selector)
        output_shape = optional_shape(output_root, selector)
        if source_shape is None and output_shape is None:
            errors.append({"issue": "unknown_content_selector", "action": kind, "selector": selector})
            continue
        source_id = shape_record(source_shape)["id"] if source_shape is not None else None
        output_id = shape_record(output_shape)["id"] if output_shape is not None else None
        identity = source_id if source_id is not None else output_id
        action_ids.setdefault(identity, set()).add(kind)
        if source_id is not None:
            reviewed_source.add(source_id)
        if output_id is not None and kind not in {"remove", "clear_text"}:
            reviewed_output.add(output_id)
    for identity, kinds in action_ids.items():
        if len(kinds) > 1:
            errors.append({"issue": "overlapping_content_actions", "shape_id": identity, "actions": sorted(kinds)})
    for record in meaningful_shapes(source_root):
        if record["id"] not in reviewed_source:
            errors.append({
                "issue": "unreviewed_source_content", "shape_id": record["id"],
                "selector": f"id:{record['id']}", "name": record["name"],
                "element": record["element"], "text_preview": record["text"][:160],
                "image_count": len(record["image_relationship_ids"]),
                "graphic_data_uri": record["graphic_data_uri"],
            })
    for record in meaningful_shapes(output_root):
        if record["id"] not in reviewed_output:
            errors.append({
                "issue": "unreviewed_output_content", "shape_id": record["id"],
                "selector": f"id:{record['id']}", "name": record["name"],
                "element": record["element"], "text_preview": record["text"][:160],
                "image_count": len(record["image_relationship_ids"]),
                "graphic_data_uri": record["graphic_data_uri"],
            })
    if (source_notes or "").strip() and "notes" not in spec and "notes" not in spec.get("preserve", {}):
        errors.append({"issue": "unreviewed_source_notes", "selector": "notes", "text_preview": source_notes[:160]})
    if not (source_notes or "").strip() and (actual_notes or "").strip() and "notes" not in spec and "notes" not in spec.get("preserve", {}):
        errors.append({"issue": "unreviewed_output_notes", "selector": "notes", "text_preview": (actual_notes or "")[:160]})
    return errors


def audit_deck(deck_path: Path, plan_path: Path) -> dict:
    plan = load_json(plan_path)
    plan_bytes = plan_path.read_bytes()
    validate_plan(plan)
    checks = []
    errors = []

    def check(name: str, passed: bool, details: dict | None = None, code: str | None = None) -> None:
        item = {"check": name, "status": "pass" if passed else "fail"}
        if details:
            item.update(details)
        if code and not passed:
            item["code"] = code
        checks.append(item)
        if not passed:
            errors.append(item)

    try:
        deck = Deck(deck_path)
        paths = deck.slide_paths()
        check("package_crc_and_required_parts", True)
        broken_relationships = []
        for rel_name in deck.entries:
            if not rel_name.endswith(".rels"):
                continue
            if rel_name == "_rels/.rels":
                source_part = ""
            else:
                match = re.fullmatch(r"(.+)/_rels/([^/]+)\.rels", rel_name)
                if not match:
                    continue
                source_part = match.group(1) + "/" + match.group(2)
            rel_root = parse_xml(deck.entries[rel_name])
            for rel in rel_root.findall(q(REL, "Relationship")):
                if rel.get("TargetMode") == "External":
                    continue
                target = resolve_target(source_part, rel.get("Target", ""))
                if target not in deck.entries:
                    broken_relationships.append({"source": source_part, "relationship": rel.get("Id"), "target": target})
        check("relationship_closure", not broken_relationships, {"broken": broken_relationships})
        defaults = {item.get("Extension", "").lower() for item in deck.content_types.findall(q(CT, "Default"))}
        overrides = {item.get("PartName", "").lstrip("/") for item in deck.content_types.findall(q(CT, "Override"))}
        uncovered = [name for name in deck.entries if name != "[Content_Types].xml" and name not in overrides and name.rsplit(".", 1)[-1].lower() not in defaults]
        check("content_type_coverage", not uncovered, {"uncovered": uncovered})
        seen_override = False
        content_order_ok = True
        for item in deck.content_types:
            if item.tag == q(CT, "Override"):
                seen_override = True
            elif item.tag == q(CT, "Default") and seen_override:
                content_order_ok = False
        check("content_type_order", content_order_ok)
        expected_mimes = {
            r"ppt/presentation\.xml": "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
            r"ppt/slides/slide\d+\.xml": SLIDE_MIME,
            r"ppt/notesSlides/notesSlide\d+\.xml": NOTES_MIME,
            r"ppt/slideLayouts/slideLayout\d+\.xml": "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
            r"ppt/slideMasters/slideMaster\d+\.xml": "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
            r"ppt/notesMasters/notesMaster\d+\.xml": "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml",
            r"ppt/theme/theme\d+\.xml": "application/vnd.openxmlformats-officedocument.theme+xml",
        }
        override_mimes = {item.get("PartName", "").lstrip("/"): item.get("ContentType") for item in deck.content_types.findall(q(CT, "Override"))}
        wrong_mimes = []
        for name in deck.entries:
            for pattern, expected_mime in expected_mimes.items():
                if re.fullmatch(pattern, name) and override_mimes.get(name) != expected_mime:
                    wrong_mimes.append({"part": name, "expected": expected_mime, "actual": override_mimes.get(name)})
        check("typed_part_mimes", not wrong_mimes, {"wrong": wrong_mimes})
    except PptxError as exc:
        check("package_crc_and_required_parts", False, {"code": exc.code, "message": exc.message})
        return {"status": "fail", "checks": checks, "errors": errors, "scientific_content_checked": False, "visual_render_checked": False}
    base_deck = None
    source_notes_by_index = {}
    source_roots_by_index = {}
    try:
        base = Path(plan["base_deck"])
        if not base.is_absolute():
            base = (plan_path.resolve().parent / base).resolve()
        base_deck = Deck(base)
        base_paths = base_deck.slide_paths()
        for source_index, source_spec in enumerate(plan["slides"], 1):
            slide_number = source_spec["source_slide"]
            if 1 <= slide_number <= len(base_paths):
                source_part = base_paths[slide_number - 1]
                source_roots_by_index[source_index] = parse_xml(base_deck.entries[source_part])
                source_notes_part = base_deck.notes_for(source_part)
                source_notes_by_index[source_index] = {
                    "present": source_notes_part is not None,
                    "text": notes_text(parse_xml(base_deck.entries[source_notes_part])) if source_notes_part else None,
                }
        check("base_deck_available", True)
    except PptxError as exc:
        check("base_deck_available", False, {"code": exc.code, "message": exc.message})
    check("slide_count", len(paths) == len(plan["slides"]), {"expected": len(plan["slides"]), "actual": len(paths)})
    for index, (part, spec) in enumerate(zip(paths, plan["slides"]), 1):
        prefix = f"slide_{index}"
        root = parse_xml(deck.entries[part])
        check(prefix + ".slide_id", root.find("p:cSld", {"p": P}).get("name") == spec["slide_id"], {"expected": spec["slide_id"]})
        try:
            layout = deck.layout_for(part)
            check(prefix + ".layout_and_master", first_target(deck.entries, layout, RT_MASTER) in deck.entries, {"layout": layout})
            layout_root = parse_xml(deck.entries[layout])
            if spec.get("expected_layout") is not None:
                actual_name = layout_root.find("p:cSld", {"p": P}).get("name", "")
                expected_layout = spec["expected_layout"]
                check(prefix + ".expected_layout", expected_layout in {layout, actual_name}, {"expected": expected_layout, "actual_part": layout, "actual_name": actual_name})
        except PptxError as exc:
            check(prefix + ".layout_and_master", False, {"code": exc.code, "message": exc.message})
            continue
        for selector, value in spec.get("text", {}).items():
            expected_value = dict(value) if isinstance(value, dict) else value
            if isinstance(expected_value, dict):
                expected_value.pop("create_from_layout", None)
            try:
                actual = paragraphs_of(select_shape(root, selector))
                expected = expected_paragraphs(expected_value)
                check(prefix + ".text." + selector, actual == expected, {"expected": expected, "actual": actual})
            except PptxError as exc:
                check(prefix + ".text." + selector, False, {"code": exc.code, "message": exc.message})
        notes_part = deck.notes_for(part)
        notes_root = parse_xml(deck.entries[notes_part]) if notes_part else None
        actual_notes = notes_text(notes_root) if notes_root is not None else None
        source_notes = source_notes_by_index.get(index, {"present": False, "text": None})
        if "notes" in spec:
            expected = spec["notes"].replace("\r\n", "\n").replace("\r", "\n")
            check(prefix + ".notes", actual_notes == expected, {"expected": expected, "actual": actual_notes})
        elif source_notes["present"]:
            check(prefix + ".notes_preserved", notes_part is not None and actual_notes == source_notes["text"], {"expected": source_notes["text"], "actual": actual_notes})
        else:
            check(prefix + ".notes_absent_as_source", notes_part is None, {"actual_notes_part": notes_part})
        if plan.get("review_cloned_content"):
            try:
                content_errors = strict_content_errors(
                    source_roots_by_index.get(index), root, spec,
                    source_notes.get("text") or "", actual_notes,
                )
                check(
                    prefix + ".cloned_content_review", not content_errors,
                    {"unreviewed": content_errors, "code": "UNREVIEWED_CLONED_CONTENT"} if content_errors else {"reviewed": True},
                    code="UNREVIEWED_CLONED_CONTENT",
                )
            except PptxError as exc:
                check(prefix + ".cloned_content_review", False, {"message": exc.message}, code=exc.code)
        if notes_part is not None or source_notes["present"]:
            note_types = []
            if notes_root is not None:
                note_tree = notes_root.find("p:cSld/p:spTree", {"p": P})
                note_types = [placeholder(shape)[0] for shape in note_tree.findall("p:sp", {"p": P})] if note_tree is not None else []
            notes_back = first_target(deck.entries, notes_part, RT_SLIDE) if notes_part else None
            notes_master_link = first_target(deck.entries, notes_part, RT_NOTES_MASTER) if notes_part else None
            structure_ok = notes_root is not None and {"sldImg", "body"}.issubset(note_types) and notes_back == part and notes_master_link in deck.entries
            check(prefix + ".notes_structure", structure_ok, {"placeholders": note_types, "slide_backlink": notes_back, "notes_master": notes_master_link})
        for selector, image_spec in spec.get("images", {}).items():
            try:
                shape = select_shape(root, selector)
                blip = shape.find("p:blipFill/a:blip", {"p": P, "a": A})
                rid = blip.get(q(R, "embed")) if blip is not None else None
                rel_root = parse_xml(deck.entries[rels_name(part)])
                rel = relationship_map(rel_root).get(rid)
                media = resolve_target(part, rel.get("Target")) if rel is not None else ""
                exists = media in deck.entries
                check(prefix + ".image_target." + selector, exists, {"media": media})
                if exists:
                    width, height, _, _ = image_info(deck.entries[media], Path(media).suffix)
                    xfrm = direct_xfrm(shape)
                    ext = xfrm.find("a:ext", {"a": A})
                    shape_ratio = int(ext.get("cx")) / int(ext.get("cy"))
                    fit = image_spec.get("fit", "contain")
                    if fit == "contain":
                        ratio_ok = abs(shape_ratio - width / height) <= 0.002 * max(1, width / height)
                    else:
                        ratio_ok = shape.find("p:blipFill/a:srcRect", {"p": P, "a": A}) is not None or abs(shape_ratio - width / height) < 1e-9
                    check(prefix + ".image_aspect." + selector, ratio_ok, {"fit": fit})
            except (PptxError, AttributeError, TypeError, ZeroDivisionError) as exc:
                check(prefix + ".image." + selector, False, {"message": str(exc)})
        check(prefix + ".evidence", bool(spec.get("evidence")), {"count": len(spec.get("evidence", []))})
    slide_parts_on_disk = {name for name in deck.entries if re.fullmatch(r"ppt/slides/slide\d+\.xml", name)}
    check("no_orphan_slide_parts", slide_parts_on_disk == set(paths), {"disk_parts": len(slide_parts_on_disk), "referenced": len(paths)})
    notes_on_disk = {name for name in deck.entries if re.fullmatch(r"ppt/notesSlides/notesSlide\d+\.xml", name)}
    notes_referenced = {deck.notes_for(part) for part in paths if deck.notes_for(part)}
    check("no_orphan_notes_parts", notes_on_disk == notes_referenced, {"disk_parts": len(notes_on_disk), "referenced": len(notes_referenced)})
    unused_image_relationships = []
    for part in paths:
        rel_name = rels_name(part)
        if rel_name not in deck.entries:
            continue
        used = relationship_ids_in_markup(parse_xml(deck.entries[part]))
        rel_root = parse_xml(deck.entries[rel_name])
        for rel in rel_root.findall(q(REL, "Relationship")):
            if rel.get("Type") == RT_IMAGE and rel.get("Id") not in used:
                unused_image_relationships.append({"slide": part, "relationship": rel.get("Id"), "target": rel.get("Target")})
    check("no_unused_slide_image_relationships", not unused_image_relationships, {"unused": unused_image_relationships})
    media_on_disk = {name for name in deck.entries if name.startswith("ppt/media/")}
    referenced = referenced_internal_parts(deck.entries)
    orphan_media = sorted(media_on_disk - referenced)
    check("no_orphan_media_parts", not orphan_media, {"orphan": orphan_media})
    return {
        "schema_version": "academic-ppt-template-audit/v1",
        "status": "pass" if not errors else "fail",
        "deck_sha256": sha256(deck_path.read_bytes()),
        "plan_sha256": sha256(plan_bytes),
        "slide_count": len(paths),
        "cloned_content_review_required": bool(plan.get("review_cloned_content")),
        "checks": checks,
        "errors": errors,
        "scientific_content_checked": False,
        "visual_render_checked": False,
        "required_follow_up": "Verify scientific claims against sources and inspect every real rendered page; structural pass alone is not delivery approval.",
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    inspect_parser = sub.add_parser("inspect", help="Inspect slides, layouts, masters, placeholders, and notes")
    inspect_parser.add_argument("--deck", required=True, type=Path)
    inspect_parser.add_argument("--output", required=True, type=Path)
    apply_parser = sub.add_parser("apply", help="Apply a page plan without overwriting the base deck")
    apply_parser.add_argument("--plan", required=True, type=Path)
    apply_parser.add_argument("--output", required=True, type=Path)
    apply_parser.add_argument("--audit", required=True, type=Path)
    audit_parser = sub.add_parser("audit", help="Audit an existing deck against a page plan")
    audit_parser.add_argument("--deck", required=True, type=Path)
    audit_parser.add_argument("--plan", required=True, type=Path)
    audit_parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args(argv)
    try:
        if args.command == "inspect":
            if args.output.resolve() == args.deck.resolve():
                fail("OUTPUT_PATH_COLLISION", "Inspection JSON must not overwrite the input deck")
            result = Deck(args.deck).inspect()
            write_json(args.output, result)
            print(json.dumps({"status": "pass", "slide_count": result["slide_count"], "output": str(args.output)}, ensure_ascii=False))
            return 0
        if args.command == "apply":
            result = apply_plan(args.plan, args.output, args.audit)
            write_json(args.audit, result)
            print(json.dumps({"status": result["status"], "slide_count": result["slide_count"], "output": str(args.output), "audit": str(args.audit)}, ensure_ascii=False))
            return 0
        audit_plan = load_json(args.plan)
        audit_base = Path(audit_plan.get("base_deck", ""))
        if not audit_base.is_absolute():
            audit_base = (args.plan.resolve().parent / audit_base).resolve()
        for input_path in (args.deck, args.plan, audit_base):
            if args.output.resolve() == input_path.resolve():
                fail("OUTPUT_PATH_COLLISION", "Audit JSON must not overwrite deck, plan, or base_deck", path=str(input_path))
        result = audit_deck(args.deck, args.plan)
        write_json(args.output, result)
        print(json.dumps({"status": result["status"], "slide_count": result.get("slide_count"), "audit": str(args.output)}, ensure_ascii=False))
        return 0 if result["status"] == "pass" else 1
    except PptxError as exc:
        print(json.dumps({"status": "error", "code": exc.code, "message": exc.message, "details": exc.details}, ensure_ascii=False), file=sys.stderr)
        return 2
    except OSError as exc:
        print(json.dumps({"status": "error", "code": "IO_ERROR", "message": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
