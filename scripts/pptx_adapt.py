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
import math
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


SHAPE_TAGS = {q(P, "sp"), q(P, "pic"), q(P, "graphicFrame"), q(P, "cxnSp")}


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
    else:
        return None, None, None
    c_nv_pr = shape.find(prefix + "p:cNvPr", {"p": P})
    nv_pr = shape.find(prefix + "p:nvPr", {"p": P})
    ph = nv_pr.find("p:ph", {"p": P}) if nv_pr is not None else None
    return c_nv_pr, nv_pr, ph


def placeholder(shape: ET.Element) -> tuple[str, str]:
    _, _, ph = shape_parts(shape)
    return (ph.get("type", "body"), ph.get("idx", "0")) if ph is not None else ("", "")


def shape_record(shape: ET.Element) -> dict:
    c_nv_pr, _, ph = shape_parts(shape)
    ph_type, ph_idx = placeholder(shape)
    return {
        "element": shape.tag.split("}")[-1],
        "id": int(c_nv_pr.get("id", "0")) if c_nv_pr is not None else None,
        "name": c_nv_pr.get("name", "") if c_nv_pr is not None else "",
        "placeholder_type": ph_type or None,
        "placeholder_idx": int(ph_idx) if ph is not None and ph_idx.isdigit() else None,
        "text": text_of(shape),
    }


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


PARAGRAPH_FORMAT_OPTIONS = {"first_line_indent_pt", "space_after_pt", "line_spacing"}


def number_in_range(value: object, code: str, message: str, minimum: float, maximum: float) -> float:
    if not isinstance(value, (int, float)) or isinstance(value, bool) or not math.isfinite(float(value)) \
            or not minimum <= float(value) <= maximum:
        fail(code, message, minimum=minimum, maximum=maximum, value=value)
    return float(value)


def validate_paragraph_format(spec: dict) -> None:
    limits = {
        "first_line_indent_pt": ("INVALID_FIRST_LINE_INDENT", "first_line_indent_pt must be between 0 and 288", 0, 288),
        "space_after_pt": ("INVALID_SPACE_AFTER", "space_after_pt must be between 0 and 144", 0, 144),
        "line_spacing": ("INVALID_LINE_SPACING", "line_spacing must be between 0.8 and 3.0", 0.8, 3.0),
    }
    for key, (code, message, minimum, maximum) in limits.items():
        if key in spec:
            number_in_range(spec[key], code, message, minimum, maximum)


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
        unknown_spec = set(spec) - {"text", "level", "font_size_pt", "bold", "italic", *PARAGRAPH_FORMAT_OPTIONS}
        if unknown_spec:
            fail("UNKNOWN_PARAGRAPH_OPTION", "Unsupported paragraph options", options=sorted(unknown_spec))
        text = spec["text"]
        if "\n" in text or "\r" in text:
            fail("TEXT_NEWLINE_USE_PARAGRAPHS", "Use separate paragraph objects instead of embedded newlines")
        level = spec.get("level", options.get("level"))
        if level is not None and (not isinstance(level, int) or isinstance(level, bool) or not 0 <= level <= 8):
            fail("INVALID_PARAGRAPH_LEVEL", "Paragraph level must be an integer from 0 through 8")
        validate_paragraph_format(spec)
        paragraphs.append(spec)
    allowed = {"font_size_pt", "bold", "italic", "level", *PARAGRAPH_FORMAT_OPTIONS}
    unknown = set(options) - allowed
    if unknown:
        fail("UNKNOWN_TEXT_OPTION", "Unsupported text options", options=sorted(unknown))
    option_level = options.get("level")
    if option_level is not None and (not isinstance(option_level, int) or isinstance(option_level, bool) or not 0 <= option_level <= 8):
        fail("INVALID_PARAGRAPH_LEVEL", "Paragraph level must be an integer from 0 through 8")
    validate_paragraph_format(options)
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


def paragraph_format_request(spec: dict, options: dict) -> dict:
    merged = dict(options)
    merged.update({key: spec[key] for key in PARAGRAPH_FORMAT_OPTIONS if key in spec})
    request = {}
    if "first_line_indent_pt" in merged:
        request["marL"] = 0
        request["indent"] = int(round(float(merged["first_line_indent_pt"]) * 12700))
    if "line_spacing" in merged:
        request["line_spacing_pct"] = int(round(float(merged["line_spacing"]) * 100000))
    if "space_after_pt" in merged:
        request["space_after_pts"] = int(round(float(merged["space_after_pt"]) * 100))
    return request


def replace_spacing(p_pr: ET.Element, tag: str, value_tag: str, value: int) -> None:
    old = p_pr.find("a:" + tag, {"a": A})
    if old is not None:
        p_pr.remove(old)
    rank = {"lnSpc": 0, "spcBef": 1, "spcAft": 2}
    position = 0
    for index, child in enumerate(list(p_pr)):
        child_tag = child.tag.split("}")[-1]
        if child_tag in rank and rank[child_tag] < rank[tag]:
            position = index + 1
    spacing = ET.Element(q(A, tag))
    ET.SubElement(spacing, q(A, value_tag), {"val": str(value)})
    p_pr.insert(position, spacing)


def apply_paragraph_style(p_pr: ET.Element | None, spec: dict, options: dict) -> ET.Element | None:
    request = paragraph_format_request(spec, options)
    if not request:
        return p_pr
    if p_pr is None:
        p_pr = ET.Element(q(A, "pPr"))
    if "marL" in request:
        p_pr.set("marL", str(request["marL"]))
        p_pr.set("indent", str(request["indent"]))
    if "line_spacing_pct" in request:
        replace_spacing(p_pr, "lnSpc", "spcPct", request["line_spacing_pct"])
    if "space_after_pts" in request:
        replace_spacing(p_pr, "spcAft", "spcPts", request["space_after_pts"])
    return p_pr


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
        p_pr = apply_paragraph_style(p_pr, spec, options)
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


def paragraph_formats_of(shape: ET.Element) -> list[dict]:
    tx_body = shape.find("p:txBody", {"p": P})
    if tx_body is None:
        return []
    records = []
    for paragraph in tx_body.findall("a:p", {"a": A}):
        p_pr = paragraph.find("a:pPr", {"a": A})
        record = {}
        if p_pr is not None:
            for key in ("marL", "indent"):
                if p_pr.get(key) is not None:
                    record[key] = int(p_pr.get(key))
            line_spacing = p_pr.find("a:lnSpc/a:spcPct", {"a": A})
            space_after = p_pr.find("a:spcAft/a:spcPts", {"a": A})
            if line_spacing is not None:
                record["line_spacing_pct"] = int(line_spacing.get("val"))
            if space_after is not None:
                record["space_after_pts"] = int(space_after.get("val"))
        records.append(record)
    return records


def expected_paragraph_formats(value: object) -> list[dict]:
    paragraphs, options = normalize_paragraphs(value)
    if not paragraphs:
        paragraphs = [{"text": ""}]
    return [paragraph_format_request(spec, options) for spec in paragraphs]


def expected_text_styles(value: object) -> list[dict]:
    paragraphs, options = normalize_paragraphs(value)
    if not paragraphs:
        paragraphs = [{"text": ""}]
    expected = []
    for spec in paragraphs:
        merged = dict(options)
        merged.update({key: spec[key] for key in ("font_size_pt", "bold", "italic", "level") if key in spec})
        request = {}
        if "font_size_pt" in merged:
            request["font_size"] = int(round(float(merged["font_size_pt"]) * 100))
        for key in ("bold", "italic", "level"):
            if key in merged:
                request[key] = merged[key]
        expected.append(request)
    return expected


def run_style_record(r_pr: ET.Element | None) -> dict:
    if r_pr is None:
        return {"font_size": None, "bold": None, "italic": None}
    size = r_pr.get("sz")
    return {
        "font_size": int(size) if size and size.isdigit() else size,
        "bold": True if r_pr.get("b") == "1" else False if r_pr.get("b") == "0" else r_pr.get("b"),
        "italic": True if r_pr.get("i") == "1" else False if r_pr.get("i") == "0" else r_pr.get("i"),
    }


def text_styles_of(shape: ET.Element) -> list[dict]:
    tx_body = shape.find("p:txBody", {"p": P})
    if tx_body is None:
        return []
    records = []
    for paragraph in tx_body.findall("a:p", {"a": A}):
        p_pr = paragraph.find("a:pPr", {"a": A})
        level = p_pr.get("lvl") if p_pr is not None else None
        records.append({
            "level": int(level) if level and level.isdigit() else level,
            "runs": [run_style_record(node) for node in paragraph.findall("a:r/a:rPr", {"a": A})],
            "end": run_style_record(paragraph.find("a:endParaRPr", {"a": A})),
        })
    return records


def direct_xfrm(shape: ET.Element) -> ET.Element | None:
    if shape.tag in {q(P, "sp"), q(P, "pic"), q(P, "cxnSp")}:
        return shape.find("p:spPr/a:xfrm", {"p": P, "a": A})
    if shape.tag == q(P, "graphicFrame"):
        return shape.find("p:xfrm", {"p": P})
    return None


def inherited_xfrm(shape: ET.Element, layout_root: ET.Element, master_root: ET.Element | None = None) -> ET.Element:
    existing = direct_xfrm(shape)
    if existing is not None:
        return existing
    ph_type, ph_idx = placeholder(shape)
    if not ph_type:
        fail("MISSING_SHAPE_GEOMETRY", "Shape has no geometry or placeholder inheritance")
    selector = "idx:" + ph_idx if ph_idx else ph_type
    source = None
    for root in (layout_root, master_root):
        if root is None:
            continue
        for candidate_selector in dict.fromkeys((selector, ph_type)):
            try:
                candidate = select_shape(root, candidate_selector)
            except PptxError:
                continue
            source = direct_xfrm(candidate)
            if source is not None:
                break
        if source is not None:
            break
    if source is None:
        fail("MISSING_SHAPE_GEOMETRY", "No geometry is available on slide, layout, or master")
    sp_pr = shape.find("p:spPr", {"p": P})
    if sp_pr is None:
        sp_pr = ET.SubElement(shape, q(P, "spPr"))
    copied = copy.deepcopy(source)
    sp_pr.insert(0, copied)
    return copied


def normalize_geometry_spec(value: object) -> dict:
    if not isinstance(value, dict) or not value:
        fail("INVALID_GEOMETRY_SPEC", "Geometry must be a nonempty object with point-valued fields")
    unknown = set(value) - {"x_pt", "y_pt", "width_pt", "height_pt"}
    if unknown:
        fail("UNKNOWN_GEOMETRY_OPTION", "Unsupported geometry options", options=sorted(unknown))
    normalized = {}
    for key, raw in value.items():
        minimum = 0 if key in {"x_pt", "y_pt"} else 0
        number = number_in_range(raw, "INVALID_GEOMETRY_VALUE", f"{key} must be finite and nonnegative", minimum, 10000)
        normalized[key[:-3]] = int(round(number * 12700))
    return normalized


def set_geometry(shape: ET.Element, value: object, layout_root: ET.Element, slide_size: tuple[int, int], master_root: ET.Element | None = None) -> None:
    spec = normalize_geometry_spec(value)
    if shape.tag == q(P, "pic") or placeholder(shape)[0] == "pic":
        fail("PICTURE_GEOMETRY_UNSUPPORTED", "Use images.fit=contain|cover for pictures and picture placeholders; direct geometry cannot stretch them")
    if shape.tag == q(P, "graphicFrame"):
        xfrm = direct_xfrm(shape)
        if xfrm is None:
            fail("MISSING_SHAPE_GEOMETRY", "Graphic frame has no direct geometry")
    else:
        xfrm = inherited_xfrm(shape, layout_root, master_root)
    off = xfrm.find("a:off", {"a": A})
    ext = xfrm.find("a:ext", {"a": A})
    if off is None or ext is None:
        fail("MISSING_SHAPE_GEOMETRY", "Geometry needs a:off and a:ext")
    if "x" in spec:
        off.set("x", str(spec["x"]))
    if "y" in spec:
        off.set("y", str(spec["y"]))
    if "width" in spec:
        ext.set("cx", str(spec["width"]))
    if "height" in spec:
        ext.set("cy", str(spec["height"]))
    x, y = int(off.get("x", "0")), int(off.get("y", "0"))
    cx, cy = int(ext.get("cx", "0")), int(ext.get("cy", "0"))
    if x < 0 or y < 0 or x + cx > slide_size[0] or y + cy > slide_size[1]:
        fail("GEOMETRY_OUTSIDE_SLIDE", "Requested shape geometry exceeds slide bounds")
    if cx < 0 or cy < 0 or (shape.tag != q(P, "cxnSp") and min(cx, cy) <= 0):
        fail("INVALID_SHAPE_GEOMETRY", "Non-connector shapes need positive width and height")


def remove_named_shape(slide_root: ET.Element, selector: str, edit_groups: dict[str, dict] | None = None) -> None:
    if not isinstance(selector, str) or not selector.startswith("name:") or not selector[5:]:
        fail("REMOVE_REQUIRES_NAME", "remove_shapes accepts only explicit name:VALUE selectors")
    shape = select_shape(slide_root, selector)
    for group, edits in (edit_groups or {}).items():
        for edit_selector in edits:
            try:
                edited = select_shape(slide_root, edit_selector)
            except PptxError as exc:
                if exc.code == "PLACEHOLDER_NOT_FOUND":
                    continue
                raise
            if edited is shape:
                fail("REMOVE_EDIT_CONFLICT", "A removed shape cannot also be edited through another selector", selector=selector, edit_selector=edit_selector, group=group)
    tree = slide_root.find("p:cSld/p:spTree", {"p": P})
    tree.remove(shape)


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


def planned_image_path(spec: object, plan_dir: Path) -> Path:
    if not isinstance(spec, dict) or not isinstance(spec.get("path"), str):
        fail("INVALID_IMAGE_SPEC", "Image value needs path and optional fit=contain|cover")
    path = Path(spec["path"])
    if not path.is_absolute():
        path = (plan_dir / path).resolve()
    if not path.is_file():
        fail("IMAGE_NOT_FOUND", "Image does not exist", path=str(path))
    return path


def apply_picture_container(xfrm: ET.Element, spec: dict, slide_size: tuple[int, int] | None) -> None:
    if "container" not in spec:
        return
    container = normalize_geometry_spec(spec["container"])
    if set(container) != {"x", "y", "width", "height"}:
        fail("INVALID_IMAGE_CONTAINER", "container requires exactly x_pt, y_pt, width_pt, and height_pt")
    if container["width"] <= 0 or container["height"] <= 0:
        fail("INVALID_IMAGE_CONTAINER", "Image container width and height must be positive")
    if slide_size is None:
        fail("MISSING_SLIDE_SIZE", "Image container validation needs the slide size")
    if container["x"] + container["width"] > slide_size[0] or container["y"] + container["height"] > slide_size[1]:
        fail("IMAGE_CONTAINER_OUTSIDE_SLIDE", "Image container exceeds slide bounds")
    off = xfrm.find("a:off", {"a": A})
    ext = xfrm.find("a:ext", {"a": A})
    if off is None or ext is None:
        fail("MISSING_SHAPE_GEOMETRY", "Picture container needs a:off and a:ext")
    off.set("x", str(container["x"]))
    off.set("y", str(container["y"]))
    ext.set("cx", str(container["width"]))
    ext.set("cy", str(container["height"]))


def set_picture(entries: dict[str, bytes], slide_part: str, slide_root: ET.Element, rel_root: ET.Element,
                shape: ET.Element, spec: object, plan_dir: Path, layout_root: ET.Element,
                content_types: ET.Element, master_root: ET.Element | None = None,
                slide_size: tuple[int, int] | None = None) -> None:
    if not isinstance(spec, dict) or not isinstance(spec.get("path"), str):
        fail("INVALID_IMAGE_SPEC", "Image value needs path and optional fit=contain|cover")
    unknown = set(spec) - {"path", "fit", "create_from_layout", "container", "z_order"}
    if unknown:
        fail("UNKNOWN_IMAGE_OPTION", "Unsupported image options", options=sorted(unknown))
    fit = spec.get("fit", "contain")
    if fit not in {"contain", "cover"}:
        fail("UNSUPPORTED_IMAGE_FIT", "Image fit must be contain or cover; stretch is intentionally unsupported")
    if spec.get("z_order", "preserve") not in {"preserve", "front"}:
        fail("INVALID_IMAGE_Z_ORDER", "Image z_order must be preserve or front")
    path = planned_image_path(spec, plan_dir)
    data = path.read_bytes()
    width, height, mime, ext = image_info(data, path.suffix)
    content_type_default(content_types, ext, mime)
    xfrm = inherited_xfrm(shape, layout_root, master_root)
    apply_picture_container(xfrm, spec, slide_size)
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
        shape = pic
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
    if spec.get("z_order") == "front":
        tree = slide_root.find("p:cSld/p:spTree", {"p": P})
        tree.remove(shape)
        extension = tree.find("p:extLst", {"p": P})
        if extension is None:
            tree.append(shape)
        else:
            tree.insert(list(tree).index(extension), shape)


def expected_picture_geometry(source_shape: ET.Element, spec: dict, plan_dir: Path,
                              layout_root: ET.Element, master_root: ET.Element | None,
                              slide_size: tuple[int, int] | None = None) -> dict:
    path = planned_image_path(spec, plan_dir)
    data = path.read_bytes()
    width, height, _, _ = image_info(data, path.suffix)
    shape_copy = copy.deepcopy(source_shape)
    xfrm = inherited_xfrm(shape_copy, layout_root, master_root)
    apply_picture_container(xfrm, spec, slide_size)
    off = xfrm.find("a:off", {"a": A})
    ext = xfrm.find("a:ext", {"a": A})
    x, y = int(off.get("x", "0")), int(off.get("y", "0"))
    cx, cy = int(ext.get("cx", "0")), int(ext.get("cy", "0"))
    if cx <= 0 or cy <= 0:
        fail("INVALID_SHAPE_GEOMETRY", "Picture container dimensions must be positive")
    fit = spec.get("fit", "contain")
    src_rect = {}
    if fit == "contain":
        scale = min(cx / width, cy / height)
        new_cx, new_cy = int(round(width * scale)), int(round(height * scale))
        x, y = x + (cx - new_cx) // 2, y + (cy - new_cy) // 2
        cx, cy = new_cx, new_cy
    elif fit == "cover":
        image_ratio = width / height
        box_ratio = cx / cy
        if image_ratio > box_ratio:
            crop = int(round((1 - box_ratio / image_ratio) * 50000))
            src_rect = {"l": str(crop), "r": str(crop)}
        elif image_ratio < box_ratio:
            crop = int(round((1 - image_ratio / box_ratio) * 50000))
            src_rect = {"t": str(crop), "b": str(crop)}
    else:
        fail("UNSUPPORTED_IMAGE_FIT", "Image fit must be contain or cover")
    return {"geometry": {"x": x, "y": y, "cx": cx, "cy": cy}, "srcRect": src_rect, "sha256": sha256(data)}


TABLE_COLORS = {
    "header_fill": "17365D",
    "body_fill": "FFFFFF",
    "alternate_fill": "F3F6FA",
    "highlight_fill": "FFF2CC",
    "text_color": "17202A",
    "header_text_color": "FFFFFF",
    "grid_color": "D9E2F3",
}


def normalize_table_spec(value: object) -> dict:
    if not isinstance(value, dict):
        fail("INVALID_TABLE_SPEC", "Each table must be an object")
    allowed = {"name", "x_pt", "y_pt", "width_pt", "height_pt", "rows", "column_widths_pt", "font_size_pt", "font_family", "header", "highlight_row", *TABLE_COLORS}
    unknown = set(value) - allowed
    if unknown:
        fail("UNKNOWN_TABLE_OPTION", "Unsupported table options", options=sorted(unknown))
    name = value.get("name")
    if not isinstance(name, str) or not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9_-]{0,63}", name):
        fail("INVALID_TABLE_NAME", "Table name must be a short portable identifier")
    normalized = {"name": name}
    for key in ("x_pt", "y_pt", "width_pt", "height_pt"):
        minimum = 0 if key in {"x_pt", "y_pt"} else 0.01
        number = number_in_range(value.get(key), "INVALID_TABLE_GEOMETRY", f"{key} is required and must be positive", minimum, 10000)
        normalized[key] = number
        normalized[key[:-3]] = int(round(number * 12700))
    rows = value.get("rows")
    if not isinstance(rows, list) or not rows or len(rows) > 100:
        fail("INVALID_TABLE_ROWS", "Table rows must be a nonempty array with at most 100 rows")
    column_count = None
    normalized_rows = []
    for row in rows:
        if not isinstance(row, list) or not row or len(row) > 30:
            fail("INVALID_TABLE_ROW", "Every table row must be a nonempty array with at most 30 cells")
        if column_count is None:
            column_count = len(row)
        if len(row) != column_count:
            fail("TABLE_NOT_RECTANGULAR", "Every table row must have the same number of cells")
        normalized_row = []
        for cell in row:
            if not isinstance(cell, str):
                fail("INVALID_TABLE_CELL", "Table cells must be strings so numeric formatting stays explicit")
            if "\n" in cell or "\r" in cell:
                fail("TABLE_CELL_NEWLINE", "Table cells cannot contain embedded newlines")
            normalized_row.append(cell)
        normalized_rows.append(normalized_row)
    normalized["rows"] = normalized_rows
    column_widths = value.get("column_widths_pt")
    if column_widths is None:
        column_widths = [normalized["width_pt"] / column_count] * column_count
    if not isinstance(column_widths, list) or len(column_widths) != column_count:
        fail("INVALID_COLUMN_WIDTHS", "column_widths_pt must match the table column count")
    widths = [number_in_range(item, "INVALID_COLUMN_WIDTHS", "Column widths must be positive", 0.01, normalized["width_pt"]) for item in column_widths]
    if abs(sum(widths) - normalized["width_pt"]) > 0.01:
        fail("COLUMN_WIDTH_SUM_MISMATCH", "column_widths_pt must sum to width_pt", expected=normalized["width_pt"], actual=sum(widths))
    normalized["column_widths_pt"] = widths
    raw_widths = [width * 12700 for width in widths]
    scale = normalized["width"] / sum(raw_widths)
    normalized["column_widths"] = [int(round(item * scale)) for item in raw_widths]
    normalized["column_widths"][-1] += normalized["width"] - sum(normalized["column_widths"])
    normalized["font_size_pt"] = number_in_range(value.get("font_size_pt", 18), "INVALID_FONT_SIZE", "font_size_pt must be between 6 and 96", 6, 96)
    font_family = value.get("font_family")
    if font_family is not None and (not isinstance(font_family, str) or not font_family.strip() or any(ord(char) < 32 for char in font_family)):
        fail("INVALID_TABLE_FONT_FAMILY", "font_family must be a nonempty font name without control characters")
    normalized["font_family"] = font_family
    header = value.get("header", True)
    if not isinstance(header, bool):
        fail("INVALID_TABLE_HEADER", "header must be boolean")
    normalized["header"] = header
    highlight = value.get("highlight_row")
    if highlight is not None and (not isinstance(highlight, int) or isinstance(highlight, bool) or not 1 <= highlight <= len(rows)):
        fail("INVALID_HIGHLIGHT_ROW", "highlight_row must be a 1-based row index")
    normalized["highlight_row"] = highlight
    for key, default in TABLE_COLORS.items():
        color = value.get(key, "#" + default)
        if not isinstance(color, str) or not re.fullmatch(r"#[0-9A-Fa-f]{6}", color):
            fail("INVALID_TABLE_COLOR", f"{key} must be a #RRGGBB color")
        normalized[key] = color[1:].upper()
    row_height = normalized["height"] / len(rows)
    normalized["row_heights"] = [int(round(row_height))] * len(rows)
    normalized["row_heights"][-1] += normalized["height"] - sum(normalized["row_heights"])
    return normalized


def color_fill(parent: ET.Element, color: str) -> ET.Element:
    fill = ET.SubElement(parent, q(A, "solidFill"))
    ET.SubElement(fill, q(A, "srgbClr"), {"val": color})
    return fill


def apply_table_typefaces(r_pr: ET.Element, font_family: str | None) -> None:
    if font_family:
        for tag in ("latin", "ea", "cs"):
            ET.SubElement(r_pr, q(A, tag), {"typeface": font_family})


def add_table(slide_root: ET.Element, value: object, slide_size: tuple[int, int]) -> None:
    spec = normalize_table_spec(value)
    slide_cx, slide_cy = slide_size
    if spec["x"] + spec["width"] > slide_cx or spec["y"] + spec["height"] > slide_cy:
        fail("TABLE_OUTSIDE_SLIDE", "Table geometry exceeds the slide bounds", table=spec["name"])
    tree = slide_root.find("p:cSld/p:spTree", {"p": P})
    if tree is None:
        fail("MISSING_SHAPE_TREE", "Target slide has no shape tree")
    used_ids = []
    used_names = set()
    for item in tree.iter():
        if item.tag == q(P, "cNvPr"):
            if item.get("id", "").isdigit():
                used_ids.append(int(item.get("id")))
            used_names.add(item.get("name", ""))
    if spec["name"] in used_names:
        fail("DUPLICATE_TABLE_NAME", "Table name collides with an existing shape", table=spec["name"])
    frame = ET.Element(q(P, "graphicFrame"))
    nv = ET.SubElement(frame, q(P, "nvGraphicFramePr"))
    ET.SubElement(nv, q(P, "cNvPr"), {"id": str(max(used_ids, default=0) + 1), "name": spec["name"]})
    c_nv = ET.SubElement(nv, q(P, "cNvGraphicFramePr"))
    ET.SubElement(c_nv, q(A, "graphicFrameLocks"), {"noGrp": "1"})
    ET.SubElement(nv, q(P, "nvPr"))
    xfrm = ET.SubElement(frame, q(P, "xfrm"))
    ET.SubElement(xfrm, q(A, "off"), {"x": str(spec["x"]), "y": str(spec["y"])})
    ET.SubElement(xfrm, q(A, "ext"), {"cx": str(spec["width"]), "cy": str(spec["height"])})
    graphic = ET.SubElement(frame, q(A, "graphic"))
    data = ET.SubElement(graphic, q(A, "graphicData"), {"uri": "http://schemas.openxmlformats.org/drawingml/2006/table"})
    table = ET.SubElement(data, q(A, "tbl"))
    ET.SubElement(table, q(A, "tblPr"), {"firstRow": "1" if spec["header"] else "0", "bandRow": "1"})
    grid = ET.SubElement(table, q(A, "tblGrid"))
    for width in spec["column_widths"]:
        ET.SubElement(grid, q(A, "gridCol"), {"w": str(width)})
    for row_index, (row, row_height) in enumerate(zip(spec["rows"], spec["row_heights"]), 1):
        tr = ET.SubElement(table, q(A, "tr"), {"h": str(row_height)})
        for column_index, text in enumerate(row, 1):
            tc = ET.SubElement(tr, q(A, "tc"))
            tx_body = ET.SubElement(tc, q(A, "txBody"))
            ET.SubElement(tx_body, q(A, "bodyPr"))
            ET.SubElement(tx_body, q(A, "lstStyle"))
            paragraph = ET.SubElement(tx_body, q(A, "p"))
            ET.SubElement(paragraph, q(A, "pPr"), {"algn": "l" if column_index == 1 else "ctr"})
            run = ET.SubElement(paragraph, q(A, "r"))
            highlighted = row_index == spec["highlight_row"]
            bold = highlighted or (spec["header"] and row_index == 1)
            r_pr = ET.SubElement(run, q(A, "rPr"), {"lang": "zh-CN", "sz": str(int(round(spec["font_size_pt"] * 100))), "b": "1" if bold else "0", "dirty": "0"})
            text_color = spec["text_color"] if highlighted or not (spec["header"] and row_index == 1) else spec["header_text_color"]
            color_fill(r_pr, text_color)
            apply_table_typefaces(r_pr, spec["font_family"])
            text_node = ET.SubElement(run, q(A, "t"))
            text_node.text = text
            if text != text.strip():
                text_node.set(q(XML, "space"), "preserve")
            end_pr = ET.SubElement(paragraph, q(A, "endParaRPr"), {"lang": "zh-CN", "sz": str(int(round(spec["font_size_pt"] * 100))), "b": "1" if bold else "0", "dirty": "0"})
            color_fill(end_pr, text_color)
            apply_table_typefaces(end_pr, spec["font_family"])
            tc_pr = ET.SubElement(tc, q(A, "tcPr"), {"marL": "76200", "marR": "76200", "marT": "38100", "marB": "38100", "anchor": "ctr"})
            for edge in ("lnL", "lnR", "lnT", "lnB"):
                line = ET.SubElement(tc_pr, q(A, edge), {"w": "12700"})
                color_fill(line, spec["grid_color"])
                ET.SubElement(line, q(A, "prstDash"), {"val": "solid"})
            if highlighted:
                fill = spec["highlight_fill"]
            elif spec["header"] and row_index == 1:
                fill = spec["header_fill"]
            else:
                fill = spec["alternate_fill"] if row_index % 2 == 0 else spec["body_fill"]
            color_fill(tc_pr, fill)
    ext_list = tree.find("p:extLst", {"p": P})
    if ext_list is not None:
        tree.insert(list(tree).index(ext_list), frame)
    else:
        tree.append(frame)


def table_of(shape: ET.Element) -> ET.Element:
    table = shape.find("a:graphic/a:graphicData/a:tbl", {"a": A})
    if table is None:
        fail("NATIVE_TABLE_MISSING", "Selected graphic frame does not contain a native table")
    return table


def table_values_of(shape: ET.Element) -> list[list[str]]:
    values = []
    for row in table_of(shape).findall("a:tr", {"a": A}):
        values.append(["".join(node.text or "" for node in cell.findall(".//" + q(A, "t"))) for cell in row.findall("a:tc", {"a": A})])
    return values


def table_cell_fill(cell: ET.Element) -> str | None:
    color = cell.find("a:tcPr/a:solidFill/a:srgbClr", {"a": A})
    return color.get("val") if color is not None else None


def table_text_style_record(r_pr: ET.Element | None) -> dict:
    record = run_style_record(r_pr)
    color = r_pr.find("a:solidFill/a:srgbClr", {"a": A}) if r_pr is not None else None
    record["color"] = color.get("val") if color is not None else None
    record["typefaces"] = [r_pr.find("a:" + tag, {"a": A}).get("typeface") if r_pr is not None and r_pr.find("a:" + tag, {"a": A}) is not None else None for tag in ("latin", "ea", "cs")]
    return record


def table_border_records(cell: ET.Element) -> list[dict]:
    records = []
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        line = cell.find("a:tcPr/a:" + edge, {"a": A})
        color = line.find("a:solidFill/a:srgbClr", {"a": A}) if line is not None else None
        dash = line.find("a:prstDash", {"a": A}) if line is not None else None
        records.append({"edge": edge, "width": int(line.get("w")) if line is not None and line.get("w", "").isdigit() else None, "color": color.get("val") if color is not None else None, "dash": dash.get("val") if dash is not None else None})
    return records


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
        tree = root.find("p:cSld/p:spTree", {"p": P})
        return {
            "part": layout_part,
            "name": root.find("p:cSld", {"p": P}).get("name", ""),
            "master_part": master,
            "placeholders": [shape_record(item) for item in tree if item.tag in SHAPE_TAGS] if tree is not None else [],
        }

    def inspect(self) -> dict:
        size = self.presentation.find("p:sldSz", {"p": P})
        slides = []
        for index, part in enumerate(self.slide_paths(), 1):
            root = parse_xml(self.entries[part])
            layout = self.layout_for(part)
            notes = self.notes_for(part)
            tree = root.find("p:cSld/p:spTree", {"p": P})
            slides.append({
                "index": index,
                "part": part,
                "name": root.find("p:cSld", {"p": P}).get("name", ""),
                "layout": self.layout_record(layout),
                "notes_part": notes,
                "has_notes_text": bool(notes and notes_text(parse_xml(self.entries[notes])).strip()),
                "shapes": [shape_record(item) for item in tree if item.tag in SHAPE_TAGS] if tree is not None else [],
            })
        layouts = sorted(name for name in self.entries if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", name))
        return {
            "schema_version": "academic-ppt-template-inspection/v1",
            "deck_sha256": sha256(self.path.read_bytes()),
            "slide_size_emu": {"cx": int(size.get("cx")), "cy": int(size.get("cy"))} if size is not None else None,
            "slide_count": len(slides),
            "slides": slides,
            "available_layouts": [self.layout_record(part) for part in layouts],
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
    unknown_root = set(plan) - {"schema_version", "base_deck", "slides", "case_id"}
    if unknown_root:
        fail("UNKNOWN_PLAN_FIELD", "Unsupported root plan fields", fields=sorted(unknown_root))
    if plan.get("schema_version") != "academic-ppt-template/v1":
        fail("UNSUPPORTED_PLAN_SCHEMA", "Expected schema_version=academic-ppt-template/v1")
    if not isinstance(plan.get("base_deck"), str) or not plan["base_deck"]:
        fail("BASE_DECK_REQUIRED", "Plan needs a base_deck path")
    slides = plan.get("slides")
    if not isinstance(slides, list) or not slides:
        fail("SLIDE_PLAN_REQUIRED", "Plan needs a nonempty slides array")
    seen = set()
    for index, slide in enumerate(slides, 1):
        if not isinstance(slide, dict):
            fail("INVALID_SLIDE_PLAN", "Each slide plan must be an object", index=index)
        unknown_slide = set(slide) - {"slide_id", "source_slide", "expected_layout", "evidence", "text", "images", "geometry", "remove_shapes", "tables", "notes", "role", "transition"}
        if unknown_slide:
            fail("UNKNOWN_SLIDE_FIELD", "Unsupported slide plan fields", index=index, fields=sorted(unknown_slide))
        slide_id = slide.get("slide_id")
        if not isinstance(slide_id, str) or not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9_-]{0,63}", slide_id):
            fail("INVALID_SLIDE_ID", "slide_id must be a short portable identifier", index=index)
        if slide_id in seen:
            fail("DUPLICATE_SLIDE_ID", slide_id)
        seen.add(slide_id)
        if not isinstance(slide.get("source_slide"), int) or isinstance(slide.get("source_slide"), bool):
            fail("SOURCE_SLIDE_REQUIRED", "source_slide must be a 1-based integer", slide_id=slide_id)
        if slide["source_slide"] < 1:
            fail("SOURCE_SLIDE_OUT_OF_RANGE", "source_slide must be at least 1", slide_id=slide_id)
        evidence = slide.get("evidence")
        if not isinstance(evidence, list) or not evidence:
            fail("EVIDENCE_REQUIRED", "Every slide needs at least one source locator", slide_id=slide_id)
        for item in evidence:
            if not isinstance(item, dict) or not isinstance(item.get("source"), str) or not item["source"].strip() \
                    or not isinstance(item.get("locator"), str) or not item["locator"].strip() \
                    or not isinstance(item.get("supports"), str) or not item["supports"].strip():
                fail("INVALID_EVIDENCE", "Evidence needs source, locator, and supports", slide_id=slide_id)
        for group in ("text", "images", "geometry"):
            if group in slide and not isinstance(slide[group], dict):
                fail("INVALID_SLIDE_GROUP", f"{group} must be an object keyed by selectors", slide_id=slide_id)
        for selector, geometry in slide.get("geometry", {}).items():
            if not isinstance(selector, str) or not selector:
                fail("INVALID_GEOMETRY_SELECTOR", "Geometry selectors must be nonempty strings", slide_id=slide_id)
            normalize_geometry_spec(geometry)
        if "remove_shapes" in slide:
            removed = slide["remove_shapes"]
            if not isinstance(removed, list) or any(not isinstance(selector, str) for selector in removed) or len(set(removed)) != len(removed):
                fail("INVALID_REMOVE_SHAPES", "remove_shapes must be an array of unique name:VALUE selectors", slide_id=slide_id)
            for selector in removed:
                if not selector.startswith("name:") or not selector[5:]:
                    fail("REMOVE_REQUIRES_NAME", "remove_shapes accepts only explicit name:VALUE selectors", slide_id=slide_id)
                for group in ("text", "images", "geometry"):
                    if selector in slide.get(group, {}):
                        fail("REMOVE_EDIT_CONFLICT", "A removed shape cannot also be edited on the same slide", slide_id=slide_id, selector=selector, group=group)
        if "tables" in slide:
            if not isinstance(slide["tables"], list):
                fail("INVALID_TABLE_GROUP", "tables must be an array of native table specifications", slide_id=slide_id)
            table_names = set()
            for table in slide["tables"]:
                normalized = normalize_table_spec(table)
                if "name:" + normalized["name"] in slide.get("remove_shapes", []):
                    fail("REMOVE_EDIT_CONFLICT", "A removed shape name cannot be reused by a new table on the same slide", slide_id=slide_id, table=normalized["name"])
                if normalized["name"] in table_names:
                    fail("DUPLICATE_TABLE_NAME", "Table names must be unique within a slide", slide_id=slide_id, table=normalized["name"])
                table_names.add(normalized["name"])
        if "notes" in slide and not isinstance(slide["notes"], str):
            fail("INVALID_NOTES", "notes must be a string; newlines separate paragraphs", slide_id=slide_id)


def planned_image_input_paths(plan: dict, plan_dir: Path) -> dict[str, Path]:
    paths = {}
    for slide_index, slide in enumerate(plan.get("slides", []), 1):
        if not isinstance(slide, dict):
            continue
        for selector, spec in slide.get("images", {}).items():
            if isinstance(spec, dict) and isinstance(spec.get("path"), str):
                path = Path(spec["path"])
                paths[f"image:slide_{slide_index}:{selector}"] = path if path.is_absolute() else (plan_dir / path).resolve()
    return paths


def apply_plan(plan_path: Path, output: Path, audit_path: Path | None = None) -> dict:
    plan = load_json(plan_path)
    plan_bytes = plan_path.read_bytes()
    validate_plan(plan)
    plan_dir = plan_path.resolve().parent
    base = Path(plan["base_deck"])
    if not base.is_absolute():
        base = (plan_dir / base).resolve()
    input_paths = {"plan": plan_path.resolve(), "base_deck": base.resolve()}
    input_paths.update(planned_image_input_paths(plan, plan_dir))
    output_path = output.resolve()
    failure_audit_path = output.with_suffix(".audit.failed.json").resolve()
    output_paths = {"output": output_path, "failure_audit": failure_audit_path}
    if audit_path is not None:
        output_paths["audit"] = audit_path.resolve()
    for output_label, candidate_output in output_paths.items():
        for input_label, input_path in input_paths.items():
            if candidate_output == input_path:
                code = "INPLACE_EDIT_FORBIDDEN" if {output_label, input_label} == {"output", "base_deck"} else "OUTPUT_PATH_COLLISION"
                fail(code, "Input and output paths must be distinct", paths=[input_label, output_label], path=str(candidate_output))
    if output_path == failure_audit_path or (audit_path is not None and audit_path.resolve() in {output_path, failure_audit_path}):
        fail("OUTPUT_PATH_COLLISION", "Output, audit, and derived failure audit paths must be distinct", paths=list(output_paths))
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
    slide_size_node = deck.presentation.find("p:sldSz", {"p": P})
    if slide_size_node is None:
        fail("MISSING_SLIDE_SIZE", "Presentation has no slide size")
    slide_size = (int(slide_size_node.get("cx", "0")), int(slide_size_node.get("cy", "0")))
    if min(slide_size) <= 0:
        fail("INVALID_SLIDE_SIZE", "Slide dimensions must be positive")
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
        master_part = first_target(deck.entries, layout_part, RT_MASTER)
        master_root = parse_xml(deck.entries[master_part]) if master_part in deck.entries else None
        expected = spec.get("expected_layout")
        if expected is not None and expected not in {layout_part, layout_root.find("p:cSld", {"p": P}).get("name", "")}:
            fail("LAYOUT_MISMATCH", "Source slide does not use expected layout", slide_id=spec["slide_id"], expected=expected, actual=layout_part)
        for selector in spec.get("remove_shapes", []):
            remove_named_shape(root, selector, {group: spec.get(group, {}) for group in ("text", "images", "geometry")})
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
            set_picture(deck.entries, new_part, root, rel_root, shape, value, plan_dir, layout_root, deck.content_types, master_root, slide_size)
        for selector, geometry in spec.get("geometry", {}).items():
            set_geometry(select_shape(root, selector), geometry, layout_root, slide_size, master_root)
        for table in spec.get("tables", []):
            add_table(root, table, slide_size)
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
            write_json(failure_audit_path, audit)
            fail("POST_WRITE_AUDIT_FAILED", "Candidate failed structural audit; previous output was not replaced", failure_audit=str(failure_audit_path))
        audit["output_file"] = output.name
        if audit_path is not None:
            write_json(audit_path, audit)
        os.replace(candidate, output)
        return audit
    finally:
        if candidate.exists():
            candidate.unlink()


def expected_paragraphs(value: object) -> list[str]:
    paragraphs, _ = normalize_paragraphs(value)
    return [item["text"] for item in paragraphs] if paragraphs else [""]


def audit_deck(deck_path: Path, plan_path: Path) -> dict:
    plan = load_json(plan_path)
    plan_bytes = plan_path.read_bytes()
    plan_dir = plan_path.resolve().parent
    validate_plan(plan)
    checks = []
    errors = []

    def check(name: str, passed: bool, details: dict | None = None) -> None:
        item = {"check": name, "status": "pass" if passed else "fail"}
        if details:
            item.update(details)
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
    source_context_by_index = {}
    source_range_errors = []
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
                source_root = parse_xml(base_deck.entries[source_part])
                source_layout_part = base_deck.layout_for(source_part)
                source_layout_root = parse_xml(base_deck.entries[source_layout_part])
                source_master_part = first_target(base_deck.entries, source_layout_part, RT_MASTER)
                source_master_root = parse_xml(base_deck.entries[source_master_part]) if source_master_part in base_deck.entries else None
                source_context_by_index[source_index] = {"root": source_root, "layout": source_layout_root, "master": source_master_root}
                source_notes_part = base_deck.notes_for(source_part)
                source_notes_by_index[source_index] = {
                    "present": source_notes_part is not None,
                    "text": notes_text(parse_xml(base_deck.entries[source_notes_part])) if source_notes_part else None,
                }
            else:
                source_range_errors.append({"slide_index": source_index, "source_slide": slide_number, "base_slide_count": len(base_paths)})
        check("base_deck_available", True)
        check("source_slide_range", not source_range_errors, {"errors": source_range_errors})
    except PptxError as exc:
        check("base_deck_available", False, {"code": exc.code, "message": exc.message})
    check("slide_count", len(paths) == len(plan["slides"]), {"expected": len(plan["slides"]), "actual": len(paths)})
    slide_size_node = deck.presentation.find("p:sldSz", {"p": P})
    audit_slide_size = (int(slide_size_node.get("cx", "0")), int(slide_size_node.get("cy", "0"))) if slide_size_node is not None else (0, 0)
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
                shape = select_shape(root, selector)
                actual = paragraphs_of(shape)
                expected = expected_paragraphs(expected_value)
                check(prefix + ".text." + selector, actual == expected, {"expected": expected, "actual": actual})
                expected_formats = expected_paragraph_formats(expected_value)
                if any(expected_formats):
                    actual_formats = paragraph_formats_of(shape)
                    formats_ok = len(actual_formats) == len(expected_formats) and all(
                        all(actual_formats[index].get(key) == expected_value for key, expected_value in requested.items())
                        for index, requested in enumerate(expected_formats)
                    )
                    check(prefix + ".text_format." + selector, formats_ok, {"expected": expected_formats, "actual": actual_formats})
                expected_styles = expected_text_styles(expected_value)
                if any(expected_styles):
                    actual_styles = text_styles_of(shape)
                    style_errors = []
                    for paragraph_index, requested in enumerate(expected_styles):
                        if paragraph_index >= len(actual_styles):
                            style_errors.append({"paragraph": paragraph_index + 1, "error": "missing paragraph"})
                            continue
                        actual_style = actual_styles[paragraph_index]
                        if "level" in requested and actual_style["level"] != requested["level"]:
                            style_errors.append({"paragraph": paragraph_index + 1, "field": "level", "expected": requested["level"], "actual": actual_style["level"]})
                        for field in ("font_size", "bold", "italic"):
                            if field not in requested:
                                continue
                            targets = actual_style["runs"] + [actual_style["end"]]
                            for target in targets:
                                if target.get(field) != requested[field]:
                                    style_errors.append({"paragraph": paragraph_index + 1, "field": field, "expected": requested[field], "actual": target.get(field)})
                    check(prefix + ".text_style." + selector, len(actual_styles) == len(expected_styles) and not style_errors, {"expected": expected_styles, "actual": actual_styles, "errors": style_errors})
            except PptxError as exc:
                check(prefix + ".text." + selector, False, {"code": exc.code, "message": exc.message})
        for selector in spec.get("remove_shapes", []):
            try:
                select_shape(root, selector)
                check(prefix + ".removed." + selector, False, {"message": "Shape remains on the cloned slide"})
            except PptxError as exc:
                check(prefix + ".removed." + selector, exc.code == "PLACEHOLDER_NOT_FOUND", {"code": exc.code})
        for selector, geometry in spec.get("geometry", {}).items():
            normalized = normalize_geometry_spec(geometry)
            try:
                shape = select_shape(root, selector)
                xfrm = direct_xfrm(shape)
                off = xfrm.find("a:off", {"a": A})
                ext = xfrm.find("a:ext", {"a": A})
                actual = {"x": int(off.get("x")), "y": int(off.get("y")), "width": int(ext.get("cx")), "height": int(ext.get("cy"))}
                matches = all(actual[key] == expected for key, expected in normalized.items())
                inside = actual["x"] >= 0 and actual["y"] >= 0 and actual["x"] + actual["width"] <= audit_slide_size[0] and actual["y"] + actual["height"] <= audit_slide_size[1]
                check(prefix + ".geometry." + selector, matches and inside, {"expected": normalized, "actual": actual, "inside_slide": inside})
            except (PptxError, AttributeError, TypeError, ValueError) as exc:
                check(prefix + ".geometry." + selector, False, {"message": str(exc)})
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
                unknown_image = set(image_spec) - {"path", "fit", "create_from_layout", "container", "z_order"}
                if unknown_image:
                    fail("UNKNOWN_IMAGE_OPTION", "Unsupported image options", options=sorted(unknown_image))
                if image_spec.get("z_order", "preserve") not in {"preserve", "front"}:
                    fail("INVALID_IMAGE_Z_ORDER", "Image z_order must be preserve or front")
                shape = select_shape(root, selector)
                blip = shape.find("p:blipFill/a:blip", {"p": P, "a": A})
                rid = blip.get(q(R, "embed")) if blip is not None else None
                rel_root = parse_xml(deck.entries[rels_name(part)])
                rel = relationship_map(rel_root).get(rid)
                media = resolve_target(part, rel.get("Target")) if rel is not None else ""
                exists = media in deck.entries
                check(prefix + ".image_target." + selector, exists, {"media": media})
                context = source_context_by_index.get(index)
                if context is None:
                    fail("SOURCE_SLIDE_OUT_OF_RANGE", "No source slide context is available for image audit")
                source_root = copy.deepcopy(context["root"])
                try:
                    source_shape = select_shape(source_root, selector)
                except PptxError as exc:
                    if exc.code == "PLACEHOLDER_NOT_FOUND" and image_spec.get("create_from_layout") is True:
                        source_shape = clone_placeholder_from_layout(source_root, context["layout"], selector)
                    else:
                        raise
                expected_image = expected_picture_geometry(source_shape, image_spec, plan_dir, context["layout"], context["master"], audit_slide_size)
                if exists:
                    actual_hash = sha256(deck.entries[media])
                    check(prefix + ".image_content." + selector, actual_hash == expected_image["sha256"], {"expected_sha256": expected_image["sha256"], "actual_sha256": actual_hash})
                    xfrm = direct_xfrm(shape)
                    off = xfrm.find("a:off", {"a": A})
                    ext = xfrm.find("a:ext", {"a": A})
                    actual_geometry = {"x": int(off.get("x")), "y": int(off.get("y")), "cx": int(ext.get("cx")), "cy": int(ext.get("cy"))}
                    src_node = shape.find("p:blipFill/a:srcRect", {"p": P, "a": A})
                    actual_src = dict(src_node.attrib) if src_node is not None else {}
                    geometry_ok = actual_geometry == expected_image["geometry"] and actual_src == expected_image["srcRect"]
                    check(prefix + ".image_geometry." + selector, geometry_ok, {"expected_geometry": expected_image["geometry"], "actual_geometry": actual_geometry, "expected_srcRect": expected_image["srcRect"], "actual_srcRect": actual_src})
                    if image_spec.get("z_order") == "front":
                        tree = root.find("p:cSld/p:spTree", {"p": P})
                        drawable = [item for item in tree if item.tag in SHAPE_TAGS]
                        check(prefix + ".image_z_order." + selector, bool(drawable) and drawable[-1] is shape, {"shape_count": len(drawable)})
            except (PptxError, OSError, AttributeError, TypeError, ValueError, ZeroDivisionError) as exc:
                check(prefix + ".image." + selector, False, {"message": str(exc)})
        for table_spec in spec.get("tables", []):
            normalized = normalize_table_spec(table_spec)
            table_prefix = prefix + ".table." + normalized["name"]
            try:
                shape = select_shape(root, "name:" + normalized["name"])
                table = table_of(shape)
                actual_values = table_values_of(shape)
                check(table_prefix + ".values", actual_values == normalized["rows"], {"expected": normalized["rows"], "actual": actual_values})
                xfrm = direct_xfrm(shape)
                off = xfrm.find("a:off", {"a": A})
                ext = xfrm.find("a:ext", {"a": A})
                actual_geometry = {key: int(node.get(key)) for key, node in (("x", off), ("y", off), ("cx", ext), ("cy", ext))}
                expected_geometry = {"x": normalized["x"], "y": normalized["y"], "cx": normalized["width"], "cy": normalized["height"]}
                geometry_ok = actual_geometry == expected_geometry
                inside = normalized["x"] >= 0 and normalized["y"] >= 0 and normalized["x"] + normalized["width"] <= audit_slide_size[0] and normalized["y"] + normalized["height"] <= audit_slide_size[1]
                check(table_prefix + ".geometry", geometry_ok and inside, {"expected": expected_geometry, "actual": actual_geometry, "inside_slide": inside})
                actual_widths = [int(item.get("w")) for item in table.findall("a:tblGrid/a:gridCol", {"a": A})]
                actual_heights = [int(item.get("h")) for item in table.findall("a:tr", {"a": A})]
                check(table_prefix + ".grid", actual_widths == normalized["column_widths"] and actual_heights == normalized["row_heights"], {"expected_columns": normalized["column_widths"], "actual_columns": actual_widths, "expected_rows": normalized["row_heights"], "actual_rows": actual_heights})
                table_properties = table.find("a:tblPr", {"a": A})
                properties_ok = table_properties is not None and table_properties.get("firstRow") == ("1" if normalized["header"] else "0") and table_properties.get("bandRow") == "1"
                check(table_prefix + ".table_properties", properties_ok, {"expected_firstRow": "1" if normalized["header"] else "0", "actual_firstRow": table_properties.get("firstRow") if table_properties is not None else None})
                style_errors = []
                for row_index, row in enumerate(table.findall("a:tr", {"a": A}), 1):
                    highlighted = row_index == normalized["highlight_row"]
                    expected_bold = highlighted or (normalized["header"] and row_index == 1)
                    if highlighted:
                        expected_fill = normalized["highlight_fill"]
                        expected_color = normalized["text_color"]
                    elif normalized["header"] and row_index == 1:
                        expected_fill = normalized["header_fill"]
                        expected_color = normalized["header_text_color"]
                    else:
                        expected_fill = normalized["alternate_fill"] if row_index % 2 == 0 else normalized["body_fill"]
                        expected_color = normalized["text_color"]
                    for column_index, cell in enumerate(row.findall("a:tc", {"a": A}), 1):
                        expected_style = {"font_size": int(round(normalized["font_size_pt"] * 100)), "bold": expected_bold, "italic": None, "color": expected_color, "typefaces": [normalized["font_family"]] * 3}
                        # add_table intentionally leaves italic unspecified; only declared table style fields are compared below.
                        expected_style.pop("italic")
                        run_properties = cell.findall("a:txBody/a:p/a:r/a:rPr", {"a": A}) + cell.findall("a:txBody/a:p/a:endParaRPr", {"a": A})
                        actual_styles = [{key: value for key, value in table_text_style_record(r_pr).items() if key != "italic"} for r_pr in run_properties]
                        expected_borders = [{"edge": edge, "width": 12700, "color": normalized["grid_color"], "dash": "solid"} for edge in ("lnL", "lnR", "lnT", "lnB")]
                        actual = {"fill": table_cell_fill(cell), "styles": actual_styles, "borders": table_border_records(cell)}
                        expected = {"fill": expected_fill, "styles": [expected_style] * len(actual_styles), "borders": expected_borders}
                        if actual != expected or not actual_styles:
                            style_errors.append({"row": row_index, "column": column_index, "expected": expected, "actual": actual})
                check(table_prefix + ".cell_styles", not style_errors, {"errors": style_errors})
            except (PptxError, AttributeError, TypeError, ValueError, ZeroDivisionError) as exc:
                check(table_prefix, False, {"message": str(exc)})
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
            print(json.dumps({"status": result["status"], "slide_count": result["slide_count"], "output": str(args.output), "audit": str(args.audit)}, ensure_ascii=False))
            return 0
        audit_plan = load_json(args.plan)
        audit_base = Path(audit_plan.get("base_deck", ""))
        if not audit_base.is_absolute():
            audit_base = (args.plan.resolve().parent / audit_base).resolve()
        audit_inputs = [args.deck, args.plan, audit_base] + list(planned_image_input_paths(audit_plan, args.plan.resolve().parent).values())
        for input_path in audit_inputs:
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
