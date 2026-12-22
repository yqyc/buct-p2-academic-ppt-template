#!/usr/bin/env python3
"""Verify technical PPT delivery completeness without judging scientific truth.

The original case output_contract remains the source of required result fields.
A pass covers machine-checkable consistency only; scientific fidelity and visual
observations remain explicit agent declarations with page-level evidence.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import struct
import subprocess
import sys
import zipfile
from pathlib import Path, PurePosixPath
import xml.etree.ElementTree as ET

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
PATH_SUFFIXES = {".pptx", ".pdf", ".json", ".png", ".jpg", ".jpeg", ".md", ".txt"}
TYPE_CHECKS = {
    "string": lambda value: isinstance(value, str),
    "number": lambda value: isinstance(value, (int, float)) and not isinstance(value, bool),
    "integer": lambda value: isinstance(value, int) and not isinstance(value, bool),
    "boolean": lambda value: isinstance(value, bool),
    "array": lambda value: isinstance(value, list),
    "object": lambda value: isinstance(value, dict),
    "null": lambda value: value is None,
    "file": lambda value: isinstance(value, str),
    "path": lambda value: isinstance(value, str),
}


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def load_json(path: Path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def resolve_path(value: str, base: Path, extra_roots: list[Path] | None = None) -> Path | None:
    candidate = Path(value)
    if candidate.is_absolute():
        return candidate.resolve()
    roots = [base] + (extra_roots or [])
    for root in roots:
        resolved = (root / candidate).resolve()
        if resolved.exists():
            return resolved
    return (base / candidate).resolve()


def normalize_contract(case: dict) -> dict:
    contract = case.get("output_contract")
    if isinstance(contract, dict) and isinstance(contract.get("schema"), dict):
        contract = contract["schema"]
    if isinstance(contract, list):
        if all(isinstance(item, str) for item in contract):
            return {"type": "object", "required": contract, "properties": {name: {} for name in contract}}
        if all(isinstance(item, dict) and isinstance(item.get("name"), str) for item in contract):
            properties = {}
            required = []
            for item in contract:
                schema = {key: value for key, value in item.items() if key not in {"name", "required", "description"}}
                properties[item["name"]] = schema
                if item.get("required", True):
                    required.append(item["name"])
            return {"type": "object", "required": required, "properties": properties}
    if not isinstance(contract, dict):
        raise ValueError("output_contract is not a machine-readable object or field list")
    if "properties" in contract or "required" in contract or "fields" in contract:
        if isinstance(contract.get("fields"), list):
            fields = contract["fields"]
            properties = dict(contract.get("properties") or {})
            required = list(contract.get("required") or [])
            for item in fields:
                if isinstance(item, str):
                    properties.setdefault(item, {})
                    required.append(item)
                elif isinstance(item, dict) and isinstance(item.get("name"), str):
                    properties[item["name"]] = {key: value for key, value in item.items() if key not in {"name", "required", "description"}}
                    if item.get("required", True):
                        required.append(item["name"])
            contract = dict(contract)
            contract["properties"] = properties
            contract["required"] = required
        contract = dict(contract)
        contract.setdefault("type", "object")
        contract.setdefault("properties", {})
        contract.setdefault("required", list(contract["properties"]))
        for name in contract["required"]:
            contract["properties"].setdefault(name, {})
        return contract
    # A simple mapping of field names to JSON-type names, schemas, or descriptions.
    return {
        "type": "object",
        "required": list(contract),
        "properties": {name: value if isinstance(value, (dict, str, list)) else {} for name, value in contract.items()},
    }


def validate_schema(value, schema, location: str, errors: list[str]) -> None:
    if schema is None or schema == {}:
        return
    if isinstance(schema, str):
        schema = {"type": schema} if schema in TYPE_CHECKS else {}
    if isinstance(schema, list):
        schema = {"enum": schema}
    if not isinstance(schema, dict):
        return
    expected_type = schema.get("type")
    if isinstance(expected_type, list):
        if not any(TYPE_CHECKS.get(kind, lambda _: True)(value) for kind in expected_type):
            errors.append(f"{location}: type is not any of {expected_type}")
            return
    elif expected_type in TYPE_CHECKS and not TYPE_CHECKS[expected_type](value):
        errors.append(f"{location}: expected {expected_type}")
        return
    if "const" in schema and value != schema["const"]:
        errors.append(f"{location}: expected const {schema['const']!r}")
    if "enum" in schema and value not in schema["enum"]:
        errors.append(f"{location}: value is outside enum {schema['enum']!r}")
    if isinstance(value, list):
        if isinstance(schema.get("minItems"), int) and len(value) < schema["minItems"]:
            errors.append(f"{location}: fewer than minItems={schema['minItems']}")
        if "items" in schema:
            for index, item in enumerate(value):
                validate_schema(item, schema["items"], f"{location}[{index}]", errors)
    if isinstance(value, dict):
        properties = schema.get("properties") or {}
        for name in schema.get("required") or []:
            if name not in value:
                errors.append(f"{location}.{name}: required field is missing")
        for name, subschema in properties.items():
            if name in value:
                validate_schema(value[name], subschema, f"{location}.{name}", errors)
        if schema.get("additionalProperties") is False:
            for name in value:
                if name not in properties:
                    errors.append(f"{location}.{name}: additional property is forbidden")


def pptx_slide_count(path: Path) -> int:
    with zipfile.ZipFile(path) as archive:
        root = ET.fromstring(archive.read("ppt/presentation.xml"))
    return len(root.findall(f"{{{P}}}sldIdLst/{{{P}}}sldId"))


def pdf_page_count(path: Path) -> tuple[int | None, str]:
    executable = shutil.which("pdfinfo")
    if executable:
        completed = subprocess.run(
            [executable, str(path)], capture_output=True, text=True, encoding="utf-8",
            errors="replace", timeout=60, check=False,
        )
        if completed.returncode == 0:
            match = re.search(r"^Pages:\s+(\d+)\s*$", completed.stdout, re.MULTILINE)
            if match:
                return int(match.group(1)), "pdfinfo"
        detail = f"pdfinfo exited {completed.returncode}: {completed.stderr.strip()[:300]}"
    else:
        detail = "pdfinfo is unavailable"
    executable = shutil.which("pdftotext")
    if executable:
        completed = subprocess.run([executable, "-layout", "-enc", "UTF-8", str(path), "-"], capture_output=True, timeout=60, check=False)
        if completed.returncode == 0:
            pages = completed.stdout.count(b"\f")
            if pages > 0:
                return pages, "pdftotext form-feed page delimiters"
        detail += f"; pdftotext exited {completed.returncode}: {completed.stderr.decode('utf-8', errors='replace')[:300]}"
    else:
        detail += "; pdftotext is unavailable"
    return None, detail


def png_dimensions(path: Path) -> tuple[int, int]:
    data = path.read_bytes()
    if len(data) < 24 or not data.startswith(b"\x89PNG\r\n\x1a\n"):
        raise ValueError("not a real PNG")
    return struct.unpack(">II", data[16:24])


def preview_inventory(directory: Path) -> tuple[list[dict], list[str]]:
    errors = []
    records = []
    if not directory.is_dir():
        return [], [f"preview directory is missing: {directory}"]
    for path in sorted(directory.glob("slide-*.png")):
        match = re.fullmatch(r"slide-(\d+)\.png", path.name, re.IGNORECASE)
        if not match:
            errors.append(f"nonconforming preview name: {path.name}")
            continue
        try:
            width, height = png_dimensions(path)
            if width <= 0 or height <= 0:
                raise ValueError("nonpositive dimensions")
        except (OSError, ValueError, struct.error) as exc:
            errors.append(f"invalid preview {path.name}: {exc}")
            continue
        records.append({"page": int(match.group(1)), "path": path, "sha256": sha256(path), "width": width, "height": height})
    records.sort(key=lambda item: item["page"])
    indices = [item["page"] for item in records]
    if len(indices) != len(set(indices)):
        errors.append("duplicate preview page numbers")
    return records, errors


def evidence_entries(evidence: dict | list) -> dict[str, dict]:
    entries = evidence.get("slides", evidence.get("pages", [])) if isinstance(evidence, dict) else evidence
    if isinstance(entries, dict):
        entries = [dict(value, slide_id=key) if isinstance(value, dict) else {"slide_id": key, "claims": value} for key, value in entries.items()]
    if not isinstance(entries, list):
        return {}
    return {item["slide_id"]: item for item in entries if isinstance(item, dict) and isinstance(item.get("slide_id"), str)}


def claim_is_traceable(claim: dict) -> bool:
    locator = claim.get("locator") or claim.get("source_page") or claim.get("source")
    support = claim.get("source_excerpt") or claim.get("supports") or claim.get("support") or claim.get("original_evidence") or claim.get("original_text")
    return bool(locator and support and str(claim.get("status", "verified")) not in {"failed", "unverified", "unsupported"})


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", required=True, type=Path)
    parser.add_argument("--plan", required=True, type=Path)
    parser.add_argument("--result", required=True, type=Path)
    parser.add_argument("--audit", required=True, type=Path)
    parser.add_argument("--render-audit", required=True, type=Path)
    parser.add_argument("--previews", type=Path)
    parser.add_argument("--source-root", type=Path, action="append", default=[])
    parser.add_argument("--exact-contract", action="store_true")
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args(argv)
    errors: list[str] = []
    checks: dict[str, object] = {}
    try:
        case_path = args.case.resolve()
        plan_path = args.plan.resolve()
        result_path = args.result.resolve()
        output_path = args.output.resolve()
        case = load_json(case_path)
        plan = load_json(plan_path)
        result = load_json(result_path)
        contract = normalize_contract(case)
        if args.exact_contract:
            contract["additionalProperties"] = False
        validate_schema(result, contract, "result", errors)
        checks["contract"] = {"required": contract.get("required", []), "exact": args.exact_contract}
        case_id = case.get("case_id", case.get("caseId", case.get("id")))
        if case_id is not None and result.get("case_id") != case_id:
            errors.append(f"result.case_id does not match original case: {result.get('case_id')!r} != {case_id!r}")
        if result.get("status") != "complete":
            errors.append("result.status is not complete; a partial delivery cannot receive a technical pass")
        for key, value in result.items():
            if isinstance(value, str) and PurePosixPath(value.replace("\\", "/")).suffix.lower() in PATH_SUFFIXES:
                resolved = resolve_path(value, result_path.parent, [case_path.parent])
                if resolved == output_path:
                    continue
                if resolved is None or not resolved.is_file():
                    errors.append(f"result.{key}: referenced file does not exist: {value}")
        deck = resolve_path(result.get("deck", ""), result_path.parent, [case_path.parent])
        pdf = resolve_path(result.get("rendered_pdf", ""), result_path.parent, [case_path.parent])
        evidence_path = resolve_path(result.get("evidence_map", ""), result_path.parent, [case_path.parent])
        visual_path = resolve_path(result.get("visual_review", ""), result_path.parent, [case_path.parent])
        for label, path in (("deck", deck), ("rendered_pdf", pdf), ("evidence_map", evidence_path), ("visual_review", visual_path)):
            if path is None or not path.is_file():
                raise ValueError(f"required delivery path is missing: {label}")
        deck_hash = sha256(deck)
        pdf_hash = sha256(pdf)
        deck_count = pptx_slide_count(deck)
        plan_slides = plan.get("slides") if isinstance(plan, dict) else None
        if not isinstance(plan_slides, list) or not plan_slides:
            raise ValueError("plan has no slides")
        slide_ids = [item.get("slide_id") for item in plan_slides]
        if len(set(slide_ids)) != len(slide_ids) or any(not isinstance(item, str) or not item for item in slide_ids):
            errors.append("plan slide_ids are missing or nonunique")
        pdf_count, pdf_method = pdf_page_count(pdf)
        if pdf_count is None:
            errors.append(f"PDF page count unavailable: {pdf_method}")
        previews_dir = args.previews.resolve() if args.previews else (result_path.parent / "previews").resolve()
        previews, preview_errors = preview_inventory(previews_dir)
        errors.extend(preview_errors)
        counts = {"plan": len(plan_slides), "pptx": deck_count, "pdf": pdf_count, "png": len(previews)}
        if len(set(counts.values())) != 1:
            errors.append(f"page counts disagree: {counts}")
        if [item["page"] for item in previews] != list(range(1, len(plan_slides) + 1)):
            errors.append("preview numbering is not continuous slide-1.png through slide-N.png")
        checks["page_counts"] = counts
        checks["pdf_page_count_method"] = pdf_method
        audit = load_json(args.audit.resolve())
        if audit.get("status") != "pass" or audit.get("deck_sha256") != deck_hash or audit.get("slide_count") != deck_count:
            errors.append("structural audit is not a fresh pass for the final deck")
        render = load_json(args.render_audit.resolve())
        render_ok = (
            render.get("status") == "pass" and render.get("input_sha256") == deck_hash
            and render.get("pdf_sha256") == pdf_hash and render.get("slide_count") == deck_count
            and render.get("expected_slides", deck_count) == deck_count
            and not render.get("overflow") and not render.get("outside_slide")
        )
        if not render_ok:
            errors.append("render audit is stale, incomplete, or reports overflow/out-of-slide content")
        evidence = load_json(evidence_path)
        mapped = evidence_entries(evidence)
        source_hashes = {}
        source_hashes_by_path = {}
        for index, slide in enumerate(plan_slides, 1):
            slide_id = slide.get("slide_id")
            entry = mapped.get(slide_id)
            if entry is None:
                errors.append(f"evidence map is missing slide_id={slide_id}")
                continue
            claims = entry.get("claims", entry.get("evidence"))
            if not isinstance(claims, list) or not claims:
                errors.append(f"evidence map has no claims/evidence for slide_id={slide_id}")
            else:
                for claim_index, claim in enumerate(claims, 1):
                    if not isinstance(claim, dict) or not claim_is_traceable(claim):
                        errors.append(f"evidence claim lacks locator/support: {slide_id} claim {claim_index}")
            for item in slide.get("evidence", []):
                source = item.get("source")
                source_path = resolve_path(source, plan_path.parent, [case_path.parent] + [path.resolve() for path in args.source_root])
                if source_path is None or not source_path.is_file():
                    errors.append(f"evidence source not found for {slide_id}: {source}")
                else:
                    source_hashes[source] = sha256(source_path)
                    source_hashes_by_path[str(source_path)] = source_hashes[source]
        declared_sources = []
        if isinstance(evidence, dict):
            if isinstance(evidence.get("source"), dict):
                declared_sources = [evidence["source"]]
            elif isinstance(evidence.get("sources"), list):
                declared_sources = evidence["sources"]
        for declaration in declared_sources:
            name = declaration.get("file") or declaration.get("path")
            declared_path = resolve_path(str(name), evidence_path.parent, [case_path.parent] + [path.resolve() for path in args.source_root])
            actual_hash = source_hashes_by_path.get(str(declared_path))
            if actual_hash and declaration.get("sha256") and declaration["sha256"] != actual_hash:
                errors.append(f"evidence-map source hash is stale: {name}")
        if isinstance(evidence, dict) and evidence.get("scientific_content_checked") is not True:
            errors.append("evidence map does not declare completed source-fidelity review")
        visual = load_json(visual_path)
        if visual.get("case_id") != result.get("case_id"):
            errors.append("visual-review case_id differs from result")
        if not (visual.get("status") == "pass" and visual.get("visual_render_checked") is True and visual.get("all_pages_reviewed") is True):
            errors.append("visual review does not declare a complete all-page pass")
        visual_deck_hash = visual.get("input_deck_sha256", visual.get("deck_sha256"))
        visual_pdf_hash = visual.get("rendered_pdf_sha256", visual.get("pdf_sha256"))
        if visual_deck_hash != deck_hash or visual_pdf_hash != pdf_hash:
            errors.append("visual-review deck/PDF hashes are stale")
        if visual.get("common_checks", {}).get("slide_count") != deck_count:
            errors.append("visual-review common slide_count differs from final deck")
        page_records = visual.get("pages") if isinstance(visual.get("pages"), list) else []
        preview_by_page = {item["page"]: item for item in previews}
        if [item.get("page") for item in page_records] != list(range(1, deck_count + 1)):
            errors.append("visual-review pages are missing, duplicated, or out of order")
        for page in page_records:
            number = page.get("page")
            preview = preview_by_page.get(number)
            if not preview:
                continue
            reviewed_path = resolve_path(str(page.get("file", "")), visual_path.parent, [result_path.parent])
            if reviewed_path != preview["path"] or not reviewed_path.is_file():
                errors.append(f"visual-review page {number}: file does not match actual preview")
            if page.get("sha256") != preview["sha256"]:
                errors.append(f"visual-review page {number}: PNG hash is stale")
            if page.get("read_image_completed") is not True or page.get("status") != "pass" or not str(page.get("observations", "")).strip():
                errors.append(f"visual-review page {number}: no completed read_image pass with observations")
        checks["hashes"] = {"deck_sha256": deck_hash, "pdf_sha256": pdf_hash}
        checks["evidence_sources"] = source_hashes
        checks["scientific_fidelity"] = {
            "agent_declaration_required": True,
            "declared": isinstance(evidence, dict) and evidence.get("scientific_content_checked") is True,
            "independently_judged_by_this_script": False,
        }
        checks["visual_review"] = {
            "agent_read_image_declaration_required": True,
            "pages_declared": len(page_records),
            "independently_judged_by_this_script": False,
        }
    except (OSError, ValueError, KeyError, TypeError, zipfile.BadZipFile, ET.ParseError, json.JSONDecodeError, subprocess.SubprocessError) as exc:
        errors.append(f"delivery verification could not complete: {type(exc).__name__}: {exc}")
    report = {
        "schema_version": "academic-ppt-template-delivery-audit/v1",
        "status": "pass" if not errors else "fail",
        "technical_consistency_only": True,
        "scientific_content_independently_checked": False,
        "visual_quality_independently_checked": False,
        "errors": errors,
        "checks": checks,
    }
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"status": report["status"], "errors": len(errors), "output": str(args.output)}, ensure_ascii=False))
    return 0 if not errors else 1


if __name__ == "__main__":
    sys.exit(main())
