#!/usr/bin/env python3
"""Extract traceable text or PNG assets from an input PDF with Poppler.

No scientific claim is inferred from extraction. Verify figure number, axes,
legend, units, and crop completeness against the original page before use.
"""

from __future__ import annotations

import argparse
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import shutil
import struct
import subprocess
import sys
import tempfile


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def run(command: list[str], timeout: int = 120) -> subprocess.CompletedProcess:
    return subprocess.run(command, capture_output=True, timeout=timeout, check=False)


def error_text(completed: subprocess.CompletedProcess) -> str:
    return completed.stderr.decode("utf-8", errors="replace").strip()[:500]


def tool_version(executable: str) -> str:
    completed = run([executable, "-v"], timeout=30)
    text = completed.stdout.decode("utf-8", errors="replace") + completed.stderr.decode("utf-8", errors="replace")
    return text.strip().splitlines()[0] if text.strip() else "unknown"


def png_dimensions(path: Path) -> tuple[int, int]:
    data = path.read_bytes()
    if len(data) < 24 or not data.startswith(b"\x89PNG\r\n\x1a\n"):
        raise ValueError("renderer did not produce a real PNG")
    width, height = struct.unpack(">II", data[16:24])
    if width <= 0 or height <= 0:
        raise ValueError("renderer produced nonpositive PNG dimensions")
    return width, height


def write_provenance(output: Path, record: dict) -> Path:
    path = output.with_suffix(output.suffix + ".provenance.json")
    path.write_text(json.dumps(record, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    text_parser = sub.add_parser("text", help="Extract layout-preserving UTF-8 text")
    text_parser.add_argument("--pdf", required=True, type=Path)
    text_parser.add_argument("--output", required=True, type=Path)
    text_parser.add_argument("--first-page", type=int)
    text_parser.add_argument("--last-page", type=int)
    render_parser = sub.add_parser("render", help="Render one PDF page or pixel crop to PNG")
    render_parser.add_argument("--pdf", required=True, type=Path)
    render_parser.add_argument("--page", required=True, type=int)
    render_parser.add_argument("--dpi", type=int, default=200)
    render_parser.add_argument("--crop", nargs=4, type=int, metavar=("X", "Y", "WIDTH", "HEIGHT"))
    render_parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args(argv)
    pdf = args.pdf.resolve()
    output = args.output.resolve()
    if not pdf.is_file():
        parser.error(f"PDF does not exist: {pdf}")
    if pdf == output:
        parser.error("input PDF and output must be distinct")
    output.parent.mkdir(parents=True, exist_ok=True)
    tool = "pdftotext" if args.command == "text" else "pdftoppm"
    executable = shutil.which(tool)
    if not executable:
        print(json.dumps({"status": "unavailable", "tool": tool}, ensure_ascii=False))
        return 2
    try:
        with tempfile.TemporaryDirectory(prefix=output.name + ".", dir=output.parent) as temporary:
            candidate = Path(temporary) / output.name
            if args.command == "text":
                if output.suffix.lower() != ".txt":
                    parser.error("text output must use .txt")
                command = [executable, "-layout", "-enc", "UTF-8"]
                for flag, value in (("-f", args.first_page), ("-l", args.last_page)):
                    if value is not None:
                        if value < 1:
                            parser.error("page numbers must be positive")
                        command.extend([flag, str(value)])
                command.extend([str(pdf), str(candidate)])
                provenance = {
                    "operation": "layout_text", "first_page": args.first_page,
                    "last_page": args.last_page, "encoding": "UTF-8",
                }
            else:
                if output.suffix.lower() != ".png":
                    parser.error("render output must use .png")
                if args.page < 1 or not 72 <= args.dpi <= 600:
                    parser.error("page must be positive and dpi must be between 72 and 600")
                command = [executable, "-f", str(args.page), "-l", str(args.page), "-singlefile", "-png", "-r", str(args.dpi)]
                if args.crop:
                    x, y, width, height = args.crop
                    if x < 0 or y < 0 or width <= 0 or height <= 0:
                        parser.error("crop requires nonnegative x/y and positive width/height in output pixels")
                    command.extend(["-x", str(x), "-y", str(y), "-W", str(width), "-H", str(height)])
                command.extend([str(pdf), str(candidate.with_suffix(""))])
                provenance = {"operation": "page_png", "page": args.page, "dpi": args.dpi, "crop_pixels": args.crop}
            completed = run(command)
            if completed.returncode != 0:
                print(json.dumps({"status": "fail", "tool": tool, "exit_code": completed.returncode, "stderr": error_text(completed)}, ensure_ascii=False))
                return 1
            if not candidate.is_file() or candidate.stat().st_size == 0:
                print(json.dumps({"status": "fail", "tool": tool, "error": "no nonempty output was produced"}, ensure_ascii=False))
                return 1
            dimensions = None
            if args.command == "render":
                dimensions = png_dimensions(candidate)
            os.replace(candidate, output)
        provenance.update({
            "schema_version": "academic-ppt-template-pdf-asset/v1",
            "created_at_utc": datetime.now(timezone.utc).isoformat(),
            "source_pdf": str(pdf), "source_sha256": sha256(pdf),
            "output": str(output), "output_sha256": sha256(output),
            "output_bytes": output.stat().st_size, "tool": tool,
            "tool_version": tool_version(executable), "command": command,
            "png_dimensions": dimensions,
            "scientific_content_checked": False,
            "required_follow_up": "Recheck source page, figure number, axes, legend, units, and crop completeness before insertion.",
        })
        provenance_path = write_provenance(output, provenance)
        print(json.dumps({"status": "pass", "output": str(output), "sha256": provenance["output_sha256"], "provenance": str(provenance_path)}, ensure_ascii=False))
        return 0
    except (OSError, ValueError, subprocess.SubprocessError) as exc:
        print(json.dumps({"status": "fail", "tool": tool, "error": f"{type(exc).__name__}: {exc}"}, ensure_ascii=False))
        return 1


if __name__ == "__main__":
    sys.exit(main())
