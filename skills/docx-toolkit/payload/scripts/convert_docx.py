#!/usr/bin/env python3
"""Convert a DOCX file to PDF, Markdown, or plain text via LibreOffice (and pandoc for Markdown)."""

from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def find_command(*names: str) -> str | None:
    for name in names:
        command = shutil.which(name)
        if command:
            return command
    return None


def run(command: list[str], env: dict[str, str] | None = None) -> None:
    result = subprocess.run(command, env=env, text=True, capture_output=True)
    if result.returncode != 0:
        details = "\n".join(part for part in (result.stdout, result.stderr) if part.strip())
        raise RuntimeError(f"Command failed ({result.returncode}): {' '.join(command)}\n{details}")


FILTERS = {
    "pdf": ("pdf", "writer_pdf_Export"),
    "txt": ("txt", "Text"),
    "text": ("txt", "Text"),
    "md": ("md", None),  # handled by pandoc
}


def convert_with_libreoffice(source: Path, out_dir: Path, fmt: str) -> Path:
    office = find_command("soffice", "libreoffice")
    if not office:
        raise RuntimeError("LibreOffice was not found (expected soffice or libreoffice in PATH).")

    ext, filtername = FILTERS[fmt]
    with tempfile.TemporaryDirectory(prefix="docx-convert-") as temp_name:
        temp_dir = Path(temp_name)
        profile_dir = temp_dir / "lo-profile"
        profile_dir.mkdir()
        env = os.environ.copy()
        env["HOME"] = str(temp_dir)
        cmd = [
            office,
            "--headless",
            "--convert-to",
            filtername,
            "--outdir",
            str(temp_dir),
            f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
            str(source),
        ]
        run(cmd, env=env)
        produced = temp_dir / f"{source.stem}.{ext}"
        if not produced.is_file() or produced.stat().st_size == 0:
            raise RuntimeError(f"LibreOffice did not produce a non-empty .{ext} file.")
        target = out_dir / f"{source.stem}.{ext}"
        shutil.copy2(produced, target)
        return target


def convert_with_pandoc(source: Path, out_dir: Path) -> Path:
    pandoc = find_command("pandoc")
    if not pandoc:
        raise RuntimeError("Pandoc was not found; cannot export Markdown. Install pandoc or use --to pdf/txt.")
    target = out_dir / f"{source.stem}.md"
    run([pandoc, str(source), "-o", str(target)])
    if not target.is_file() or target.stat().st_size == 0:
        raise RuntimeError("Pandoc did not produce a non-empty Markdown file.")
    return target


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path, help="DOCX file to convert")
    parser.add_argument("--to", required=True, choices=sorted(set(FILTERS)), help="Output format")
    parser.add_argument("--output-dir", required=True, type=Path, help="Directory for the converted file")
    args = parser.parse_args()

    source = args.docx.resolve()
    if not source.is_file():
        parser.error(f"file not found: {source}")
    if source.suffix.lower() != ".docx":
        parser.error("input must have a .docx extension")

    out_dir = args.output_dir.resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    try:
        if args.to == "md":
            target = convert_with_pandoc(source, out_dir)
        else:
            target = convert_with_libreoffice(source, out_dir, args.to)
    except RuntimeError as exc:
        print(str(exc), file=sys.stderr)
        return 1

    print(target)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
