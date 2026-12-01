#!/usr/bin/env python3
"""DOCX 结构校验脚本。

不依赖 python-docx，仅用标准库 zipfile + xml.etree 直接读取 OOXML 包，
检查文件能否正常作为 ZIP 打开、核心 XML 是否可解析，并统计关键结构元素。
返回退出码 0 表示结构健康，非 0 表示存在问题。
"""

import argparse
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
CONTENT_TYPES = "[Content_Types].xml"
DOCUMENT_PART = "word/document.xml"

IMAGE_SUFFIXES = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".emf", ".wmf", ".svg")


def load_xml(zf: zipfile.ZipFile, name: str) -> ET.Element:
    with zf.open(name) as fh:
        return ET.fromstring(fh.read())


def count_elements(root: ET.Element, tag_local: str) -> int:
    full = f"{{{WORD_NS}}}{tag_local}"
    return sum(1 for _ in root.iter(full))


def inspect(path: Path) -> dict:
    report = {
        "path": str(path),
        "exists": path.exists(),
        "valid_zip": False,
        "readable_parts": [],
        "missing_required": [],
        "paragraphs": 0,
        "tables": 0,
        "images": 0,
        "styles": 0,
        "errors": [],
    }
    if not report["exists"]:
        report["errors"].append("文件不存在")
        return report

    try:
        with zipfile.ZipFile(path) as zf:
            report["valid_zip"] = True
            report["readable_parts"] = sorted(zf.namelist())
    except zipfile.BadZipFile:
        report["errors"].append("不是合法的 ZIP/OOXML 包")
        return report
    except Exception as exc:  # noqa: BLE001
        report["errors"].append(f"打开失败: {exc}")
        return report

    names = set(report["readable_parts"])
    for required in (CONTENT_TYPES, DOCUMENT_PART):
        if required not in names:
            report["missing_required"].append(required)

    try:
        with zipfile.ZipFile(path) as zf:
            tree = load_xml(zf, DOCUMENT_PART)
            report["paragraphs"] = count_elements(tree, "p")
            report["tables"] = count_elements(tree, "tbl")
            report["images"] = sum(
                1
                for n in names
                if n.startswith("word/media/") and n.lower().endswith(IMAGE_SUFFIXES)
            )
            if "word/styles.xml" in names:
                styles_tree = load_xml(zf, "word/styles.xml")
                report["styles"] = count_elements(styles_tree, "style")
    except ET.ParseError as exc:
        report["errors"].append(f"XML 解析失败: {exc}")
    except Exception as exc:  # noqa: BLE001
        report["errors"].append(f"读取结构失败: {exc}")

    return report


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="校验 DOCX 文件结构")
    parser.add_argument("files", nargs="+", help="一个或多个 .docx 路径")
    parser.add_argument("--json", action="store_true", help="以 JSON 输出")
    args = parser.parse_args(argv)

    overall_ok = True
    for f in args.files:
        rep = inspect(Path(f))
        ok = (
            rep["exists"]
            and rep["valid_zip"]
            and not rep["missing_required"]
            and not rep["errors"]
        )
        if not ok:
            overall_ok = False

        if args.json:
            import json

            print(json.dumps(rep, ensure_ascii=False, indent=2))
        else:
            status = "OK" if ok else "FAIL"
            print(f"[{status}] {rep['path']}")
            if rep["valid_zip"]:
                print(
                    f"  段落={rep['paragraphs']} 表格={rep['tables']} "
                    f"图片={rep['images']} 样式={rep['styles']}"
                )
            if rep["missing_required"]:
                print(f"  缺失必填部件: {', '.join(rep['missing_required'])}")
            for err in rep["errors"]:
                print(f"  错误: {err}")

    return 0 if overall_ok else 1


if __name__ == "__main__":
    sys.exit(main())
