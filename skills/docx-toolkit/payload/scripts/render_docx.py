#!/usr/bin/env python3
"""把 DOCX 逐页渲染成 PNG 图片，用于视觉检查。

流程：先用 LibreOffice 无头模式把 DOCX 转成 PDF，再把 PDF 每页栅格化。
PDF 栅格化优先用 PyMuPDF（fitz），未安装时回退到 pdf2image + poppler。
任一依赖缺失会在 stderr 给出可执行的安装提示，并以非零码退出。
"""

import argparse
import shutil
import subprocess
import sys
from pathlib import Path


def find_libreoffice() -> str | None:
    for cmd in ("libreoffice", "soffice", "libreoffice7.6", "soffice.bin"):
        if shutil.which(cmd):
            return cmd
    return None


def docx_to_pdf(docx: Path, workdir: Path) -> Path:
    soffice = find_libreoffice()
    if soffice is None:
        raise RuntimeError(
            "未找到 LibreOffice。请安装：\n"
            "  Windows: https://www.libreoffice.org/download/\n"
            "  macOS:   brew install --cask libreoffice\n"
            "  Linux:   sudo apt install libreoffice"
        )
    workdir.mkdir(parents=True, exist_ok=True)
    # 用单独的用户配置目录，避免与正在运行的 LibreOffice 实例冲突
    user_profile = workdir / "lo_profile"
    user_profile.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        [
            soffice,
            "--headless",
            "--norestore",
            "-env:UserInstallation=file://" + str(user_profile),
            "--convert-to",
            "pdf",
            "--outdir",
            str(workdir),
            str(docx),
        ],
        check=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    pdf = workdir / (docx.stem + ".pdf")
    if not pdf.exists():
        raise RuntimeError(f"LibreOffice 未生成 PDF：{pdf}")
    return pdf


def pdf_to_png(pdf: Path, outdir: Path) -> list[Path]:
    outdir.mkdir(parents=True, exist_ok=True)
    try:
        import fitz  # PyMuPDF
    except ImportError:
        return _pdf_to_png_poppler(pdf, outdir)
    doc = fitz.open(str(pdf))
    pages = []
    for i, page in enumerate(doc, start=1):
        pix = page.get_pixmap(dpi=110)
        target = outdir / f"page-{i:03d}.png"
        pix.save(str(target))
        pages.append(target)
    doc.close()
    return pages


def _pdf_to_png_poppler(pdf: Path, outdir: Path) -> list[Path]:
    try:
        from pdf2image import convert_from_path
    except ImportError:
        raise RuntimeError(
            "需要 PDF 栅格化依赖。安装其一：\n"
            "  pip install PyMuPDF\n"
            "  pip install pdf2image  并安装 poppler（Windows 需单独下载）"
        )
    images = convert_from_path(str(pdf), dpi=110)
    pages = []
    for i, img in enumerate(images, start=1):
        target = outdir / f"page-{i:03d}.png"
        img.save(str(target), "PNG")
        pages.append(target)
    return pages


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="把 DOCX 逐页渲染为 PNG")
    parser.add_argument("docx", help="输入 .docx 路径")
    parser.add_argument("--output-dir", default="render", help="PNG 输出目录")
    parser.add_argument("--keep-pdf", action="store_true", help="保留中间 PDF")
    args = parser.parse_args(argv)

    docx = Path(args.docx)
    if not docx.exists():
        print(f"错误：文件不存在 {docx}", file=sys.stderr)
        return 2

    workdir = Path(args.output_dir) / "_work"
    try:
        pdf = docx_to_pdf(docx, workdir)
        pages = pdf_to_png(pdf, Path(args.output_dir))
    except Exception as exc:  # noqa: BLE001
        print(f"渲染失败：{exc}", file=sys.stderr)
        return 1
    finally:
        if not args.keep_pdf and workdir.exists():
            shutil.rmtree(workdir, ignore_errors=True)

    print(f"已生成 {len(pages)} 页：")
    for p in pages:
        print(f"  {p}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
