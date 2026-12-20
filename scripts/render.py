#!/usr/bin/env python3
"""pptx -> pdf -> png，用于逐页目视核对（不依赖 PowerPoint）。

用法：
    python3 scripts/render.py examples/curtain-wall/curtain-wall.pptx
    python3 scripts/render.py deck.pptx --dpi 150 --out preview/

依赖：libreoffice（soffice）+ PyMuPDF。
注意：本机若无「微软雅黑」，LibreOffice 会替换为 Noto Sans CJK，
行宽略有差异，只用于看版式，不用于校字宽。
"""

import argparse
import os
import subprocess
import sys

import fitz


def to_pdf(pptx, outdir):
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", pptx,
                    "--outdir", outdir],
                   check=True, stdout=subprocess.DEVNULL,
                   stderr=subprocess.DEVNULL, timeout=600)
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(pptx))[0] + ".pdf")
    if not os.path.exists(pdf):
        sys.exit(f"转换失败：{pdf}")
    return pdf


def to_png(pdf, outdir, dpi):
    doc = fitz.open(pdf)
    os.makedirs(outdir, exist_ok=True)
    pages = []
    for i, page in enumerate(doc, 1):
        p = os.path.join(outdir, f"p{i:02d}.png")
        page.get_pixmap(dpi=dpi).save(p)
        pages.append(p)
    doc.close()
    return pages


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--out", default=None, help="图片目录，默认 <deck>/preview")
    ap.add_argument("--dpi", type=int, default=110)
    a = ap.parse_args()
    root = os.path.dirname(os.path.abspath(a.pptx))
    out = a.out or os.path.join(root, "preview")
    os.makedirs(out, exist_ok=True)
    pdf = to_pdf(os.path.abspath(a.pptx), out)
    pages = to_png(pdf, out, a.dpi)
    print(f"{os.path.basename(pdf)}  {len(pages)} 页 -> {out}")


if __name__ == "__main__":
    main()
