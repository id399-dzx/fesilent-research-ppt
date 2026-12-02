#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Extract high-resolution (300 DPI) original figures from academic PDFs with auto white-margin trim.

Usage:
  1) Inspect embedded image bounding boxes (normalized 0..1):
     uv run --with pymupdf --with pillow python3 pdf_fig_extractor.py inspect paper.pdf
  2) Crop specific regions via JSON spec [{"page": 4, "rect": [0.05, 0.06, 0.49, 0.34], "name": "fig1.png"}, ...]:
     uv run --with pymupdf --with pillow python3 pdf_fig_extractor.py extract paper.pdf spec.json out_dir [--dpi 300]
"""

import argparse
import json
import os
import pymupdf
from PIL import Image, ImageChops, ImageDraw


def trim_white(im: Image.Image, pad: int = 10, thresh: int = 10) -> Image.Image:
    bg = Image.new(im.mode, im.size, (255, 255, 255))
    diff = ImageChops.difference(im, bg).convert("L")
    diff = diff.point(lambda x: 255 if x > thresh else 0)
    bbox = diff.getbbox()
    if not bbox:
        return im
    l, t, r, b = bbox
    return im.crop((max(0, l - pad), max(0, t - pad), min(im.width, r + pad), min(im.height, b + pad)))


def cmd_inspect(pdf_path: str):
    doc = pymupdf.open(pdf_path)
    print(f"PDF: {pdf_path} ({len(doc)} pages)")
    for idx, page in enumerate(doc, start=1):
        w, h = page.rect.width, page.rect.height
        rects = []
        for info in page.get_images(full=True):
            for r in page.get_image_rects(info[0]):
                if r.width > 70 and r.height > 50:
                    rects.append([round(r.x0 / w, 3), round(r.y0 / h, 3), round(r.x1 / w, 3), round(r.y1 / h, 3)])
        if rects:
            print(f"  Page {idx:2d}: {rects}")


def cmd_extract(pdf_path: str, spec_path: str, out_dir: str, dpi: int = 300):
    os.makedirs(out_dir, exist_ok=True)
    doc = pymupdf.open(pdf_path)
    with open(spec_path, "r", encoding="utf-8") as f:
        specs = json.load(f)

    saved = []
    for item in specs:
        pno = int(item["page"])
        x0, y0, x1, y1 = item["rect"]
        name = item["name"]
        page = doc[pno - 1]
        clip = pymupdf.Rect(page.rect.width * x0, page.rect.height * y0, page.rect.width * x1, page.rect.height * y1)
        pix = page.get_pixmap(dpi=dpi, clip=clip)
        im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        im = trim_white(im, pad=10)
        fp = os.path.join(out_dir, name)
        im.save(fp, "PNG")
        saved.append(fp)
        print(f"Extracted {name:24s} -> {im.size}")

    if saved:
        tw, th = 460, 280
        cols = 3
        rows = (len(saved) + cols - 1) // cols
        sheet = Image.new("RGB", (cols * tw + (cols + 1) * 12, rows * (th + 28) + 16), (235, 240, 244))
        draw = ImageDraw.Draw(sheet)
        for i, fp in enumerate(saved):
            im = Image.open(fp).convert("RGB")
            im.thumbnail((tw, th), Image.Resampling.LANCZOS)
            r_i, c_i = divmod(i, cols)
            ox = 12 + c_i * (tw + 12) + (tw - im.width) // 2
            oy = 12 + r_i * (th + 28) + (th - im.height) // 2
            sheet.paste(im, (ox, oy))
            draw.text((12 + c_i * (tw + 12) + 4, 12 + r_i * (th + 28) + th + 4), os.path.basename(fp), fill=(15, 35, 55))
        sheet_fp = os.path.join(out_dir, "extracted_verify.png")
        sheet.save(sheet_fp, "PNG")
        print(f"Verification sheet saved: {sheet_fp}")


def main():
    ap = argparse.ArgumentParser(description="PDF original figure extractor for fesilent-research-ppt")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p_ins = sub.add_parser("inspect")
    p_ins.add_argument("pdf")

    p_ext = sub.add_parser("extract")
    p_ext.add_argument("pdf")
    p_ext.add_argument("spec")
    p_ext.add_argument("out_dir")
    p_ext.add_argument("--dpi", type=int, default=300)

    args = ap.parse_args()
    if args.cmd == "inspect":
        cmd_inspect(args.pdf)
    else:
        cmd_extract(args.pdf, args.spec, args.out_dir, args.dpi)


if __name__ == "__main__":
    main()
