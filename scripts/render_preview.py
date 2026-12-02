#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Render all slides of a .pptx to individual PNGs + a contact sheet and check text box overflows
using real TrueType font metrics (native Arial for Latin + system CJK sans-serif).

Usage:
  uv run --with python-pptx --with lxml --with pillow python3 render_preview.py <path.pptx> [out_dir]
"""

import argparse
import math
import os
import sys
from io import BytesIO
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

DPI = 120
SCALE = DPI / 914400.0

CN_CANDIDATES = [
    "/System/Library/Fonts/STHeiti Medium.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
]
EN_REG_CANDIDATES = [
    "/System/Library/Fonts/Supplemental/Arial.ttf",
    os.path.expanduser("~/Library/Fonts/Carlito-Regular.ttf"),
]
EN_BLD_CANDIDATES = [
    "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
    os.path.expanduser("~/Library/Fonts/Carlito-Bold.ttf"),
]

_font_cache = {}


def _first_existing(paths):
    for p in paths:
        if os.path.exists(p):
            return p
    return None


FONT_CN_PATH = _first_existing(CN_CANDIDATES)
FONT_EN_REG = _first_existing(EN_REG_CANDIDATES)
FONT_EN_BLD = _first_existing(EN_BLD_CANDIDATES)


def get_font(pt_size: float, bold: bool = False, is_cjk: bool = True):
    px = max(10, int(round(pt_size * DPI / 72.0)))
    key = (px, bold, is_cjk)
    if key in _font_cache:
        return _font_cache[key]
    if is_cjk and FONT_CN_PATH:
        f = ImageFont.truetype(FONT_CN_PATH, px, index=0)
    else:
        path = (FONT_EN_BLD if bold else FONT_EN_REG) or FONT_CN_PATH
        f = ImageFont.truetype(path, px) if path else ImageFont.load_default()
    _font_cache[key] = f
    return f


def rgb_from_color(color_obj):
    if color_obj is None:
        return None
    try:
        if color_obj.type is not None and color_obj.rgb is not None:
            r = color_obj.rgb
            return (r[0], r[1], r[2])
    except Exception:
        pass
    return None


def hex_to_rgb(h):
    if not h or len(h) != 6:
        return (0, 0, 0)
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def extract_paragraph_runs(p_elem):
    runs = []
    for child in p_elem:
        lname = child.tag.split("}")[-1]
        if lname == "r":
            t_el = child.find("{http://schemas.openxmlformats.org/drawingml/2006/main}t")
            txt = t_el.text if (t_el is not None and t_el.text) else ""
            rPr = child.find("{http://schemas.openxmlformats.org/drawingml/2006/main}rPr")
            sz = int(rPr.get("sz")) / 100.0 if (rPr is not None and rPr.get("sz")) else 18.0
            bld = (rPr is not None and rPr.get("b") == "1")
            col = (0, 0, 0)
            if rPr is not None:
                srgb = rPr.xpath(".//*[local-name()='srgbClr']")
                if srgb:
                    col = hex_to_rgb(srgb[0].get("val"))
            if txt:
                runs.append((txt, sz, bld, col))
        elif lname == "br":
            runs.append(("\n", 18.0, False, (0, 0, 0)))
        elif lname == "AlternateContent":
            m_t = child.xpath(".//*[local-name()='Choice']//*[local-name()='t']")
            txt = "".join(el.text or "" for el in m_t)
            rPrs = child.xpath(".//*[local-name()='Choice']//*[local-name()='rPr']")
            sz, bld, col = 18.0, True, (49, 104, 134)
            for rp in rPrs:
                if rp.get("sz"):
                    sz = int(rp.get("sz")) / 100.0
                    bld = rp.get("b") == "1"
                    srgb = rp.xpath(".//*[local-name()='srgbClr']")
                    if srgb:
                        col = hex_to_rgb(srgb[0].get("val"))
                    break
            if txt:
                runs.append((txt, sz, bld, col))
    return runs


def measure_char(draw, ch, sz, bold):
    f = get_font(sz, bold, is_cjk=(ord(ch) >= 128))
    bbox = draw.textbbox((0, 0), ch, font=f)
    return bbox[2] - bbox[0], f


def draw_text_in_box(draw, tf, x, y, w, h, overflow_log, slide_idx):
    ml = (tf.margin_left or 0) * SCALE
    mr = (tf.margin_right or 0) * SCALE
    mt = (tf.margin_top or 0) * SCALE
    mb = (tf.margin_bottom or 0) * SCALE
    avail_w = max(10, w - ml - mr)
    avail_h = max(10, h - mt - mb)

    visual_lines = []
    p_elems = tf._txBody.findall("{http://schemas.openxmlformats.org/drawingml/2006/main}p")
    for p_idx, p_el in enumerate(p_elems):
        p_obj = tf.paragraphs[p_idx]
        align = p_obj.alignment or PP_ALIGN.LEFT
        runs = extract_paragraph_runs(p_el)
        if not runs:
            continue
        sp_after = (p_obj.space_after.pt * DPI / 72.0) if p_obj.space_after else 0.0
        ls = p_obj.line_spacing if isinstance(p_obj.line_spacing, float) else 1.15

        cur_line, cur_w, max_sz = [], 0.0, 18.0
        for txt, sz, bld, col in runs:
            for ch in txt:
                if ch == "\n":
                    visual_lines.append((align, max_sz * DPI / 72.0 * ls, cur_line, 0.0))
                    cur_line, cur_w, max_sz = [], 0.0, sz
                    continue
                cw, fnt = measure_char(draw, ch, sz, bld)
                if cur_w + cw > avail_w and cur_line:
                    visual_lines.append((align, max_sz * DPI / 72.0 * ls, cur_line, 0.0))
                    cur_line, cur_w, max_sz = [], 0.0, sz
                cur_line.append((ch, sz, bld, col, cw, fnt))
                cur_w += cw
                max_sz = max(max_sz, sz)
        visual_lines.append((align, max_sz * DPI / 72.0 * ls, cur_line, sp_after))

    total_h = sum(l[1] + l[3] for l in visual_lines)
    if total_h > avail_h + 6:
        sample = "".join(c[0] for c in visual_lines[0][2])[:18] if visual_lines else ""
        overflow_log.append(f"Slide {slide_idx}: box overflow ({total_h:.0f}px > {avail_h:.0f}px) text='{sample}...'")

    anchor = tf.vertical_anchor or MSO_ANCHOR.TOP
    if anchor == MSO_ANCHOR.MIDDLE:
        cur_y = y + mt + (avail_h - total_h) / 2.0
    elif anchor == MSO_ANCHOR.BOTTOM:
        cur_y = y + h - mb - total_h
    else:
        cur_y = y + mt

    for align, lh, chars, sp_after in visual_lines:
        line_w = sum(c[4] for c in chars)
        if align == PP_ALIGN.CENTER:
            cur_x = x + ml + (avail_w - line_w) / 2.0
        elif align == PP_ALIGN.RIGHT:
            cur_x = x + w - mr - line_w
        else:
            cur_x = x + ml
        for ch, sz, bld, col, cw, fnt in chars:
            draw.text((cur_x, cur_y), ch, fill=col, font=fnt)
            cur_x += cw
        cur_y += lh + sp_after


def render_deck(pptx_path: str, out_dir: str) -> int:
    os.makedirs(out_dir, exist_ok=True)
    prs = Presentation(pptx_path)
    W = int(round(prs.slide_width * SCALE))
    H = int(round(prs.slide_height * SCALE))
    overflow_log = []
    slide_imgs = []

    for s_idx, slide in enumerate(prs.slides, start=1):
        canvas = Image.new("RGB", (W, H), (255, 255, 255))
        draw = ImageDraw.Draw(canvas)

        for sh in slide.shapes:
            x, y = sh.left * SCALE, sh.top * SCALE
            w, h = sh.width * SCALE, sh.height * SCALE

            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pic = Image.open(BytesIO(sh.image.blob)).convert("RGB")
                pic = pic.resize((max(1, int(round(w))), max(1, int(round(h)))), Image.Resampling.LANCZOS)
                canvas.paste(pic, (int(round(x)), int(round(y))))
                continue

            if sh.shape_type == MSO_SHAPE_TYPE.TABLE:
                tbl = sh.table
                cy = y
                for r_i, row in enumerate(tbl.rows):
                    rh = row.height * SCALE
                    cx = x
                    for c_i, col in enumerate(tbl.columns):
                        cw = col.width * SCALE
                        cell = tbl.cell(r_i, c_i)
                        fill_rgb = rgb_from_color(cell.fill.fore_color) if cell.fill.type == 1 else None
                        if fill_rgb:
                            draw.rectangle([cx, cy, cx + cw, cy + rh], fill=fill_rgb)
                        draw.line([cx, cy + rh, cx + cw, cy + rh], fill=(201, 211, 218), width=1)
                        draw_text_in_box(draw, cell.text_frame, cx, cy, cw, rh, overflow_log, s_idx)
                        cx += cw
                    cy += rh
                continue

            if sh.shape_type == MSO_SHAPE_TYPE.LINE:
                col = rgb_from_color(sh.line.color) or (49, 104, 134)
                lw = max(2, int(round((sh.line.width.pt if sh.line.width else 1.5) * DPI / 72.0)))
                x1, y1 = sh.begin_x * SCALE, sh.begin_y * SCALE
                x2, y2 = sh.end_x * SCALE, sh.end_y * SCALE
                draw.line([x1, y1, x2, y2], fill=col, width=lw)
                ang = math.atan2(y2 - y1, x2 - x1)
                ah = 10
                p1 = (x2 - ah * math.cos(ang - 0.45), y2 - ah * math.sin(ang - 0.45))
                p2 = (x2 - ah * math.cos(ang + 0.45), y2 - ah * math.sin(ang + 0.45))
                draw.polygon([(x2, y2), p1, p2], fill=col)
                continue

            fill_rgb = None
            try:
                if sh.fill.type == 1:
                    fill_rgb = rgb_from_color(sh.fill.fore_color)
            except Exception:
                pass
            outline_rgb, outline_w = None, 1
            try:
                if sh.line.fill.type == 1:
                    outline_rgb = rgb_from_color(sh.line.color)
                    outline_w = max(1, int(round((sh.line.width.pt if sh.line.width else 1.0) * DPI / 72.0)))
            except Exception:
                pass

            if sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                at = sh.auto_shape_type
                if at == MSO_SHAPE.RIGHT_ARROW:
                    pts = [
                        (x, y + h * 0.25), (x + w * 0.58, y + h * 0.25), (x + w * 0.58, y),
                        (x + w, y + h * 0.5), (x + w * 0.58, y + h), (x + w * 0.58, y + h * 0.75),
                        (x, y + h * 0.75),
                    ]
                    draw.polygon(pts, fill=fill_rgb or (49, 104, 134))
                elif at == MSO_SHAPE.ROUNDED_RECTANGLE:
                    rad = max(4, min(14, int(min(w, h) * 0.12)))
                    draw.rounded_rectangle([x, y, x + w, y + h], radius=rad, fill=fill_rgb, outline=outline_rgb, width=outline_w)
                elif fill_rgb or outline_rgb:
                    draw.rectangle([x, y, x + w, y + h], fill=fill_rgb, outline=outline_rgb, width=outline_w)

            if sh.has_text_frame:
                draw_text_in_box(draw, sh.text_frame, x, y, w, h, overflow_log, s_idx)

        canvas.save(os.path.join(out_dir, f"slide_{s_idx:02d}.png"), "PNG")
        slide_imgs.append(canvas)

    tw, th, pad = 533, 300, 16
    cols = 3
    rows = (len(slide_imgs) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * tw + (cols + 1) * pad, rows * th + (rows + 1) * pad), (235, 238, 242))
    for i, im in enumerate(slide_imgs):
        r, c = divmod(i, cols)
        sheet.paste(im.resize((tw, th), Image.Resampling.LANCZOS), (pad + c * (tw + pad), pad + r * (th + pad)))
    sheet_path = os.path.join(out_dir, "contact_sheet.png")
    sheet.save(sheet_path, "PNG")

    print(f"Rendered {len(slide_imgs)} slides + contact sheet -> {sheet_path}")
    if overflow_log:
        print(f"TEXT OVERFLOWS DETECTED ({len(overflow_log)}):")
        for line in overflow_log:
            print("  !", line)
        return 1
    print("NO TEXT BOX OVERFLOWS DETECTED.")
    return 0


def main():
    ap = argparse.ArgumentParser(description="Static preview renderer & overflow checker for fesilent-research-ppt")
    ap.add_argument("pptx", help="Path to .pptx file")
    ap.add_argument("out_dir", nargs="?", default=None, help="Output directory for PNG previews")
    args = ap.parse_args()
    out_dir = args.out_dir or os.path.splitext(args.pptx)[0] + "_preview"
    sys.exit(render_deck(args.pptx, out_dir))


if __name__ == "__main__":
    main()
