#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Reusable PPTX construction kit for fesilent-research-ppt.
Enforces:
- 16:9 widescreen (13.333 x 7.5 in), clean flat academic style
- Chinese: Microsoft YaHei, English/Numbers: Arial, all visible fonts integer >= 18 pt
- Native editable PowerPoint OMML equations (<a14:m><m:oMath> with <mc:Fallback>)
- Zero duplicate images across a deck (enforced at insertion time)
- Uniform image framing: center-crop cover for real photos, equal-height white frame for figures
- Footer: page number only, NO institution/journal logo
"""

import os
import tempfile
from PIL import Image, ImageFilter
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR

# Preset single-accent themes
THEMES = {
    "steel_blue": {"primary": (0x31, 0x68, 0x86), "tint": (0xED, 0xF3, 0xF7)},
    "deep_teal":  {"primary": (0x1E, 0x5B, 0x53), "tint": (0xEB, 0xF3, 0xF1)},
    "navy_blue":  {"primary": (0x1F, 0x3F, 0x6E), "tint": (0xED, 0xF1, 0xF7)},
}

C_TEXT = RGBColor(0x00, 0x00, 0x00)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_CONCL = RGBColor(0xE7, 0xE6, 0xE6)
C_LIGHT = RGBColor(0xF2, 0xF2, 0xF2)
C_LINE = RGBColor(0xC9, 0xD3, 0xDA)

FONT_CN = "Microsoft YaHei"
FONT_EN = "Arial"

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
NS_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"


class ResearchDeck:
    """High-level builder enforcing fesilent-research-ppt design & integrity rules."""

    def __init__(self, theme: str = "steel_blue", cache_dir: str | None = None):
        if theme not in THEMES:
            raise ValueError(f"Unknown theme '{theme}'. Choose from {list(THEMES)}")
        p_rgb = THEMES[theme]["primary"]
        t_rgb = THEMES[theme]["tint"]
        self.C_PRIMARY = RGBColor(*p_rgb)
        self.C_TINT = RGBColor(*t_rgb)
        self.HEX_PRIMARY = f"{p_rgb[0]:02X}{p_rgb[1]:02X}{p_rgb[2]:02X}"

        self.prs = Presentation()
        self.prs.slide_width = Inches(13.333)
        self.prs.slide_height = Inches(7.5)
        self.blank_layout = self.prs.slide_layouts[6]

        self._cache_dir = cache_dir or tempfile.mkdtemp(prefix="fesilent_ppt_")
        os.makedirs(self._cache_dir, exist_ok=True)
        self._img_seq = 0
        self._used_sources: set[str] = set()

    def new_slide(self, title: str | None = None, page_num: int | None = None):
        slide = self.prs.slides.add_slide(self.blank_layout)
        if title is not None and page_num is not None:
            self.add_header_and_footer(slide, title, page_num)
        return slide

    def save(self, out_path: str):
        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        self.prs.save(out_path)
        return out_path

    # ---- Image helpers (zero reuse enforced) ----
    def _register_img(self, img_path: str):
        norm = os.path.abspath(img_path)
        if norm in self._used_sources:
            raise ValueError(f"Duplicate image prohibited by fesilent-research-ppt: {norm}")
        self._used_sources.add(norm)

    def add_picture_cover(self, slide, img_path: str, x: float, y: float, w: float, h: float,
                          sharpen: bool = False, keep_png: bool = False):
        """Center-crop real photo to exact target box aspect ratio without distortion."""
        self._register_img(img_path)
        self._img_seq += 1
        im = Image.open(img_path).convert("RGB")
        iw, ih = im.size
        tr, cr = w / h, iw / ih
        if cr > tr:
            nw = int(round(ih * tr))
            left = (iw - nw) // 2
            im = im.crop((left, 0, left + nw, ih))
        elif cr < tr:
            nh = int(round(iw / tr))
            top = (ih - nh) // 2
            im = im.crop((0, top, iw, top + nh))

        min_w, min_h = int(round(w * 200)), int(round(h * 200))
        if im.size[0] < min_w or im.size[1] < min_h:
            im = im.resize((min_w, min_h), Image.Resampling.LANCZOS)
            if sharpen:
                im = im.filter(ImageFilter.UnsharpMask(radius=1.0, percent=80, threshold=2))

        if keep_png:
            out = os.path.join(self._cache_dir, f"cov_{self._img_seq:02d}.png")
            im.save(out, "PNG")
        else:
            out = os.path.join(self._cache_dir, f"cov_{self._img_seq:02d}.jpg")
            im.save(out, "JPEG", quality=92, optimize=True)
        return slide.shapes.add_picture(out, Inches(x), Inches(y), width=Inches(w), height=Inches(h))

    def add_figure_framed(self, slide, img_path: str, x: float, y: float, w: float, h: float,
                          pad: float = 0.08, border=C_LINE):
        """Place academic figure inside an equal-height white framed box preserving full axes."""
        self._register_img(img_path)
        self.add_rect(slide, x, y, w, h, fill=C_WHITE, border=border, border_pt=1.0, rounded=True, adj=0.03)
        im = Image.open(img_path)
        iw, ih = im.size
        aw, ah = w - 2 * pad, h - 2 * pad
        r_img, r_box = iw / ih, aw / ah
        if r_img > r_box:
            pw, ph = aw, aw / r_img
            px, py = x + pad, y + pad + (ah - ph) / 2.0
        else:
            ph, pw = ah, ah * r_img
            px, py = x + pad + (aw - pw) / 2.0, y + pad
        return slide.shapes.add_picture(img_path, Inches(px), Inches(py), width=Inches(pw), height=Inches(ph))

    # ---- Typography & OMML ----
    @staticmethod
    def set_run_font(run, size_pt: int, bold: bool = False, color: RGBColor = C_TEXT, italic: bool = False):
        if not isinstance(size_pt, int) or size_pt < 18:
            raise ValueError(f"Font size must be integer >= 18 pt, got {size_pt}")
        run.font.size = Pt(size_pt)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
        run.font.name = FONT_EN
        rPr = run._r.get_or_add_rPr()
        for tag in ("latin", "ea", "cs"):
            el = rPr.find(f"{{{NS_A}}}{tag}")
            if el is None:
                el = etree.SubElement(rPr, f"{{{NS_A}}}{tag}")
            el.set("typeface", FONT_CN if tag == "ea" else FONT_EN)

    def append_omml_inline(self, paragraph, expr: str, size_pt: int, bold: bool = True, hex_color: str | None = None):
        if not isinstance(size_pt, int) or size_pt < 18:
            raise ValueError(f"OMML font size must be integer >= 18 pt, got {size_pt}")
        hcol = hex_color or self.HEX_PRIMARY
        sz_str = str(size_pt * 100)
        b_attr = "1" if bold else "0"

        mc_ac = etree.SubElement(paragraph._p, f"{{{NS_MC}}}AlternateContent")
        mc_choice = etree.SubElement(mc_ac, f"{{{NS_MC}}}Choice", nsmap={"a14": NS_A14})
        mc_choice.set("Requires", "a14")

        a14_m = etree.SubElement(mc_choice, f"{{{NS_A14}}}m")
        oMath = etree.SubElement(a14_m, f"{{{NS_M}}}oMath", nsmap={"m": NS_M})
        m_r = etree.SubElement(oMath, f"{{{NS_M}}}r")
        m_rPr = etree.SubElement(m_r, f"{{{NS_M}}}rPr")
        etree.SubElement(m_rPr, f"{{{NS_M}}}nor")

        a_rPr = etree.SubElement(m_r, f"{{{NS_A}}}rPr", lang="en-US", sz=sz_str, b=b_attr)
        solid = etree.SubElement(a_rPr, f"{{{NS_A}}}solidFill")
        etree.SubElement(solid, f"{{{NS_A}}}srgbClr", val=hcol)
        etree.SubElement(a_rPr, f"{{{NS_A}}}latin", typeface="Cambria Math")
        etree.SubElement(a_rPr, f"{{{NS_A}}}ea", typeface=FONT_CN)
        m_t = etree.SubElement(m_r, f"{{{NS_M}}}t")
        m_t.text = expr

        mc_fb = etree.SubElement(mc_ac, f"{{{NS_MC}}}Fallback")
        fb_r = etree.SubElement(mc_fb, f"{{{NS_A}}}r")
        fb_rPr = etree.SubElement(fb_r, f"{{{NS_A}}}rPr", lang="zh-CN", sz=sz_str, b=b_attr)
        fb_solid = etree.SubElement(fb_rPr, f"{{{NS_A}}}solidFill")
        etree.SubElement(fb_solid, f"{{{NS_A}}}srgbClr", val=hcol)
        etree.SubElement(fb_rPr, f"{{{NS_A}}}latin", typeface=FONT_EN)
        etree.SubElement(fb_rPr, f"{{{NS_A}}}ea", typeface=FONT_CN)
        fb_t = etree.SubElement(fb_r, f"{{{NS_A}}}t")
        fb_t.text = expr

    def add_rich_paragraph(self, tf, segments, align=PP_ALIGN.LEFT, space_after_pt=0, line_spacing=1.14, first=False):
        """
        segments: list of tuples:
          ('t', text, size_pt, bold, color[, italic])
          ('m', math_expr, size_pt, bold, hex_color)
        """
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after_pt)
        p.line_spacing = line_spacing
        for seg in segments:
            if seg[0] == "t":
                _, text, sz, bld, col = seg[:5]
                it = seg[5] if len(seg) > 5 else False
                r = p.add_run()
                r.text = text
                self.set_run_font(r, sz, bld, col, italic=it)
            elif seg[0] == "m":
                _, expr, sz, bld, hcol = seg
                self.append_omml_inline(p, expr, sz, bld, hcol)
        return p

    # ---- Layout Components ----
    @staticmethod
    def configure_tf(tf, margin_lr=0.08, margin_tb=0.04, anchor=MSO_ANCHOR.MIDDLE):
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        tf.margin_left = Inches(margin_lr)
        tf.margin_right = Inches(margin_lr)
        tf.margin_top = Inches(margin_tb)
        tf.margin_bottom = Inches(margin_tb)

    def add_rect(self, slide, x, y, w, h, fill=None, border=None, border_pt=1.2,
                 rounded=False, adj=0.08, dash=None):
        stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
        sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
        if rounded:
            sh.adjustments[0] = adj
        if fill is not None:
            sh.fill.solid()
            sh.fill.fore_color.rgb = fill
        else:
            sh.fill.background()
        if border is not None:
            sh.line.color.rgb = border
            sh.line.width = Pt(border_pt)
            if dash:
                prst = etree.SubElement(sh._element.spPr.ln, f"{{{NS_A}}}prstDash")
                prst.set("val", dash)
        else:
            sh.line.fill.background()
        return sh

    def add_textbox(self, slide, x, y, w, h, segments, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
                    margin_lr=0.04, margin_tb=0.02, line_spacing=1.14):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        self.configure_tf(tb.text_frame, margin_lr, margin_tb, anchor)
        self.add_rich_paragraph(tb.text_frame, segments, align=align, first=True, line_spacing=line_spacing)
        return tb

    def add_header_and_footer(self, slide, title_text: str, page_num: int):
        self.add_rect(slide, 0.0, 0.0, 13.333, 0.92, fill=C_LIGHT)
        self.add_rect(slide, 0.0, 0.0, 0.31, 0.92, fill=self.C_PRIMARY)
        self.add_textbox(
            slide, 0.48, 0.08, 12.50, 0.76,
            [("t", title_text, 28, True, self.C_PRIMARY)],
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, margin_lr=0.0, margin_tb=0.0
        )
        pg_box = self.add_rect(slide, 12.40, 7.02, 0.62, 0.36, fill=C_LIGHT)
        self.configure_tf(pg_box.text_frame, 0.02, 0.0, MSO_ANCHOR.MIDDLE)
        self.add_rich_paragraph(pg_box.text_frame, [("t", str(page_num), 18, False, self.C_PRIMARY)], PP_ALIGN.CENTER, first=True)

    def add_section_bar(self, slide, x, y, w, text, h=0.45, size_pt=20):
        bar = self.add_rect(slide, x, y, w, h, fill=self.C_PRIMARY, rounded=True, adj=0.10)
        self.configure_tf(bar.text_frame, 0.08, 0.02, MSO_ANCHOR.MIDDLE)
        self.add_rich_paragraph(bar.text_frame, [("t", text, size_pt, True, C_WHITE)], PP_ALIGN.CENTER, first=True)
        return bar

    def add_conclusion_bar(self, slide, segments, y=6.28, h=0.58):
        bar = self.add_rect(slide, 0.42, y, 12.493, h, fill=C_CONCL, rounded=True, adj=0.18)
        self.configure_tf(bar.text_frame, 0.16, 0.03, MSO_ANCHOR.MIDDLE)
        self.add_rich_paragraph(bar.text_frame, segments, PP_ALIGN.CENTER, first=True, line_spacing=1.10)
        return bar

    def add_arrow_connector(self, slide, x1, y1, x2, y2, color=None, width_pt=1.75, dashed=False, both_ends=False):
        col = color or self.C_PRIMARY
        conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        conn.line.color.rgb = col
        conn.line.width = Pt(width_pt)
        ln = conn._element.spPr.ln
        if dashed:
            prst = etree.SubElement(ln, f"{{{NS_A}}}prstDash")
            prst.set("val", "dash")
        tail = etree.SubElement(ln, f"{{{NS_A}}}tailEnd")
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")
        if both_ends:
            head = etree.SubElement(ln, f"{{{NS_A}}}headEnd")
            head.set("type", "triangle")
            head.set("w", "med")
            head.set("len", "med")
        return conn

    def style_table_cell(self, cell, segments, fill=None, align=PP_ALIGN.LEFT, margin_lr=0.07, margin_tb=0.03):
        if fill is not None:
            cell.fill.solid()
            cell.fill.fore_color.rgb = fill
        else:
            cell.fill.background()
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(margin_lr)
        cell.margin_right = Inches(margin_lr)
        cell.margin_top = Inches(margin_tb)
        cell.margin_bottom = Inches(margin_tb)
        cell.text_frame.word_wrap = True
        self.add_rich_paragraph(cell.text_frame, segments, align=align, first=True, line_spacing=1.08)
        tcPr = cell._tc.get_or_add_tcPr()
        for edge in ("lnL", "lnR", "lnT", "lnB"):
            old = tcPr.find(f"{{{NS_A}}}{edge}")
            if old is not None:
                tcPr.remove(old)
            ln = etree.SubElement(tcPr, f"{{{NS_A}}}{edge}", w="6350" if edge == "lnB" else "0")
            if edge == "lnB":
                sf = etree.SubElement(ln, f"{{{NS_A}}}solidFill")
                etree.SubElement(sf, f"{{{NS_A}}}srgbClr", val="C9D3DA")
            else:
                etree.SubElement(ln, f"{{{NS_A}}}noFill")

    @staticmethod
    def add_notes(slide, notes_text: str):
        slide.notes_slide.notes_text_frame.text = notes_text.strip()
