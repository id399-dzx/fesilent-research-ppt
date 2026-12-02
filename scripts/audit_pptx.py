#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Automated compliance auditor for fesilent-research-ppt.
Checks:
1. All visible font sizes (text runs & OMML) are integer >= 18 pt
2. Fonts strictly enforce Chinese = Microsoft YaHei, English/Numbers = Arial
3. Zero duplicate images across entire deck (binary SHA-256 hash check)
4. Zero on-slide image source attributions (Wikimedia / CC BY / CC0 / 来源：)
5. Footer clean (only page number in y >= 7.0 in, NO logos)
6. All shapes within 13.333 x 7.5 in bounds
7. Speaker notes present on every slide (default min 180 chars)
8. All XML/RELS parts inside .pptx are well-formed

Usage:
  uv run --with python-pptx --with lxml python3 audit_pptx.py <path.pptx> [--min-notes 180]
"""

import argparse
import hashlib
import os
import sys
import zipfile
from collections import Counter
from lxml import etree
from pptx import Presentation

FONT_CN = "Microsoft YaHei"
FONT_EN = "Arial"
FORBIDDEN_SOURCE_TOKENS = ("Wikimedia", "来源：", "CC BY", "CC0")


def audit_pptx(pptx_path: str, min_notes: int = 180) -> int:
    prs = Presentation(pptx_path)
    issues = []
    omml_count = 0
    min_pt = 999.0
    non_en = set()
    non_cn = set()
    img_hashes = []

    for idx, slide in enumerate(prs.slides, start=1):
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        if len(notes) < min_notes:
            issues.append(f"Slide {idx}: notes too short ({len(notes)} < {min_notes} chars)")

        xml_root = slide._element
        for rPr in xml_root.xpath(".//*[local-name()='rPr']"):
            sz = rPr.get("sz")
            if sz is not None:
                val = int(sz)
                if val % 100 != 0 or val < 1800:
                    issues.append(f"Slide {idx}: font size violation sz={val} ({val/100} pt)")
                min_pt = min(min_pt, val / 100.0)
            for lat in rPr.xpath("./*[local-name()='latin']"):
                tf = lat.get("typeface")
                if tf and tf not in (FONT_EN, "Cambria Math"):
                    non_en.add(tf)
            for ea in rPr.xpath("./*[local-name()='ea']"):
                tf = ea.get("typeface")
                if tf and tf != FONT_CN:
                    non_cn.add(tf)

        omml_count += len(xml_root.xpath(".//*[local-name()='oMath']"))

        for sh in slide.shapes:
            if sh.shape_type == 13:  # PICTURE
                img_hashes.append((idx, hashlib.sha256(sh.image.blob).hexdigest()))
            if sh.has_text_frame:
                txt = sh.text_frame.text
                for tok in FORBIDDEN_SOURCE_TOKENS:
                    if tok in txt:
                        issues.append(f"Slide {idx}: forbidden on-slide source text '{tok}'")

            top_in = sh.top / 914400.0
            bot_in = (sh.top + sh.height) / 914400.0
            left_in = sh.left / 914400.0
            right_in = (sh.left + sh.width) / 914400.0
            if left_in < -0.02 or right_in > 13.36 or top_in < -0.02 or bot_in > 7.52:
                issues.append(f"Slide {idx}: out of bounds ({left_in:.2f},{top_in:.2f})..({right_in:.2f},{bot_in:.2f})")
            if idx > 1 and top_in >= 6.98:
                txt = sh.text_frame.text.strip() if sh.has_text_frame else ""
                if txt != str(idx):
                    issues.append(f"Slide {idx}: unexpected footer element '{txt}' at y={top_in:.2f}")

    dups = [h for h, c in Counter(h for _, h in img_hashes).items() if c > 1]
    if dups:
        issues.append(f"Duplicate image hashes detected: {len(dups)}")
    if non_en:
        issues.append(f"Non-Arial Latin fonts found: {sorted(non_en)}")
    if non_cn:
        issues.append(f"Non-Microsoft YaHei EA fonts found: {sorted(non_cn)}")

    with zipfile.ZipFile(pptx_path, "r") as z:
        for name in z.namelist():
            if name.endswith((".xml", ".rels")):
                etree.fromstring(z.read(name))

    sha256 = hashlib.sha256(open(pptx_path, "rb").read()).hexdigest()
    size_mb = os.path.getsize(pptx_path) / (1024 * 1024)
    print(f"File: {pptx_path} ({size_mb:.2f} MB, SHA-256={sha256[:16]}...)")
    print(f"Stats: slides={len(prs.slides)}, unique_imgs={len(img_hashes)}, min_font={min_pt:.1f}pt, OMML={omml_count}")

    if issues:
        print(f"AUDIT FAILED ({len(issues)} issue(s)):")
        for it in issues:
            print("  -", it)
        return 1
    print("AUDIT PASSED: 0 violations (unique images, 0 on-slide sources, YaHei+Arial, >=18pt, XML valid).")
    return 0


def main():
    ap = argparse.ArgumentParser(description="Compliance auditor for fesilent-research-ppt")
    ap.add_argument("pptx", help="Path to .pptx file")
    ap.add_argument("--min-notes", type=int, default=180, help="Min speaker notes chars per slide")
    args = ap.parse_args()
    sys.exit(audit_pptx(args.pptx, args.min_notes))


if __name__ == "__main__":
    main()
