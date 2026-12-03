#!/usr/bin/env python3
"""在 PPTX 指定页加一个「▶ 动画演示（点这里）」按钮，超链接到同目录下的 HTML。

用法:
    python3 scripts/link_ppt.py deck.pptx 17,18 --href 动画/演示.html
    python3 scripts/link_ppt.py deck.pptx 17,18 --href 动画/演示.html --label "▶ 看它怎么跑"
可选:
    --left/--top/--width/--height  单位厘米，默认 23.05/10.32/8.95/0.80
    --font 15 --no-backup
"""
import argparse, shutil, sys, os
from pptx import Presentation
from pptx.util import Cm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR


def parse_pages(s):
    out = []
    for part in s.split(","):
        part = part.strip()
        if "-" in part:
            a, b = part.split("-")
            out += list(range(int(a), int(b) + 1))
        elif part:
            out.append(int(part))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("pages")
    ap.add_argument("--href", required=True)
    ap.add_argument("--label", default="▶ 动画演示（点这里）")
    ap.add_argument("--left", type=float, default=23.05)
    ap.add_argument("--top", type=float, default=10.32)
    ap.add_argument("--width", type=float, default=8.95)
    ap.add_argument("--height", type=float, default=0.80)
    ap.add_argument("--font", type=float, default=15)
    ap.add_argument("--no-backup", action="store_true")
    a = ap.parse_args()

    prs = Presentation(a.deck)
    pages = parse_pages(a.pages)
    for p in pages:
        if not 1 <= p <= len(prs.slides):
            sys.exit(f"✗ 页码 {p} 超出范围 1–{len(prs.slides)}")

    if not a.no_backup:
        bak = a.deck.replace(".pptx", f".bak-{os.path.basename(a.href)}.pptx")
        shutil.copy(a.deck, bak)
        print(f"· 备份 {bak}")

    for p in pages:
        s = prs.slides[p - 1]
        for old in [x for x in s.shapes if x.name == "BtnAnim"]:
            old._element.getparent().remove(old._element)
        sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(a.left), Cm(a.top), Cm(a.width), Cm(a.height))
        sh.name = "BtnAnim"; sh.shadow.inherit = False
        sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor(0x6B, 0x4A, 0x2A)
        sh.line.color.rgb = RGBColor(0x6B, 0x4A, 0x2A); sh.line.width = Cm(0.02)
        tf = sh.text_frame; tf.word_wrap = False
        tf.margin_left = Cm(0.08); tf.margin_right = Cm(0.08)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        pa = tf.paragraphs[0]; pa.alignment = PP_ALIGN.CENTER
        r = pa.add_run(); r.text = a.label
        r.font.size = Pt(a.font); r.font.bold = True; r.font.name = "微软雅黑"
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        r.hyperlink.address = a.href
        print(f"✓ 第 {p} 页已加按钮 → {a.href}")

    prs.save(a.deck)
    print(f"✓ 已保存 {a.deck}")


if __name__ == "__main__":
    main()
