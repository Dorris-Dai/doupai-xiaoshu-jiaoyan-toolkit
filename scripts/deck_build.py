# -*- coding: utf-8 -*-
"""课件 PPTX 生成器：把源课件（HTML 优先）复刻成 16:9 可编辑 pptx。

口径（2026-12-03 定）：
- 字号按「大屏看得清」定：正文 ≥24pt，注释 ≥18pt，小节标签 ≥15pt。
- 留白收紧：内容区从 2.6cm 起，尽量撑满版面。
- 动画默认开：故事对话、要点、快问答案、任务卡步骤逐次单击出现。
- 插图：page["img"] + page["imgmode"]="bg"（满幅淡底）或 "right"（右侧图窗）。

用法：python3 deck_build.py spec.json out.pptx
"""
import json, sys
from lxml import etree
from pptx.oxml.ns import qn
from pptx import Presentation
from pptx.util import Cm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

THEMES = {
 "a": dict(bg="F5F3EC", card="FFFFFF", ink="1A2A24", ink2="54635C", line="D9D5C7", accent="1F5C4B", gold="8E6120", ask="A6442A", label="E8DDC6"),
 "b": dict(bg="F2F4F7", card="FFFFFF", ink="16232E", ink2="5A6B7A", line="D5DEE6", accent="2A5C8A", gold="B4762A", ask="A0431F", label="DCE7EF"),
 "c": dict(bg="FBF3E4", card="FFFDF7", ink="2A211A", ink2="6B5B49", line="E3D2B8", accent="8A4B2A", gold="3F6B4E", ask="9E2F25", label="EDE0C8"),
 "d": dict(bg="EEF5F2", card="FFFFFF", ink="16302A", ink2="4E6B62", line="CFE0D8", accent="2E6F5E", gold="C2762F", ask="A6442A", label="D9E9E3"),
 "e": dict(bg="FFFFFF", card="FFFFFF", ink="101B2B", ink2="48566B", line="D8DFE8", accent="1B3A6B", gold="A6631F", ask="9E2418", label="E4EAF2"),
}
FONT = "微软雅黑"
W, H = Cm(33.867), Cm(19.05)
M = Cm(2.0)
CW = W - 2 * M


def rgb(h):
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _solid(shape, color):
    shape.fill.solid(); shape.fill.fore_color.rgb = rgb(color); shape.line.fill.background()
    shape.shadow.inherit = False


def _veil(s, color, alpha):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H)
    sh.fill.solid(); sh.fill.fore_color.rgb = rgb(color)
    sh.line.fill.background(); sh.shadow.inherit = False
    sf = sh.fill._xPr.find(qn("a:solidFill"))
    clr = sf.find(qn("a:srgbClr"))
    a = etree.SubElement(clr, qn("a:alpha")); a.set("val", str(alpha))


def _line(slide, x, y, w, color, weight=Pt(1.0)):
    from pptx.enum.shapes import MSO_CONNECTOR
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x, y, x + w, y)
    ln.line.color.rgb = rgb(color); ln.line.width = weight


def _txt(slide, x, y, w, h, text, size, color, bold=False, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, spacing=1.25):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0; tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]; p.alignment = align
    p.line_spacing = spacing
    r = p.add_run(); r.text = text
    r.font.size = Pt(size); r.font.bold = bold; r.font.name = FONT
    r.font.color.rgb = rgb(color)
    return tb


def _txt2(slide, x, y, w, h, a, b, size, color_a, color_b, spacing=1.3):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0; tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]; p.line_spacing = spacing
    r1 = p.add_run(); r1.text = a
    r1.font.size = Pt(size); r1.font.bold = True; r1.font.name = FONT; r1.font.color.rgb = rgb(color_a)
    if b:
        r2 = p.add_run(); r2.text = "　" + b
        r2.font.size = Pt(size); r2.font.name = FONT; r2.font.color.rgb = rgb(color_b)
    return tb


def _pic(s, path, x, y, w, h):
    """铺满目标框的图片（居中裁切，不变形）。"""
    from PIL import Image
    iw, ih = Image.open(path).size
    box = w / h
    pic = s.shapes.add_picture(path, x, y, w, h)
    if iw / ih > box:
        keep = (box / (iw / ih))
        pic.crop_left = pic.crop_right = (1 - keep) / 2
    else:
        keep = ((iw / ih) / box)
        pic.crop_top = pic.crop_bottom = (1 - keep) / 2
    return pic



try:
    from PIL import ImageFont as _IF
    _FCACHE = {}
    _FPATH = "/System/Library/Fonts/Hiragino Sans GB.ttc"
    def _tw(text, pt):
        if pt not in _FCACHE:
            _FCACHE[pt] = _IF.truetype(_FPATH, 200)
        return _FCACHE[pt].getlength(text) * (pt / 200.0)
except Exception:
    def _tw(text, pt):
        return sum((1.0 if ord(c) > 127 else 0.58) for c in text) * pt

def _tok(s):
    out, i = [], 0
    while i < len(s):
        c = s[i]
        if ord(c) < 128 and not c.isspace():
            j = i
            while j < len(s) and ord(s[j]) < 128 and not s[j].isspace():
                j += 1
            out.append(s[i:j]); i = j
        elif c.isspace():
            out.append(" "); i += 1
        else:
            out.append(c); i += 1
    return out

def _tails(text, pt, wcm):
    budget = wcm * 28.3465 - 2.0
    last = 0
    for seg in str(text).split("\n"):
        cur = 0.0
        for t in _tok(seg):
            w = _tw(t, pt)
            if cur + w > budget and cur > 0:
                cur = 0.0
                if t == " ":
                    continue
            cur += w
        last = cur
    return last / max(1.0, pt * 0.5)

def _nlines(text, pt, wcm):
    budget = wcm * 28.3465 - 2.0
    total = 0
    for seg in str(text).split("\n"):
        lines, cur = 1, 0.0
        for t in _tok(seg):
            w = _tw(t, pt)
            if cur + w > budget and cur > 0:
                lines += 1; cur = 0.0
                if t == " ":
                    continue
            cur += w
        total += lines
    return max(1, total)

def vlen(text):
    """视觉字宽：汉字算 1，数字/字母算 0.55。"""
    return sum(1.0 if ord(ch) > 127 else 0.55 for ch in text)


def fit_size(text, box_w_cm, base, max_lines):
    size = base
    while size > 18:
        cpl = max(1, int(box_w_cm / (size * 0.0353)))
        lines = 0
        for seg in text.split("\n"):
            lines += max(1, -(-len(seg) // cpl))
        if lines <= max_lines:
            return size, cpl, lines
        size -= 2
    return size, max(1, int(box_w_cm / (size * 0.0353))), max_lines


NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


def _ensure_timing(slide):
    sld = slide._element
    tm = sld.find(qn("p:timing"))
    if tm is None:
        xml = (
            '<p:timing xmlns:p="%s"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" '
            'restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" '
            'nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
            '<p:childTnLst/></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0">'
            '<p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst>'
            '<p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>'
            '</p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'
        ) % NS
        tm = etree.fromstring(xml.encode())
        sld.append(tm)
    return tm


def appear_on_click(slide, shape_id, first=False):
    tm = _ensure_timing(slide)
    seq_par = tm.find(".//{%s}seq" % NS)
    main = seq_par.find("{%s}cTn" % NS)
    holder = main.find("{%s}childTnLst" % NS)
    base = 10 + len(holder) * 3
    xml = (
        '<p:par xmlns:p="%(p)s"><p:cTn id="%(a)d" fill="hold"><p:stCondLst><p:cond delay="%(d)s"/>'
        '</p:stCondLst><p:childTnLst><p:par><p:cTn id="%(b)d" fill="hold"><p:stCondLst>'
        '<p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="%(c)d" '
        'presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr>'
        '<p:cTn id="%(e)d" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
        '</p:cTn><p:tgtEl><p:spTgt spid="%(sid)d"/></p:tgtEl><p:attrNameLst><p:attrName>'
        'style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/>'
        '</p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
        '</p:childTnLst></p:cTn></p:par>'
    ) % dict(p=NS, a=base, b=base + 1, c=base + 2, e=base + 3, sid=shape_id,
             d="indefinite" if first else "0")
    holder.append(etree.fromstring(xml.encode()))


def _flow(slide, shapes, first_click):
    first = first_click
    for sh in shapes:
        if sh is None:
            continue
        appear_on_click(slide, sh.shape_id, first=first)
        first = False
    return first


def _ans_need(pg, wcm, size):
    LH = size * 1.35 * 0.0353
    nls = [_nlines(a, size, wcm - 1.15) for a in pg["answers"]]
    return sum(nls) * LH + 1.75


def _ans_fit(pg, wcm, top_cm, bottom_max=17.15):
    """从 24pt 往下试，找一张能在提示行（1.5cm）之后装下的卡；返回 (size, box_cm, needs_shrink)。"""
    for size in (24, 22, 20, 18):
        box = _ans_need(pg, wcm, size)
        tail = [a for a in pg["answers"]
                if _nlines(a, size, wcm - 1.15) > 1 and _tails(a, size, wcm - 1.15) < 9]
        if top_cm + 1.5 + box <= bottom_max and not tail:
            return size, box, (size < 24)
    return 18, _ans_need(pg, wcm, 18), True


def _answers(s, th, spec, pg, top_cm, width=None, bottom_max=17.15):
    """答案卡：卡高按真实折行算、一定包住字；「点一下看答案」在卡上方 1.5cm，
    卡底不超过 bottom_max，绝不压正文、不压页脚。返回卡顶位置（cm）。"""
    if not pg.get("answers"):
        return None
    w = width or CW
    wcm = w / 360000.0
    size, box_h, _ = _ans_fit(pg, wcm, top_cm, bottom_max)
    card_top = top_cm + 1.5
    if card_top + box_h > bottom_max:
        card_top = bottom_max - box_h
    _txt(s, M, Cm(card_top - 1.42), Cm(12), Cm(0.9), "点一下看答案", 20, th["ink2"])
    card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, M - Cm(0.28), Cm(card_top), w + Cm(0.56), Cm(box_h))
    card.fill.solid(); card.fill.fore_color.rgb = rgb(th["card"])
    card.line.color.rgb = rgb(th["line"]); card.line.width = Pt(1.0)
    card.shadow.inherit = False
    card.adjustments[0] = 0.06
    bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, M - Cm(0.28), Cm(card_top + 0.4), Cm(0.26), Cm(box_h - 0.8))
    _solid(bar, th["accent"])
    box = s.shapes.add_textbox(M + Cm(0.5), Cm(card_top + 0.85), w - Cm(1.0), Cm(box_h - 1.0))
    tf = box.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0; tf.margin_top = tf.margin_bottom = 0
    for k, line in enumerate(pg["answers"]):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.line_spacing = 1.35
        r = p.add_run(); r.text = line
        r.font.size = Pt(size); r.font.name = FONT; r.font.color.rgb = rgb(th["accent"])
    _flow(s, [card, bar, box], True)


def _chrome(s, th, spec, label=None):
    """页眉：左＝本页环节名（给学生看的），右＝课程名；不放老师姓名与授课时长。"""
    if label:
        cw_l = sum(_tw(c, 16) for c in label) / 28.3465 + 0.85
        chip = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, M - Cm(0.25), Cm(0.62), Cm(cw_l), Cm(1.02))
        chip.fill.solid(); chip.fill.fore_color.rgb = rgb(th["label"]); chip.line.fill.background()
        chip.shadow.inherit = False; chip.adjustments[0] = 0.28
        tf = chip.text_frame; tf.word_wrap = False
        tf.margin_left = tf.margin_right = Cm(0.1); tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = label
        r.font.size = Pt(16); r.font.name = FONT; r.font.bold = True
        r.font.color.rgb = rgb(th["accent"])
    _txt(s, W - M - Cm(16), Cm(0.95), Cm(16), Cm(0.8), spec["title"], 13, th["ink2"], align=PP_ALIGN.RIGHT)
    _line(s, M, Cm(1.95), CW, th["line"])


def _label(s, th, text):
    _txt(s, M, Cm(2.15), Cm(26), Cm(0.95), text, 18, th["accent"])


def _pageimg(s, pg):
    if not pg.get("img"):
        return None, None
    mode = pg.get("imgmode", "right")
    if mode == "bg":
        _pic(s, pg["img"], 0, 0, W, H)
        _veil(s, "FFFFFF", pg.get("veil", 84000))
        return "bg", CW / 360000
    iw = Cm(pg.get("imgw", 11.6))
    ih = Cm(pg.get("imgw", 11.6) * 0.5625)
    _pic(s, pg["img"], W - M - iw, Cm(pg.get("imgy", 2.55)), iw, ih)
    return "right", (CW - iw - Cm(0.9)) / 360000


def _ask_y(text, tw, size=28):
    """收口提问的纵向位置：从版心底往上让，最多两行。"""
    cpl = max(1, int((tw - 0.55) / (size * 0.0353)))
    n = max(1, int(-(-vlen(text) // cpl)))
    return 17.30 - n * size * 1.2 * 0.0353, n


def _ask(s, th, text, tw, y=None):
    """收口提问：暖色、加粗、加大，放在版心最后，独立一次单击才出现。"""
    if y is None:
        y, _ = _ask_y(text, tw)
    bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, M, Cm(y + 0.1), Cm(0.16), Cm(1.15))
    _solid(bar, th["ask"])
    sh = _txt(s, M + Cm(0.55), Cm(y), Cm(tw - 0.55), Cm(2.4), text, 28, th["ask"],
              bold=True, spacing=1.25)
    appear_on_click(s, bar.shape_id, first=True)
    appear_on_click(s, sh.shape_id, first=False)


def _note(s, th, text, tw, size=19):
    """页脚讲解语：贴在版心底，单独一次单击出现。"""
    cpl = max(1, int(tw / (size * 0.0353)))
    n = max(1, int(-(-vlen(text) // cpl)))
    y = 17.30 - n * size * 1.3 * 0.0353
    sh = _txt(s, M, Cm(y), Cm(tw), Cm(n * size * 1.3 * 0.0353 + 0.2), text, size, th["ink2"], spacing=1.3)
    appear_on_click(s, sh.shape_id, first=True)


def _cover(s, th, spec, pg):
    if spec.get("poster"):
        _pic(s, spec["poster"], 0, 0, W, H)
        tag = spec.get("poster_tag") or ""
        if tag:
            tw_ = sum(_tw(c, 15) for c in tag) / 28.3465 + 0.9
            tchip = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, M, Cm(1.15), Cm(tw_), Cm(0.92))
            tchip.fill.solid(); tchip.fill.fore_color.rgb = rgb("FFFDF6")
            tchip.line.fill.background(); tchip.shadow.inherit = False
            tchip.adjustments[0] = 0.4
            tf2 = tchip.text_frame; tf2.word_wrap = False
            tf2.margin_left = tf2.margin_right = Cm(0.3); tf2.margin_top = tf2.margin_bottom = 0
            r = tf2.paragraphs[0].add_run(); r.text = tag
            r.font.size = Pt(15); r.font.name = FONT; r.font.bold = True
            r.font.color.rgb = rgb("6B4A2A")
        line = spec.get("poster_line") or ""
        if line:
            wcm = sum(_tw(c, 16) for c in line) / 28.3465 + 1.0
            chip = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, M, Cm(16.55), Cm(wcm), Cm(1.05))
            chip.fill.solid(); chip.fill.fore_color.rgb = rgb("FFFDF6")
            chip.line.fill.background(); chip.shadow.inherit = False
            chip.adjustments[0] = 0.32
            tf = chip.text_frame; tf.word_wrap = False
            tf.margin_left = tf.margin_right = Cm(0.12); tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            r = p.add_run(); r.text = line
            r.font.size = Pt(16); r.font.name = FONT; r.font.bold = True
            r.font.color.rgb = rgb("6B4A2A")
        return
    if spec.get("img"):
        _pic(s, spec["img"], 0, 0, W, H)
        _veil(s, "FFFFFF", spec.get("veil", 82000))
    _txt(s, M, Cm(4.60), CW, Cm(1.0), spec.get("kicker", "数学素养"), 18, th["accent"])
    _txt(s, M, Cm(5.65), CW, Cm(2.6), spec["title"], 48, th["ink"], bold=True)
    if spec.get("sub"):
        _txt(s, M, Cm(8.75), CW, Cm(1.5), spec["sub"], 26, th["ink"], bold=True, spacing=1.3)
    if spec.get("sub2"):
        _txt(s, M, Cm(10.05), CW, Cm(1.5), spec["sub2"], 22, th["ink2"], spacing=1.3)
    _line(s, M, Cm(11.95), Cm(7), th["accent"], Pt(2))
    if spec.get("author"):
        _txt(s, M, Cm(16.55), Cm(14), Cm(1.0), spec["author"], 18, th["ink2"])
    _txt(s, W - M - Cm(15), Cm(16.55), Cm(15), Cm(1.0), spec.get("foot", "豆派素养中心 · 数学教研"),
         18, th["ink2"], align=PP_ALIGN.RIGHT)


def _story(s, th, spec, pg):
    tw = _pageimg(s, pg)[1] or CW / 360000
    _chrome(s, th, spec, pg.get("label", "故事小屋"))
    _txt(s, M, Cm(2.55), Cm(tw), Cm(1.9), pg["title"], 34, th["ink"], bold=True)
    ask = pg.get("ask")
    ask_y = _ask_y(ask, tw)[0] if ask else 17.0
    top, bottom = 4.33, (ask_y - 1.45 if ask else 16.2)
    lines = [ln.split("｜", 1)[-1] for ln in pg.get("lines", [])]
    size = 26
    for size in (26, 24, 22):
        cpl = max(1, int(tw / (size * 0.0353)))
        nls = [max(1, int(-(-vlen(t) // cpl))) for t in lines]
        hs = [n * size * 1.35 * 0.0353 for n in nls]
        if sum(hs) + 0.35 * max(1, len(lines) - 1) <= bottom - top:
            break
    gap = max(0.55, min(1.30, (bottom - top - sum(hs)) / max(1, len(lines))))
    y = top + gap
    ask_at = None
    if ask:
        _, an = _ask_y(ask, tw)
        a_h = an * 28 * 1.2 * 0.0353 + 0.45
        total = sum(hs) + gap * max(1, len(lines) - 1) + a_h + 0.95
        avail = 16.25 - top
        if total < avail:
            y = top + (avail - total) / 2 + gap
            ask_at = y + a_h - gap - 0.95 + 0.95
    first = True
    for t, h in zip(lines, hs):
        sh = _txt(s, M, Cm(y), Cm(tw), Cm(h + 0.25), t, size, th["ink"], spacing=1.35)
        first = _flow(s, [sh], first)
        y += h + gap
    if ask:
        _ask(s, th, ask, tw, y=(y + 0.55 if ask_at else None))


def _teach(s, th, spec, pg):
    tw = _pageimg(s, pg)[1] or CW / 360000
    _chrome(s, th, spec, pg.get("label", "知识点"))
    _txt(s, M, Cm(2.55), Cm(tw), Cm(1.9), pg["title"], 34, th["ink"], bold=True)
    ask = pg.get("ask")
    ask_y = _ask_y(ask, tw)[0] if ask else 17.0
    top, bottom = 4.33, (ask_y - 1.45 if ask else 16.4)
    hs, blocks = [], []
    body = pg.get("body")
    if body:
        bsize = 26
        for bsize in (26, 24):
            cpl = max(1, int(tw / (bsize * 0.0353)))
            n = sum(max(1, int(-(-vlen(seg) // cpl))) for seg in body.split("\n"))
            h = n * bsize * 1.35 * 0.0353
            if h + 0.9 <= bottom - top:
                break
        hs.append(h)
        blocks.append(("body", (body, bsize)))
    for p in (pg.get("points") or []):
        h1 = p[0] if isinstance(p, (list, tuple)) else p
        h2 = p[1] if isinstance(p, (list, tuple)) and len(p) > 1 else ""
        cpl = max(1, int(tw / (24 * 0.0353)))
        n = max(1, int(-(-vlen(h1 + "　" + h2) // cpl)))
        hs.append(n * 24 * 1.30 * 0.0353)
        blocks.append(("pt", (h1, h2)))
    n = len(blocks)
    extra = 0.45 if body and n > 1 else 0.0
    cap = 1.60 if tw < CW / 360000 - 1 else 1.95
    gap = max(0.55, min(cap, (bottom - top - sum(hs) - extra) / max(1, n)))
    y = top + gap
    first = True
    for k, (kind, pay) in enumerate(blocks):
        if kind == "body":
            sh = _txt(s, M, Cm(y), Cm(tw), Cm(hs[k] + 0.25), pay[0], pay[1], th["ink"], spacing=1.35)
        else:
            sh = _txt2(s, M, Cm(y), Cm(tw), Cm(hs[k] + 0.25), pay[0], pay[1], 24, th["ink"], th["ink2"])
        first = _flow(s, [sh], first)
        y += hs[k] + gap + (extra if (k == 0 and body) else 0.0)
    if ask:
        _ask(s, th, ask, tw)


def _qa(s, th, spec, pg):
    tw = _pageimg(s, pg)[1] or CW / 360000
    _chrome(s, th, spec, pg.get("label", "快问快答"))
    _txt(s, M, Cm(2.40), Cm(tw), Cm(1.7), pg["title"], 32, th["ink"], bold=True)
    y0 = 4.70
    if pg.get("body"):
        size, _, lines = fit_size(pg["body"], tw, 24, 3)
        _txt(s, M, Cm(y0), Cm(tw), Cm(2.6), pg["body"], size, th["ink"], spacing=1.3)
        y0 += lines * size * 1.3 * 0.0353 + 0.45
    rows = pg.get("items") or []
    ntw = tw
    if pg.get("note"):
        nn = max(1, _nlines(pg["note"], 19, ntw))
        bottom = 17.75 - nn * 19 * 1.3 * 0.0353 - 0.40
    else:
        bottom = 16.55
    avail = bottom - y0
    qs, asz = 26, 24
    if len(rows) <= 3 and avail / max(1, len(rows)) >= 4.0:
        qs, asz = 30, 27
    hs, qhs = [], []
    for it in rows:
        qn = max(1, _nlines(it.get("q") or "", qs, tw))
        qh = qn * qs * 1.3 * 0.0353
        ah = 0.0
        if it.get("a"):
            an = max(1, _nlines(it["a"], asz, tw - 1.4))
            ah = an * asz * 1.25 * 0.0353 + 0.18
        qhs.append(qh)
        hs.append(qh + ah)
    gap = max(0.28, min(3.2, (avail - sum(hs)) / max(1, len(rows) - 1))) if rows else 0
    used = sum(hs) + gap * max(1, len(rows) - 1)
    y = y0 + max(0.0, (avail - used) / 2)
    first = True
    for k, it in enumerate(rows):
        q = _txt(s, M, Cm(y), Cm(tw), Cm(qhs[k] + 0.2), it.get("q") or "", qs, th["ink"], spacing=1.3)
        ab = None
        if it.get("a"):
            ab = s.shapes.add_textbox(M + Cm(1.4), Cm(y + qhs[k] + 0.15), Cm(tw - 1.4), Cm(2.6))
            tf = ab.text_frame; tf.word_wrap = True
            tf.margin_left = tf.margin_right = 0; tf.margin_top = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            r = p.add_run(); r.text = it["a"]
            r.font.size = Pt(asz); r.font.name = FONT; r.font.color.rgb = rgb(th["accent"])
        first = _flow(s, [q, ab], first)
        y += hs[k]
        if k < len(rows) - 1:
            _line(s, M, Cm(y + gap / 2 - 0.12), Cm(tw), th["line"])
            y += gap
    if pg.get("note"):
        _note(s, th, pg["note"], ntw)


def _task(s, th, spec, pg):
    tw = _pageimg(s, pg)[1] or CW / 360000
    _chrome(s, th, spec, pg.get("label", "任务卡"))
    tsize = 30 if len(pg["title"]) <= 18 else (26 if len(pg["title"]) <= 26 else 22)
    _txt(s, M, Cm(2.45), Cm(tw - (5.4 if pg.get("minutes") else 0)), Cm(2.0), pg["title"], tsize, th["ink"], bold=True)
    if pg.get("minutes"):
        w = Cm(4.6)
        sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, W - M - w, Cm(2.40), w, Cm(1.5))
        sh.fill.solid(); sh.fill.fore_color.rgb = rgb(th["accent"])
        sh.line.fill.background(); sh.shadow.inherit = False
        tf = sh.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = "计时 " + str(pg["minutes"])
        r.font.size = Pt(18); r.font.name = FONT; r.font.bold = True
        r.font.color.rgb = rgb("FFFFFF")
    steps = pg.get("steps") or []
    note_h = 2.2 if pg.get("note") else 0.0
    y0 = 4.90
    avail = 16.0 - note_h - y0
    for size in (24, 22, 20, 18):
        LH = size * 1.3 * 0.0353
        cpl = max(1, int((tw - 1.6) / (size * 0.0353)))
        nls = [max(1, int(-(-vlen(st) // cpl))) for st in steps]
        hs = [n * LH for n in nls]
        if sum(hs) + 0.6 * max(1, len(steps) - 1) <= avail or size == 18:
            break
    gap = max(0.55, min(1.7, (avail - sum(hs)) / max(1, len(steps))))
    y = y0 + gap * 0.5
    first = True
    for k, st in enumerate(steps):
        a = _txt(s, M, Cm(y + 0.1), Cm(1.6), Cm(1.0), f"{k + 1}", size + 2, th["accent"], bold=True)
        b = _txt(s, M + Cm(1.6), Cm(y), Cm(tw - 1.6), Cm(hs[k] - 0.2), st, size, th["ink"], spacing=1.3)
        first = _flow(s, [a, b], first)
        y += hs[k] + gap
    if pg.get("note"):
        _line(s, M, Cm(y + 0.2), Cm(tw), th["line"])
        _txt(s, M, Cm(y + 0.6), Cm(tw), Cm(1.8), pg["note"], 19, th["ink2"], spacing=1.3)


def _example(s, th, spec, pg):
    tw = _pageimg(s, pg)[1] or CW / 360000
    label = pg.get("label") or ("例 " + str(pg.get("no", "")))
    _chrome(s, th, spec, label)
    head = pg.get("topic") or label
    for tsize in (34, 30, 26, 24):
        if _nlines(head, tsize, tw - 0.1) == 1:
            break
    _txt(s, M, Cm(2.45), Cm(tw), Cm(1.9), head, tsize, th["ink"], bold=True)
    body = pg["body"]
    btop = 5.05
    ans_need = sum(_nlines(a, 24, tw - 1.15) for a in pg.get("answers", [])) * 24 * 1.35 * 0.0353 + 1.75
    reserve = 5.35 if pg.get("diagram") else 2.0
    for size in (26, 24, 22, 20):
        lines = _nlines(body, size, tw - 0.1)
        if btop + lines * size * 1.35 * 0.0353 + ans_need + reserve <= 17.05 or size == 20:
            break
    _txt(s, M, Cm(btop), Cm(tw), Cm(6.2), body, size, th["ink"], spacing=1.35)
    body_bottom = btop + lines * size * 1.35 * 0.0353
    if pg.get("diagram"):
        dh = _diagram(s, th, pg, body_bottom + 0.45)
        top = body_bottom + 0.45 + dh + 0.95
    else:
        top = body_bottom + 2.05
    _answers(s, th, spec, pg, top, Cm(tw))
    if not pg.get("chips", True):
        return
    y = Cm(16.2); x = M
    for text in ("条件", "问什么", "这一步在做什么"):
        wchip = Cm(0.0353 * 18 * len(text) + 0.9)
        sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, wchip, Cm(1.15))
        sh.fill.solid(); sh.fill.fore_color.rgb = rgb(th["card"])
        sh.line.color.rgb = rgb(th["line"]); sh.line.width = Pt(1.0)
        sh.adjustments[0] = 0.25
        tf = sh.text_frame; tf.word_wrap = False
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = Cm(0.15)
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = text
        r.font.size = Pt(18); r.font.name = FONT; r.font.color.rgb = rgb(th["ink2"])
        x += wchip + Cm(0.4)
    _line(s, M, Cm(15.9), CW, th["line"])


def _diagram(s, th, pg, y):
    """两车速程线段图：按米数比例拼两条车长线段，颜色跟车（甲红．乙蓝），箭头表方向。"""
    d = pg["diagram"]; a = d["a"]; b = d["b"]; kind = d.get("kind", "meet")
    total = a["len"] + b["len"]
    left = M + Cm(1.4)
    band = CW - Cm(10.4)
    unit = band / total
    RED, BLUE = "A0431F", "2658A0"
    segs = ([("%s %d 米  →" % (a["name"], a["len"]), a["len"], RED),
             ("←  %s %d 米" % (b["name"], b["len"]), b["len"], BLUE)]
            if kind == "meet" else
            [("%s %d 米  →" % (b["name"], b["len"]), b["len"], BLUE),
             ("%s %d 米  →" % (a["name"], a["len"]), a["len"], RED)])
    yb = Cm(y + 0.62); bh = Cm(0.86)
    x = left
    for txt, ln, col in segs:
        w = int(ln * unit)
        bar = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, yb, w, bh)
        bar.fill.solid(); bar.fill.fore_color.rgb = rgb(col)
        bar.line.fill.background(); bar.shadow.inherit = False; bar.adjustments[0] = 0.12
        _bar_text(bar, txt, 18, "FFFFFF")
        x += w
    wsum = x - left
    ay = Cm(y + 1.66)
    _line(s, left, ay, wsum, th["ink2"], Pt(1.2))
    for xx in (left, left + wsum):
        tk = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, xx - Cm(0.015), ay - Cm(0.18), Cm(0.03), Cm(0.36))
        _solid(tk, th["ink2"])
    _txt(s, left, Cm(y + 1.86), wsum, Cm(0.8),
         "%d + %d = %d 米" % (a["len"], b["len"], total), 19, th["ink"], bold=True, align=PP_ALIGN.CENTER)
    cap = ("速度和 %d + %d = %d 米/秒" % (a["v"], b["v"], a["v"] + b["v"]) if kind == "meet"
           else "速度差 %d − %d = %d 米/秒" % (b["v"], a["v"], b["v"] - a["v"]))
    _txt(s, W - M - Cm(9.4), Cm(y + 0.55), Cm(9.4), Cm(0.75), cap, 17, th["accent"], bold=True, align=PP_ALIGN.RIGHT)
    _txt(s, W - M - Cm(9.4), Cm(y + 1.40), Cm(9.4), Cm(0.75), d.get("hint", ""), 16, th["ink2"], align=PP_ALIGN.RIGHT)
    return 3.05


def _bar_text(shape, text, size, color):
    tf = shape.text_frame; tf.word_wrap = False
    tf.margin_left = tf.margin_right = Cm(0.1); tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = text
    r.font.size = Pt(size); r.font.name = FONT; r.font.bold = True
    r.font.color.rgb = rgb(color)


def _think(s, th, spec, pg):
    _chrome(s, th, spec)
    _label(s, th, "先想最后一步，再动笔")
    _txt(s, M, Cm(2.9), Cm(28), Cm(1.4), "怎么想", 30, th["ink2"], bold=True)
    body = pg["body"]
    size, _, lines = fit_size(body, 29.8, 26, 5)
    _txt(s, M, Cm(5.4), CW, Cm(6.0), body, size, th["ink"], spacing=1.4)
    top = min(13.0, 5.4 + lines * size * 1.4 * 0.0353 * 1.15 + 1.1)
    _answers(s, th, spec, pg, top)


def _table(s, th, spec, pg):
    _chrome(s, th, spec, pg.get("label", "对照表"))
    _txt(s, M, Cm(2.50), CW, Cm(1.7), pg["title"], 32, th["ink"], bold=True)
    head, rows = pg["head"], pg["rows"]
    n = len(head)
    wtot = CW / 360000.0
    need = []
    for j in range(n):
        raw = max([_tw(str(r[j]), 19) for r in rows] + [_tw(str(head[j]), 19) * 1.06])
        need.append(max(2.0, raw / 28.3465 + 0.55))
    tot = sum(need)
    colw = [c * wtot / tot for c in need]
    top = 4.85
    bottom = 17.20 - (3.1 if pg.get("body") else 0.35)
    for tsize in (20, 19, 18, 17, 16):
        LH = tsize * 1.25 * 0.0353
        hs = [max(1.30, max(_nlines(v, tsize, colw[j] - 0.55) for j, v in enumerate(row)) * LH + 0.55)
              for row in rows]
        hn = max(1, max(_nlines(h, tsize, colw[j] - 0.55) for j, h in enumerate(head)))
        head_h = max(1.30, hn * LH + 0.55)
        if top + head_h + sum(hs) <= bottom or tsize == 16:
            break
    even = max(hs)
    if top + head_h + even * len(rows) <= bottom:
        slack = (bottom - top - head_h - even * len(rows)) / max(1, len(rows))
        hs = [even + min(1.35, slack)] * len(rows)
    else:
        extra = max(0.0, (bottom - top - head_h - sum(hs)) / max(1, len(rows)))
        hs = [h + min(1.1, extra) for h in hs]
    for j, htxt in enumerate(head):
        cell(s, th, M + Cm(sum(colw[:j])), Cm(top), Cm(colw[j]), Cm(head_h), htxt, tsize,
             th["ink"], bold=True, fill=th["accent"], color_fg="FFFFFF")
    yy = top + head_h
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell(s, th, M + Cm(sum(colw[:j])), Cm(yy), Cm(colw[j]), Cm(hs[i]), val, tsize,
                 th["ink"], fill=th["card"] if i % 2 == 0 else th["bg"])
        yy += hs[i]
    if pg.get("body"):
        _txt(s, M, Cm(yy + 0.65), CW, Cm(2.4), pg["body"], 20, th["ink2"], spacing=1.3)


def cell(s, th, x, y, w, h, text, size, color, bold=False, fill=None, color_fg=None):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    sh.fill.solid(); sh.fill.fore_color.rgb = rgb(fill or th["card"])
    sh.line.color.rgb = rgb(th["line"]); sh.line.width = Pt(0.75)
    sh.shadow.inherit = False
    tf = sh.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = Cm(0.2)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = text
    r.font.size = Pt(size); r.font.name = FONT; r.font.bold = bold
    r.font.color.rgb = rgb(color_fg or color)


def _source(s, th, spec, pg):
    _chrome(s, th, spec, pg.get("label", "知识溯源"))
    _txt(s, M, Cm(2.55), CW, Cm(1.7), pg["title"], 32, th["ink"], bold=True)
    cards = pg.get("cards") or []
    n = max(1, len(cards))
    cw = (CW - Cm(0.8) * (n - 1)) / n
    top = Cm(4.75); ch = Cm(7.6)
    for k, c in enumerate(cards):
        x = M + (cw + Cm(0.8)) * k
        sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, top, cw, ch)
        sh.fill.solid(); sh.fill.fore_color.rgb = rgb(th["card"])
        sh.line.color.rgb = rgb(th["line"]); sh.line.width = Pt(1.0)
        sh.shadow.inherit = False
        _txt(s, x + Cm(0.7), top + Cm(0.65), cw - Cm(1.4), Cm(1.0), c[0], 21, th["accent"], bold=True)
        _txt(s, x + Cm(0.7), top + Cm(1.95), cw - Cm(1.4), ch - Cm(2.5), c[1], 18, th["ink2"], spacing=1.35)
    if pg.get("body"):
        _txt(s, M, Cm(12.9), CW, Cm(2.2), pg["body"], 20, th["ink"], spacing=1.35)


def _section(s, th, spec, pg):
    _chrome(s, th, spec, pg.get("label", ""))
    _txt(s, M, Cm(7.0), CW, Cm(1.0), "", 18, th["accent"])
    _txt(s, M, Cm(8.2), CW, Cm(2.4), pg["title"], 40, th["ink"], bold=True)
    _line(s, M, Cm(11.4), Cm(7), th["accent"], Pt(2))
    if pg.get("body"):
        _txt(s, M, Cm(12.2), Cm(26), Cm(2.4), pg["body"], 22, th["ink2"], spacing=1.35)


def _closing(s, th, spec, pg):
    if pg.get("board"):
        _pic(s, pg["board"], 0, 0, W, H)
        items = pg.get("items") or []
        y = 7.90
        for k, t in enumerate(items):
            box = s.shapes.add_textbox(Cm(7.5), Cm(y), Cm(12.9), Cm(2.2))
            tf = box.text_frame; tf.word_wrap = True
            tf.margin_left = tf.margin_right = 0; tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            r1 = p.add_run(); r1.text = "0%d　" % (k + 1)
            r1.font.size = Pt(21); r1.font.name = FONT; r1.font.bold = True
            r1.font.color.rgb = rgb("E8C98A")
            r2 = p.add_run(); r2.text = t
            r2.font.size = Pt(26); r2.font.name = FONT; r2.font.bold = True
            r2.font.color.rgb = rgb("F4F1E4")
            y += 2.45
        return
    if spec.get("img"):
        _pic(s, spec["img"], 0, 0, W, H)
        _veil(s, "FFFFFF", 86000)
    _chrome(s, th, spec)
    _txt(s, M, Cm(4.45), CW, Cm(2.0), pg["title"], 38, th["ink"], bold=True)
    _line(s, M, Cm(6.85), Cm(7), th["accent"], Pt(2))
    items = pg.get("items") or []
    if items:
        y = 7.55
        step = 1.70 if len(items) >= 5 else (2.10 if len(items) == 4 else 2.35)
        for k, t in enumerate(items):
            _txt(s, M, Cm(y + 0.12), Cm(1.8), Cm(1.2), f"0{k + 1}", 20, th["accent"], bold=True)
            _txt(s, M + Cm(2.0), Cm(y), CW - Cm(2.0), Cm(1.55), t, 28, th["ink"], spacing=1.2)
            y += step
    elif pg.get("body"):
        _txt(s, M, Cm(8.2), CW, Cm(3.4), pg["body"], 26, th["ink2"], spacing=1.45)
    if pg.get("foot"):
        _txt(s, M, Cm(16.35), CW, Cm(0.95), pg["foot"], 18, th["ink2"])


def _corner(s, icons, i, y=13.78, wcm=1.9, x=29.95):
    """页脚右下角小贴纸：轮换使用，轻微倾斜，只做趣味不承载信息。"""
    if not icons:
        return
    path = icons[i % len(icons)]
    pic = _pic(s, path, Cm(x), Cm(y), Cm(wcm), Cm(wcm))
    pic.rotation = 8 if i % 2 == 0 else -7
    return pic


def new_deck(spec):
    prs = Presentation()
    prs.slide_width, prs.slide_height = W, H
    th = THEMES[spec.get("theme", "a")]
    blank = prs.slide_layouts[6]
    for pg in spec["pages"]:
        s = prs.slides.add_slide(blank)
        bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H)
        _solid(bg, th["bg"])
        if spec.get("bgtex") and pg.get("imgmode") != "bg" and not pg.get("board") and not (pg["type"] == "cover" and spec.get("poster")):
            _pic(s, spec["bgtex"], 0, 0, W, H)
            _veil(s, "FFFFFF", spec.get("bgveil", 88000))
        for d in (pg.get("deco") or []):
            _pic(s, d["img"], Cm(d["x"]), Cm(d["y"]), Cm(d["w"]), Cm(d.get("h", d["w"] * 0.45)))
        t = pg["type"]
        {"cover": _cover, "example": _example, "table": _table, "think": _think,
         "story": _story, "teach": _teach, "qa": _qa, "task": _task,
         "source": _source, "section": _section, "closing": _closing}[t](s, th, spec, pg)
    return prs


def main():
    spec = json.load(open(sys.argv[1], encoding="utf-8"))
    prs = new_deck(spec)
    prs.save(sys.argv[2])
    print("saved", sys.argv[2], len(spec["pages"]), "pages")


if __name__ == "__main__":
    main()
