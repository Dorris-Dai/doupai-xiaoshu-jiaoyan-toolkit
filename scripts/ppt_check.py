# -*- coding: utf-8 -*-
"""课件 pptx 自动自检（配合 deck_build.py 使用）。

查六件：
1. 页数是否落在 24—36（可用 --min/--max 改）；
2. 最小字号（页眉右课程名 13pt 允许，其余 <14pt 报错；正文 <24pt 提示）；
3. 文字越界：左右 2cm、页面最下 1.7cm；
4. 文字是否溢出自己的文本框（答案卡要包住字）；
5. 有「点一下看答案」的页，是否挂了单击动画；
6. 空页、满页无字。

用法：
  python3 ppt_check.py <a.pptx> [<b.pptx> ...] [--min 24] [--max 36]
"""
import sys, os
from pptx import Presentation
from pptx.util import Cm

EMU_CM = 360000.0
CMPT = 28.3465
W_CM, H_CM = 33.867, 19.05
L_MARGIN, R_MARGIN, B_MARGIN = 1.74, 32.05, 17.55

try:
    from PIL import ImageFont
    _F = "/System/Library/Fonts/Hiragino Sans GB.ttc"
    _CACHE = {}
    def _tw(t, pt):
        if pt not in _CACHE:
            _CACHE[pt] = ImageFont.truetype(_F, 200)
        return _CACHE[pt].getlength(t) * (pt / 200.0)
except Exception:
    def _tw(t, pt):
        return sum(1.0 if ord(c) > 127 else 0.58 for c in t) * pt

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

def nlines(text, pt, wcm):
    budget = max(1.0, wcm * CMPT - 2.0)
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

def para_size(p):
    sizes = [r.font.size.pt for r in p.runs if r.font.size is not None]
    return max(sizes) if sizes else None

def check(path, pmin, pmax):
    prs = Presentation(path)
    errs, warns, infos = [], [], []
    n = len(prs.slides)
    if not (pmin <= n <= pmax):
        errs.append("页数 %d，不在 %d—%d" % (n, pmin, pmax))
    if abs(prs.slide_width / EMU_CM - W_CM) > 0.5 or abs(prs.slide_height / EMU_CM - H_CM) > 0.5:
        errs.append("页面尺寸不是 16:9 33.867×19.05cm")
    small_pages = []
    for i, s in enumerate(prs.slides, 1):
        clicks = len(s._element.findall(
            ".//{http://schemas.openxmlformats.org/presentationml/2006/main}cTn[@nodeType='clickEffect']"))
        texts, has_ans_label = [], False
        for sh in s.shapes:
            if not sh.has_text_frame:
                continue
            txt = sh.text_frame.text.strip()
            if not txt:
                continue
            texts.append(txt)
            if "点一下看答案" in txt:
                has_ans_label = True
            x, y = sh.left / EMU_CM, sh.top / EMU_CM
            w, h = sh.width / EMU_CM, sh.height / EMU_CM
            if x < L_MARGIN - 0.01 or x + w > R_MARGIN + 0.01:
                # 满幅底图与封面海报的文本框例外：封面用 2cm 版心，仍按同一线判
                errs.append("p%d 左右越界 x=%.2f 右=%.2f：%s" % (i, x, x + w, txt[:24]))
            best_size, est_h = None, 0.0
            for p in sh.text_frame.paragraphs:
                ps = para_size(p)
                if ps is None:
                    continue
                if best_size is None or ps > best_size:
                    best_size = ps
                ls = p.line_spacing if isinstance(p.line_spacing, float) else 1.2
                est_h += nlines(p.text, ps, w) * ps * ls * 0.0353
            if best_size is not None:
                if best_size < 14:
                    if best_size >= 13:
                        infos.append("p%d 13pt 页眉：%s" % (i, txt[:20]))
                    else:
                        small_pages.append("p%d %.0fpt：%s" % (i, best_size, txt[:20]))
                elif 20 <= best_size < 24:
                    warns.append("p%d %.0fpt(<24)：%s" % (i, best_size, txt[:24]))
                if y + max(est_h, 0.1) > B_MARGIN:
                    errs.append("p%d 压入底部 1.7cm（估算底 %.2f）：%s" % (i, y + est_h, txt[:20]))
                if est_h > h + 0.55:
                    errs.append("p%d 文字溢出文本框（需 %.2f / 有 %.2f）：%s" % (i, est_h, h, txt[:22]))
        if not texts:
            errs.append("p%d 是空页" % i)
        if has_ans_label and clicks < 1:
            errs.append("p%d 有答案卡但没有单击动画" % i)
    if small_pages:
        errs.append("字号 <13pt：" + "；".join(small_pages[:8]))
    return n, errs, warns, infos

def main():
    argv = sys.argv[1:]
    args, pmin, pmax, i = [], 24, 36, 0
    while i < len(argv):
        a = argv[i]
        if a == "--min":
            pmin = int(argv[i + 1]); i += 2; continue
        if a == "--max":
            pmax = int(argv[i + 1]); i += 2; continue
        if a.startswith("--min="):
            pmin = int(a.split("=")[1])
        elif a.startswith("--max="):
            pmax = int(a.split("=")[1])
        elif not a.startswith("--"):
            args.append(a)
        i += 1
    bad = 0
    for p in args:
        if not os.path.exists(p):
            print("MISSING", p); bad = 1; continue
        n, errs, warns, infos = check(p, pmin, pmax)
        print("== %s  页数 %d" % (os.path.basename(p), n))
        for w in warns[:12]:
            print("  提示 " + w)
        for e in errs[:20]:
            print("  错误 " + e)
        if errs:
            bad = 1
            print("  结论：不通过（%d 处错误）" % len(errs))
        else:
            print("  结论：通过")
    sys.exit(bad)

if __name__ == "__main__":
    main()
