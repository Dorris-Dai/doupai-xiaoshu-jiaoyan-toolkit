# -*- coding: utf-8 -*-
"""在 Word（docx）中插入微软公式格式（OMML）的辅助工具。
    用法：from omath import Omml, OMath
    所有数学表达式一律用本模块生成，勿用 ASCII 平铺。"""
from docx.oxml.ns import qn, nsmap
from docx.oxml import OxmlElement
import re

M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'

def _m(tag, attrs=None, text=None):
    el = OxmlElement(tag)
    if attrs:
        for k, v in attrs.items():
            el.set(qn('m:' + k), v)
    if text is not None:
        r = OxmlElement('m:r')
        t = OxmlElement('m:t'); t.text = text
        r.append(t)
        el.append(r)
    return el

def omath_para(runs):
    """runs: 单个 str 或 [ (text, style) ] 或 OMath 元素列表，构造一段 OMML 公式段落。"""
    p = OxmlElement('w:p')
    omp = OxmlElement('m:oMathPara')
    om = OxmlElement('m:oMath')
    om.set(qn('xmlns:m'), M)
    omp.append(om)
    p.append(omp)
    if isinstance(runs, str):
        om.append(_m('m:r', text=runs))
    elif isinstance(runs, list):
        for item in runs:
            if isinstance(item, tuple):
                txt, style = item
                r = OxmlElement('m:r')
                if style:
                    rPr = OxmlElement('m:rPr')
                    b = OxmlElement('m:sty'); b.set(qn('m:val'), 'b'); rPr.append(b)
                    r.append(rPr)
                t = OxmlElement('m:t'); t.text = txt
                r.append(t); om.append(r)
            else:
                om.append(item)
    return p

class OMath:
    """构造 m:oMath 的子元素：分数/上标/下标/根号/普通文本。返回可 append 到 om 的元素。"""

    @staticmethod
    def text(s):
        return _m('m:r', text=s)

    @staticmethod
    def frac(num, den):
        """分数 num/den（num、den 可为 str 或元素）"""
        f2 = OxmlElement('m:f')
        num_node = OxmlElement('m:num'); den_node = OxmlElement('m:den')
        f2.append(num_node); f2.append(den_node)
        def _el(x):
            return x if hasattr(x, 'tag') else _m('m:r', text=str(x))
        num_node.append(_el(num))
        den_node.append(_el(den))
        return f2

    @staticmethod
    def sup(base, exp):
        s = OxmlElement('m:sSup')
        e1 = OxmlElement('m:e'); e2 = OxmlElement('m:sup')
        s.append(e1); s.append(e2)
        def _el(x):
            return x if hasattr(x, 'tag') else _m('m:r', text=str(x))
        e1.append(_el(base)); e2.append(_el(exp))
        return s

    @staticmethod
    def sub(base, idx):
        s = OxmlElement('m:sSub')
        e1 = OxmlElement('m:e'); e2 = OxmlElement('m:sub')
        s.append(e1); s.append(e2)
        def _el(x):
            return x if hasattr(x, 'tag') else _m('m:r', text=str(x))
        e1.append(_el(base)); e2.append(_el(idx))
        return s

    @staticmethod
    def rad(idx, base):
        """根号，idx 为空则为开平方"""
        r = OxmlElement('m:rad')
        deg = OxmlElement('m:deg'); e = OxmlElement('m:e')
        r.append(deg); r.append(e)
        def _el(x):
            return x if hasattr(x, 'tag') else _m('m:r', text=str(x))
        if idx is not None:
            deg.append(_el(idx))
        e.append(_el(base))
        return r


def add_math_to_paragraph(p, expr_elements):
    """把 OMML 公式元素追加进已有段落 p（表达式元素序列）。"""
    om = OxmlElement('m:oMath')
    for e in expr_elements:
        om.append(e)
    p._p.append(om)


def new_math_paragraph(expr_elements):
    """新建一段独立公式段落，expr_elements 为 OMath 元素列表。"""
    p = OxmlElement('w:p')
    om = OxmlElement('m:oMath')
    for e in expr_elements:
        om.append(e)
    p.append(om)
    return p
