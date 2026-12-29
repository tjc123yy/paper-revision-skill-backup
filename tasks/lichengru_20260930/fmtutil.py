# -*- coding: utf-8 -*-
"""李诚汝 论文重建 —— 公共库（格式规范应用、正文编辑工具）

格式基准取自学校《计算机专业毕业设计说明书（表3）写作格式规范》：
  章标题(style 2)  黑体 三号(32) 加粗 居中 单倍行距 段前480 段后360
  一级节标题(3)    黑体 小三(30) 顶左 单倍行距 段前480 段后120
  二级节标题(4)    黑体 四号(28) 顶左 单倍行距 段前240 段后120
  正文             宋体 小四(24) 两端对齐 首行缩进2字符 行距20磅(exact 400) 段前段后0
  图题注           宋体 五号(21) 居中 单倍行距 段前120 段后240
  表题注           宋体 五号(21) 居中 单倍行距 段前120 段后120
  参考文献         宋体 五号(21) 行距16磅(exact 320) 段前段后0
  参考文献标题     黑体 三号(32) 加粗 居中 段前480 段后360
  致谢正文         仿宋 小四(24) 首行缩进2字符 行距20磅(exact 400)

所有取值都在 task.json 的 "format" 段里，代码不硬编码。
"""
import copy
import re

from lxml import etree

import docxlib as D

# rPr / pPr 子元素 schema 顺序
_PPR_ORDER = ('pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr',
              'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd',
              'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
              'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN',
              'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind',
              'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
              'textDirection', 'textAlignment', 'textboxTightWrap',
              'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange')


def pget(p):
    return D.get_or_add(p, 'pPr', _PPR_ORDER)


def set_spacing(pPr, before=None, after=None, line=None, lineRule=None,
                line_rule=None, clear_line=True):
    sp = D.get_or_add(pPr, 'spacing', _PPR_ORDER)
    lr = lineRule if lineRule is not None else line_rule
    if before is not None:
        sp.set(D.qn('before'), str(before))
    if after is not None:
        sp.set(D.qn('after'), str(after))
    if line is not None:
        sp.set(D.qn('line'), str(line))
    if lr is not None:
        sp.set(D.qn('lineRule'), lr)
    elif clear_line:
        for a in ('line', 'lineRule'):
            if sp.get(D.qn(a)) is not None:
                del sp.attrib[D.qn(a)]
    return sp


def set_indent(pPr, first_line=None, first_line_chars=None, left=None,
               left_chars=None, clear_left=True):
    ind = D.get_or_add(pPr, 'ind', _PPR_ORDER)
    for a in ('firstLine', 'firstLineChars'):
        if ind.get(D.qn(a)) is not None:
            del ind.attrib[D.qn(a)]
    if clear_left:
        for a in ('left', 'leftChars', 'hanging', 'hangingChars', 'start',
                  'startChars', 'end', 'endChars', 'right'):
            if ind.get(D.qn(a)) is not None:
                del ind.attrib[D.qn(a)]
    if first_line is not None:
        ind.set(D.qn('firstLine'), str(first_line))
    if first_line_chars is not None:
        ind.set(D.qn('firstLineChars'), str(first_line_chars))
    if left is not None:
        ind.set(D.qn('left'), str(left))
    if left_chars is not None:
        ind.set(D.qn('leftChars'), str(left_chars))
    return ind


def set_jc(pPr, val):
    jc = D.get_or_add(pPr, 'jc', _PPR_ORDER)
    jc.set(D.qn('val'), val)
    return jc


def apply_run_font(r, east_asia, ascii_font=None, size=None, bold=None):
    """只改 rPr 的字体/字号/加粗，不动 run 里的其他东西。"""
    rPr = D.ensure_rPr(r)
    rf = D.get_or_add(rPr, 'rFonts', D._RPR_ORDER)
    if east_asia:
        rf.set(D.qn('eastAsia'), east_asia)
    if ascii_font:
        rf.set(D.qn('ascii'), ascii_font)
        rf.set(D.qn('hAnsi'), ascii_font)
    if size is not None:
        sz = D.get_or_add(rPr, 'sz', D._RPR_ORDER)
        sz.set(D.qn('val'), str(size))
        szcs = D.get_or_add(rPr, 'szCs', D._RPR_ORDER)
        szcs.set(D.qn('val'), str(size))
    if bold is not None:
        b = D.get_or_add(rPr, 'b', D._RPR_ORDER)
        if bold:
            if b.get(D.qn('val')) is not None:
                del b.attrib[D.qn('val')]
        else:
            b.set(D.qn('val'), '0')
    return rPr


def clear_direct_run_font(r):
    rPr = r.find(D.qn('rPr'))
    if rPr is None:
        return
    for tag in ('rFonts', 'sz', 'szCs', 'b', 'bCs', 'color'):
        for el in rPr.findall(D.qn(tag)):
            rPr.remove(el)


def style_rpr_template(p, east_asia, ascii_font, size, bold):
    """返回一个 rPr 模板（从段落 pPr/rPr 或空新建）。"""
    rPr = etree.Element(D.qn('rPr'))
    rf = D._place(rPr, etree.Element(D.qn('rFonts')), D._RPR_ORDER)
    rf.set(D.qn('eastAsia'), east_asia)
    if ascii_font:
        rf.set(D.qn('ascii'), ascii_font)
        rf.set(D.qn('hAnsi'), ascii_font)
    sz = D._place(rPr, etree.Element(D.qn('sz')), D._RPR_ORDER)
    sz.set(D.qn('val'), str(size))
    szcs = D._place(rPr, etree.Element(D.qn('szCs')), D._RPR_ORDER)
    szcs.set(D.qn('val'), str(size))
    if bold:
        D._place(rPr, etree.Element(D.qn('b')), D._RPR_ORDER)
    return rPr


def set_style_paragraph(sroot, style_id, rpr_spec, spacing_spec,
                        jc=None, keep_bold=False):
    """改写 styles.xml 中某个段落样式的 pPr/rPr（用于 TOC 等整类段落）。

    rpr_spec:    {'eastAsia':..,'ascii':..,'sz':..,'bold':bool}
    spacing_spec:{'before':..,'after':..,'line':..,'lineRule':..}
    """
    for st in sroot.iter(D.qn('style')):
        if st.get(D.qn('styleId')) != style_id:
            continue
        pPr = D.get_or_add(st, 'pPr', ('name', 'aliases', 'basedOn', 'next',
                                       'link', 'autoRedefine', 'hidden',
                                       'uiPriority', 'semiHidden', 'unhideWhenUsed',
                                       'qFormat', 'locked', 'personal',
                                       'personalCompose', 'personalReply',
                                       'rsid', 'pPr', 'rPr', 'tblPr', 'trPr',
                                       'tcPr', 'tblStylePr'))
        set_spacing(pPr, **spacing_spec)
        set_indent(pPr, first_line=0, first_line_chars=0, left=0, left_chars=0)
        rPr = st.find(D.qn('rPr'))
        if rPr is None:
            rPr = etree.SubElement(st, D.qn('rPr'))
        rf = D.get_or_add(rPr, 'rFonts', D._RPR_ORDER)
        if rpr_spec.get('eastAsia'):
            rf.set(D.qn('eastAsia'), rpr_spec['eastAsia'])
        if rpr_spec.get('ascii'):
            rf.set(D.qn('ascii'), rpr_spec['ascii'])
            rf.set(D.qn('hAnsi'), rpr_spec['ascii'])
        if rpr_spec.get('sz'):
            sz = D.get_or_add(rPr, 'sz', D._RPR_ORDER)
            sz.set(D.qn('val'), str(rpr_spec['sz']))
            szcs = D.get_or_add(rPr, 'szCs', D._RPR_ORDER)
            szcs.set(D.qn('val'), str(rpr_spec['sz']))
        if rpr_spec.get('bold') and not keep_bold:
            D.get_or_add(rPr, 'b', D._RPR_ORDER)
        return st
    return None


# ---------------------------------------------------------------------------
# 文本替换：只动 w:t 文本节点，绝不清空段落（见技能"陷阱十"）
# ---------------------------------------------------------------------------

GUARD_TAGS = ('drawing', 'pict', 'object', 'bookmarkStart', 'bookmarkEnd',
              'commentRangeStart', 'commentRangeEnd', 'fldChar', 'sectPr')


def paragraph_guard(p):
    """段落里含图片/书签/域/sectPr 时返回命中的标签名，否则 None。

    整段重写这类段落会静默吃掉图片与目录书签，因此重写前必须过这道检查。
    """
    hits = []
    for tag in GUARD_TAGS:
        if p.find('.//' + D.qn(tag)) is not None:
            hits.append(tag)
    return hits


def iter_runs(p):
    """段落里直属的 run（含超链接里的 run 也算，用于改字体）。"""
    out = list(p.findall(D.qn('r')))
    for h in p.findall(D.qn('hyperlink')):
        out.extend(h.findall(D.qn('r')))
    return out


def replace_in_texts(p, old, new):
    """在段落现有 w:t 节点上做字面替换，节点结构不变。返回替换次数。"""
    n = 0
    for t in p.findall('.//' + D.qn('t')):
        if t.text and old in t.text:
            t.text = t.text.replace(old, new)
            n += 1
    return n


def para_plain_text(p):
    return D.get_text(p)
