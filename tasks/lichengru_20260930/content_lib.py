# -*- coding: utf-8 -*-
"""李诚汝 论文 —— 第 3 步：内容增补 + 上标引用 + 参考文献替换 / 新增插图。

老师批注要求"再丰富添加一点内容"（字数与上一稿相同），所以本步同时做五件事：

  A. 新增"1.6 研究内容与研究方法"及其研究技术路线图（图1-1）
     —— 对应批注②"论文格式要求里好像需要绘制论文结构图"
  B. 正文各章增补内容
     —— 对应批注⑥"再丰富添加一点内容"
  C. 把正文里 15 处空角标 [] 换成真实上标编号
     —— 对应批注⑤"正式公开发表的文献不用做注脚引用，文内加角标就行"
  D. 替换文后参考文献为近 5 年（2021 年起）真实文献
  E. 第 5 章补"测试环境 / 测试方法 / 性能测试"，并新增测试结果表

引用标记约定：文中写 {{n}}，由本脚本转成上标 run（docxlib.add_text_runs 的 Q 占位符）。
"""
import copy
import json
import os
import re
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import docxlib as D
from lxml import etree
import fmtutil as F

Q = D.Q


# ---------------------------------------------------------------------------
# 段落工厂：克隆模板段落的 pPr / rPr，保证新段落与全文格式一致
# ---------------------------------------------------------------------------

class ParaFactory(object):
    def __init__(self, children, fmt):
        self.fmt = fmt
        self.tpl_body = None
        self.tpl_h = {}
        self.tpl_cap = None
        self._scan(children)

    def _scan(self, children):
        for el in children:
            if el.tag != D.qn('p'):
                continue
            sid = D.para_style(el)
            t = D.get_text(el).strip()
            if sid in ('2', '3', '4') and t and sid not in self.tpl_h:
                self.tpl_h[sid] = el
            elif not sid and t and self.tpl_body is None and len(t) > 40 \
                    and not t.startswith('图') and not t.startswith('表') \
                    and not t.startswith('['):
                self.tpl_body = el
            elif not sid and t and re.match(r'^(图|表)\s*[0-9]', t) \
                    and self.tpl_cap is None:
                self.tpl_cap = el

    def _new_from(self, tpl, text, rpr_spec, spacing=None, indent=None, jc=None):
        p = etree.Element(D.qn('p'))
        src_pPr = tpl.find(D.qn('pPr')) if tpl is not None else None
        if src_pPr is not None:
            pPr = copy_pPr(src_pPr)
        else:
            pPr = etree.Element(D.qn('pPr'))
        p.append(pPr)
        # 去掉模板里可能存在的 rPr（段落标记属性），避免影响
        for rp in pPr.findall(D.qn('rPr')):
            pPr.remove(rp)
        if spacing:
            F.set_spacing(pPr, **spacing)
        if indent is not None:
            F.set_indent(pPr, **indent)
        if jc:
            F.set_jc(pPr, jc)
        # 文本
        rpr = F.style_rpr_template(p, rpr_spec['eastAsia'], rpr_spec.get('ascii'),
                                   rpr_spec['sz'], rpr_spec.get('bold', False))
        r = etree.SubElement(p, D.qn('r'))
        r.append(copy.deepcopy(rpr))
        D.add_text_runs(p, text, rpr)
        return p

    def body(self, text):
        f = self.fmt['body']
        return self._new_from(self.tpl_body, text,
                              {'eastAsia': f['eastAsia'], 'ascii': f['ascii'],
                               'sz': f['sz']},
                              spacing={'before': 0, 'after': 0, 'line': f['line'],
                                       'lineRule': f['lineRule']},
                              indent={'first_line': f['firstLine'],
                                      'first_line_chars': f['firstLineChars']},
                              jc=f['jc'])

    def h1(self, text):
        f = self.fmt['h1']
        return self._new_from(self.tpl_h.get('3'), text,
                              {'eastAsia': f['eastAsia'], 'ascii': f['ascii'],
                               'sz': f['sz'], 'bold': True},
                              spacing={'before': f['before'], 'after': f['after'],
                                       'line': f['line'], 'lineRule': f['lineRule']},
                              indent={'first_line': 0, 'first_line_chars': 0},
                              jc=f['jc'])

    def h2(self, text):
        f = self.fmt['h2']
        return self._new_from(self.tpl_h.get('4'), text,
                              {'eastAsia': f['eastAsia'], 'ascii': f['ascii'],
                               'sz': f['sz'], 'bold': True},
                              spacing={'before': f['before'], 'after': f['after'],
                                       'line': f['line'], 'lineRule': f['lineRule']},
                              indent={'first_line': 0, 'first_line_chars': 0},
                              jc=f['jc'])

    def figcap(self, text):
        f = self.fmt['captionFigure']
        return self._new_from(self.tpl_cap, text,
                              {'eastAsia': f['eastAsia'], 'ascii': f['ascii'],
                               'sz': f['sz']},
                              spacing={'before': f['before'], 'after': f['after'],
                                       'line': f['line'], 'lineRule': f['lineRule']},
                              indent={'first_line': 0, 'first_line_chars': 0},
                              jc=f['jc'])

    def tbcap(self, text):
        f = self.fmt['captionTable']
        return self._new_from(self.tpl_cap, text,
                              {'eastAsia': f['eastAsia'], 'ascii': f['ascii'],
                               'sz': f['sz']},
                              spacing={'before': f['before'], 'after': f['after'],
                                       'line': f['line'], 'lineRule': f['lineRule']},
                              indent={'first_line': 0, 'first_line_chars': 0},
                              jc=f['jc'])

    def empty(self):
        """给图片占位的空正文段（图片之后单独插入 drawing）。"""
        f = self.fmt['body']
        return self._new_from(self.tpl_body, '',
                              {'eastAsia': f['eastAsia'], 'ascii': f['ascii'],
                               'sz': f['sz']},
                              spacing={'before': 0, 'after': 0, 'line': f['line'],
                                       'lineRule': f['lineRule']},
                              indent={'first_line': 0, 'first_line_chars': 0},
                              jc='center')


def copy_pPr(pPr):
    """复制 pPr，但去掉 sectPr（分节符不能被复制）。"""
    new = copy.deepcopy(pPr)
    for sp in new.findall(D.qn('sectPr')):
        new.remove(sp)
    for rp in new.findall(D.qn('rPr')):
        new.remove(rp)
    return new


# ---------------------------------------------------------------------------
# 表格：克隆既有行来新增行，保留全部单元格格式与边框
# ---------------------------------------------------------------------------

def set_cell_text(tc, text):
    """把单元格里的文字换掉，但保留第一个 run 的 rPr 与段落 pPr。

    只动 w:t 文本节点：删掉多余 run、保留第一个 run 的格式。
    """
    ps = tc.findall(D.qn('p'))
    if not ps:
        return
    p = ps[0]
    runs = p.findall(D.qn('r'))
    if not runs:
        D.append_run(p, text)
        return
    keep = runs[0]
    for r in runs[1:]:
        p.remove(r)
    for t in list(keep.findall(D.qn('t'))):
        keep.remove(t)
    t = etree.SubElement(keep, D.qn('t'))
    t.text = text
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')


def clone_row(prototype, values, bottom_border=None, header=False):
    """以 prototype 行为模板生成新行，写入 values，可覆盖底边框。

    bottom_border: None 表示不动；'single'/'nil' 覆盖每个 tcBorders/bottom 的 val。
    """
    tr = copy.deepcopy(prototype)
    for trPr in tr.findall(D.qn('trPr')):
        if header:
            if trPr.find(D.qn('tblHeader')) is None:
                etree.SubElement(trPr, D.qn('tblHeader'))
        else:
            for h in trPr.findall(D.qn('tblHeader')):
                trPr.remove(h)
    tcs = tr.findall(D.qn('tc'))
    for tc, v in zip(tcs, values):
        set_cell_text(tc, v)
        if bottom_border is not None:
            tcPr = tc.find(D.qn('tcPr'))
            if tcPr is not None:
                tb = tcPr.find(D.qn('tcBorders'))
                if tb is not None:
                    bot = tb.find(D.qn('bottom'))
                    if bot is None:
                        bot = etree.SubElement(tb, D.qn('bottom'))
                    if bottom_border == 'single':
                        bot.set(D.qn('val'), 'single')
                        bot.set(D.qn('sz'), '4')
                        bot.set(D.qn('color'), '000000')
                        bot.set(D.qn('space'), '0')
                    else:
                        bot.set(D.qn('val'), bottom_border)
    return tr
