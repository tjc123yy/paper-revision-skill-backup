# -*- coding: utf-8 -*-
"""Build 刘杨-论文10.17_已修改.docx from the 10.17 source."""
import copy
import re
import sys
import os

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches
from docx.text.paragraph import Paragraph

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import content as C

SRC = r'刘杨\刘杨-论文10.17.docx'
DST = r'刘杨\刘杨-论文10.17_已修改.docx'
ER_PNG = r'work\er_overall.png'

doc = docx.Document(SRC)
paras = list(doc.paragraphs)
print('source paragraphs', len(paras))

# sanity: no tracked changes
body_xml = doc.element.body.xml
assert '<w:ins ' not in body_xml and '<w:del ' not in body_xml, 'tracked changes found'
assert len(paras) == 524, len(paras)


def template_rpr(p):
    for r in p.runs:
        rp = r._element.rPr
        if rp is not None and len(rp) > 0:
            return copy.deepcopy(rp)
    return None


def build_run(text, rpr, sup=False):
    r = OxmlElement('w:r')
    if rpr is not None:
        rp = copy.deepcopy(rpr)
        for va in rp.findall(qn('w:vertAlign')):
            rp.remove(va)
        if sup:
            va = OxmlElement('w:vertAlign')
            va.set(qn('w:val'), 'superscript')
            rp.append(va)
        r.append(rp)
    t = OxmlElement('w:t')
    t.set(qn('xml:space'), 'preserve')
    t.text = text
    r.append(t)
    return r


def add_text_runs(p_el, text, rpr, cites=False):
    parts = re.split(r'(\[\d+\])', text) if cites else [text]
    for part in parts:
        if not part:
            continue
        sup = cites and re.fullmatch(r'\[\d+\]', part) is not None
        p_el.append(build_run(part, rpr, sup=sup))


def set_text(p, text, cites=False):
    rpr = template_rpr(p)
    for child in list(p._p):
        if child.tag in (qn('w:r'), qn('w:hyperlink')):
            p._p.remove(child)
    add_text_runs(p._p, text, rpr, cites)


# ---------------------------------------------------------------- 1. split image+caption paragraphs
merged = []
for p in paras:
    if p._element.findall('.//' + qn('w:drawing')) and p.text.strip().startswith('图'):
        merged.append(p)
print('merged image+caption paragraphs:', len(merged))
for p in merged:
    new_p = OxmlElement('w:p')
    if p._p.pPr is not None:
        new_p.append(copy.deepcopy(p._p.pPr))
    moved = 0
    for child in list(p._p):
        if child.tag == qn('w:r') and not child.findall('.//' + qn('w:drawing')):
            txt = ''.join(t.text or '' for t in child.findall(qn('w:t')))
            if txt.strip():
                new_p.append(copy.deepcopy(child))
                p._p.remove(child)
                moved += 1
    if moved:
        p._p.addnext(new_p)
print('captions split out')

# ---------------------------------------------------------------- 2. rewrite paragraphs
missing = [i for i in list(C.REWRITES) if i >= len(paras)]
assert not missing, missing
for idx, (text, cites) in sorted(C.REWRITES.items()):
    set_text(paras[idx], text, cites)
print('rewrote', len(C.REWRITES), 'paragraphs')

# ---------------------------------------------------------------- 3. delete obsolete paragraphs
assert '第三层' in paras[105].text
paras[105]._p.getparent().remove(paras[105]._p)
# remove two empty spacer paragraphs so that abstract + keywords fit on one page
for idx in (74, 77):
    assert paras[idx].text.strip() == ''
    paras[idx]._p.getparent().remove(paras[idx]._p)
print('deleted P105 and empty spacers P74/P77')

# ---------------------------------------------------------------- 4. renumber citations in P084
for r in paras[84].runs:
    if r.font.superscript and re.fullmatch(r'\[\d+\]', r.text or ''):
        n = int(r.text[1:-1])
        if n in C.REF_RENUMBER:
            r.text = '[%d]' % C.REF_RENUMBER[n]
print('renumbered P084 citations')

# ---------------------------------------------------------------- 5. insert new paragraphs
def make_para(template_p, text, cites=False):
    p_el = OxmlElement('w:p')
    if template_p._p.pPr is not None:
        p_el.append(copy.deepcopy(template_p._p.pPr))
    add_text_runs(p_el, text, template_rpr(template_p), cites)
    return p_el


for anchor_idx, items in C.INSERTS.items():
    if anchor_idx == 165:  # E-R figure block is inserted explicitly below
        continue
    last = paras[anchor_idx]._p
    for text, cites in items:
        el = make_para(paras[anchor_idx], text, cites)
        last.addnext(el)
        last = el
    print('inserted', len(items), 'paragraphs after P%d' % anchor_idx)

# overall E-R figure: lead text + image + caption, after 图4.10 caption (P165)
lead = make_para(paras[163], C.INSERTS[165][0][0], False)
paras[165]._p.addnext(lead)

img_para = doc.add_paragraph()
img_run = img_para.add_run()
img_run.add_picture(ER_PNG, width=Inches(5.7))
img_el = img_para._p
if img_el.pPr is not None:
    img_el.remove(img_el.pPr)
from lxml import etree
img_el.insert(0, copy.deepcopy(paras[164]._p.pPr))
lead.addnext(img_el)

cap_el = OxmlElement('w:p')
cap_el.append(copy.deepcopy(paras[165]._p.pPr))
add_text_runs(cap_el, '图4.11 系统整体E-R图', template_rpr(paras[165]), False)
img_el.addnext(cap_el)
print('inserted overall E-R figure')

# reference entries after [12] (P515)
last = paras[515]._p
ref_paras = []
for t in C.NEW_REFS:
    el = make_para(paras[515], t, False)
    last.addnext(el)
    last = el
    ref_paras.append(el)
print('inserted new references')

# ---------------------------------------------------------------- 6. renumber old references [13]-[20] -> [16]-[23]
for idx in range(516, 524):
    p = paras[idx]
    done = False
    for r in p.runs:
        m = re.search(r'\[(\d+)\]', r.text or '')
        if m:
            n = int(m.group(1))
            if n in C.REF_RENUMBER:
                r.text = (r.text[:m.start()] + '[%d]' % C.REF_RENUMBER[n] + r.text[m.end():])
                done = True
                break
    assert done, 'ref renumber failed at P%d: %s' % (idx, p.text[:40])
print('renumbered reference list')

# ---------------------------------------------------------------- 7. caption fixes (search fresh)
for p in doc.paragraphs:
    t = p.text.strip()
    if t in C.CAPTION_FIX:
        set_text(p, C.CAPTION_FIX[t], False)
        print('caption ->', C.CAPTION_FIX[t])

# ---------------------------------------------------------------- 8. table cell edits
tables = doc.tables
for (ti, ri, ci), text in C.TABLE_EDITS.items():
    cell = tables[ti].rows[ri].cells[ci]
    p = cell.paragraphs[0]
    if p.runs:
        set_text(p, text, False)
    else:
        # fall back: use previous cell's run formatting via plain run
        run = p.add_run(text)
    print('table %d r%d c%d -> %s' % (ti, ri, ci, text[:20]))

doc.save(DST)
print('saved', DST)

# quick re-open sanity
d2 = docx.Document(DST)
print('result paragraphs', len(d2.paragraphs), 'tables', len(d2.tables), 'images', len(d2.inline_shapes))
