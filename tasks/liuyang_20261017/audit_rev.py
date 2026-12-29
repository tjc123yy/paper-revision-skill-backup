# -*- coding: utf-8 -*-
"""Audit the revised document."""
import re
import sys
import docx
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

path = sys.argv[1]
doc = docx.Document(path)
paras = list(doc.paragraphs)

print('paragraphs', len(paras), 'tables', len(doc.tables), 'images', len(doc.inline_shapes))

# ---------- figure <-> reference correspondence
fig_ref_re = re.compile(r'图\s*(\d+)\.(\d+)')
cap_re = re.compile(r'^\s*图\s*(\d+)\.(\d+)\s*(.*)$')

# build order of paragraphs with image flag
order = []
for idx, p in enumerate(paras):
    has_img = bool(p._element.findall('.//' + qn('w:drawing')))
    txt = p.text.strip()
    order.append({'idx': idx, 'img': has_img, 'text': txt})

problems = []
caps = {}
last_ref = None
refs_after_image = []
for pos, item in enumerate(order):
    if item['img']:
        # caption may be same paragraph (should have been split) or next
        m = cap_re.match(item['text'])
        capfig = None
        if m:
            capfig = m.group(1) + '.' + m.group(2)
            problems.append(f'image paragraph still carries caption text: P{item["idx"]} {item["text"][:30]}')
        else:
            nxt = order[pos + 1] if pos + 1 < len(order) else None
            if nxt:
                m2 = cap_re.match(nxt['text'])
                if m2:
                    capfig = m2.group(1) + '.' + m2.group(2)
        if capfig is None:
            problems.append(f'image without caption at P{item["idx"]}')
        else:
            caps.setdefault(capfig, []).append(item['idx'])
            if last_ref != capfig:
                problems.append(f'figure {capfig} image at P{item["idx"]}, but nearest preceding reference is {last_ref}')
    else:
        txt = item['text']
        ms = fig_ref_re.findall(txt)
        if ms:
            m = ms[-1]
            if not cap_re.match(txt):
                last_ref = m[0] + '.' + m[1]

print('captions', len(caps), 'unique', len(set(caps)))
dup = {k: v for k, v in caps.items() if len(v) > 1}
if dup:
    problems.append(f'duplicate captions: {dup}')

# ---------- references in body vs captions
body_text = '\n'.join(p.text for p in paras)
cited_figs = set(f'{a}.{b}' for a, b in fig_ref_re.findall(body_text))
print('figures referenced', len(cited_figs))
print('missing captions:', sorted(cited_figs - set(caps)))
print('uncited captions:', sorted(set(caps) - cited_figs))

# ---------- citations
sup = []
for idx, p in enumerate(paras):
    for r in p.runs:
        if r.font.superscript and re.fullmatch(r'\[\d+\]', r.text or ''):
            sup.append((idx, int(r.text[1:-1])))
nums = [n for _, n in sup]
print('superscript citations', len(sup), 'unique', sorted(set(nums)))
first = []
for n in nums:
    if n not in first:
        first.append(n)
print('first-appearance order ok:', first == list(range(1, len(first) + 1)), first)

# ---------- reference list
refs = []
for p in paras:
    m = re.match(r'^\[(\d+)\]', p.text.strip())
    if m:
        refs.append((int(m.group(1)), p.text.strip()[:50]))
print('reference entries', len(refs), 'numbers ok:', [r[0] for r in refs] == list(range(1, len(refs) + 1)))

# ---------- tables
rows = []
for t in doc.tables:
    rows.append(len(t.rows))
print('table rows', rows)

# ---------- anomalies
bad = []
for idx, p in enumerate(paras):
    t = p.text
    for pat in ['Tomact', 'Public', 'Stringy', 'PageUtilspage', '@ @', '的的', '７', '\u200b', '\u200a']:
        if pat in t:
            bad.append((idx, pat, t[:50]))
print('anomalies', bad[:20])

# ---------- structure
xml = doc.element.body.xml
print('drawings', xml.count('<w:drawing>'), 'tbl', xml.count('<w:tbl>'), 'sectPr', xml.count('<w:sectPr'))
settings = doc.part.package.parts
print('updateFields:', 'updateFields' in doc.settings.element.xml)

# TOC
toc = [p for p in paras if p.style.name.startswith('toc') and p.text.strip()]
heads = [p for p in paras if p.style.name in ('Heading 1', 'Heading 2', 'Heading 3')]
print('toc entries', len(toc), 'headings', len(heads))

if problems:
    print('\nPROBLEMS:')
    for x in problems:
        print(' -', x)
else:
    print('\nNo figure problems.')
