# -*- coding: utf-8 -*-
"""Update static TOC page numbers using improved heading page mapping.

Usage: python update_toc.py [rendered.pdf]
"""
import re
import sys
import docx
sys.path.insert(0, r'work')
from page_map import heading_page_map, strip_prefix

DOCX = r'刘杨\刘杨-论文10.17_已修改.docx'
PDF = sys.argv[1] if len(sys.argv) > 1 else r'work\pdf_new\final.pdf'

doc, results = heading_page_map(DOCX, PDF)
head_map = {}
for level, text, page in results:
    head_map.setdefault(text, page)

updated = 0
missing = []
for p in doc.paragraphs:
    if not p.style.name.startswith('toc'):
        continue
    txt = p.text
    if '\t' not in txt:
        continue
    label = txt.split('\t')[0]
    key = strip_prefix(label)
    if key not in head_map or head_map[key] is None:
        missing.append(label)
        continue
    newpage = head_map[key]
    seen_tab = False
    changed = False
    for r in p.runs:
        if '\t' in r.text:
            seen_tab = True
            continue
        if seen_tab and re.fullmatch(r'[IVX]+|\d+', r.text.strip()) and not changed:
            r.text = newpage
            changed = True
    if not changed:
        missing.append(label + ' (no number run)')
    else:
        updated += 1

print('toc updated', updated, 'missing', missing)
doc.save(DOCX)
print('saved')
