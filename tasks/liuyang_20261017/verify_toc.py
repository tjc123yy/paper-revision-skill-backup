# -*- coding: utf-8 -*-
"""Verify TOC numbers against rendered PDF using line-based heading mapping."""
import re
import sys
sys.path.insert(0, r'work')
from page_map import heading_page_map, strip_prefix

DOCX = r'刘杨\刘杨-论文10.17_已修改.docx'
PDF = r'work\pdf_new\final2.pdf'
doc, results = heading_page_map(DOCX, PDF, verbose=True)
head_map = {}
for level, text, page in results:
    head_map.setdefault(text, page)

bad = 0
n = 0
for p in doc.paragraphs:
    if not p.style.name.startswith('toc'):
        continue
    txt = p.text
    if '\t' not in txt:
        continue
    n += 1
    label, num = txt.split('\t')[0], txt.split('\t')[-1].strip()
    key = strip_prefix(label)
    exp = head_map.get(key)
    if exp is None:
        print('MISSING HEAD', label)
        bad += 1
    elif num != exp:
        print('MISMATCH', label, 'toc=', num, 'actual=', exp)
        bad += 1
print('toc entries', n, 'mismatches', bad)
