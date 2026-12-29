# -*- coding: utf-8 -*-
"""Full text dump of a docx including tables, in document order."""
import sys, os, zipfile
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

def qn(t):
    return '{%s}%s' % (W, t)

def get_text(el):
    return ''.join(t.text or '' for t in el.iter(qn('t')))

path = sys.argv[1]
z = zipfile.ZipFile(path)
root = etree.fromstring(z.read('word/document.xml'))
body = root.find(qn('body'))
out = []
i = 0
for child in body:
    if child.tag == qn('p'):
        out.append(get_text(child))
    elif child.tag == qn('tbl'):
        out.append('<<TABLE>>')
        for tr in child.findall(qn('tr')):
            cells = [get_text(tc).replace('\n', ' ').strip()
                     for tc in tr.findall(qn('tc'))]
            out.append('  | ' + ' | '.join(cells))
        out.append('<<END TABLE>>')
    i += 1

txt = '\n'.join(out)
op = sys.argv[2] if len(sys.argv) > 2 else path + '.txt'
with open(op, 'w', encoding='utf-8') as f:
    f.write(txt)
print('blocks:', i, 'chars:', len(txt))
print('written:', op)
