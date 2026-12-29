# -*- coding: utf-8 -*-
"""Dump the body element sequence (p + tbl) around chapter 5 for anchor planning."""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
import docxlib as D
from lxml import etree

path = sys.argv[1]
lo = int(sys.argv[2]) if len(sys.argv) > 2 else 0
hi = int(sys.argv[3]) if len(sys.argv) > 3 else 10 ** 9
z, root, data = D.open_docx(path)
body = root.find(D.qn('body'))
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
rels = {}
for rel in etree.fromstring(z.read('word/_rels/document.xml.rels')):
    rels[rel.get('Id')] = rel.get('Target')

for i, el in enumerate(body):
    if not (lo <= i <= hi):
        continue
    if el.tag == D.qn('tbl'):
        rows = el.findall(D.qn('tr'))
        first = '|'.join(D.get_text(tc) for tc in rows[0].findall(D.qn('tc'))) if rows else ''
        # drawings inside table?
        nd = len(list(el.iter(D.qn('drawing'))))
        print('[%04d] <TBL rows=%d drawings=%d> %s' % (i, len(rows), nd, first[:60]))
        continue
    if el.tag != D.qn('p'):
        print('[%04d] <%s>' % (i, etree.QName(el).localname))
        continue
    txt = D.get_text(el)
    imgs = [rels.get(b.get(R + 'embed')) for b in el.iter(A + 'blip')]
    tag = ('  <<IMG %s>>' % imgs) if imgs else ''
    print('[%04d] %s%s' % (i, txt[:110], tag))
