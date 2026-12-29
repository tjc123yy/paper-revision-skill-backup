# -*- coding: utf-8 -*-
"""Dump body structure (p and tbl interleaved) with numbering info for a docx."""
import sys, os, re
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
    if i < lo or i > hi:
        continue
    if el.tag == D.qn('tbl'):
        rows = el.findall(D.qn('tr'))
        first = '|'.join(D.get_text(tc) for tc in rows[0].findall(D.qn('tc'))) if rows else ''
        print('[%04d] <TABLE rows=%d> %s' % (i, len(rows), first[:70]))
        continue
    if el.tag != D.qn('p'):
        print('[%04d] <%s>' % (i, etree.QName(el).localname))
        continue
    txt = D.get_text(el)
    imgs = [rels.get(b.get(R + 'embed')) for b in el.iter(A + 'blip')]
    pPr = el.find(D.qn('pPr'))
    np = pPr.find(D.qn('numPr')) if pPr is not None else None
    num = ''
    if np is not None:
        il = np.find(D.qn('ilvl'))
        ni = np.find(D.qn('numId'))
        num = 'ilvl=%s numId=%s' % (il.get(D.qn('val')) if il is not None else '?',
                                    ni.get(D.qn('val')) if ni is not None else '?')
    tag = ('  <<IMG %s>>' % imgs) if imgs else ''
    print('[%04d] st=%-3s %-16s | %s%s' % (i, D.para_style(el), num, txt[:96], tag))
