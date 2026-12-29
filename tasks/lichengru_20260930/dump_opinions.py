# -*- coding: utf-8 -*-
"""Dump the opinion docx: paragraphs in document order, noting embedded images."""
import sys, os, zipfile
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
import docxlib as D
from lxml import etree

path = sys.argv[1]
z, root, data = D.open_docx(path)

# map rId -> media target
rels = {}
rroot = etree.fromstring(z.read('word/_rels/document.xml.rels'))
for rel in rroot:
    rels[rel.get('Id')] = rel.get('Target')

body = root.find(D.qn('body'))
i = 0
for child in body:
    if child.tag == D.qn('p'):
        txt = D.get_text(child)
        imgs = []
        for blip in child.iter('{http://schemas.openxmlformats.org/drawingml/2006/main}blip'):
            rid = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
            imgs.append((rid, rels.get(rid)))
        for pict in child.iter(D.qn('pict')):
            imgs.append(('vml', ''))
        style = D.para_style(child)
        marker = ('  <<IMG %s>>' % imgs) if imgs else ''
        print('[%03d] style=%-4s | %s%s' % (i, style, txt, marker))
        i += 1
    elif child.tag == D.qn('tbl'):
        print('[%03d] <TABLE>' % i)
        i += 1
