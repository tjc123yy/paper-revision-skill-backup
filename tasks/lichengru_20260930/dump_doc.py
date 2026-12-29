# -*- coding: utf-8 -*-
"""Dump thesis structure: every paragraph with index, style, outline level, and text.
Also dumps sectPr locations, tables, and drawings."""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
import docxlib as D
from lxml import etree

path = sys.argv[1]
mode = sys.argv[2] if len(sys.argv) > 2 else 'all'
z, root, data = D.open_docx(path)
style_map = D.read_styles(z)

A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
rels = {}
rroot = etree.fromstring(z.read('word/_rels/document.xml.rels'))
for rel in rroot:
    rels[rel.get('Id')] = rel.get('Target')

def outline(p):
    pPr = p.find(D.qn('pPr'))
    if pPr is None:
        return ''
    ol = pPr.find(D.qn('outlineLvl'))
    return ol.get(D.qn('val')) if ol is not None else ''

def runinfo(p):
    """Return (eastAsia font, size half-points, bold) of first run."""
    for r in p.findall(D.qn('r')):
        rPr = r.find(D.qn('rPr'))
        if rPr is None:
            continue
        rf = rPr.find(D.qn('rFonts'))
        sz = rPr.find(D.qn('sz'))
        b = rPr.find(D.qn('b'))
        return (rf.get(D.qn('eastAsia')) if rf is not None else None,
                sz.get(D.qn('val')) if sz is not None else None,
                (b.get(D.qn('val')) if b is not None else '1') if b is not None else None)
    return (None, None, None)

body = root.find(D.qn('body'))
i = 0
out = []
for child in body:
    if child.tag == D.qn('p'):
        txt = D.get_text(child)
        sid = D.para_style(child)
        ol = outline(child)
        imgs = [rels.get(b.get(R + 'embed')) for b in child.iter(A + 'blip')]
        imgs += ['VML'] * len(list(child.iter(D.qn('pict'))))
        f, sz, b = runinfo(child)
        has_sect = child.find(D.qn('pPr')) is not None and child.find(D.qn('pPr')).find(D.qn('sectPr')) is not None
        tags = []
        if imgs: tags.append('IMG:' + ','.join(str(x) for x in imgs))
        if has_sect: tags.append('SECTPR')
        if child.find('.//' + D.qn('bookmarkStart')) is not None: tags.append('BM')
        if child.find('.//' + D.qn('fldChar')) is not None: tags.append('FLD')
        if child.find('.//' + D.qn('instrText')) is not None: tags.append('INSTR')
        out.append('[%04d] st=%-3s ol=%-2s f=%-12s sz=%-4s b=%-4s | %s%s' % (
            i, sid, ol, f, sz, b, txt[:120], ('  <<' + ' '.join(tags) + '>>') if tags else ''))
        i += 1
    elif child.tag == D.qn('tbl'):
        rows = child.findall(D.qn('tr'))
        first = '|'.join(D.get_text(tc) for tc in rows[0].findall(D.qn('tc'))) if rows else ''
        out.append('[%04d] <TABLE rows=%d> %s' % (i, len(rows), first[:100]))
        i += 1

text = '\n'.join(out)
outpath = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                       'doc_dump_%s.txt' % mode)
with open(outpath, 'w', encoding='utf-8') as fh:
    fh.write(text)
print('paragraphs+tables in body:', i)
print('written:', outpath)
print('total lines:', len(out))
