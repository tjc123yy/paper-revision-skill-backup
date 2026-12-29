# -*- coding: utf-8 -*-
"""Inspect numbering.xml + raw XML of representative headings."""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
import docxlib as D
from lxml import etree

path = r'李诚汝\_备份_终稿第五稿.docx'
z, root, data = D.open_docx(path)

print('=== numbering.xml ===')
if 'word/numbering.xml' in z.namelist():
    nroot = etree.fromstring(z.read('word/numbering.xml'))
    for num in nroot.iter(D.qn('num')):
        print(' num id=%s abstractNumId=%s' % (num.get(D.qn('numId')),
              num.find(D.qn('abstractNumId')).get(D.qn('val'))))
    for an in nroot.iter(D.qn('abstractNum')):
        aid = an.get(D.qn('abstractNumId'))
        print(' abstractNum %s' % aid)
        for lvl in an.findall(D.qn('lvl')):
            ilvl = lvl.get(D.qn('ilvl'))
            fmt = lvl.find(D.qn('numFmt'))
            txt = lvl.find(D.qn('lvlText'))
            st = lvl.find(D.qn('start'))
            print('    ilvl=%s fmt=%s text=%r start=%s' % (
                ilvl, fmt.get(D.qn('val')) if fmt is not None else None,
                txt.get(D.qn('val')) if txt is not None else None,
                st.get(D.qn('val')) if st is not None else None))
else:
    print('  (no numbering.xml)')

print()
print('=== raw XML of chapter/heading paragraphs ===')
targets = ('绪言', '课题研究背景', '软件环境', '参考文献', '致  谢')
seen = set()
for p in root.iter(D.qn('p')):
    t = D.get_text(p).strip()
    if t in targets and t not in seen:
        seen.add(t)
        if D.para_style(p) == '21':
            continue
        print('--- %r style=%s' % (t, D.para_style(p)))
        s = etree.tostring(p, pretty_print=True).decode('utf-8')
        s = s.replace(' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"', '')
        print(s[:2000])
