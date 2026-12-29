# -*- coding: utf-8 -*-
"""Dump styles.xml defaults + docDefaults, and count font usage per body region."""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
import docxlib as D
from lxml import etree

path = r'李诚汝\(20260923085506)_李诚汝-基于Springboot的高校二手电子产品拍卖管理系统的设计与实现-终稿第五稿.docx'
z, root, data = D.open_docx(path)
sroot = etree.fromstring(z.read(D.STYLES))

print('=== docDefaults ===')
dd = sroot.find(D.qn('docDefaults'))
if dd is not None:
    print(etree.tostring(dd, pretty_print=True).decode('utf-8'))

print('=== style definitions of interest ===')
for st in sroot.iter(D.qn('style')):
    sid = st.get(D.qn('styleId'))
    nm = st.find(D.qn('name'))
    name = nm.get(D.qn('val')) if nm is not None else ''
    if sid in ('a', '1', '2', '3', '4', '13', '14', '21', '23', 'Normal', 'DefaultParagraphFont'):
        print('--- styleId=%s name=%s type=%s' % (sid, name, st.get(D.qn('type'))))
        print(etree.tostring(st, pretty_print=True).decode('utf-8'))
