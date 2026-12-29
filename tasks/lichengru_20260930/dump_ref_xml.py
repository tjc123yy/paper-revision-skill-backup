# -*- coding: utf-8 -*-
"""Raw XML of the 参考文献 / 致谢 headings and the first two reference entries."""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
import docxlib as D
from lxml import etree

path = r'李诚汝\_备份_终稿第五稿.docx'
z, root, data = D.open_docx(path)
body = root.find(D.qn('body'))


def clean(s):
    import re
    return re.sub(r'\sxmlns:[a-zA-Z0-9]+="[^"]*"', '', s)


targets = []
for i, ch in enumerate(body):
    if ch.tag != D.qn('p'):
        continue
    t = D.get_text(ch).strip()
    if t.startswith('参考文献') or t.startswith('致  谢') or t.startswith('郭林盛') \
            or t.startswith('刘珉彤') or t.startswith('本文选择Thymeleaf'):
        targets.append((i, ch))

for i, ch in targets:
    print('=' * 30, 'body[%d] style=%r' % (i, D.para_style(ch)))
    print(clean(etree.tostring(ch, pretty_print=True).decode('utf-8'))[:3000])
    print()
