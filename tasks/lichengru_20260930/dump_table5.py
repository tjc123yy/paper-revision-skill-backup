# -*- coding: utf-8 -*-
"""Dump the raw XML of table 5-1 (用例测试情况) so we can clone it."""
import sys, os, re
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
import docxlib as D
from lxml import etree

path = sys.argv[1]
z, root, data = D.open_docx(path)
body = root.find(D.qn('body'))
tables = [el for el in body if el.tag == D.qn('tbl')]
print('body tables:', len(tables))
t = tables[4]
s = etree.tostring(t, pretty_print=True).decode('utf-8')
s = re.sub(r'\sxmlns:[a-zA-Z0-9]+="[^"]*"', '', s)
print(s)
