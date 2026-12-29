# -*- coding: utf-8 -*-
"""Extract the exact paragraph/run formatting used by the school's format-spec
document for each role (chapter title, L1/L2 heading, body, caption, reference).
This is the authoritative byte-level basis for the reformatting step."""
import sys, os, re
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
import docxlib as D
from lxml import etree

path = r'王寒露\_work\tpl\计算机专业毕业设计说明书（表3）写作格式规范.docx'
z, root, data = D.open_docx(path)
sroot = etree.fromstring(z.read(D.STYLES))


def clean(s):
    return re.sub(r'\sxmlns:[a-zA-Z0-9]+="[^"]*"', '', s)


print('===== styles.xml: Normal / heading 1..4 =====')
for st in sroot.iter(D.qn('style')):
    sid = st.get(D.qn('styleId'))
    nm = st.find(D.qn('name'))
    name = (nm.get(D.qn('val')) if nm is not None else '')
    if name.lower() in ('normal', 'heading 1', 'heading 2', 'heading 3', 'heading 4',
                        'toc 1', 'toc 2', 'toc 3'):
        print('--- styleId=%r name=%r' % (sid, name))
        print(clean(etree.tostring(st, pretty_print=True).decode('utf-8')))

print()
print('===== representative paragraphs =====')
body = root.find(D.qn('body'))
PATTERNS = [
    ('chapter', re.compile(r'^第\s*\d+\s*章')),
    ('l1', re.compile(r'^\d+\.\d+\s+\S')),
    ('l2', re.compile(r'^\d+\.\d+\.\d+\s+\S')),
    ('body', re.compile(r'^段落文字')),
    ('figure-caption', re.compile(r'^图\s*\d')),
    ('table-caption', re.compile(r'^表\s*\d')),
    ('ref-heading', re.compile(r'^参考文献$')),
    ('ref-entry', re.compile(r'^\[\d+\]')),
]
found = {}
for i, ch in enumerate(body):
    if ch.tag != D.qn('p'):
        continue
    t = D.get_text(ch).strip()
    for role, pat in PATTERNS:
        if role in found:
            continue
        if pat.match(t):
            found[role] = (i, ch, t)
for role, _ in PATTERNS:
    if role not in found:
        print('--- %s : NOT FOUND' % role)
        continue
    i, ch, t = found[role]
    print('--- %s  (body[%d]) text=%r' % (role, i, t[:50]))
    print(clean(etree.tostring(ch, pretty_print=True).decode('utf-8'))[:2200])
    print()
