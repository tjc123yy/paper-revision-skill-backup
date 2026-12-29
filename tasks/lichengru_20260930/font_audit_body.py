# -*- coding: utf-8 -*-
"""Per-run effective font for real body text (chapter 1..6 only), heading excluded."""
import sys, os, re
from collections import Counter, defaultdict
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
import docxlib as D
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from font_audit import effective, style_rpr, docdef  # noqa

path = sys.argv[1]
z, root, data = D.open_docx(path)

body = root.find(D.qn('body'))
children = list(body)

# locate 正文 start: the heading1 paragraph that is NOT a TOC entry (style 21/23/14)
start = None
for i, ch in enumerate(children):
    if ch.tag != D.qn('p'):
        continue
    sid = D.para_style(ch)
    t = D.get_text(ch).strip()
    if sid == '2' and t.startswith('绪言'):
        start = i
end = None
for i, ch in enumerate(children):
    if ch.tag != D.qn('p'):
        continue
    if D.get_text(ch).strip().startswith('参考文献') and D.para_style(ch) != '21':
        end = i
        break
print('正文区间 body-child indices: %s .. %s' % (start, end))

HEAD = {'2', '3', '4'}
CAP = re.compile(r'^(图|表)\s*[0-9]')
stats = Counter()
offenders = []
for i in range(start, end):
    ch = children[i]
    if ch.tag != D.qn('p'):
        continue
    txt = D.get_text(ch).strip()
    if not txt:
        continue
    sid = D.para_style(ch)
    if sid in HEAD or CAP.match(txt):
        continue
    for r in ch.findall(D.qn('r')):
        rt = ''.join(t.text or '' for t in r.findall(D.qn('t')))
        if not rt.strip():
            continue
        e = effective(ch, r)
        stats[(e.get('font_eastAsia'), e.get('font_ascii'), e.get('sz'))] += 1
        if e.get('font_eastAsia') != '宋体' or e.get('sz') != '24':
            offenders.append((i, sid, e.get('font_eastAsia'), e.get('font_ascii'),
                              e.get('sz'), rt[:40]))
# also count runs with NO explicit font at all in rPr
noexplicit = 0
explicit = 0
for i in range(start, end):
    ch = children[i]
    if ch.tag != D.qn('p'):
        continue
    sid = D.para_style(ch)
    if sid in HEAD:
        continue
    for r in ch.findall(D.qn('r')):
        rt = ''.join(t.text or '' for t in r.findall(D.qn('t')))
        if not rt.strip():
            continue
        rPr = r.find(D.qn('rPr'))
        rf = rPr.find(D.qn('rFonts')) if rPr is not None else None
        if rf is not None and (rf.get(D.qn('eastAsia')) or rf.get(D.qn('ascii'))):
            explicit += 1
        else:
            noexplicit += 1

print('=== 正文 run 有效字体分布 ===')
for k, v in stats.most_common(20):
    print('  eastAsia=%-10s ascii=%-18s sz=%-5s %d' % (k[0], k[1], k[2], v))
print('explicit rFonts runs=%d  no-explicit-rFonts runs=%d' % (explicit, noexplicit))
print('=== 正文中有效字体不是 宋体/24 的 run 数: %d ===' % len(offenders))
for row in offenders[:40]:
    print('   [%04d] st=%-3s ea=%-8s asc=%-16s sz=%-5s | %s' % row)
