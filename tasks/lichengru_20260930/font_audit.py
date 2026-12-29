# -*- coding: utf-8 -*-
"""Resolve the EFFECTIVE eastAsia font / size / bold for every run in the thesis,
walking:  rPr -> pStyle -> basedOn chain -> docDefaults.

Also reports, for each body paragraph, whether the effective CJK font is 宋体
and effective size is 24 half-points (小四), which is the teacher's requirement.
"""
import sys, os, re, json
from collections import Counter, defaultdict
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
import docxlib as D
from lxml import etree

path = sys.argv[1]
z, root, data = D.open_docx(path)
sroot = etree.fromstring(z.read(D.STYLES))

# ---- build style property tables ----
styles = {}
for st in sroot.iter(D.qn('style')):
    sid = st.get(D.qn('styleId'))
    styles[sid] = st

def style_rpr(sid, seen=None):
    """Merged rPr dict for a style id, walking basedOn (child wins)."""
    seen = seen or set()
    if sid in seen or sid not in styles:
        return {}
    seen.add(sid)
    st = styles[sid]
    out = {}
    base = st.find(D.qn('basedOn'))
    if base is not None:
        out.update(style_rpr(base.get(D.qn('val')), seen))
    rPr = st.find(D.qn('rPr'))
    if rPr is not None:
        out.update(parse_rpr(rPr))
    return out

def parse_rpr(rPr):
    out = {}
    rf = rPr.find(D.qn('rFonts'))
    if rf is not None:
        for a in ('eastAsia', 'ascii', 'hAnsi'):
            v = rf.get(D.qn(a))
            if v:
                out['font_' + a] = v
    sz = rPr.find(D.qn('sz'))
    if sz is not None:
        out['sz'] = sz.get(D.qn('val'))
    b = rPr.find(D.qn('b'))
    if b is not None:
        out['b'] = b.get(D.qn('val')) or '1'
    return out

docdef = {}
dd = sroot.find(D.qn('docDefaults'))
if dd is not None:
    rp = dd.find(D.qn('rPrDefault'))
    if rp is not None:
        r = rp.find(D.qn('rPr'))
        if r is not None:
            docdef = parse_rpr(r)

def effective(p, r):
    """Effective rPr dict for run r in paragraph p."""
    eff = dict(docdef)
    sid = D.para_style(p)
    if sid:
        eff.update(style_rpr(sid))
    rPr = r.find(D.qn('rPr'))
    if rPr is not None:
        eff.update(parse_rpr(rPr))
    return eff

# ---- walk body ----
body = root.find(D.qn('body'))
rows = []
for idx, child in enumerate(body):
    if child.tag != D.qn('p'):
        continue
    txt = D.get_text(child).strip()
    if not txt:
        continue
    sid = D.para_style(child)
    for r in child.findall(D.qn('r')):
        rt = ''.join(t.text or '' for t in r.findall(D.qn('t')))
        if not rt.strip():
            continue
        eff = effective(child, r)
        rows.append({
            'idx': idx, 'style': sid, 'text': rt[:24],
            'ea': eff.get('font_eastAsia'), 'ascii': eff.get('font_ascii'),
            'sz': eff.get('sz'), 'b': eff.get('b'),
        })

print('total runs with visible text in body:', len(rows))
c = Counter((r['ea'], r['sz']) for r in rows)
print('=== effective (eastAsia, sz) top 25 ===')
for k, v in c.most_common(25):
    print('  eastAsia=%-12s sz=%-5s %d' % (k[0], k[1], v))

# Region = chapter determined by preceding heading 1 (style 2)
print('=== chapter regions ===')
cur = '(front matter)'
region_stats = defaultdict(Counter)
chapter_of = {}
for idx, child in enumerate(body):
    if child.tag != D.qn('p'):
        continue
    sid = D.para_style(child)
    if sid == '2' and D.get_text(child).strip():
        m = re.match(r'^\s*(\d+)', D.get_text(child).strip())
        cur = m.group(1) if m else D.get_text(child).strip()[:12]
    chapter_of[idx] = cur

for r in rows:
    region_stats[chapter_of.get(r['idx'], '?')][(r['ea'], r['sz'])] += 1

for ch in sorted(region_stats):
    tot = sum(region_stats[ch].values())
    top = region_stats[ch].most_common(4)
    print('  章 %-14s runs=%-5d %s' % (ch, tot, ' | '.join(
        '%s/%s:%d' % (k[0], k[1], v) for k, v in top)))

# body text (非标题、非题注) that is not 宋体 24
BAD = []
HEAD_STYLES = {'2', '3', '4'}
CAP = re.compile(r'^(图|表)\s*[0-9]')
for idx, child in enumerate(body):
    if child.tag != D.qn('p'):
        continue
    txt = D.get_text(child).strip()
    if not txt:
        continue
    sid = D.para_style(child)
    if sid in HEAD_STYLES:
        continue
    if CAP.match(txt):
        continue
    if len(txt) < 25:      # skip short structural lines
        continue
    for r in child.findall(D.qn('r')):
        rt = ''.join(t.text or '' for t in r.findall(D.qn('t')))
        if not rt.strip():
            continue
        eff = effective(child, r)
        if eff.get('font_eastAsia') != '宋体' or eff.get('sz') != '24':
            BAD.append((idx, sid, eff.get('font_eastAsia'), eff.get('sz'), rt[:30]))
            break

print('=== body paragraphs whose effective CJK font/size != 宋体/24 : %d ===' % len(BAD))
for row in BAD[:60]:
    print('   [%04d] st=%-3s ea=%-10s sz=%-5s | %s' % row)
