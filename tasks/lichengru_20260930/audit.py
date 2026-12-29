# -*- coding: utf-8 -*-
"""Baseline audit of the thesis:
1. body-region font distribution (eastAsia / ascii / sz)
2. paragraphs whose visible text is not SimSun 12pt
3. sectPr structure + pgNumType
4. captions (图/表) and cross references
5. docCounts style invariants
6. bracketed-empty citations in body
7. empty superscript positions
"""
import sys, os, re, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
import docxlib as D
from lxml import etree

path = sys.argv[1]
z, root, data = D.open_docx(path)
style_map = D.read_styles(z)

body = root.find(D.qn('body'))

# ---------- 1. sectPr ----------
print('=== sectPr ===')
sects = root.findall('.//' + D.qn('sectPr'))
for i, s in enumerate(sects):
    pg = s.find(D.qn('pgNumType'))
    print('  sect%d: pgNumType=%s' % (i, etree.tostring(pg).decode() if pg is not None else None))
print('  body-level sectPr present:', body.find(D.qn('sectPr')) is not None)

# ---------- 2. body-level font stats ----------
print('=== body paragraph font stats (body children only) ===')
stats = {}
texts_off = []
REF_FONT = '宋体'
REF_SZ = '24'
for idx, child in enumerate(body):
    if child.tag != D.qn('p'):
        continue
    txt = D.get_text(child).strip()
    if not txt:
        continue
    sid = D.para_style(child)
    for r in child.findall(D.qn('r')):
        rPr = r.find(D.qn('rPr'))
        rf = rPr.find(D.qn('rFonts')) if rPr is not None else None
        sz = rPr.find(D.qn('sz')) if rPr is not None else None
        ea = rf.get(D.qn('eastAsia')) if rf is not None else None
        asc = rf.get(D.qn('ascii')) if rf is not None else None
        szv = sz.get(D.qn('val')) if sz is not None else None
        key = (ea, asc, szv)
        stats[key] = stats.get(key, 0) + 1
for k, v in sorted(stats.items(), key=lambda kv: -kv[1]):
    print('  eastAsia=%-10s ascii=%-18s sz=%-5s runs=%d' % (k[0], k[1], k[2], v))

# ---------- 3. captions ----------
print('=== captions and cross references ===')
cap_pat = re.compile(r'^(图|表)\s*[0-9]')
ref_pat = re.compile(r'(如图|如表|见图|见表)\s*[0-9]')
caps = []
cross = []
for idx, child in enumerate(body):
    if child.tag != D.qn('p'):
        continue
    txt = D.get_text(child).strip()
    if cap_pat.match(txt):
        caps.append((idx, txt))
    for m in ref_pat.finditer(txt):
        cross.append((idx, txt[max(0, m.start()-10):m.start()+20]))
print('  captions: %d' % len(caps))
for i, t in caps:
    print('    [%04d] %s' % (i, t))
print('  cross refs found in text: %d' % len(cross))
for i, t in cross:
    print('    [%04d] ...%s...' % (i, t))

# ---------- 4. empty bracket citations ----------
print('=== empty bracketed citations "[]" ===')
n_empty = 0
for idx, child in enumerate(body):
    if child.tag != D.qn('p'):
        continue
    txt = D.get_text(child)
    for m in re.finditer(r'\[\]', txt):
        n_empty += 1
        print('    [%04d] ...%s...' % (idx, txt[max(0, m.start()-30):m.end()+10]))
print('  total []:', n_empty)

# ---------- 5. docCounts invariants ----------
print('=== structural counts ===')
doc_text = data.decode('utf-8', 'ignore')
for needle in ('<w:drawing>', '<w:pict>', '<w:bookmarkStart', '<w:bookmarkEnd',
               '<w:fldChar', '<w:tbl>', '<w:tr>', '<w:sectPr', '<w:object>',
               'bookmarkStart', 'w:instrText'):
    print('  %-24s %d' % (needle, doc_text.count(needle)))

# ---------- 6. inline shapes / drawings with data URIs ----------
print('=== drawings: rel embeds vs embedded data ===')
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
rels = {}
for rel in etree.fromstring(z.read('word/_rels/document.xml.rels')):
    rels[rel.get('Id')] = rel.get('Target')
cnt_rel = 0
cnt_embed = 0
for b in root.iter(A + 'blip'):
    rid = b.get(R + 'embed')
    if rid is None:
        cnt_embed += 1
    else:
        cnt_rel += 1
print('  blip with r:embed = %d ; blip without = %d' % (cnt_rel, cnt_embed))
picts = list(root.iter(D.qn('pict')))
print('  w:pict = %d' % len(picts))
for p in picts[:5]:
    s = etree.tostring(p).decode('utf-8', 'ignore')
    print('   pict head:', s[:200].replace('\n', ' '))
