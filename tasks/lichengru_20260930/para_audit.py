# -*- coding: utf-8 -*-
"""Audit paragraph formatting (spacing/indent) of headings, body, captions, refs,
and compare against the school's 写作格式规范.

Spec (计算机专业毕业设计说明书（表3）写作格式规范):
  章标题(style2)  黑体 三号(32) 加粗 居中 单倍行距 段前24磅 段后18磅
  一级节标题(3)   黑体 小三(30) 顶左 单倍行距 段前24磅 段后6磅
  二级节标题(4)   黑体 四号(28) 顶左 单倍行距 段前12磅 段后6磅
  正文            宋体 小四(24) 两端对齐 首行缩进2字符 行距20磅 段前段后0
  图题注          宋体 五号(21) 居中 单倍行距 段前6磅 段后12磅 (图下方)
  表题注          宋体 五号(21) 居中 单倍行距 段前6磅 段后6磅  (表上方)
  参考文献        宋体 五号(21) 行距16磅 段前段后0
  致谢            仿宋 小四(24) 首行缩进2字符 行距20磅
"""
import sys, os, re
from collections import Counter, defaultdict
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
import docxlib as D
from lxml import etree

path = sys.argv[1]
z, root, data = D.open_docx(path)
sroot = etree.fromstring(z.read(D.STYLES))
body = root.find(D.qn('body'))

# style -> pPr summary
print('=== style pPr (spacing/ind/jc) ===')
for st in sroot.iter(D.qn('style')):
    sid = st.get(D.qn('styleId'))
    nm = st.find(D.qn('name'))
    name = nm.get(D.qn('val')) if nm is not None else ''
    if sid not in ('1', '2', '3', '4', '13', '21', '23', '14'):
        continue
    pPr = st.find(D.qn('pPr'))
    parts = []
    if pPr is not None:
        sp = pPr.find(D.qn('spacing'))
        if sp is not None:
            parts.append('spacing=' + etree.tostring(sp).decode().split('w:spacing')[1].split('/>')[0][:120])
        ind = pPr.find(D.qn('ind'))
        if ind is not None:
            parts.append('ind=' + etree.tostring(ind).decode().split('w:ind')[1].split('/>')[0][:120])
        jc = pPr.find(D.qn('jc'))
        if jc is not None:
            parts.append('jc=' + str(jc.get(D.qn('val'))))
        ol = pPr.find(D.qn('outlineLvl'))
        if ol is not None:
            parts.append('outlineLvl=' + str(ol.get(D.qn('val'))))
        np = pPr.find(D.qn('numPr'))
        if np is not None:
            parts.append('numPr=yes')
        ln = pPr.find(D.qn('pPrChange'))
    print('  style %-3s %-14s %s' % (sid, name, ' ; '.join(parts)))


def para_fmt(p):
    pPr = p.find(D.qn('pPr'))
    out = {}
    if pPr is None:
        return out
    sp = pPr.find(D.qn('spacing'))
    if sp is not None:
        for a in ('before', 'after', 'line', 'lineRule', 'beforeLines', 'afterLines'):
            v = sp.get(D.qn(a))
            if v:
                out[a] = v
    ind = pPr.find(D.qn('ind'))
    if ind is not None:
        for a in ('firstLine', 'firstLineChars', 'left', 'leftChars', 'hanging'):
            v = ind.get(D.qn(a))
            if v:
                out['ind_' + a] = v
    jc = pPr.find(D.qn('jc'))
    if jc is not None:
        out['jc'] = jc.get(D.qn('val'))
    return out


CAP = re.compile(r'^(图|表)\s*[0-9]')
HEAD = {'2', '3', '4'}
print('=== per-category direct-format histogram ===')
cat = defaultdict(Counter)
for i, ch in enumerate(body):
    if ch.tag != D.qn('p'):
        continue
    txt = D.get_text(ch).strip()
    if not txt:
        continue
    sid = D.para_style(ch)
    if sid in HEAD:
        k = 'heading' + sid
    elif CAP.match(txt):
        k = 'caption'
    elif txt.startswith('['):
        k = 'ref'
    else:
        k = 'body'
    f = para_fmt(ch)
    key = 'line=%s/%s before=%s after=%s firstLine=%s/%s left=%s jc=%s' % (
        f.get('line'), f.get('lineRule'), f.get('before'), f.get('after'),
        f.get('ind_firstLine'), f.get('ind_firstLineChars'),
        f.get('ind_left'), f.get('jc'))
    cat[k][key] += 1

for k in ('heading2', 'heading3', 'heading4', 'body', 'caption', 'ref'):
    print(' --- %s ---' % k)
    for key, v in cat[k].most_common(8):
        print('     %-110s %d' % (key, v))
