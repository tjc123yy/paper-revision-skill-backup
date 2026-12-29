# -*- coding: utf-8 -*-
"""提取带批注 docx 的每一条批注 + 它的**逐字锚点** + 锚点所在段落序号。

段落序号口径与 docxlib 一致：对 `root.iter(w:p)` 从 0 计数（**含表格单元格内的段落**），
所以 `para_start` 可以直接和编辑台账里的 pid 对齐。

锚点取 `commentRangeStart..commentRangeEnd` 之间的原文（按文档顺序逐元素走，
不是"含标记的整段"）；只有孤立 `commentReference` 时，锚点段 = reference 所在段。

    python dump_comments.py 论文_reviewed.docx --out comments.json
"""
import argparse
import json
import re
import sys
import zipfile
from lxml import etree

sys.path.insert(0, __file__.rsplit('/', 1)[0].rsplit('\\', 1)[0])
from docxlib import qn  # noqa: E402


def ptext(p):
    return ''.join(n.text or '' for n in p.iter(qn('t')))


def extract(path):
    z = zipfile.ZipFile(path)
    doc = etree.fromstring(z.read('word/document.xml'))
    body = doc.find(qn('body'))
    items = []
    if 'word/comments.xml' not in z.namelist():
        return items
    croot = etree.fromstring(z.read('word/comments.xml'))
    comments = {}
    for c in croot.findall(qn('comment')):
        comments[c.get(qn('id'))] = {
            'author': c.get(qn('author')),
            'date': c.get(qn('date')),
            'text': '\n'.join(ptext(p) for p in c.findall(qn('p'))).strip(),
        }

    started_at, ended_at, anchors, buf = {}, {}, {}, {}
    ref_only = set()
    pi = -1
    for el in body.iter():
        tag = etree.QName(el).localname
        if tag == 'p':
            pi += 1
        elif tag == 'commentRangeStart':
            cid = el.get(qn('id'))
            buf[cid] = []
            started_at[cid] = pi
        elif tag == 'commentRangeEnd':
            cid = el.get(qn('id'))
            anchors[cid] = ''.join(buf.get(cid, []))
            ended_at[cid] = pi
        elif tag == 'commentReference':
            cid = el.get(qn('id'))
            if cid not in started_at:          # 孤立引用：没有 range，只能定位到段
                ref_only.add(cid)
                started_at[cid] = ended_at[cid] = pi
                buf[cid] = []
        elif tag == 't' and buf:
            for cid in buf:
                buf[cid].append(el.text or '')

    paras = list(body.iter(qn('p')))
    for cid, info in comments.items():
        s = started_at.get(cid)
        items.append({
            'id': cid,
            'kind': 'range' if cid in anchors else (
                'reference' if cid in ref_only else 'none'),
            'para_start': s,
            'para_end': ended_at.get(cid),
            'anchor': anchors.get(cid, ''),
            'paragraph': ptext(paras[s]).strip() if s is not None else '',
            'author': info['author'],
            'date': info['date'],
            'text': info['text'],
        })
    items.sort(key=lambda x: (x['para_start'] if x['para_start'] is not None
                              else 10 ** 9, int(x['id'])))
    return items


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--out', default='comments.json')
    args = ap.parse_args()

    items = extract(args.docx)
    with open(args.out, 'w', encoding='utf-8') as f:
        json.dump(items, f, ensure_ascii=False, indent=1)

    for it in items:
        print('[#%s] p%s..p%s (%s)' % (it['id'], it['para_start'],
                                       it['para_end'], it['kind']))
        a = re.sub(r'\s+', ' ', it['anchor'])
        print('  ANCHOR: %s' % (a[:300] + ' …' if len(a) > 300 else a))
        print('  TEXT: %s' % re.sub(r'\s*\n\s*', ' / ', it['text']))
        print()
    print('total comments: %d   with range: %d   ref-only: %d   -> %s' % (
        len(items), sum(1 for x in items if x['kind'] == 'range'),
        len([x for x in items if x['kind'] == 'reference']), args.out))


if __name__ == '__main__':
    main()
