# -*- coding: utf-8 -*-
"""按最终 PDF 的真实分页，回写目录（TOC 域）里的**缓存页码**。

问题（见 SKILL.md 陷阱十四 / 四十二）：目录每个条目的页码是 `PAGEREF` 域的缓存结果，
就是一个普通 `<w:t>`。正文增删后页码会整体偏移，而
`<w:updateFields w:val="true"/>` 只让 Word **打开时**重算；
`libreoffice-kit convert` 出的 PDF 里仍然是旧页码 —— 于是"渲染看着正常"会骗过常规验收。

本脚本：转 PDF → 量真实分页 → 回写缓存页码；配合 `--check` 做**不动点校验**。

用法::

    python fix_toc_pages.py 论文.docx out.pdf --body-first-page 5 [--front-first-page 4]
    python fix_toc_pages.py 论文.docx out.pdf --body-first-page 5 --check   # 只校验不写
    python fix_toc_pages.py 论文.docx out.pdf --body-first-page 5 --toc-styles auto

参数含义（都必须按渲染出的**页脚**确认，不要凭封面/摘要页数推算）：

* ``--body-first-page``：PDF 里"正文第 1 页"是第几页（本次为 5）。
* ``--front-first-page``：PDF 里罗马数字页码" I "是第几页；不给则视为没有罗马数字前缀页。
* ``--toc-styles``：目录段落的样式号，逗号分隔；``auto`` 表示**按 PAGEREF 域自动识别**
  （2026-10-09 王寒露任务新增——默认集合 ``{20,22,15}`` 在该稿只命中 9 个章标题，
  另外 49 条（样式 19/10）被静默跳过，脚本却报"0 条不一致 PASS"）。

**覆盖率自检（陷阱七十二）**：脚本会统计全文含 ``PAGEREF`` 的段落数与本次选中的目录条目数，
两者不等就报警并以退出码 1 结束——绝不允许"只改了 9 条却说全部一致"。

退出码：``--check`` 时 0 表示全部一致（且无未覆盖的目录条目）；正常回写后有条目未定位到 → 1。
"""
import argparse
import os
import re
import sys
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import docxlib as D                      # noqa: E402
from lxml import etree                   # noqa: E402

# 目录段落的样式号（toc 1 / toc 2 / toc 3）。不同模板可能不同，必要时用 --toc-styles 覆盖。
DEFAULT_TOC_STYLES = {'20', '22', '15'}

# 正文标题的"一、""（一）""1．"等编号由 numPr 自动生成，**不落在 XML 文字里**（陷阱十四），
# 而 PDF 里渲染出来了。所以比对前要把行首编号剥掉再做**等值**比较；
# 不能用"包含即可"——那会让"图3.17 蓝牙模块实物图"命中标题"蓝牙模块"。
NUM_PREFIX = [
    r'^[一二三四五六七八九十]+、',
    r'^（[一二三四五六七八九十]+）',
    r'^\d+[．.、]',
    r'^（\d+）',
    r'^[\(\（]\d+[\)\）]',
]

ROMAN = ['', 'I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X',
         'XI', 'XII', 'XIII', 'XIV', 'XV', 'XVI', 'XVII', 'XVIII', 'XIX', 'XX']


def norm(s):
    return re.sub(r'\s+', '', s or '')


def strip_num(s):
    prev = None
    while prev != s:
        prev = s
        for pat in NUM_PREFIX:
            s = re.sub(pat, '', s)
    return s


def pdf_lines(path):
    import pypdf
    r = pypdf.PdfReader(path)
    out = []
    for i, p in enumerate(r.pages):
        for line in (p.extract_text() or '').splitlines():
            out.append((i + 1, norm(line)))
    return out, len(r.pages)


def build_entries(root, toc_styles):
    """返回 [(标题文字, 当前缓存页码, 书签名)]，按文档顺序。"""
    body = root.find(D.qn('body'))
    paras = [c for c in body if c.tag == D.qn('p')]
    bm2text = {}
    for p in paras:
        t = D.get_text(p)
        for bs in p.iter(D.qn('bookmarkStart')):
            nm = bs.get(D.qn('name'))
            if nm:
                bm2text[nm] = t

    entries = []
    for p in paras:
        if D.para_style(p) not in toc_styles:
            continue
        name = None
        st = None
        for r in p.iter(D.qn('r')):
            ins = r.find(D.qn('instrText'))
            fld = r.find(D.qn('fldChar'))
            if ins is not None and 'PAGEREF' in (ins.text or ''):
                m = re.search(r'PAGEREF\s+(\S+)', ins.text)
                name = m.group(1) if m else None
                st = 'ref'
                continue
            if fld is not None:
                ft = fld.get(D.qn('fldCharType'))
                if ft == 'separate' and st == 'ref':
                    st = 'num'
                elif ft == 'end' and st == 'num':
                    st = None
                continue
            if st == 'num':
                ts = r.findall(D.qn('t'))
                if ts:
                    entries.append([bm2text.get(name, ''), ts[0], name])
                    st = None
    return entries


def detect_toc_styles(root):
    """按 PAGEREF 域自动识别目录段落样式号（--toc-styles auto）。

    只认"段落里同时有 PAGEREF 域与缓存页码 run"的段落，因此不会把正文里
    顺手引用了书签的段落误判成目录条目。
    """
    body = root.find(D.qn('body'))
    styles = []
    for p in body:
        if p.tag != D.qn('p'):
            continue
        if not any('PAGEREF' in (ins.text or '')
                   for ins in p.iter(D.qn('instrText'))):
            continue
        st = D.para_style(p)
        if st and st not in styles:
            styles.append(st)
    return styles


def count_pageref_paras(root):
    """全文含 PAGEREF 域的段落数（覆盖率自检的分母）。"""
    body = root.find(D.qn('body'))
    n = 0
    for p in body.iter(D.qn('p')):
        if any('PAGEREF' in (ins.text or '') for ins in p.iter(D.qn('instrText'))):
            n += 1
    return n


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('pdf')
    ap.add_argument('--body-first-page', type=int, required=True,
                    help='PDF 中"正文第 1 页"的页序号（看页脚确认）')
    ap.add_argument('--front-first-page', type=int, default=None,
                    help='PDF 中罗马数字"I"的页序号；省略表示无前缀页')
    ap.add_argument('--toc-styles', default=','.join(sorted(DEFAULT_TOC_STYLES)),
                    help='目录段落样式号（逗号分隔），或 auto 自动识别')
    ap.add_argument('--check', action='store_true', help='只校验不写回')
    args = ap.parse_args()

    with zipfile.ZipFile(args.docx) as z:
        root = etree.fromstring(z.read('word/document.xml'))

    if args.toc_styles.strip().lower() == 'auto':
        detected = detect_toc_styles(root)
        toc_styles = set(detected)
        print('自动识别目录样式: %s' % (','.join(detected) or '(无)'))
    else:
        toc_styles = set(x.strip() for x in args.toc_styles.split(',') if x.strip())
    print('使用目录样式: %s' % ','.join(sorted(toc_styles)))

    lines, npages = pdf_lines(args.pdf)
    print('PDF 页数: %d' % npages)

    entries = build_entries(root, toc_styles)
    print('目录条目: %d' % len(entries))

    # ---- 覆盖率自检：目录条目必须覆盖全文所有 PAGEREF 段落 ----
    total_ref = count_pageref_paras(root)
    uncovered = total_ref - len(entries)
    if uncovered > 0:
        print('!! 覆盖率不足：全文有 %d 个 PAGEREF 段落，本次只选中 %d 条，'
              '%d 条被样式过滤漏掉' % (total_ref, len(entries), uncovered))
        miss = []
        for p in root.find(D.qn('body')).iter(D.qn('p')):
            if not any('PAGEREF' in (ins.text or '') for ins in p.iter(D.qn('instrText'))):
                continue
            if D.para_style(p) not in toc_styles:
                st = D.para_style(p) or '(无)'
                if st not in miss:
                    miss.append(st)
        print('   漏掉的样式号: %s  → 用 --toc-styles auto 或把它们补进 --toc-styles'
              % ','.join(miss))
    else:
        print('覆盖率自检: 目录条目 %d / PAGEREF 段落 %d —— 完整' % (len(entries), total_ref))

    start = (args.front_first_page or args.body_first_page)

    def find_page(title):
        key = norm(title)
        if not key:
            return None
        for pno, l in lines:                                  # 完全相等
            if pno >= start and l == key:
                return pno
        for pno, l in lines:                                  # 剥掉行首自动编号后相等
            if pno >= start and strip_num(l) == key:
                return pno
        return None

    def printed(pno):
        if args.front_first_page and pno < args.body_first_page:
            idx = pno - args.front_first_page + 1
            return ROMAN[idx] if 0 < idx < len(ROMAN) else str(idx)
        return str(pno - args.body_first_page + 1)

    updated, skipped = 0, []
    for title, tnode, _bm in entries:
        pno = find_page(title)
        if pno is None:
            skipped.append(norm(title)[:24])
            continue
        want = printed(pno)
        if (tnode.text or '') != want:
            if args.check:
                print('  不一致: %-28s 缓存=%s 实测=%s' % (norm(title)[:26], tnode.text, want))
            else:
                tnode.text = want
            updated += 1

    if skipped:
        print('未定位到页码（保持原值）: %s' % skipped)
    print('待更新/不一致条目: %d' % updated)

    if args.check:
        if updated == 0 and not skipped and uncovered <= 0:
            print('[不动点校验] 全部条目页码已与实测分页一致，且无未覆盖条目 —— PASS')
            return 0
        if uncovered > 0:
            print('[不动点校验] FAIL：有 %d 个 PAGEREF 段落未被 --toc-styles 选中，'
                  '本次校验不成立' % uncovered)
        print('[不动点校验] 仍有 %d 条不一致 —— FAIL' % (updated + len(skipped)))
        return 1

    D.save_root(args.docx, args.docx, root)
    print('已写回:', args.docx)
    return 0 if (not skipped and uncovered <= 0) else 1


if __name__ == '__main__':
    sys.exit(main())
