# -*- coding: utf-8 -*-
"""图-题注-正文引用 顺序核对（2026-10-17 刘杨第二轮任务固化）。

背景：批量重写"图前说明句"时容易把图号填错一格。常规检查只数
「图片数 == 题注数」，图号整体错位一格时照样 PASS（刘杨稿图 5.6~5.11 全错位），
只有逐图核对"最近一次正文引用图号 == 该图题注图号"才查得出来。

本脚本按 body 段落顺序扫描：
  1) 图片段落（w:drawing 或 VML v:imagedata）→ 找它的题注（同段或下一段）；
  2) 记录每张图的题注号，和"最近一次出现在正文里的图号引用"比较；
  3) 统计缺题注、未引用题注、重复题注、图片与题注同段。

用法：
    python check_figures.py 论文_已修改.docx
    python check_figures.py 论文_已修改.docx --allow-uncaptioned 3      # 封面/页眉装饰图豁免
    python check_figures.py 论文_已修改.docx --strict-same-para        # 图文同段也判失败
    python check_figures.py 论文_已修改.docx --warn-only               # 只提示不改变退出码

退出码：0 = 全部通过；1 = 有错误（--warn-only 时恒为 0）。
"""
import argparse
import re
import sys
import zipfile

from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
V = 'urn:schemas-microsoft-com:vml'


def qn(tag):
    return '{%s}%s' % (W, tag)


def get_text(el):
    return ''.join(t.text or '' for t in el.iter(qn('t')))


# 图 5.6 / 图5-6 / 图 4.11
FIG_RE = re.compile(r'图\s*(\d+)\s*[\.\-．]\s*(\d+)')
CAP_RE = re.compile(r'^\s*图\s*(\d+)\s*[\.\-．]\s*(\d+)\s*(.*)$')


def is_caption(text):
    m = CAP_RE.match(text.strip())
    return bool(m) and len(text.strip()) <= 40


def count_images(p):
    return len(p.findall('.//' + qn('drawing'))) + len(p.findall('.//{%s}imagedata' % V))


def main():
    ap = argparse.ArgumentParser(description='图-题注-正文引用顺序核对')
    ap.add_argument('docx')
    ap.add_argument('--allow-uncaptioned', type=int, default=0,
                    help='允许没有题注的图片数（封面校徽/页眉装饰/签名图）')
    ap.add_argument('--strict-same-para', action='store_true',
                    help='图片与题注同段也判失败（建议先拆分成独立题注段）')
    ap.add_argument('--warn-only', action='store_true', help='只提示，不改变退出码')
    args = ap.parse_args()

    with zipfile.ZipFile(args.docx) as zin:
        root = etree.fromstring(zin.read('word/document.xml'))
    body = root.find(qn('body'))
    if body is None:
        print('[FAIL] document.xml 里找不到 body')
        return 1

    # body 直属段落（表格内图片单独计数，不参与图文配对）
    paras = [el for el in body if el.tag == qn('p')]
    table_images = sum(count_images(el) for el in body if el.tag == qn('tbl'))

    captions = []            # [(fig_id, para_idx, caption_text)]
    image_paras = []         # [(fig_id or None, para_idx, same_para_bool)]
    errors, notes = [], []

    total_images = 0
    for idx, p in enumerate(paras):
        text = get_text(p).strip()
        nimg = count_images(p)
        if nimg:
            total_images += nimg
            same = is_caption(text)
            fig_id = None
            if same:
                fig_id = '%s.%s' % CAP_RE.match(text).groups()[:2]
                captions.append((fig_id, idx, text))
            else:
                # 题注在下一段
                for j in range(idx + 1, min(idx + 3, len(paras))):
                    nxt = get_text(paras[j]).strip()
                    if not nxt:
                        continue
                    if is_caption(nxt):
                        fig_id = '%s.%s' % CAP_RE.match(nxt).groups()[:2]
                        captions.append((fig_id, j, nxt))
                    break
            image_paras.append((fig_id, idx, same))

    # 逐图核对"最近前置引用图号 == 题注图号"
    last_ref = None
    ref_context = ''
    order_bad = []
    cap_by_idx = {}
    for fig_id, idx, txt in captions:
        cap_by_idx[idx] = fig_id
    seen_imgs = set()
    for idx, p in enumerate(paras):
        text = get_text(p).strip()
        if count_images(p):
            continue
        m = FIG_RE.findall(text)
        if m and not is_caption(text):
            last_ref = '%s.%s' % m[-1]
            ref_context = text
        if idx in cap_by_idx:
            fig_id = cap_by_idx[idx]
            if last_ref != fig_id:
                order_bad.append((fig_id, last_ref, ref_context, text))

    # ---- 汇总 ----
    print('== 图-题注-正文引用 顺序核对 ==')
    print('文件: %s' % args.docx)
    print('图片: body %d 张（图片段落 %d 个）%s' % (
        total_images, len([x for x in image_paras if x[0]]),
        '，表格内图片 %d 张（不参与配对）' % table_images if table_images else ''))

    if captions:
        print('题注: %d 条，编号 %s .. %s' % (
            len(captions), captions[0][0], captions[-1][0]))

    # 重复题注
    fig_ids = [c[0] for c in captions]
    dup = sorted({f for f in fig_ids if fig_ids.count(f) > 1})
    if dup:
        errors.append('重复题注: %s' % ', '.join(dup))

    # 缺题注
    no_cap = [x for x in image_paras if not x[0]]
    allowed = args.allow_uncaptioned
    if len(no_cap) > allowed:
        errors.append('缺题注的图片 %d 张（允许 %d 张）: 图片段落序号 %s'
                      % (len(no_cap), allowed, [x[1] for x in no_cap[:10]]))
    elif no_cap:
        notes.append('有 %d 张图片无题注（在豁免范围内）' % len(no_cap))

    # 图文同段
    same_para = [x for x in image_paras if x[2]]
    if same_para:
        msg = '图片与题注同段 %d 处（建议拆成独立题注段落，否则批量改图号易错位）: %s' % (
            len(same_para), [x[1] for x in same_para[:10]])
        (errors if args.strict_same_para else notes).append(msg)

    # 未引用题注
    body_text = '\n'.join(get_text(p) for p in paras)
    cited = set('%s.%s' % m for m in FIG_RE.findall(body_text))
    uncited = [f for f in fig_ids if f not in cited]
    if uncited:
        errors.append('有题注但正文未引用: %s' % ', '.join(uncited))

    # 顺序错位
    if order_bad:
        lines = ['图题注 %s 之前的最近一次正文引用是图 %s（引用句：%s）'
                 % (f, r, (ctx or '')[:40]) for f, r, ctx, _ in order_bad[:10]]
        errors.append('图文顺序不一致 %d 处：\n    ' % len(order_bad) + '\n    '.join(lines))
    elif captions:
        print('[PASS] 逐图顺序一致：最近前置引用图号 == 图题注图号（%d 张）' % len(captions))

    for n in notes:
        print('[NOTE] ' + n)
    for e in errors:
        print('[FAIL] ' + e)

    ok = not errors
    print('')
    print('结论：%s' % ('PASS 图像与题注、引用顺序一致' if ok else 'FAIL 见上方 %d 项' % len(errors)))
    if args.warn_only:
        return 0
    return 0 if ok else 1


if __name__ == '__main__':
    sys.exit(main())
