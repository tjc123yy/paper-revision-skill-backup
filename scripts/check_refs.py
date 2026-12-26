#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""check_refs.py —— 参考文献表与正文角标一致性检查（paper-revision，2026-12-27 重建版）

检查项：
  refs.entries      参考文献条目编号连续（[1]..[N]）
  refs.type_marker  每条都有文献类型标识 [J]/[M]/[D]/[C]/[EB/OL]...
  refs.cited        正文上标编号 ≤ 条目数（越界 FAIL）
  refs.uncited      有条目从未被正文引用（WARN）
  refs.cite_order    正文编号是否按首次出现升序（WARN）
  refs.heading      未找到「参考文献」标题（WARN，退出码仍 0）

用法: python check_refs.py 文件.docx [--heading 参考文献] [--json out.json]
退出码: 0 无 FAIL；1 有 FAIL。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import docxlib as D  # noqa: E402

qn = D.qn
ENTRY_RE = re.compile(r'^\s*[\[［]\s*(\d+)\s*[\]］]')
TYPE_RE = re.compile(r'[\[［]\s*(J|M|D|C|S|P|N|R|G|A|Z|EB/OL|DB/OL|CP/DK|J/OL|M/OL|D/OL)\s*[\]］]',
                     re.I)
_CN_DIGIT = {'一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9}


def _is_heading(p, styles):
    pPr = p.find(qn('pPr'))
    if pPr is not None:
        ol = pPr.find(qn('outlineLvl'))
        if ol is not None and ol.get(qn('val')) not in (None, '9'):
            return True
    sid = D.para_style(p)
    nm = (styles.get(sid) or '').strip().lower()
    return bool(re.match(r'heading\s*[1-9]', nm) or re.match(r'标题\s*[1-9一二三四五六七八九]', nm))


def _is_toc(p, styles):
    sid = (D.para_style(p) or '').lower()
    nm = (styles.get(sid) or '').strip().lower()
    return sid.startswith('toc') or nm.startswith('toc') or nm.startswith('目录')


def check(path: str, heading_text: str = '参考文献', end_markers=None) -> dict:
    """end_markers: 旧版 task.json 的 refEndMarkers（参考文献区间结束标记，如 评语/致谢/附录）。"""
    z, root, data = D.open_docx(path)
    styles = D.read_styles(z)
    body = root.find(qn('body'))
    kids = list(body) if body is not None else []
    problems = []

    def add(level, name, detail):
        problems.append({'level': level, 'name': name, 'detail': detail})

    # 定位参考文献标题（跳过目录里的同名条目）
    start_idx = None
    for i, c in enumerate(kids):
        if c.tag != qn('p') or _is_toc(c, styles):
            continue
        t = re.sub(r'\s+', '', D.get_text(c)).strip()
        if t == heading_text or t.startswith(heading_text):
            start_idx = i
    if start_idx is None:
        add('WARN', 'refs.heading', '未找到「%s」标题，跳过文献表检查' % heading_text)
        return {'file': str(Path(path).resolve()), 'entries': 0, 'result': 'PASS',
                'problems': problems}

    entries = []
    markers = [re.sub(r'\s+', '', m) for m in (end_markers or []) if m and m.strip()]
    for c in kids[start_idx + 1:]:
        if c.tag != qn('p'):
            if c.tag == qn('tbl'):
                continue
            break
        t = D.get_text(c).strip()
        if not t:
            continue
        if _is_heading(c, styles):
            break
        nt = re.sub(r'\s+', '', t)
        if any(nt.startswith(m) for m in markers):
            break
        if re.match(r'^(致\s*谢|附\s*录|作者简介|攻读)', t):
            break
        entries.append(t)

    # 1) 编号连续
    nums = []
    bad_no = []
    for idx, t in enumerate(entries, 1):
        m = ENTRY_RE.match(t)
        if not m:
            bad_no.append('第%d条缺 [n] 编号: %s' % (idx, t[:28]))
            continue
        nums.append(int(m.group(1)))
    for i, (a, b) in enumerate(zip(nums, nums[1:]), 1):
        if b != a + 1:
            bad_no.append('编号不连续: [%d] → [%d]' % (a, b))
    if not entries:
        add('FAIL', 'refs.entries', '「%s」标题后没有找到条目' % heading_text)
        N = 0
    elif bad_no:
        add('FAIL', 'refs.entries', '; '.join(bad_no[:5]))
        N = len(entries)
    else:
        N = len(entries)
        add('PASS', 'refs.entries', '%d 条，编号连续 [1]..[%d]' % (N, N))

    # 2) 类型标识
    missing_type = [i + 1 for i, t in enumerate(entries) if not TYPE_RE.search(t)]
    if missing_type:
        add('FAIL', 'refs.type_marker',
            '%d 条缺文献类型标识（[J]/[M]/[D]…）: 第 %s 条'
            % (len(missing_type), missing_type[:10]))
    elif N:
        add('PASS', 'refs.type_marker', '全部条目均有文献类型标识')

    # 3) 正文上标编号 vs 条目数
    sup_nums, sup_empty, sup_field = D.superscript_detail(root)
    out_of_range = [n for n in sup_nums if N and n > N]
    if N and out_of_range:
        add('FAIL', 'refs.cited',
            '正文角标编号超出文献表范围（N=%d）: %s' % (N, sorted(set(out_of_range))[:10]))
    elif N:
        add('PASS', 'refs.cited',
            '正文上标 %d 个，最大编号 %s ≤ %d'
            % (len(sup_nums), max(sup_nums) if sup_nums else '-', N))

    # 4) 未引用条目
    if N:
        cited = set(sup_nums)
        uncited = [i for i in range(1, N + 1) if i not in cited]
        if uncited:
            add('WARN', 'refs.uncited',
                '%d 条文献未在正文标角标: %s' % (len(uncited), uncited[:15]))
        elif sup_nums:
            add('PASS', 'refs.uncited', '全部条目均被正文引用')

    # 5) 首次出现顺序
    first = []
    seen = set()
    for n in sup_nums:
        if n not in seen:
            seen.add(n)
            first.append(n)
    if first and first != sorted(first):
        inversions = [(a, b) for a, b in zip(first, first[1:]) if b < a]
        add('WARN', 'refs.cite_order',
            '正文首次引用顺序非升序（%d 处逆序，例 %s）' % (len(inversions), inversions[:3]))
    elif first:
        add('PASS', 'refs.cite_order', '正文首次引用顺序升序')

    result = 'FAIL' if any(p['level'] == 'FAIL' for p in problems) else 'PASS'
    return {'file': str(Path(path).resolve()), 'entries': len(entries),
            'superscript_numbers': sup_nums, 'result': result, 'problems': problems}


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
    ap = argparse.ArgumentParser(description='参考文献表与角标一致性检查')
    ap.add_argument('docx')
    ap.add_argument('--heading', default='参考文献')
    ap.add_argument('--json', dest='json_out')
    args = ap.parse_args(argv)
    res = check(args.docx, heading_text=args.heading)
    print('文件: %s' % res['file'])
    for p in res['problems']:
        print('[%s] %-24s %s' % (p['level'], p['name'], p['detail']))
    print('RESULT: %s' % res['result'])
    if args.json_out:
        Path(args.json_out).write_text(json.dumps(res, ensure_ascii=False, indent=2),
                                       encoding='utf-8')
    return 0 if res['result'] == 'PASS' else 1


if __name__ == '__main__':
    sys.exit(main())
