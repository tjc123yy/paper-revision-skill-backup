#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""fix_keep_next.py —— 给表题/标题设 keepNext（与下段同页），给图前段设 keepNext

paper-revision 技能（2026-12-27 重建版）。
作用（按 2026-11/12 实战教训）：
  * 表题段若与表格分页 → 表题孤立在页底：表题段设 keepNext；
  * 章/节标题孤立在页底：标题段设 keepNext；
  * 图与图题分页（图在本页、图题在下页）：图片段设 keepNext；
  * 图题段、表题段自身设 keepLines（段内不跨页）。

只改 pPr/keepNext、pPr/keepLines（按 schema 顺序插入，不破坏结构）。
用法：
  python fix_keep_next.py 文件.docx                 # 输出 文件_keepnext.docx
  python fix_keep_next.py 文件.docx -o 输出.docx
  python fix_keep_next.py 文件.docx --only captions
  python fix_keep_next.py 文件.docx --off           # 清除
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import docxlib as D  # noqa: E402

qn = D.qn
_CN_DIGIT = {'一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9}
FIG_CAP_RE = re.compile(r'^\s*(图|Fig\.?|Figure)\s*[0-9]', re.I)


def _is_heading(p, styles):
    pPr = p.find(qn('pPr'))
    if pPr is not None:
        ol = pPr.find(qn('outlineLvl'))
        if ol is not None and ol.get(qn('val')) not in (None, '9'):
            return True
    sid = D.para_style(p)
    nm = (styles.get(sid) or '').strip().lower()
    return bool(re.match(r'heading\s*[1-9]', nm) or re.match(r'标题\s*[1-9一二三四五六七八九]', nm))


def fix(path: str, out: str | None = None, only: str = 'all', on: bool = True) -> dict:
    z, root, data = D.open_docx(path)
    styles = D.read_styles(z)
    body = root.find(qn('body'))
    kids = list(body) if body is not None else []

    stat = {'captions': 0, 'headings': 0, 'figure_prev': 0, 'keep_lines': 0}

    def want(part):
        return only in ('all', part)

    for i, c in enumerate(kids):
        if c.tag != qn('p'):
            continue
        txt = D.get_text(c).strip()
        if not txt and c.find('.//' + qn('drawing')) is None:
            continue

        # 表题 / 图题：keepNext + keepLines
        if txt and D.looks_like_caption(txt) and want('captions'):
            D.set_keep_next(c, on)
            D.set_keep_lines(c, on)
            stat['captions'] += 1
            continue
        if txt and FIG_CAP_RE.match(txt) and want('captions'):
            D.set_keep_next(c, on)
            D.set_keep_lines(c, on)
            stat['captions'] += 1
            continue

        # 图片段：下个非空段若是图题 → keepNext
        has_pic = (c.find('.//' + qn('drawing')) is not None
                   or c.find('.//' + qn('pict')) is not None)
        if has_pic and want('captions'):
            nxt = None
            for j in range(i + 1, min(i + 3, len(kids))):
                if kids[j].tag == qn('p') and D.get_text(kids[j]).strip():
                    nxt = kids[j]
                    break
            if nxt is not None and FIG_CAP_RE.match(D.get_text(nxt).strip()):
                D.set_keep_next(c, on)
                stat['figure_prev'] += 1
            continue

        # 标题
        if txt and want('headings') and _is_heading(c, styles):
            D.set_keep_next(c, on)
            stat['headings'] += 1

    out_path = out or (str(Path(path).with_suffix('')) + '_keepnext.docx')
    D.save_root(out_path, path, root)
    return {'out': str(Path(out_path).resolve()), **stat}


def main(argv=None) -> int:
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:  # noqa: BLE001
        pass
    ap = argparse.ArgumentParser(description='表题/标题/图前段 keepNext 批量设置')
    ap.add_argument('docx')
    ap.add_argument('-o', '--out')
    ap.add_argument('--only', choices=('all', 'captions', 'headings'), default='all')
    ap.add_argument('--off', action='store_true', help='清除 keepNext/keepLines')
    args = ap.parse_args(argv)
    r = fix(args.docx, out=args.out, only=args.only, on=not args.off)
    print('[ok] 表题/图题 %d、标题 %d、图前段 %d（keepLines 同步）→ %s'
          % (r['captions'], r['headings'], r['figure_prev'], r['out']))
    return 0


if __name__ == '__main__':
    sys.exit(main())
