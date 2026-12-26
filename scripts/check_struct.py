#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""check_struct.py —— 单文件 OOXML 结构合法性自检（paper-revision，2026-12-27 重建版）

不改文件，只体检。检查项：
  xml.parts           全部 xml/rels 可解析
  doc.nested_runs     无嵌套 <w:r>（Word 会判文件需修复）
  doc.superscript_parent  上标 run 的父节点只能是 <w:p> / <w:hyperlink>
  doc.bookmark_dup    书签 id 无重复、start/end 配对
  doc.body_last_sect  body 末元素是 sectPr
  doc.table_shape     表格非空（每个 tbl 有 tr，每个 tr 有 tc，每个 tc 有 p）
  doc.element_order   pPr/rPr 必须是 p/r 的首个子元素（FAIL），
                      rPr 子元素顺序违例（WARN，仅统计）
  doc.placeholder     无 §n§ 占位符残留
  doc.empty_run       空 run 数量（WARN，仅报告）

用法: python check_struct.py 文件.docx [--json out.json]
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

from lxml import etree  # noqa: E402

qn = D.qn
Q = chr(167)
PLACEHOLDER_RE = re.compile(re.escape(Q) + r'\s*\d+\s*' + re.escape(Q))

_RPR_ORDER = D._RPR_ORDER
_PPR_ORDER = D._PPR_ORDER


def _order_violations(root, parent_tag, order):
    """统计 parent 下 order 违例数。未知子元素跳过。"""
    idx = {n: i for i, n in enumerate(order)}
    bad = 0
    for el in root.iter(qn(parent_tag)):
        last = -1
        for child in el:
            name = etree.QName(child).localname
            if name not in idx:
                continue
            i = idx[name]
            if i < last:
                bad += 1
                break
            last = i
    return bad


def check(path: str) -> dict:
    problems = []

    def fail(name, msg):
        problems.append({'level': 'FAIL', 'name': name, 'detail': msg})

    def warn(name, msg):
        problems.append({'level': 'WARN', 'name': name, 'detail': msg})

    def ok(name, msg):
        problems.append({'level': 'PASS', 'name': name, 'detail': msg})

    z, root, data = D.open_docx(path)

    # 1) XML 部件全部可解析
    bad_xml = []
    for name in z.namelist():
        if name.lower().endswith(('.xml', '.rels')):
            try:
                etree.fromstring(z.read(name))
            except Exception as e:  # noqa: BLE001
                bad_xml.append('%s: %s' % (name, e))
    if bad_xml:
        fail('xml.parts', '有 %d 个 XML 部件解析失败: %s' % (len(bad_xml), bad_xml[:3]))
    else:
        ok('xml.parts', '全部 XML 部件可解析')

    # 2) 嵌套 run
    nested = D.check_nested_runs(root)
    if nested:
        fail('doc.nested_runs', '存在 %d 处嵌套 <w:r>（Word 会提示文件需修复）' % nested)
    else:
        ok('doc.nested_runs', '无嵌套 run')

    # 3) 上标 run 的父节点
    bad_parent = 0
    for r in root.iter(qn('r')):
        rPr = r.find(qn('rPr'))
        va = rPr.find(qn('vertAlign')) if rPr is not None else None
        if va is not None and va.get(qn('val')) == 'superscript':
            par = r.getparent()
            if par is not None and par.tag not in (qn('p'), qn('hyperlink')):
                bad_parent += 1
    if bad_parent:
        fail('doc.superscript_parent',
             '%d 个上标 run 的父节点不是段落直属' % bad_parent)
    else:
        ok('doc.superscript_parent', '上标 run 均为段落/超链接直属')

    # 4) 书签
    starts = list(root.iter(qn('bookmarkStart')))
    ends = list(root.iter(qn('bookmarkEnd')))
    ids = [b.get(qn('id')) for b in starts]
    dup = len(ids) - len(set(ids))
    end_ids = {b.get(qn('id')) for b in ends}
    unmatched = [i for i in ids if i not in end_ids]
    if dup:
        fail('doc.bookmark_dup', '书签 id 重复 %d 个' % dup)
    elif unmatched:
        warn('doc.bookmark_dup', '%d 个 bookmarkStart 没有配对的 bookmarkEnd' % len(unmatched))
    else:
        ok('doc.bookmark_dup', '书签 %d 个，id 无重复、配对完整' % len(ids))

    # 5) body 末元素
    body = root.find(qn('body'))
    if body is not None and len(body) and body[-1].tag == qn('sectPr'):
        ok('doc.body_last_sect', 'body 末元素为 sectPr')
    else:
        fail('doc.body_last_sect', 'body 末元素不是 sectPr（节属性丢失/移位）')

    # 6) 表格形状
    bad_tbl = []
    for ti, tbl in enumerate(root.iter(qn('tbl'))):
        trs = tbl.findall(qn('tr'))
        if not trs:
            bad_tbl.append('第%d个表: 无 tr' % (ti + 1))
            continue
        for ri, tr in enumerate(trs):
            tcs = tr.findall(qn('tc'))
            if not tcs:
                bad_tbl.append('第%d个表 第%d行: 无 tc' % (ti + 1, ri + 1))
            for tc in tcs:
                if tc.find(qn('p')) is None:
                    bad_tbl.append('第%d个表 第%d行: 格内无 p' % (ti + 1, ri + 1))
                    break
    if bad_tbl:
        fail('doc.table_shape', '表格结构异常: %s' % '; '.join(bad_tbl[:3]))
    else:
        ok('doc.table_shape', '全部表格结构完整')

    # 7) 元素顺序
    bad_p_first = sum(1 for p in root.iter(qn('p'))
                      if p.find(qn('pPr')) is not None and p[0].tag != qn('pPr'))
    bad_r_first = sum(1 for r in root.iter(qn('r'))
                      if r.find(qn('rPr')) is not None and r[0].tag != qn('rPr'))
    if bad_p_first or bad_r_first:
        fail('doc.element_order',
             'pPr/rPr 不是首子元素：p=%d r=%d' % (bad_p_first, bad_r_first))
    else:
        ok('doc.element_order', 'pPr / rPr 均为首子元素')
    viol_r = _order_violations(root, 'rPr', _RPR_ORDER)
    viol_p = _order_violations(root, 'pPr', _PPR_ORDER)
    if viol_r or viol_p:
        warn('doc.element_order_detail',
             'rPr 子元素顺序违例 %d 个、pPr 违例 %d 个（多为原稿既有，Word 通常容忍）'
             % (viol_r, viol_p))
    else:
        ok('doc.element_order_detail', 'rPr / pPr 子元素顺序合规')

    # 8) 占位符
    all_text = ''.join(t.text or '' for t in root.iter(qn('t')))
    ph = PLACEHOLDER_RE.findall(all_text)
    if ph:
        fail('doc.placeholder', '残留 §n§ 占位符 %d 处（例: %s）' % (len(ph), ph[:3]))
    else:
        ok('doc.placeholder', '无 §n§ 占位符残留')

    # 9) 空 run（信息项）
    empty_runs = 0
    for r in root.iter(qn('r')):
        has_payload = False
        for child in r:
            name = etree.QName(child).localname
            if name in ('t', 'instrText', 'drawing', 'pict', 'object', 'tab',
                        'br', 'sym', 'fldChar', 'footnoteReference',
                        'endnoteReference', 'commentReference', 'cr'):
                has_payload = True
                break
        if not has_payload:
            empty_runs += 1
    if empty_runs:
        warn('doc.empty_run', '存在 %d 个空 run（无害，仅报告）' % empty_runs)
    else:
        ok('doc.empty_run', '无空 run')

    return {
        'file': str(Path(path).resolve()),
        'result': 'FAIL' if any(p['level'] == 'FAIL' for p in problems) else 'PASS',
        'problems': problems,
    }


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
    ap = argparse.ArgumentParser(description='docx 结构合法性自检')
    ap.add_argument('docx')
    ap.add_argument('--json', dest='json_out')
    args = ap.parse_args(argv)

    res = check(args.docx)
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
