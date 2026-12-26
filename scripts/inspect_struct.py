#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""inspect_struct.py —— 论文 docx 结构探查（paper-revision 技能，2026-12-27 重建版）

第一步永远是探查：先看清文档结构，再谈改动。
输出段落/表格/节/图片/上标/标题/目录域/批注/脚注/修订等全部结构统计，
并可选导出 task.json 模板，供 verify_revision.py 做前后对比验收。

用法（解释器用绝对路径，见 SKILL.md「环境」）:
    python inspect_struct.py 论文.docx
    python inspect_struct.py 论文.docx --json out.json
    python inspect_struct.py 论文.docx --list 40          # 列出标题（上限 40）
    python inspect_struct.py 论文.docx --emit-task task.json   # 生成 task.json 模板
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import docxlib as D  # noqa: E402

from lxml import etree  # noqa: E402

qn = D.qn
W = D.W
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'

_CN_DIGIT = {'一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9}


def _xml_parts(z):
    """返回无法解析的 xml 部件列表（空 = 全部合法）。"""
    bad = []
    for name in z.namelist():
        low = name.lower()
        if not (low.endswith('.xml') or low.endswith('.rels')):
            continue
        try:
            etree.fromstring(z.read(name))
        except Exception as e:  # noqa: BLE001
            bad.append('%s: %s' % (name, e))
    return bad


def _heading_level(p, styles):
    """返回标题级别（1 起），非标题返回 None。

    判定两条路：pPr/outlineLvl 优先；其次看 pStyle 对应的样式名
    （heading 1 / 标题 1）或 styleId 本身（"1"、"2" 这类 Word 内置标题样式号，
    Word 另存后会重映射 styleId，所以必须同时看 styles.xml 的样式名）。
    """
    pPr = p.find(qn('pPr'))
    if pPr is not None:
        ol = pPr.find(qn('outlineLvl'))
        if ol is not None and ol.get(qn('val')) not in (None, '9'):
            try:
                lv = int(ol.get(qn('val'))) + 1
                if 1 <= lv <= 9:
                    return lv
            except ValueError:
                pass
    sid = D.para_style(p)
    if not sid:
        return None
    nm = (styles.get(sid) or '').strip().lower()
    m = re.match(r'heading\s*([1-9])', nm)
    if m:
        return int(m.group(1))
    m = re.match(r'标题\s*([1-9一二三四五六七八九])', nm)
    if m:
        g = m.group(1)
        return int(g) if g.isdigit() else _CN_DIGIT[g]
    return None


def _toc_style(p, styles):
    """段落是否目录样式（TOC1 / toc 1 / 目录 1）。"""
    sid = (D.para_style(p) or '').lower()
    nm = (styles.get(sid) or '').strip().lower()
    return sid.startswith('toc') or nm.startswith('toc') or nm.startswith('目录')


def _is_toc_field_para(p):
    """段落是否包含 TOC 域指令。"""
    for it in p.iter(qn('instrText')):
        if 'TOC' in (it.text or '').upper():
            return True
    return False


def inspect(path: str) -> dict:
    z, root, data = D.open_docx(path)
    styles = D.read_styles(z)
    body = root.find(qn('body'))

    body_ps = body.findall(qn('p')) if body is not None else []
    all_ps = list(root.iter(qn('p')))
    body_tbls = body.findall(qn('tbl')) if body is not None else []
    all_tbls = list(root.iter(qn('tbl')))
    sects = list(root.iter(qn('sectPr')))

    all_text = ''.join(t.text or '' for t in root.iter(qn('t')))
    chars_cn = len(re.findall(r'[\u4e00-\u9fff]', all_text))
    chars_total = len(re.sub(r'\s+', '', all_text))

    # ---- 图片 ----
    drawings = list(root.iter(qn('drawing')))
    picts = list(root.iter(qn('pict')))
    anchors = 0
    inlines = 0
    for d in drawings:
        anchors += len(list(d.iter('{%s}anchor' % WP)))
        inlines += len(list(d.iter('{%s}inline' % WP)))
    media = D.list_media(z)

    # ---- 上标 / 引用 ----
    # 编号按「每个上标 run 的全部数字」统计：Word 会合并相邻角标（[2][3][4] 一个 run）
    _, sup_empty, sup_field_runs = D.superscript_detail(root)
    sup_nums = []
    for txt, is_empty in D.superscript_runs(root):
        if is_empty:
            continue
        sup_nums.extend(int(x) for x in re.findall(r'[0-9]+', txt))
    cite_problems = D.check_citation_placement(root)
    nested = D.check_nested_runs(root)

    # ---- 标题 ----
    headings = []
    for i, p in enumerate(all_ps):
        txt = D.get_text(p).strip()
        if not txt or len(txt) > 80:
            continue
        lv = _heading_level(p, styles)
        if lv:
            headings.append({'level': lv, 'text': txt, 'style': D.para_style(p)})

    # ---- 目录 ----
    toc_paras = [p for p in all_ps if _toc_style(p, styles)]
    toc_field = [p for p in all_ps if _is_toc_field_para(p)]
    toc_hlink = sum(len(list(p.iter(qn('hyperlink')))) for p in toc_paras)
    # 目录页数：连续 toc 段落所在页未知，这里只报条目数

    # ---- 域 / 更新标记 ----
    fld_begin = len(list(root.iter(qn('fldChar'))))  # 含 begin/separate/end 全部
    fld_simple = len(list(root.iter(qn('fldSimple'))))
    update_fields = None
    settings_name = 'word/settings.xml'
    if settings_name in z.namelist():
        sroot = etree.fromstring(z.read(settings_name))
        uf = sroot.find(qn('updateFields'))
        if uf is not None:
            update_fields = (uf.get(qn('val')) or 'true').lower() not in ('0', 'false')

    # ---- 书签 ----
    bm_starts = list(root.iter(qn('bookmarkStart')))
    bm_toc = [b for b in bm_starts if (b.get(qn('name')) or '').startswith('_Toc')]

    # ---- 批注 / 脚注 / 修订 ----
    comments = D.list_comments(z)
    comment_refs = len(list(root.iter(qn('commentReference'))))

    footnotes = 0
    if 'word/footnotes.xml' in z.namelist():
        froot = etree.fromstring(z.read('word/footnotes.xml'))
        for fn in froot.iter(qn('footnote')):
            try:
                if int(fn.get(qn('id')) or 0) >= 1:
                    footnotes += 1
            except ValueError:
                pass
    endnotes = 0
    if 'word/endnotes.xml' in z.namelist():
        eroot = etree.fromstring(z.read('word/endnotes.xml'))
        for en in eroot.iter(qn('endnote')):
            try:
                if int(en.get(qn('id')) or 0) >= 1:
                    endnotes += 1
            except ValueError:
                pass

    ins = len(list(root.iter(qn('ins'))))
    dels = len(list(root.iter(qn('del'))))

    # ---- 页脚 PAGE 域 ----
    footer_parts = [n for n in z.namelist() if re.match(r'word/footer\d*\.xml', n)]
    footer_page_fields = 0
    footer_textbox = 0
    for fn in footer_parts:
        froot = etree.fromstring(z.read(fn))
        for it in froot.iter(qn('instrText')):
            if 'PAGE' in (it.text or '').upper():
                footer_page_fields += 1
        for it in froot.iter(qn('instrText')):
            pass
        footer_textbox += len(list(froot.iter(qn('txbxContent'))))

    body_last_is_sect = (body is not None and len(body) > 0
                         and body[-1].tag == qn('sectPr'))

    res = {
        'file': str(Path(path).resolve()),
        'size_bytes': Path(path).stat().st_size,
        'sha256': D.sha256_file(path),
        'zip': {
            'entries': len(z.namelist()),
            'media': media,
            'xml_bad': _xml_parts(z),
        },
        'doc': {
            'body_paras': len(body_ps),
            'all_paras': len(all_ps),
            'body_tables': len(body_tbls),
            'all_tables': len(all_tbls),
            'sections': len(sects),
            'nested_runs': nested,
            'bookmarks': len(bm_starts),
            'bookmarks_toc': len(bm_toc),
            'drawings': len(drawings),
            'drawing_anchor': anchors,
            'drawing_inline': inlines,
            'picts': len(picts),
            'media_count': len(media),
            'chars_cn': chars_cn,
            'chars_total': chars_total,
            'body_last_is_sectPr': body_last_is_sect,
        },
        'superscript': {
            'count': len(sup_nums),
            'numbers': sup_nums,
            'empty_text_runs': sup_empty,
            'field_runs': sup_field_runs,
        },
        'citation_problem_count': len(cite_problems),
        'citation_problems': cite_problems[:50],
        'headings': headings,
        'heading_count': len(headings),
        'toc': {
            'para_count': len(toc_paras),
            'field_para_count': len(toc_field),
            'hyperlink_count': toc_hlink,
        },
        'fields': {
            'fldChar_count': fld_begin,
            'fldSimple_count': fld_simple,
            'updateFields': update_fields,
        },
        'comments': len(comments),
        'comment_refs': comment_refs,
        'footnotes': footnotes,
        'endnotes': endnotes,
        'tracked_changes': {'ins': ins, 'del': dels},
        'footer': {
            'parts': footer_parts,
            'page_fields': footer_page_fields,
            'textbox_count': footer_textbox,
        },
        'styles': {
            'count': len(styles),
            'names': {k: v for k, v in list(styles.items())[:120]},
        },
    }
    return res


def _emit_task(res: dict, out: str, src_arg: str):
    d = res['doc']
    task = {
        'task': Path(res['file']).stem,
        'source_docx': src_arg,
        'baseline_docx': src_arg,
        'target_docx': '修改稿.docx',
        'expect': {
            'body_tables_min': d['body_tables'],
            'sections': d['sections'],
            'bookmarks_min': d['bookmarks'],
            'media_min': d['media_count'],
            'chars_cn_min': d['chars_cn'],
            'superscript_min': res['superscript']['count'],
        },
        'forbid_text': [],
        'notes': '由 inspect_docx.py --emit-task 生成，按实际修改情况调整',
    }
    Path(out).write_text(json.dumps(task, ensure_ascii=False, indent=2), encoding='utf-8')
    print('[ok] task 模板已写到 %s' % out)


def _print_summary(res: dict, list_headings: int = 0, show_text: bool = False):
    d = res['doc']
    print('文件: %s' % res['file'])
    print('大小: %.1f KB | sha256: %s...' % (res['size_bytes'] / 1024, res['sha256'][:16]))
    print('XML 部件异常: %s' % (res['zip']['xml_bad'] or '无'))
    print('')
    print('[结构]  body 段=%d  全部段=%d(含表格)  表=%d/%d(全部)  节=%d  嵌套run=%d'
          % (d['body_paras'], d['all_paras'], d['body_tables'], d['all_tables'],
             d['sections'], d['nested_runs']))
    print('[隔离]  书签=%d(目录书签 %d)  图片 drawing=%d(inline=%d, anchor=%d)  pict=%d  media=%d'
          % (d['bookmarks'], d['bookmarks_toc'], d['drawings'], d['drawing_inline'],
             d['drawing_anchor'], d['picts'], d['media_count']))
    print('[文字]  汉字=%d  非空白字符=%d' % (d['chars_cn'], d['chars_total']))
    print('[上标]  上标编号=%d  空文本上标=%d  域run=%d  落点问题=%d'
          % (res['superscript']['count'], res['superscript']['empty_text_runs'],
             res['superscript']['field_runs'], res['citation_problem_count']))
    if res['superscript']['numbers']:
        nums = res['superscript']['numbers']
        print('        编号: %s%s' % (nums[:40], ' ...' if len(nums) > 40 else ''))
    print('[标题]  共 %d 个（样式: %s）'
          % (res['heading_count'], sorted({h['style'] for h in res['headings']})))
    print('[目录]  目录段=%d  含TOC域段=%d  目录超链接=%d  updateFields=%s'
          % (res['toc']['para_count'], res['toc']['field_para_count'],
             res['toc']['hyperlink_count'], res['fields']['updateFields']))
    print('[其他]  批注=%d(标记%d)  脚注=%d  尾注=%d  修订 ins=%d del=%d'
          % (res['comments'], res['comment_refs'], res['footnotes'], res['endnotes'],
             res['tracked_changes']['ins'], res['tracked_changes']['del']))
    print('[页脚]  部件=%d  PAGE域=%d  文本框=%d'
          % (len(res['footer']['parts']), res['footer']['page_fields'],
             res['footer']['textbox_count']))
    if d['drawing_anchor']:
        print('[警告]  存在 %d 个 wp:anchor 浮动图（会自己跳页留空白），建议换 inline'
              % d['drawing_anchor'])
    if res['citation_problems']:
        print('[警告]  角标落点问题前 5 条:')
        for s in res['citation_problems'][:5]:
            print('        - %s' % s)
    if list_headings:
        print('\n[标题列表]')
        for h in res['headings'][:list_headings]:
            print('  %sL%d  %s' % ('  ' * (h['level'] - 1), h['level'], h['text'][:70]))


def main(argv=None):
    ap = argparse.ArgumentParser(description='论文 docx 结构探查')
    ap.add_argument('docx')
    ap.add_argument('--json', dest='json_out', help='把探查结果写成 JSON')
    ap.add_argument('--emit-task', dest='emit_task', help='生成 task.json 模板')
    ap.add_argument('--list', dest='list_n', type=int, default=0, help='列出前 N 个标题')
    args = ap.parse_args(argv)

    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

    res = inspect(args.docx)
    _print_summary(res, list_headings=args.list_n)
    if args.json_out:
        Path(args.json_out).write_text(
            json.dumps(res, ensure_ascii=False, indent=2), encoding='utf-8')
        print('\n[ok] JSON 结果已写到 %s' % args.json_out)
    if args.emit_task:
        _emit_task(res, args.emit_task, args.docx)
    return 0


if __name__ == '__main__':
    sys.exit(main())
