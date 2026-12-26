#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""verify_diff.py —— 修订前后对比验收（paper-revision 技能，2026-12-27 重建版）

规则：所有断言都比较「原稿(baseline) → 修改稿(target)」两端，
只在 target 比 baseline 更差时判 FAIL；baseline 自身已有的老毛病只记 NOTE，
不算本次回归（与 SKILL.md「任何 check FAIL 先对备份跑同一条命令」一致）。

用法：
    python verify_diff.py 原稿.docx 修改稿.docx
    python verify_diff.py 原稿.docx 修改稿.docx --json report.json
    python verify_diff.py 原稿.docx 修改稿.docx --allow-shrink
    python verify_diff.py --task task.json          # 从 task.json 读路径与期望

退出码：0 全部 PASS；1 有 FAIL；2 用法/读文件错误。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from itertools import zip_longest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import docxlib as D  # noqa: E402

from lxml import etree  # noqa: E402

qn = D.qn
Q = chr(167)
PLACEHOLDER_RE = re.compile(re.escape(Q) + r'\s*\d+\s*' + re.escape(Q))


# --------------------------------------------------------------------------
# 采集
# --------------------------------------------------------------------------
def collect(path: str) -> dict:
    z, root, data = D.open_docx(path)
    body = root.find(qn('body')) if root.find(qn('body')) is not None else root
    all_ps = list(root.iter(qn('p')))
    all_text = ''.join(t.text or '' for t in root.iter(qn('t')))
    drawing = len(list(root.iter(qn('drawing'))))
    pict = len(list(root.iter(qn('pict'))))
    # 上标编号取「全部 run 的全部数字」：Word 会把相邻角标合并成一个 run（如 [2][3][4]），
    # 只取 digits[0] 会漏掉 3、4（2026-12-27 李小康旧配置实测踩到）
    _, sup_empty, sup_field_runs = D.superscript_detail(root)
    sup_nums = []
    for txt, is_empty in D.superscript_runs(root):
        if is_empty:
            continue
        sup_nums.extend(int(x) for x in re.findall(r'[0-9]+', txt))
    cite_problems = D.check_citation_placement(root)

    # XML 部件解析
    bad = []
    for name in z.namelist():
        if name.lower().endswith(('.xml', '.rels')):
            try:
                etree.fromstring(z.read(name))
            except Exception as e:  # noqa: BLE001
                bad.append('%s: %s' % (name, e))
    media = D.list_media(z)
    settings = z.read('word/settings.xml') if 'word/settings.xml' in z.namelist() else b''
    return {
        'path': str(Path(path).resolve()),
        'root': root,  # 仅进程内用，不序列化
        'xml_bad': bad,
        'body_paras': len(body.findall(qn('p'))) if body is not None else 0,
        'all_paras': len(all_ps),
        'tables': len(list(root.iter(qn('tbl')))),
        'sections': len(list(root.iter(qn('sectPr')))),
        'nested_runs': D.check_nested_runs(root),
        'bookmarks': len(list(root.iter(qn('bookmarkStart')))),
        'bookmarks_toc': sum(
            1 for b in root.iter(qn('bookmarkStart'))
            if (b.get(qn('name')) or '').startswith('_Toc')),
        # 有效书签：排除 _Toc（随目录更新重排）与 _GoBack（Word 记录光标位置，存盘常被清）
        'bookmarks_keep': sum(
            1 for b in root.iter(qn('bookmarkStart'))
            if not (b.get(qn('name')) or '').startswith('_Toc')
            and (b.get(qn('name')) or '') != '_GoBack'),
        'drawing': drawing,
        'pict': pict,
        'media_count': len(media),
        'chars_cn': len(re.findall(r'[\u4e00-\u9fff]', all_text)),
        'chars_total': len(re.sub(r'\s+', '', all_text)),
        'sup_count': len(sup_nums),
        'sup_nums': sup_nums,
        'sup_empty': sup_empty,
        'cite_problems': cite_problems,
        'placeholder': len(PLACEHOLDER_RE.findall(all_text)),
        'ins': len(list(root.iter(qn('ins')))),
        'del': len(list(root.iter(qn('del')))),
        'toc_paras': sum(
            1 for p in all_ps
            if (D.para_style(p) or '').lower().startswith('toc')
        ),
        'has_update_fields': (b'updateFields' in settings),
        'comments': len(D.list_comments(z)),
        'comment_refs': len(list(root.iter(qn('commentReference')))),
        'body_last_is_sectPr': bool(
            body is not None and len(body) and body[-1].tag == qn('sectPr')),
        'text': all_text,
        'para_texts': [D.get_text(p).strip() for p in all_ps],
    }


# --------------------------------------------------------------------------
# 断言
# --------------------------------------------------------------------------
class Report:
    def __init__(self):
        self.rows = []          # (status, name, detail)

    def add(self, status: str, name: str, detail: str):
        self.rows.append((status, name, detail))

    def check(self, cond: bool, name: str, ok_detail: str, fail_detail: str,
              note_detail: str = ''):
        if cond:
            self.add('PASS', name, ok_detail if not note_detail else ok_detail + '；' + note_detail)
        else:
            self.add('FAIL', name, fail_detail)

    def fail(self, name, detail):
        self.add('FAIL', name, detail)

    def warn(self, name, detail):
        self.add('WARN', name, detail)

    @property
    def n_fail(self):
        return sum(1 for s, _, _ in self.rows if s == 'FAIL')

    @property
    def n_warn(self):
        return sum(1 for s, _, _ in self.rows if s == 'WARN')


def verify(base_path: str, target_path: str, *, allow_shrink=False,
           allow_sup_decrease=False, expect=None, require_text=(),
           forbid_text=(), verbose=True, legacy=None) -> Report:
    B = collect(base_path)
    T = collect(target_path)
    expect = expect or {}
    rep = Report()

    # 0) XML 合法性：target 不劣于 baseline
    rep.check(len(T['xml_bad']) <= len(B['xml_bad']), 'xml.parses',
              '全部 XML 部件可解析',
              '有 %d 个 XML 部件解析失败: %s' % (len(T['xml_bad']), T['xml_bad'][:2]))

    # 1) 嵌套 run（上标被嵌进正文 run → Word 判需修复）
    rep.check(T['nested_runs'] <= B['nested_runs'], 'doc.no_nested_runs',
              '嵌套 run = %d（原稿 %d）' % (T['nested_runs'], B['nested_runs']),
              '嵌套 run 增多：%d → %d（结构非法，见 docxlib 文档）'
              % (B['nested_runs'], T['nested_runs']))

    # 2) 表格数不减少
    rep.check(T['tables'] >= B['tables'], 'doc.tables',
              '表格 %d → %d' % (B['tables'], T['tables']),
              '表格减少：%d → %d（有表被删）' % (B['tables'], T['tables']))

    # 3) 节数不减少
    rep.check(T['sections'] >= B['sections'], 'doc.sections',
              '节 %d → %d' % (B['sections'], T['sections']),
              '节数减少：%d → %d' % (B['sections'], T['sections']))

    # 4) 书签不减少（_Toc 书签被整段重写会吞）
    #    _Toc 书签在 Word 更新目录域时会被重排（合法），单独作 WARN 处理
    b_nt, t_nt = B['bookmarks_keep'], T['bookmarks_keep']
    rep.check(t_nt >= b_nt, 'doc.bookmarks',
              '有效书签（不含 _Toc/_GoBack）%d → %d（_Toc %d → %d）'
              % (b_nt, t_nt, B['bookmarks_toc'], T['bookmarks_toc']),
              '有效书签减少：%d → %d（整段重写吃掉了书签？）' % (b_nt, t_nt))
    if T['bookmarks_toc'] < B['bookmarks_toc']:
        rep.warn('doc.bookmarks_toc',
                 '_Toc 书签 %d → %d（Word 更新目录域会重排 _Toc 书签；未更目录却减少则要查）'
                 % (B['bookmarks_toc'], T['bookmarks_toc']))

    # 5) 图片不减少
    b_img, t_img = B['drawing'] + B['pict'], T['drawing'] + T['pict']
    rep.check(t_img >= b_img and T['media_count'] >= B['media_count'], 'doc.images',
              '图引用 %d → %d，media 部件 %d → %d'
              % (b_img, t_img, B['media_count'], T['media_count']),
              '图片减少：图引用 %d → %d，media %d → %d（保存丢图）'
              % (b_img, t_img, B['media_count'], T['media_count']))

    # 6) 正文字数不缩水（降重/改稿规则；--allow-shrink 可关）
    if allow_shrink:
        rep.check(True, 'doc.chars_cn',
                  '汉字 %d → %d（--allow-shrink，允许减少）'
                  % (B['chars_cn'], T['chars_cn']), '')
    else:
        rep.check(T['chars_cn'] >= B['chars_cn'], 'doc.chars_cn',
                  '汉字 %d → %d' % (B['chars_cn'], T['chars_cn']),
                  '汉字减少：%d → %d（少 %d 字；如需允许删减请加 --allow-shrink）'
                  % (B['chars_cn'], T['chars_cn'], B['chars_cn'] - T['chars_cn']))

    # 7) 角标落点问题不增多
    rep.check(len(T['cite_problems']) <= len(B['cite_problems']), 'doc.citation_placement',
              '角标落点问题 %d → %d' % (len(B['cite_problems']), len(T['cite_problems'])),
              '角标落点问题增多：%d → %d；例：%s'
              % (len(B['cite_problems']), len(T['cite_problems']),
                 (T['cite_problems'] or [''])[0][:80]))

    # 8) 占位符残留
    rep.check(T['placeholder'] <= B['placeholder'], 'doc.placeholder_residue',
              '无 §n§ 占位符残留',
              '有 %d 处 §n§ 占位符未转成上标（原稿 %d）'
              % (T['placeholder'], B['placeholder']))

    # 9) 上标数不减少
    if allow_sup_decrease:
        rep.check(True, 'doc.superscript_count',
                  '上标 %d → %d（--allow-sup-decrease）'
                  % (B['sup_count'], T['sup_count']), '')
    else:
        rep.check(T['sup_count'] >= B['sup_count'], 'doc.superscript_count',
                  '上标编号 %d → %d' % (B['sup_count'], T['sup_count']),
                  '上标减少：%d → %d（角标被吃？可用 --allow-sup-decrease 解除）'
                  % (B['sup_count'], T['sup_count']))
    if T['sup_empty'] > B['sup_empty']:
        rep.warn('doc.superscript_empty_text',
                 '空文本上标 %d → %d（带 <w:t> 却为空的上标）'
                 % (B['sup_empty'], T['sup_empty']))

    # 10) 目录段不消失
    if B['toc_paras'] > 0:
        rep.check(T['toc_paras'] > 0, 'doc.toc_present',
                  '目录段 %d → %d' % (B['toc_paras'], T['toc_paras']),
                  '原稿有 %d 个目录段，修改稿一个不剩（目录被删）' % B['toc_paras'])

    # 11) body 末尾仍是 sectPr
    if B['body_last_is_sectPr']:
        rep.check(T['body_last_is_sectPr'], 'doc.body_tail',
                  'body 末元素仍为 sectPr',
                  'body 末元素不是 sectPr（节属性被移到别处，页码/纸张可能失效）')

    # 12) 未接受修订提示
    if T['ins'] + T['del'] > B['ins'] + B['del']:
        rep.warn('doc.tracked_changes',
                 '修订标记增多：ins %d→%d，del %d→%d（交付前应接受修订或说明）'
                 % (B['ins'], T['ins'], B['del'], T['del']))

    # 13) 文字改动量（信息项，不变则 WARN）
    pa, pb = B['para_texts'], T['para_texts']
    changed = sum(1 for x, y in zip_longest(pa, pb) if (x or '') != (y or ''))
    rep.add('PASS' if changed else 'WARN', 'doc.text_diff',
            '段落文本有 %d 段发生变化（全部段 %d → %d）'
            % (changed, B['all_paras'], T['all_paras'])
            if changed else '未检测到任何段落文本变化（只改了格式？）')

    # 14) task.json 显式期望 + 15) require/forbid
    _apply_expect(rep, T, expect, require_text, forbid_text, base_text=B['text'])
    if legacy:
        _legacy_checks(rep, T, legacy)
    return rep


def _apply_expect(rep, T, expect, require_text=(), forbid_text=(), base_text=None):
    """新版 task.json 的 expect / require_text / forbid_text 检查。"""
    expect = expect or {}
    if expect:
        for key, field in (
            ('tables_min', 'tables'),
            ('body_tables_min', 'tables'),
            ('sections', 'sections'),
            ('bookmarks_min', 'bookmarks'),
            ('media_min', 'media_count'),
            ('chars_cn_min', 'chars_cn'),
            ('superscript_min', 'sup_count'),
        ):
            if key in expect:
                want = expect[key]
                got = T[field]
                rep.check(got >= want, 'task.%s' % key,
                          '%s = %d（要求 ≥ %d）' % (field, got, want),
                          '%s = %d，低于 task.json 要求 ≥ %d' % (field, got, want))
        for key in ('tables', 'bookmarks', 'media_count', 'chars_cn'):
            if key in expect:
                want = expect[key]
                got = T[key]
                rep.check(got == want, 'task.%s' % key,
                          '%s = %d（要求 = %d）' % (key, got, want),
                          '%s = %d，不等于 task.json 要求 %d' % (key, got, want))
    for s in require_text:
        rep.check(s in T['text'], 'task.require_text(%s)' % s[:18],
                  '修改稿包含要求的文本',
                  '修改稿缺少要求的文本：%r' % s)
        if base_text is not None and s in base_text:
            rep.warn('task.require_text_baseline(%s)' % s[:18],
                     '该文本原稿已存在，反向自测无法区分（换一个只在新稿出现的锚点）')
    for s in forbid_text:
        if base_text is not None:
            cond = (s not in T['text']) or (s in base_text)
        else:
            cond = s not in T['text']
        rep.check(cond, 'task.forbid_text(%s)' % s[:18],
                  '修改稿中已无该文本',
                  '修改稿仍含禁止文本：%r' % s)


def _body_tables(root):
    """按 body 顺序产出 (表格, 上方最近非空段文本)。"""
    body = root.find(qn('body'))
    out = []
    if body is None:
        return out
    recent = ''
    for child in body:
        if child.tag == qn('p'):
            t = D.get_text(child).strip()
            if t:
                recent = t
        elif child.tag == qn('tbl'):
            out.append((child, recent))
            recent = ''
    return out


def _is_heading_para(p, styles, extra_styles=()):
    sid = D.para_style(p)
    if sid and sid in (extra_styles or ()):
        return True
    pPr = p.find(qn('pPr'))
    if pPr is not None:
        ol = pPr.find(qn('outlineLvl'))
        if ol is not None and ol.get(qn('val')) not in (None, '9'):
            return True
    nm = (styles.get(sid) or '').strip().lower()
    return bool(re.match(r'heading\s*[1-9]', nm) or re.match(r'标题\s*[1-9一二三四五六七八九]', nm))


def _legacy_checks(rep, T, cfg):
    """旧版 task.json（refCount / superscripts / sections / expectTables / media /
    docCounts / fontChecks / commentFilesExpectZero / requireHeadingsNotBold ...）兼容层。
    未实现的键（formatChecks 等）记 SKIP，不判 FAIL。
    """
    root = T['root']
    z = zipfile.ZipFile(T['path'])
    names = set(z.namelist())
    styles = D.read_styles(z)

    # 参考文献条数
    if 'refCount' in cfg:
        try:
            import check_refs
            r = check_refs.check(T['path'],
                                 heading_text=cfg.get('refHeadingText') or '参考文献',
                                 end_markers=cfg.get('refEndMarkers'))
            got = r.get('entries', 0)
        except Exception as e:  # noqa: BLE001
            got = -1
            rep.warn('cfg.refCount', '统计参考文献条数失败: %r' % e)
        want = int(cfg['refCount'])
        rep.check(got == want, 'cfg.refCount',
                  '参考文献 %d 条（task.json refCount=%d）' % (got, want),
                  '参考文献 %d 条，与 refCount=%d 不符' % (got, want))

    # 上标
    sup = cfg.get('superscripts') or {}
    nums = T['sup_nums']
    if 'expectCount' in sup:
        want = int(sup['expectCount'])
        got = T['sup_count']
        rep.check(got == want, 'cfg.superscripts.count',
                  '上标 %d 个（要求 %d）' % (got, want),
                  '上标 %d 个，与 expectCount=%d 不符' % (got, want))
    if 'expectCoverage' in sup:
        cov = int(sup['expectCoverage'])
        missing = sorted(set(range(1, cov + 1)) - set(nums))
        rep.check(not missing, 'cfg.superscripts.coverage',
                  '角标编号覆盖 1..%d' % cov,
                  '角标编号缺少: %s' % missing[:12])
    if 'maxEmpty' in sup:
        me = int(sup['maxEmpty'])
        rep.check(T['sup_empty'] <= me, 'cfg.superscripts.maxEmpty',
                  '空文本上标 %d ≤ %d' % (T['sup_empty'], me),
                  '空文本上标 %d，超过 maxEmpty=%d' % (T['sup_empty'], me))

    # 分节页码
    sect = cfg.get('sections') or {}
    sects = list(root.iter(qn('sectPr')))
    if 'count' in sect:
        want = int(sect['count'])
        got = len(sects)
        rep.check(got == want, 'cfg.sections.count',
                  'sectPr %d 个（要求 %d）' % (got, want),
                  'sectPr %d 个，与 task.json count=%d 不符' % (got, want))
    if 'expected' in sect:
        got = []
        for s in sects:
            pg = s.find(qn('pgNumType'))
            if pg is not None:
                got.append((pg.get(qn('fmt')), pg.get(qn('start'))))
        want = [(e.get('fmt'), str(e.get('start')) if e.get('start') is not None else None)
                for e in (sect.get('expected') or [])]
        rep.check(got == want, 'cfg.sections.expected',
                  '各节页码格式一致: %s' % (got,),
                  '各节页码格式不符: 实际 %s ≠ 要求 %s' % (got, want))

    # 关键表格（按题注文字定位）
    for spec in cfg.get('expectTables') or []:
        cap_sub = spec.get('captionContains') or spec.get('label') or ''
        want = spec.get('rows')
        hit = None
        for tbl, cap in _body_tables(root):
            if cap_sub and cap_sub in (cap or ''):
                hit = tbl
                break
        key = 'cfg.expectTables[%s]' % cap_sub[:18]
        if hit is None:
            rep.fail(key, '找不到题注含「%s」的表格' % cap_sub)
            continue
        got = len(hit.findall(qn('tr')))
        if want is None:
            rep.add('PASS', key, '找到，%d 行' % got)
        else:
            rep.check(got == int(want), key, '表格行数 %d（要求 %d）' % (got, int(want)),
                      '行数 %d，要求 %d' % (got, int(want)))

    # 表格（按 body 内序号，0 起）
    body = root.find(qn('body'))
    btbls = body.findall(qn('tbl')) if body is not None else []
    for spec in cfg.get('tables') or []:
        idx = spec.get('index')
        want = spec.get('rows')
        label = spec.get('label') or ('#%s' % idx)
        key = 'cfg.tables[%s]' % label[:18]
        if idx is None or not (0 <= idx < len(btbls)):
            rep.fail(key, '表格序号 %s 越界（body 表 %d 个）' % (idx, len(btbls)))
            continue
        got = len(btbls[idx].findall(qn('tr')))
        if want is not None:
            rep.check(got == int(want), key,
                      '%d 行（要求 %d）' % (got, int(want)),
                      '表格 %s 行数 %d，要求 %d' % (label, got, int(want)))

    # 替换图字节数
    for part, size in (cfg.get('media') or {}).items():
        key = 'cfg.media[%s]' % part
        if part not in names:
            rep.fail(key, 'zip 中没有部件 %s' % part)
            continue
        got = z.getinfo(part).file_size
        rep.check(got == int(size), key, '%s 字节一致（%d）' % (part, got),
                  '%s 字节 %d ≠ 要求 %d' % (part, got, int(size)))

    # 字体抽查（run rFonts → 段落样式 → 默认段落样式 逐级找有效 eastAsia）
    style_fonts = {}
    default_style_id = None
    if cfg.get('fontChecks'):
        if 'word/styles.xml' in names:
            sroot = etree.fromstring(z.read('word/styles.xml'))
            for st in sroot.iter(qn('style')):
                if st.get(qn('type')) != 'paragraph':
                    continue
                rf = st.find('.//' + qn('rFonts'))
                if rf is not None and rf.get(qn('eastAsia')):
                    style_fonts[st.get(qn('styleId'))] = rf.get(qn('eastAsia'))
                if st.get(qn('default')) in ('1', 'true'):
                    default_style_id = st.get(qn('styleId'))
        for spec in cfg.get('fontChecks') or []:
            needle = spec.get('paragraphContains') or ''
            want = spec.get('expectEastAsia') or ''
            p = None
            for cand in root.iter(qn('p')):
                if needle and needle in D.get_text(cand):
                    p = cand
                    break
            key = 'cfg.fontChecks[%s]' % needle[:16]
            if p is None:
                rep.fail(key, '找不到含「%s」的段落' % needle)
                continue
            fonts = []
            for r in p.iter(qn('r')):
                rPr = r.find(qn('rPr'))
                rf = rPr.find(qn('rFonts')) if rPr is not None else None
                if rf is not None and rf.get(qn('eastAsia')):
                    fonts.append(rf.get(qn('eastAsia')))
            src = 'run'
            if want not in fonts:
                sid = D.para_style(p) or default_style_id
                if style_fonts.get(sid) == want:
                    fonts.append(want)
                    src = '样式继承'
            rep.check(want in fonts, key,
                      '段落 eastAsia 含「%s」（%s）' % (want, src),
                      '段落「%s」的 eastAsia 为 %s，未见「%s」'
                      % (needle[:16], sorted(set(f for f in fonts if f))[:5], want))

    # 批注清零
    if cfg.get('commentFilesExpectZero'):
        has_part = 'word/comments.xml' in names
        rep.check(T['comments'] == 0 and T['comment_refs'] == 0 and not has_part,
                  'cfg.commentFilesExpectZero',
                  '批注已清空（无 comments.xml、无批注标记）',
                  '批注未清空：comments 条=%d 标记=%d 部件存在=%s'
                  % (T['comments'], T['comment_refs'], has_part))

    # document.xml 原始子串计数（结构不变量）
    dc = cfg.get('docCounts') or {}
    if dc:
        xml_text = z.read('word/document.xml').decode('utf-8', 'ignore')
        for token, want in dc.items():
            got = xml_text.count(token)
            rep.check(got == int(want), 'cfg.docCounts[%s]' % token,
                      '%s × %d' % (token, got),
                      '%s 计数 %d，要求 %d' % (token, got, int(want)))

    # 标题不加粗
    if cfg.get('requireHeadingsNotBold'):
        extra = set(cfg.get('headingStyles') or [])
        bad = 0
        bad_txt = []
        for p in root.iter(qn('p')):
            if not _is_heading_para(p, styles, extra):
                continue
            bold = False
            for b in p.iter(qn('b')):
                if b.get(qn('val')) not in ('0', 'false', 'off'):
                    bold = True
                    break
            if bold:
                bad += 1
                if len(bad_txt) < 3:
                    bad_txt.append(D.get_text(p).strip()[:22])
        rep.check(bad == 0, 'cfg.requireHeadingsNotBold', '标题均未加粗',
                  '%d 个标题仍加粗: %s' % (bad, bad_txt))

    # 旧配置里重建版未实现的键 → 如实 SKIP
    unsupported = [k for k in ('formatChecks', 'refHeadingStyle', 'headingStyles',
                               'refFirst', 'refLast')
                   if cfg.get(k) and k != 'headingStyles']
    if unsupported:
        rep.add('SKIP', 'cfg.unsupported',
                '旧配置键未在重建版实现（不判失败）: %s' % ', '.join(unsupported))


def verify_single(target_path, *, expect=None, require_text=(), forbid_text=(),
                  legacy=None):
    """单文件验收（旧版 --config 用法：只给成品 docx，无基线）。"""
    T = collect(target_path)
    rep = Report()
    rep.check(len(T['xml_bad']) == 0, 'xml.parses', '全部 XML 部件可解析',
              '有 %d 个 XML 部件解析失败: %s' % (len(T['xml_bad']), T['xml_bad'][:2]))
    rep.check(T['nested_runs'] == 0, 'doc.no_nested_runs', '无嵌套 run',
              '嵌套 run %d 处（Word 会判文件需修复）' % T['nested_runs'])
    rep.check(len(T['cite_problems']) == 0, 'doc.citation_placement', '角标落点无问题',
              '角标落点问题 %d 条: %s'
              % (len(T['cite_problems']), (T['cite_problems'] or [''])[0][:60]))
    rep.check(T['placeholder'] == 0, 'doc.placeholder_residue', '无 §n§ 占位符',
              '§n§ 占位符 %d 处' % T['placeholder'])
    rep.check(T['body_last_is_sectPr'], 'doc.body_tail', 'body 末元素为 sectPr',
              'body 末元素不是 sectPr')
    if T['ins'] + T['del'] > 0:
        rep.warn('doc.tracked_changes',
                 '存在修订标记 ins=%d del=%d（交付前应接受）' % (T['ins'], T['del']))
    rep.add('SKIP', 'doc.invariants',
            '单文件模式：无基线，跳过前后对比（表格/书签/图片/字数等）')
    _apply_expect(rep, T, expect or {}, require_text, forbid_text)
    if legacy:
        _legacy_checks(rep, T, legacy)
    return rep


def print_report(rep: Report, base_path='', target_path=''):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
    print('基线: %s' % (base_path or '（单文件模式：无基线）'))
    print('修改: %s' % target_path)
    print('-' * 70)
    for status, name, detail in rep.rows:
        print('[%s] %-34s %s' % (status, name, detail))
    print('-' * 70)
    n_pass = sum(1 for s, _, _ in rep.rows if s == 'PASS')
    n_skip = sum(1 for s, _, _ in rep.rows if s == 'SKIP')
    print('合计: PASS %d / FAIL %d / WARN %d%s'
          % (n_pass, rep.n_fail, rep.n_warn, (' / SKIP %d' % n_skip) if n_skip else ''))
    print('RESULT: %s' % ('PASS' if rep.n_fail == 0 else 'FAIL'))


_LEGACY_KEYS = ('refCount', 'superscripts', 'sections', 'docCounts', 'expectTables',
                'formatChecks', 'media', 'fontChecks', 'commentFilesExpectZero',
                'tables', 'requireHeadingsNotBold', 'refHeadingText')


def main(argv=None):
    ap = argparse.ArgumentParser(description='论文修订验收（新版 --task / 旧版 --config 兼容）')
    ap.add_argument('base', nargs='?')
    ap.add_argument('target', nargs='?')
    ap.add_argument('--task', help='task.json 路径（新版 schema：source_docx/target_docx/expect）')
    ap.add_argument('--config', help='旧版 task.json（camelCase：refCount/superscripts/…）；'
                                     '只给一个 docx 时按单文件模式验收')
    ap.add_argument('--json', dest='json_out', help='把报告写成 JSON')
    ap.add_argument('--allow-shrink', action='store_true', help='允许汉字数减少')
    ap.add_argument('--allow-sup-decrease', action='store_true', help='允许上标数减少')
    ap.add_argument('--expect', action='append', default=[], metavar='KEY=NUM',
                    help='临时期望，如 --expect tables=12')
    ap.add_argument('--require-text', action='append', default=[], help='修改稿必须包含的文本')
    ap.add_argument('--forbid-text', action='append', default=[], help='修改稿必须不含的文本')
    args = ap.parse_args(argv)

    expect = {}
    pos = [x for x in (args.base, args.target) if x]
    require_text = list(args.require_text)
    forbid_text = list(args.forbid_text)
    cfg_path = args.task or args.config
    cfg = None
    legacy = None
    is_legacy = False

    if cfg_path:
        tp = Path(cfg_path)
        if not tp.exists():
            print('配置文件不存在: %s' % tp, file=sys.stderr)
            return 2
        cfg = json.loads(tp.read_text(encoding='utf-8'))
        is_legacy = any(k in cfg for k in _LEGACY_KEYS)
        if is_legacy:
            legacy = cfg
        else:
            expect.update(cfg.get('expect') or {})
            require_text += list(cfg.get('require_text') or [])
            forbid_text += list(cfg.get('forbid_text') or [])
            if cfg.get('allow_shrink'):
                args.allow_shrink = True
            if cfg.get('allow_sup_decrease'):
                args.allow_sup_decrease = True

    # 解析 base / target
    if len(pos) == 1 and is_legacy:
        base, target = None, pos[0]          # 旧用法：verify 成品.docx --config task.json
    elif len(pos) == 2:
        base, target = pos[0], pos[1]
    elif len(pos) == 1:
        target = pos[0]
        base = (cfg or {}).get('source_docx') or (cfg or {}).get('baseline_docx')
    elif cfg and not is_legacy:
        base = cfg.get('source_docx') or cfg.get('baseline_docx')
        target = cfg.get('target_docx')
    else:
        base = target = None

    for kv in args.expect:
        if '=' in kv:
            k, v = kv.split('=', 1)
            expect[k.strip()] = int(v)

    if not target:
        ap.error('需要 target docx（旧版：成品.docx --config task.json；新版：--task task.json）')
    if base is not None and not Path(base).exists():
        print('基线文件不存在: %s' % base, file=sys.stderr)
        return 2
    if not Path(target).exists():
        print('文件不存在: %s' % target, file=sys.stderr)
        return 2

    try:
        if base:
            rep = verify(base, target, allow_shrink=args.allow_shrink,
                         allow_sup_decrease=args.allow_sup_decrease,
                         expect=expect, require_text=require_text,
                         forbid_text=forbid_text, legacy=legacy)
        else:
            rep = verify_single(target, expect=expect, require_text=require_text,
                                forbid_text=forbid_text, legacy=legacy)
    except Exception as e:  # noqa: BLE001
        print('验收异常: %r' % e, file=sys.stderr)
        return 2
    print_report(rep, base, target)
    if args.json_out:
        Path(args.json_out).write_text(json.dumps(
            {'base': base, 'target': target,
             'result': 'PASS' if rep.n_fail == 0 else 'FAIL',
             'rows': [{'status': s, 'name': n, 'detail': d} for s, n, d in rep.rows]},
            ensure_ascii=False, indent=2), encoding='utf-8')
        print('报告 JSON: %s' % args.json_out)
    return 0 if rep.n_fail == 0 else 1


if __name__ == '__main__':
    sys.exit(main())
