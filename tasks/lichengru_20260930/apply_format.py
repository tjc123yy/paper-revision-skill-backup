# -*- coding: utf-8 -*-
"""李诚汝 论文 —— 第 2 步：按学校格式规范统一全篇格式。

从 _备份_终稿第五稿.docx 出发，产出 lichengru_fmt.docx。

处理内容（全部来自 task.json 的 format 段）：
  1. 章标题 / 一级节标题 / 二级节标题 的字体、字号、加粗、对齐、段前段后
     —— 其中"一级节标题段前 480twips(=24磅=空两行)"就是老师批注
        "格式里要求一级标题上面要空两行，这最新一版里全是有问题的" 的修法。
  2. 正文：宋体 小四、行距 20 磅、首行缩进 2 字符、两端对齐、段前段后 0
  3. 图题注 / 表题注：宋体 五号、居中、段前 6 磅 / 段后 12(或 6) 磅
  4. 参考文献标题 + 条目：宋体 五号、行距 16 磅
  5. 中文摘要 楷体→宋体；关键词标签加粗；Abstract 标题 Arial
  6. 目录样式（toc1/2/3）行距 18 磅
  7. settings.xml 加 updateFields（打开时刷新目录页码）

不整段重写任何段落：只改 pPr 与各 run 的 rPr，图片、书签、域一概不动。
"""
import copy
import json
import os
import re
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import docxlib as D
from lxml import etree
import fmtutil as F


# ---------------------------------------------------------------------------
def block_kind(el):
    if el.tag == D.qn('tbl'):
        return 'table'
    if el.tag != D.qn('p'):
        return 'other'
    return 'para'


def has_image(p):
    if p.find('.//' + D.qn('drawing')) is not None:
        return True
    if p.find('.//' + D.qn('pict')) is not None:
        return True
    return False


def has_linebreak(p):
    return (p.find('.//' + D.qn('br')) is not None
            or p.find('.//' + D.qn('cr')) is not None)


CAP_RE = re.compile(r'^(图|表)\s*[0-9]')


def apply_plan(children, plan, stats):
    """plan: list of (index, role, kw)。index 为 children 中的位置。"""
    for idx, role, kw in plan:
        el = children[idx]
        if el.tag != D.qn('p'):
            stats['skip-' + role] += 1
            continue
        hits = F.paragraph_guard(el)
        pPr = F.pget(el)
        if role == 'chapter':
            F.set_spacing(pPr, before=kw['before'], after=kw['after'], line=kw['line'],
                          line_rule=kw['lineRule'])
            F.set_indent(pPr, first_line=0, first_line_chars=0)
            F.set_jc(pPr, kw['jc'])
        elif role in ('h1', 'h2'):
            F.set_spacing(pPr, before=kw['before'], after=kw['after'], line=kw['line'],
                          line_rule=kw['lineRule'])
            F.set_indent(pPr, first_line=0, first_line_chars=0)
            F.set_jc(pPr, kw['jc'])
        elif role in ('body', 'ref', 'caption', 'ackbody'):
            F.set_spacing(pPr, before=kw['before'], after=kw['after'],
                          line=kw['line'], line_rule=kw['lineRule'])
            if role in ('body', 'ackbody'):
                F.set_indent(pPr, first_line=kw['firstLine'],
                             first_line_chars=kw['firstLineChars'])
            else:
                F.set_indent(pPr, first_line=0, first_line_chars=0)
            if kw.get('jc'):
                F.set_jc(pPr, kw['jc'])
        # 字体：逐 run 设置（只改 rPr）
        for r in F.iter_runs(el):
            txt = ''.join(t.text or '' for t in r.findall(D.qn('t')))
            if not txt:
                # 空 run 也统一，避免下次编辑时格式漂移
                pass
            bold = kw.get('bold_label') and txt.strip() == kw['bold_label']
            if role in ('ref',) and kw.get('prepend_number'):
                index = kw['prepend_number']
                t = r.find(D.qn('t'))
                if t is not None and t.text and not t.text.lstrip().startswith('['):
                    t.text = '[%d] ' % index + t.text
                    kw['prepend_number'] = None      # 只加一次
            F.apply_run_font(
                r,
                east_asia=kw.get('eastAsia'),
                ascii_font=kw.get('ascii'),
                size=kw.get('sz'),
                bold=True if bold else None,
            )
        stats[role] += 1
        if hits:
            stats['guarded-' + role] += 1
    return stats


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument('base')
    ap.add_argument('out')
    ap.add_argument('--config', required=True)
    a = ap.parse_args()

    with open(a.config, 'r', encoding='utf-8') as f:
        cfg = json.load(f)
    fmt = cfg['format']
    stats = {}
    from collections import Counter
    stats = Counter()

    z, root, data = D.open_docx(a.base)
    sroot = etree.fromstring(z.read(D.STYLES))
    children = list(root.find(D.qn('body')))
    style_map = D.read_styles(z)

    # ---------- 1. 整类样式：目录 ----------
    toc = fmt['toc']
    for sid in ('21', '23', '14'):
        F.set_style_paragraph(sroot, sid,
                              {'eastAsia': toc['eastAsia'], 'ascii': toc['ascii'],
                               'sz': toc['sz'], 'bold': False},
                              {'line': toc['line'], 'lineRule': toc['lineRule'],
                               'before': 0, 'after': 0},
                              keep_bold=False)

    # ---------- 2. 找出各区段边界 ----------
    def find_idx(pred, start=0):
        for i in range(start, len(children)):
            if block_kind(children[i]) != 'para':
                continue
            t = D.get_text(children[i]).strip()
            if pred(t, D.para_style(children[i])):
                return i
        return None

    i_ch1 = find_idx(lambda t, s: s == '2' and t.startswith('绪言'))
    i_ref = find_idx(lambda t, s: s != '21' and t.startswith('参考文献'))
    i_ack = find_idx(lambda t, s: s != '21' and t.startswith('致'))
    i_abs = find_idx(lambda t, s: t.startswith('摘') and '要' in t and s != '21')
    i_abs_en = find_idx(lambda t, s: t.strip().lower() == 'abstract')
    i_ai = find_idx(lambda t, s: t.startswith('四川大学本科毕业论文') and 'AI' in t)
    i_toc = find_idx(lambda t, s: t.startswith('目') and len(t) <= 4 and s == '2')
    print('边界: 摘要=%s Abstract=%s 目录=%s 正文首章=%s 参考文献=%s 致谢=%s AI声明=%s'
          % (i_abs, i_abs_en, i_toc, i_ch1, i_ref, i_ack, i_ai))
    assert None not in (i_abs, i_abs_en, i_toc, i_ch1, i_ref, i_ack, i_ai), '边界定位失败'

    plan = []

    # ---------- 3. 章标题 / 节标题（只在正文区内 + 参考文献标题） ----------
    f2, f3, f4 = fmt['chapter'], fmt['h1'], fmt['h2']
    for i in range(i_ch1, i_ack):
        el = children[i]
        if block_kind(el) != 'para':
            continue
        sid = D.para_style(el)
        t = D.get_text(el).strip()
        if not t:
            continue
        if sid == '2':
            plan.append((i, 'chapter', dict(f2)))
        elif sid == '3':
            plan.append((i, 'h1', dict(f3)))
        elif sid == '4':
            plan.append((i, 'h2', dict(f4)))

    # 参考文献标题 / 致谢标题 / 目录标题（无 pStyle，按文本定位）
    plan.append((i_ref, 'chapter', dict(f2)))
    plan.append((i_ack, 'chapter', dict(f2)))
    plan.append((i_toc, 'chapter', dict(f2)))

    # ---------- 4. 正文 / 题注 / 参考文献条目 ----------
    cap_kw_fig = dict(fmt['captionFigure'])
    cap_kw_tbl = dict(fmt['captionTable'])
    ref_kw = dict(fmt['ref'])
    ref_no = 0
    for i in range(i_ch1, i_ack):
        el = children[i]
        if block_kind(el) != 'para':
            continue
        sid = D.para_style(el)
        t = D.get_text(el).strip()
        if not t:
            continue
        if sid in ('2', '3', '4'):
            continue
        if CAP_RE.match(t):
            # 判定图题注 / 表题注：前一个块是含图段落 -> 图；后一个块是表格 -> 表
            prev_img = False
            j = i - 1
            while j >= 0 and block_kind(children[j]) == 'other':
                j -= 1
            if j >= 0 and block_kind(children[j]) == 'para' and has_image(children[j]):
                prev_img = True
            nxt_tbl = False
            j = i + 1
            while j < len(children) and block_kind(children[j]) == 'other':
                j += 1
            if j < len(children) and block_kind(children[j]) == 'table':
                nxt_tbl = True
            kw = dict(cap_kw_tbl if (nxt_tbl and not prev_img) else cap_kw_fig)
            plan.append((i, 'caption', kw))
            continue
        if i > i_ref:
            # 参考文献条目（i_ref 之后、致谢之前）
            ref_no += 1
            kw = dict(ref_kw)
            kw['prepend_number'] = ref_no
            plan.append((i, 'ref', kw))
            continue
        # 普通正文段；含换行的段（如登录流程的步骤）用 bodyAlt
        kw = dict(fmt['body'])
        if has_linebreak(el):
            kw = dict(fmt.get('bodyAlt', fmt['body']))
        plan.append((i, 'body', kw))

    # 致谢正文（i_ack 之后，到 AI 声明前）
    for i in range(i_ack + 1, i_ai):
        el = children[i]
        if block_kind(el) != 'para':
            continue
        t = D.get_text(el).strip()
        if not t:
            continue
        plan.append((i, 'ackbody', dict(fmt['ackBody'])))

    # ---------- 5. 摘要 / Abstract ----------
    kw_abs_head = dict(fmt['abstractHead'])
    plan.append((i_abs, 'chapter', kw_abs_head))
    plan.append((i_abs_en, 'chapter', dict(fmt['abstractHeadEn'])))
    for i in range(i_abs + 1, i_abs_en):
        el = children[i]
        if block_kind(el) != 'para':
            continue
        t = D.get_text(el).strip()
        if not t:
            continue
        if t.startswith(fmt.get('keywordLabel', '关键词')):
            kw = dict(fmt['keyword'])
            kw['bold_label'] = fmt.get('keywordLabel', '关键词')
            plan.append((i, 'body', kw))
        else:
            plan.append((i, 'body', dict(fmt['abstractBody'])))
    for i in range(i_abs_en + 1, i_ch1):
        el = children[i]
        if block_kind(el) != 'para':
            continue
        t = D.get_text(el).strip()
        if not t:
            continue
        if t.lower().startswith('key words'):
            kw = dict(fmt['keywordEn'])
            kw['bold_label'] = None
            plan.append((i, 'body', kw))
        elif D.para_style(el) == '2' or t.startswith('目'):
            continue
        else:
            plan.append((i, 'body', dict(fmt['abstractBodyEn'])))

    # ---------- 6. 应用 ----------
    order = sorted(plan, key=lambda x: x[0])
    seen = set()
    dedup = []
    for it in order:
        if it[0] in seen:
            continue
        seen.add(it[0])
        dedup.append(it)
    print('计划处理段落数:', len(dedup))
    apply_plan(children, dedup, stats)
    print('分类计数:', json.dumps({k: v for k, v in sorted(stats.items())},
                                  ensure_ascii=False))

    # ---------- 7. updateFields ----------
    settings = z.read(D.SETTINGS)
    new_settings, added = D.enable_update_fields(settings)
    print('settings.xml updateFields 新增:', added)

    # ---------- 8. 打包 ----------
    styles_xml = etree.tostring(sroot, xml_declaration=True, encoding='UTF-8',
                                standalone=True)
    D.save_root(a.out, a.base, root,
                extra={D.STYLES: styles_xml, D.SETTINGS: new_settings},
                drop_comments=False)
    print('已写出:', a.out)


if __name__ == '__main__':
    main()
