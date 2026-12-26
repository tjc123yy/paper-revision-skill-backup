#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
writeback_docx.py —— 论文修改稿写回原 docx 工具（保留格式、表格、图片）

用途：把基于原稿文本(.md)写出的修改稿(Markdown)，按行映射写回原始 Word 文档。
典型场景：用户提供 `原稿.docx` + `修改意见`，我们产出 `paper_draft.md`（Markdown 修改稿），
本脚本负责把修改文本落回 docx，保留原文档的样式、表格、图片与分页结构。

前置条件（由 agent 在调用本脚本前准备）：
  1. original_draft.md：原稿逐行文本（每行对应 docx 一个段落，行号从 0 开始）。
     提取方式见 REFERENCES 或下方 --extract-only 模式。
  2. paper_draft.md：修改稿正文（Markdown 标题用 # 开头）。
  3. line_map.json：{"原稿行号": "修改稿行号"}，只登记需要替换的段落；
     未登记的段落保持原样。也可用 --auto-map 自动生成（见后）。

输出：
  - 修改后的 docx（默认覆盖原文件，或经 -o 指定新文件）
  - 可选 --report 输出替换/插入统计 JSON，供验证引用

插入新段落（修改意见要求增补内容时）：
  用 --insert '{"before_line":501,"template_line":478,"text":"新增分析段..."}' 可多次传入，
  在 before_line（原稿行号）段落之前插入 text 新段；template_line 指定复用哪一段的格式
  （建议选相邻的正文段落，避免复用标题样式导致新段变成标题）。

示例：
  python writeback_docx.py 原稿.docx -o 修改稿.docx \\
      --orig original_draft.md --rev paper_draft.md --map line_map.json \\
      --insert '{"before_line":501,"template_line":478,"text":"..."}'

注意：本脚本不修改检查脚本、不绕过门禁；revision_contract.json 中的 approved_changes
仍须由 agent 依据 check_draft.py 的失败清单逐条登记（见 SKILL.md 工作流）。
"""
import argparse
import copy
import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

# --------------------------------------------------------------------------
# 文本提取（供 original_draft.md 生成）
# --------------------------------------------------------------------------

def iter_paragraphs(doc_element):
    """按文档顺序产出所有段落（含表格内单元格段落），返回 [(p_element, in_table), ...]"""
    paras = []

    def walk(parent, in_tbl):
        for child in parent:
            tag = child.tag
            if tag == qn('w:p'):
                paras.append((child, in_tbl))
            elif tag == qn('w:tbl'):
                for row in child.iter(qn('w:tr')):
                    for cell in row.iter(qn('w:tc')):
                        walk(cell, True)

    walk(doc_element, False)
    return paras


def para_text(p):
    return ''.join(t.text or '' for t in p.iter(qn('w:t')))


def extract_text(docx_path):
    doc = Document(docx_path)
    paras = iter_paragraphs(doc.element.body)
    return [para_text(p) for p, _t in paras]


def write_extract(docx_path, out_md):
    lines = extract_text(docx_path)
    Path(out_md).write_text('\n'.join(lines) + '\n', encoding='utf-8')
    print(f'已提取 {len(lines)} 段 -> {out_md}')


# --------------------------------------------------------------------------
# 段落文本替换（保留段落格式与图片）
# --------------------------------------------------------------------------

def set_para_text(p, text):
    """把段落文本替换为 text：保留首个文本 run 的格式，删除多余文本 run，保留图片 run。"""
    runs = p.findall(qn('w:r'))
    if not runs:
        r = etree.SubElement(p, qn('w:r'))
        t = etree.SubElement(r, qn('w:t'))
        t.text = text
        t.set(qn('xml:space'), 'preserve')
        return
    # 找第一个非图片 run 作为文本载体
    first_text_run = None
    for r in runs:
        if r.find(qn('w:drawing')) is None and r.find(qn('w:pict')) is None:
            first_text_run = r
            break
    if first_text_run is None:
        first_text_run = runs[0]
    # 清空该 run 的既有文本
    for t in first_text_run.findall(qn('w:t')):
        first_text_run.remove(t)
    t = etree.SubElement(first_text_run, qn('w:t'))
    t.text = text
    t.set(qn('xml:space'), 'preserve')
    # 删除其他非图片 run
    for r in runs:
        if r is first_text_run:
            continue
        if r.find(qn('w:drawing')) is None and r.find(qn('w:pict')) is None:
            p.remove(r)


def make_para_like(template_p, text, body_style=True):
    """基于模板段落深拷贝新段落并写入 text。body_style=True 时移除标题样式，避免新段变标题。"""
    new_p = copy.deepcopy(template_p)
    pPr = new_p.find(qn('w:pPr'))
    if pPr is not None and body_style:
        for tag in ('w:pStyle', 'w:outlineLvl'):
            el = pPr.find(qn(tag))
            if el is not None:
                pPr.remove(el)
    for r in new_p.findall(qn('w:r')):
        new_p.remove(r)
    r = etree.SubElement(new_p, qn('w:r'))
    t = etree.SubElement(r, qn('w:t'))
    t.text = text
    t.set(qn('xml:space'), 'preserve')
    return new_p


# --------------------------------------------------------------------------
# 主流程
# --------------------------------------------------------------------------

def strip_md_heading(line):
    """去掉 Markdown 标题前缀 #，让标题落回原文档时保留原标题样式。"""
    if line.startswith('#'):
        return re.sub(r'^#+\s*', '', line).strip()
    return line.strip()


def load_json(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'))


def build_auto_map(orig_lines, rev_lines):
    """顺序贪心：把修改稿每行与原稿中尚未匹配且文本不同的行对齐（仅推荐用，需人工复核数字锚点）。"""
    mapping = {}
    j = 0
    for i, o in enumerate(orig_lines):
        ot = o.strip()
        if not ot:
            continue
        while j < len(rev_lines) and rev_lines[j].strip() == ot:
            j += 1
        if j < len(rev_lines) and rev_lines[j].strip():
            mapping[i] = j
            j += 1
    return mapping


def main():
    ap = argparse.ArgumentParser(description='论文修改稿写回 docx（保留格式/表格/图片）')
    ap.add_argument('docx', help='原稿 docx 路径')
    ap.add_argument('-o', '--output', help='输出 docx 路径（默认覆盖原文件）')
    ap.add_argument('--extract-only', action='store_true',
                    help='只提取原稿段落文本到 --orig 指定文件后退出')
    ap.add_argument('--orig', help='original_draft.md（原稿逐行文本）')
    ap.add_argument('--rev', help='paper_draft.md（修改稿 Markdown）')
    ap.add_argument('--map', help='line_map.json：{"原稿行号": "修改稿行号"}')
    ap.add_argument('--auto-map', action='store_true',
                    help='顺序贪心自动生成映射（数字/引用锚点必须事后人工复核）')
    ap.add_argument('--insert', action='append', default=[],
                    help='插入新段：JSON {"before_line":原稿行号,"template_line":模板原稿行号,"text":"新文本"}，可多次')
    ap.add_argument('--report', help='输出替换/插入统计 JSON 路径（供验证引用）')
    args = ap.parse_args()

    src = Path(args.docx)
    if args.extract_only:
        if not args.orig:
            sys.exit('--extract-only 需要 --orig 输出路径')
        write_extract(src, args.orig)
        return

    if not (args.orig and args.rev):
        sys.exit('需要 --orig 与 --rev')
    orig_lines = Path(args.orig).read_text(encoding='utf-8-sig').splitlines()
    rev_lines = Path(args.rev).read_text(encoding='utf-8-sig').splitlines()

    if args.map:
        mapping = {int(k): v for k, v in load_json(args.map).items()}
    elif args.auto_map:
        mapping = build_auto_map(orig_lines, rev_lines)
        print(f'自动映射 {len(mapping)} 条（需人工复核数字/引用锚点）')
    else:
        sys.exit('需要 --map 或 --auto-map')

    # 计算待替换清单
    replacements = []
    for oi in sorted(mapping.keys()):
        rj = mapping[oi]
        if oi >= len(orig_lines) or rj >= len(rev_lines):
            continue
        ot = orig_lines[oi].strip()
        rt = rev_lines[rj].strip()
        if not rt:
            continue
        new_text = strip_md_heading(rt) if rt.startswith('#') else rt
        if ot != new_text:
            replacements.append((oi, new_text))

    # 读 docx
    doc = Document(str(src))
    paras = iter_paragraphs(doc.element.body)

    # 替换
    changed = 0
    skipped_table = 0
    for oi, new_text in replacements:
        if oi >= len(paras):
            continue
        elem, in_tbl = paras[oi]
        if in_tbl:
            skipped_table += 1  # 表格内段落不替换（表格内容属结构化数据，另行处理）
            continue
        set_para_text(elem, new_text)
        changed += 1

    # 插入
    inserts_done = 0
    for spec in args.insert:
        cfg = json.loads(spec)
        bl = cfg['before_line']
        tl = cfg.get('template_line')
        text = cfg['text']
        if bl >= len(paras):
            print(f'警告：before_line {bl} 超出段落数，跳过插入')
            continue
        anchor, _t = paras[bl]
        if tl is not None and tl < len(paras):
            tpl, _ = paras[tl]
        else:
            tpl = anchor
        new_p = make_para_like(tpl, text)
        anchor.addprevious(new_p)
        inserts_done += 1

    out = Path(args.output) if args.output else src
    doc.save(str(out))

    report = {
        'docx': str(out),
        'mapped': len(mapping),
        'replacements': changed,
        'skipped_table_paras': skipped_table,
        'inserts': inserts_done,
        'original_paras': len(paras),
    }
    print(json.dumps(report, ensure_ascii=False))
    if args.report:
        Path(args.report).write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding='utf-8')


if __name__ == '__main__':
    main()
