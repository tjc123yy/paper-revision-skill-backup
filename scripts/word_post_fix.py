# -*- coding: utf-8 -*-
"""Word 另存后的通用后处理：拆回被合并的相邻上标 run + 补回 updateFields。

为什么需要它（2026-11-03 李小康任务固化，见 SKILL.md 陷阱一百零六）：
  * Word 保存会把相邻同格式 run 合并，`[2]` 与 `[3]` 合成一条 run，文本变成 "[2][3]"。
    页面上看不出差别，但按 run 计数验收就少一个，`superscript_numbers()` 还会把 3 判成"缺失"。
  * Word 打开时执行完 updateFields 就把这个开关从 settings.xml 里吃掉，交付件因此不再自动刷域。

用法：
    python word_post_fix.py <Word另存后的docx> <输出docx>

自检输出：上标 run 数与编号集合、嵌套 run 检查、角标位置检查、批注部件、段落数。
"""
import copy
import re
import sys
import os

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import docxlib as D
from docxlib import qn
from lxml import etree

MERGED = re.compile(r'^((?:\[\d+\]){2,})$')


def split_merged_superscripts(root):
    """把文本形如 "[2][3]" 的单条上标 run 拆成多条，rPr 原样复制。返回拆分数量。"""
    n = 0
    for r in list(root.iter(qn('r'))):
        rpr = r.find(qn('rPr'))
        if rpr is None:
            continue
        va = rpr.find(qn('vertAlign'))
        if va is None or va.get(qn('val')) != 'superscript':
            continue
        ts = r.findall(qn('t'))
        if len(ts) != 1:
            continue
        txt = ts[0].text or ''
        if not MERGED.match(txt):
            continue
        nums = re.findall(r'\[\d+\]', txt)
        parent = r.getparent()
        idx = list(parent).index(r)
        parent.remove(r)
        for i, token in enumerate(nums):
            nr = copy.deepcopy(r)
            nts = nr.findall(qn('t'))
            nts[0].text = token
            if nts[0].get(D.XML_SPACE) is not None:
                del nts[0].attrib[D.XML_SPACE]
            parent.insert(idx + i, nr)
        n += 1
    return n


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        raise SystemExit(2)
    src, out = sys.argv[1], sys.argv[2]
    z, root, _ = D.open_docx(src)
    n = split_merged_superscripts(root)
    print('拆分的合并上标 run:', n)
    doc_xml = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
    settings_bytes, added = D.enable_update_fields(z.read(D.SETTINGS))
    print('updateFields 补回:', added)
    D.save_root(out, src, root, extra={D.DOCUMENT: doc_xml, D.SETTINGS: settings_bytes})
    z.close()

    z2, root2, _ = D.open_docx(out)
    nums, empty = D.superscript_numbers(root2)
    print('上标 run 数:', len(nums), '编号:', sorted(nums), '空上标:', empty)
    print('嵌套 run 检查（必须为 0）:', D.check_nested_runs(root2))
    print('角标位置检查（必须为空）:', D.check_citation_placement(root2))
    print('批注部件（必须为空）:', [x for x in z2.namelist() if 'comment' in x])
    print('段落数:', len(list(root2.iter(qn('p')))))


if __name__ == '__main__':
    main()
