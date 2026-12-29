# -*- coding: utf-8 -*-
"""把页脚里"wps 浮动文本框 + PAGE 域"的页码改成普通居中段落 + PAGE 域。

为什么需要它（2026-10-29 刘正强、2026-11-11 王倩玉两次踩中，见 SKILL.md 陷阱）：
  * 原稿 footer 把 PAGE 域塞进 `<mc:AlternateContent><wps:txbx>`（extent 1828800 EMU、
    `wrap="none"`）。Word 刷新域后 **10 显示成 "1"、26 成 "2"、40 成 "4"**，
    逐页翻会误判成"页码跳变/分节错乱"，答辩时是硬伤。
  * 修复：删掉整个 `mc:AlternateContent`，外层段落改为 `jc=center`，段落内直接放
    PAGE 域五个 run（begin / instrText / separate / t / end），字体字号沿用原段落样式。

用法：
    python fix_footer_page_field.py <src.docx> <out.docx>
    python fix_footer_page_field.py <src.docx> <out.docx> --only word/footer3.xml

自检输出：改写了哪些部件、每个部件是否还剩 AlternateContent、剩余段落数。
"""
import argparse
import os
import sys
import zipfile

from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import docxlib as D  # noqa: E402

qn = D.qn
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'


def _has_page_field(data):
    text = data.decode('utf-8', 'ignore')
    return 'PAGE' in text


def make_field_runs():
    runs = []

    r = etree.Element(qn('r'))
    etree.SubElement(r, qn('fldChar')).set(qn('fldCharType'), 'begin')
    runs.append(r)

    r = etree.Element(qn('r'))
    it = etree.SubElement(r, qn('instrText'))
    it.set(XML_SPACE, 'preserve')
    it.text = ' PAGE  \\* MERGEFORMAT '
    runs.append(r)

    r = etree.Element(qn('r'))
    etree.SubElement(r, qn('fldChar')).set(qn('fldCharType'), 'separate')
    runs.append(r)

    r = etree.Element(qn('r'))
    etree.SubElement(r, qn('t')).text = '1'
    runs.append(r)

    r = etree.Element(qn('r'))
    etree.SubElement(r, qn('fldChar')).set(qn('fldCharType'), 'end')
    runs.append(r)
    return runs


def rebuild(data):
    """返回 (新字节, 是否改建)。只处理"首个段落含文本框页码"的页脚。"""
    root = etree.fromstring(data)
    ps = root.findall(qn('p'))
    if not ps:
        return None, False
    p = ps[0]
    if p.find('.//' + MC + 'AlternateContent') is None:
        return None, False

    pPr = p.find(qn('pPr'))
    if pPr is None:
        pPr = etree.Element(qn('pPr'))
        p.insert(0, pPr)
    # 清掉除 pPr 以外的全部子节点（文本框、pict fallback、域都在这里）
    for ch in list(p):
        if ch is not pPr:
            p.remove(ch)
    jc = pPr.find(qn('jc'))
    if jc is None:
        jc = etree.SubElement(pPr, qn('jc'))
    jc.set(qn('val'), 'center')
    for r in make_field_runs():
        p.append(r)
    # 同名页脚里多余的段落（一般没有）一并去掉，避免空段撑高页脚
    for extra in ps[1:]:
        if not ''.join(t.text or '' for t in extra.iter(qn('t'))).strip():
            root.remove(extra)
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8',
                          standalone=True), True


def main():
    ap = argparse.ArgumentParser(description='修正页脚浮动文本框里的 PAGE 域')
    ap.add_argument('src')
    ap.add_argument('out')
    ap.add_argument('--only', action='append', default=None,
                    help='只处理指定部件（可多次），默认扫描全部 word/footer*.xml')
    args = ap.parse_args()

    targets = args.only
    repl = {}
    with zipfile.ZipFile(args.src) as z:
        names = z.namelist()
        if targets is None:
            targets = [n for n in names
                       if n.startswith('word/footer') and n.endswith('.xml')]
        for n in targets:
            if n not in names:
                continue
            raw = z.read(n)
            if not _has_page_field(raw):
                continue
            new, changed = rebuild(raw)
            if changed:
                repl[n] = new

    if not repl:
        print('未发现需要修的页脚（无 mc:AlternateContent 文本框）')
        return 0

    tmp = args.out + '.tmp'
    with zipfile.ZipFile(args.src) as zin, \
            zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            zout.writestr(item, repl.get(item.filename, zin.read(item.filename)))
    os.replace(tmp, args.out)

    print('已改写页脚部件:', list(repl))
    with zipfile.ZipFile(args.out) as z:
        for n in repl:
            raw = z.read(n)
            root = etree.fromstring(raw)
            left = len(root.findall('.//' + MC + 'AlternateContent'))
            paras = len(root.findall(qn('p')))
            print(f'  {n}: 剩余文本框 {left}，段落 {paras}')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
