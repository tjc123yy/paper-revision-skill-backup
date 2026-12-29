# -*- coding: utf-8 -*-
"""按实测 PDF 分页回写目录缓存页码 —— **WPS 型目录**（超链接 + 纯文本页码）。

`fix_toc_pages.py` 处理的是带 `PAGEREF` 域的 Word 目录；而 WPS/部分模板生成的目录是
`<w:hyperlink w:anchor="书签名"><w:t>条目名</w:t><w:tab/><w:t>页码</w:t></w:hyperlink>`：
条目名与页码都是普通文本，页码没有域可改（Word 刷新 TOC 域时才重算）。此时按条目文字
反查它在 PDF 里实际落在哪一页，把该页页脚显示的页码写回最后一个 `<w:t>`。

2026-10-08 王丹任务首次使用（26 条条目，19 条页码过期；回写后再转 PDF 复核为 0 条不一致）。

用法::

    python fix_toc_entries.py 论文_已修改.docx --pdf 论文.pdf --check
    python fix_toc_entries.py 论文_已修改.docx --pdf 论文.pdf --write

* `--check`：只报"缓存 vs 实测"的差异，有差异退出码 1；
* `--write`：回写差异条目（原子替换 + 退避重试，见 SKILL 陷阱二十五）。

判据说明：页码取自 PDF **页脚显示的标签**（`I`/`1`/`22`…，即渲染出来的真实页码），
不是 PDF 物理页序；目录页自身用"含『目录』且含点线"识别并跳过。
"""
import argparse
import io
import os
import re
import sys
import time
import zipfile

from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import docxlib as D  # noqa: E402

WN = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
Q = lambda t: WN + t


def norm(s):
    return re.sub(r"\s+", "", s or "")


def page_index(pdf):
    from pypdf import PdfReader
    r = PdfReader(pdf)
    pages = []
    for i, pg in enumerate(r.pages):
        t = pg.extract_text() or ""
        lines = [x.strip() for x in t.split("\n") if x.strip()]
        label = ""
        for ln in lines[:2]:
            if re.fullmatch(r"(?:\d+|[IVXLC]+)", ln):
                label = ln
                break
        pages.append({"no": i + 1, "label": label, "text": norm(t), "raw": t})
    return pages


def toc_entries(docx):
    z = zipfile.ZipFile(docx)
    root = etree.fromstring(z.read("word/document.xml"))
    entries = []
    for sdt in root.iter(Q("sdt")):
        for p in sdt.iter(Q("p")):
            links = list(p.iter(Q("hyperlink")))
            if not links:
                continue
            ts = [t for t in links[0].iter(Q("t"))]
            if len(ts) < 2:
                continue
            name = "".join(t.text or "" for t in ts[:-1])
            entries.append({"name": name, "num_el": ts[-1],
                            "cur": (ts[-1].text or "").strip()})
    return root, entries


def measure(pages, name):
    n = norm(name)
    toc_pages = [p["no"] for p in pages if "目录" in p["text"] and "...." in p["raw"]]
    start = max(toc_pages) if toc_pages else 0
    for p in pages:
        if p["no"] <= start:
            continue
        if n and n in p["text"]:
            return p["label"] or "?"
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--write", action="store_true")
    ap.add_argument("--quiet", action="store_true")
    a = ap.parse_args()

    pages = page_index(a.pdf)
    root, entries = toc_entries(a.docx)
    if not entries:
        print("未找到『超链接 + 纯文本页码』型目录条目（本文件可能不是 WPS 型目录）")
        return 0

    bad = 0
    for e in entries:
        want = measure(pages, e["name"])
        if want != e["cur"]:
            bad += 1
            if not a.quiet:
                print("差异 %r: 缓存=%r 实测=%r" % (e["name"], e["cur"], want))
        if a.write and want and want != "?":
            e["num_el"].text = want
    print("目录条目 %d 条，不一致 %d 条" % (len(entries), bad))

    if a.write and bad:
        tmp = a.docx + ".tmp"
        xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        D.save_docx(tmp, a.docx, {"word/document.xml": xml})
        for _ in range(12):
            try:
                os.replace(tmp, a.docx)
                break
            except PermissionError:
                time.sleep(1.5)
        else:
            raise SystemExit("回写失败：文件被占用")
        print("已回写目录页码")
    return 1 if (a.check and bad) else 0


if __name__ == "__main__":
    sys.exit(main())
