#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""word_refresh.py —— 用 Word COM 刷新域/目录并导出 PDF（豆包环境补充工具）。

为什么需要它
------------
- 目录页码只有 Word 的实际分页算数。LibreOffice 对带 docGrid、多倍行距的稿子可能多出
  近一倍页数，拿它回写目录页码会整体错位（真源陷阱七十二、七十九，专题「Word 分页才是
  目录页码的唯一依据」）。
- Word COM 打不开含中文的路径（真源陷阱一百一十三）。本脚本自动把 docx 复制到纯 ASCII
  的临时目录处理，产物再拷回原目录。

做什么
------
1. 复制到纯 ASCII 临时目录（%TEMP%\\paper_rev_word\\）；
2. Word 打开 → Fields.Update() → 逐个 TablesOfContents(i).Update()
   → 每一节页眉页脚里的 Fields.Update() → Repaginate() → Save()；
3. ExportAsFixedFormat(PDF, 17)，并用 ComputeStatistics(2) 得到 Word 口径的页数；
4. 产物拷回原目录：<原名>_word.docx 与 <原名>_word.pdf，并打印一行 JSON。

用法：
    python word_refresh.py 成稿.docx                   # 刷域 + 另存 + 导出 PDF
    python word_refresh.py 成稿.docx --pdf-only       # 不写回 docx，只要 PDF 和页数
    python word_refresh.py 成稿.docx --no-toc-update  # 不重建目录（见下面第 2 条注意）
    python word_refresh.py 成稿.docx -o 输出.docx --pdf 预览.pdf --timeout 300

拿到结果后必须做的事（都是真源踩过的坑）：
1. Word 另存会合并相邻上标 run、删掉 settings.xml 的 updateFields、重映射 styleId。
   用了默认的"另存"模式，就要接着跑 word_post_fix.py，并重测全部计数基线
   （陷阱九十九、一百零六、一百零九）。
2. 目录样式是 toc 1 / toc 2 且要求保留行距的稿子，重建目录会把它们换成内置 TOC1 / TOC2
   并丢掉行距（陷阱一百一十二）。这类稿子用 --pdf-only（或 --no-toc-update），
   只借 Word 的分页去回写缓存页码。
3. 脚本不会结束任何 Word 进程。超时时它只列出自己启动的那个 WINWORD 的 PID，
   由你确认后再结束：Stop-Process -Id <PID>。

退出码：0 成功；1 找不到输入文件；2 缺 pywin32；3 Word 超时；4 Word 报错；5 拷回失败。
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import uuid

WD_EXPORT_PDF = 17
WD_STAT_PAGES = 2
MSO_AUTOMATION_FORCE_DISABLE = 3


def ascii_dir() -> str:
    """挑一个纯 ASCII 的可写目录，避开 Word COM 打不开中文路径的问题。"""
    for cand in (tempfile.gettempdir(), os.environ.get('PUBLIC', ''), os.environ.get('TEMP', '')):
        if cand and cand.isascii():
            path = os.path.join(cand, 'paper_rev_word')
            try:
                os.makedirs(path, exist_ok=True)
                return path
            except OSError:
                continue
    return os.getcwd()


def winword_pids() -> list:
    """当前 WINWORD.EXE 的 PID 列表。只用于提示，本脚本不结束任何进程。"""
    try:
        out = subprocess.run(
            ['tasklist', '/FI', 'IMAGENAME eq WINWORD.EXE', '/FO', 'CSV', '/NH'],
            capture_output=True, text=True, timeout=20,
        ).stdout
    except Exception:
        return []
    pids = []
    for line in out.splitlines():
        parts = [p.strip('"') for p in line.split('","')]
        if len(parts) > 1 and parts[0].upper() == 'WINWORD.EXE' and parts[1].isdigit():
            pids.append(int(parts[1]))
    return pids


def run_word(tmp_docx: str, tmp_pdf: str, save: bool, update_toc: bool, result: dict) -> None:
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        # DispatchEx：另起一个独立的 Word 进程，不碰用户正开着的 Word
        word = win32com.client.DispatchEx('Word.Application')
        word.Visible = False
        word.DisplayAlerts = 0
        try:
            word.AutomationSecurity = MSO_AUTOMATION_FORCE_DISABLE  # 禁用宏
        except Exception:
            pass
        doc = word.Documents.Open(
            FileName=tmp_docx, ConfirmConversions=False, ReadOnly=not save, AddToRecentFiles=False,
        )
        doc.Fields.Update()
        if update_toc:
            for i in range(1, doc.TablesOfContents.Count + 1):
                doc.TablesOfContents(i).Update()
        # 页眉页脚的域要逐节刷，否则正文页码更新了、前置罗马页码不更新
        for sec in doc.Sections:
            for hf in (sec.Headers, sec.Footers):
                for i in range(1, hf.Count + 1):
                    hf(i).Range.Fields.Update()
        doc.Repaginate()
        if save:
            doc.Save()
        doc.ExportAsFixedFormat(
            tmp_pdf, WD_EXPORT_PDF, False, 0, 0, 0, 0, 0, True, True, 0, True, True, False,
        )
        result.update(
            ok=True,
            pages=int(doc.ComputeStatistics(WD_STAT_PAGES)),
            toc_count=int(doc.TablesOfContents.Count),
            sections=int(doc.Sections.Count),
        )
    except Exception as e:  # noqa: BLE001 - 把 COM 的任何异常原样带回主线程
        result.update(ok=False, error='%s: %s' % (type(e).__name__, e))
    finally:
        try:
            if doc is not None:
                doc.Close(False)  # wdDoNotSaveChanges：要保存的已在上面 Save() 过
        except Exception:
            pass
        try:
            if word is not None:
                word.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


def main() -> int:
    ap = argparse.ArgumentParser(description='用 Word COM 刷新域/目录并导出 PDF')
    ap.add_argument('docx', help='要处理的 docx 路径')
    ap.add_argument('-o', '--out', help='另存的 docx（默认 <原名>_word.docx）')
    ap.add_argument('--pdf', help='导出的 PDF（默认 <原名>_word.pdf）')
    ap.add_argument('--pdf-only', action='store_true', help='不写回 docx，只导出 PDF 并量页数')
    ap.add_argument('--no-toc-update', action='store_true', help='不重建目录，只刷其它域')
    ap.add_argument('--timeout', type=int, default=180, help='等待 Word 的秒数，默认 180')
    args = ap.parse_args()

    src = os.path.abspath(args.docx)
    if not os.path.isfile(src):
        print('找不到文件：%s' % src, file=sys.stderr)
        return 1
    stem, _ext = os.path.splitext(src)
    save = not args.pdf_only
    out_docx = os.path.abspath(args.out) if args.out else stem + '_word.docx'
    out_pdf = os.path.abspath(args.pdf) if args.pdf else stem + '_word.pdf'
    if save and os.path.normcase(out_docx) == os.path.normcase(src):
        print('拒绝用 Word 另存版覆盖原稿：请用 -o 指定别的输出名', file=sys.stderr)
        return 1

    try:
        import win32com  # noqa: F401
    except ImportError:
        print('缺 pywin32：pip install pywin32', file=sys.stderr)
        return 2

    tmp_root = ascii_dir()
    token = dt.datetime.now().strftime('%H%M%S') + '_' + uuid.uuid4().hex[:6]
    tmp_docx = os.path.join(tmp_root, 'doc_%s.docx' % token)
    tmp_pdf = os.path.join(tmp_root, 'doc_%s.pdf' % token)
    shutil.copy2(src, tmp_docx)

    before = set(winword_pids())
    result: dict = {}
    worker = threading.Thread(
        target=run_word, args=(tmp_docx, tmp_pdf, save, not args.no_toc_update, result), daemon=True,
    )
    worker.start()
    worker.join(args.timeout)
    if worker.is_alive():
        new_pids = sorted(set(winword_pids()) - before)
        print(json.dumps({
            'ok': False, 'error': 'Word COM 超时（%d 秒）' % args.timeout, 'new_winword_pids': new_pids,
        }, ensure_ascii=False))
        print('Word 没有响应。确认上面的 PID 是本脚本刚启动的进程后再结束它：', file=sys.stderr)
        print('  Stop-Process -Id <PID>', file=sys.stderr)
        return 3
    if not result.get('ok'):
        print(json.dumps(result, ensure_ascii=False))
        return 4
    if not os.path.isfile(tmp_pdf):
        print(json.dumps({'ok': False, 'error': 'Word 没有生成 PDF：%s' % tmp_pdf}, ensure_ascii=False))
        return 4

    try:
        if save:
            shutil.copy2(tmp_docx, out_docx)
        shutil.copy2(tmp_pdf, out_pdf)
    except OSError as e:
        print(json.dumps({'ok': False, 'error': '产物拷回原目录失败：%s' % e}, ensure_ascii=False))
        return 5
    finally:
        for path in (tmp_docx, tmp_pdf):
            try:
                os.remove(path)
            except OSError:
                pass

    print(json.dumps({
        'ok': True,
        'docx': out_docx if save else None,
        'pdf': out_pdf,
        'pages': result['pages'],
        'toc_count': result['toc_count'],
        'sections': result['sections'],
    }, ensure_ascii=False))
    return 0


if __name__ == '__main__':
    sys.exit(main())
