#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""word_update.py —— Word COM 收尾：更新目录域 → 接受修订 → 另存 → 导出 PDF

paper-revision 技能（2026-12-27 重建版）。
⚠ 必须在非沙箱环境运行（Word COM 被沙箱拒绝会留下 ~$ 锁文件）。
  用 win32com DispatchEx 起独立实例；不要用 Dispatch（会贴到用户已打开的 Word/WPS）。

顺序硬规则（2026-12-27 笔记）：
  先 TablesOfContents.Update() + Fields.Update()，**再** Revisions.AcceptAll()，
  最后 SaveAs/Export —— 反过来做等于没接受修订。
  ExportAsFixedFormat 的 Range 必须是 0（全文），传 3 只会导 1 页且照样报成功。

用法：
  python word_update.py 修改稿.docx
  python word_update.py 修改稿.docx --out 修改稿_定稿.docx --pdf 修改稿_定稿.pdf
  python word_update.py 修改稿.docx --no-toc --no-accept
选项：
  --out PATH      另存为（SaveAs2 path,16）；缺省原地 Save
  --pdf PATH      同时导出 PDF
  --no-toc        不更新目录域
  --no-accept     不接受修订
  --no-fields     不执行 Fields.Update()
"""
from __future__ import annotations

import argparse
import os
import shutil
import sys


def _com_quit(word, doc):
    try:
        if doc is not None:
            doc.Close(False)
    except Exception:  # noqa: BLE001
        pass
    try:
        word.Quit()
    except Exception:  # noqa: BLE001
        pass


def run(docx: str, out: str | None = None, pdf: str | None = None,
        update_toc: bool = True, accept: bool = True, update_fields: bool = True) -> dict:
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    src = os.path.abspath(docx)
    if not os.path.exists(src):
        raise FileNotFoundError(src)

    # 用 ASCII 临时路径打开？中文路径 Word COM 一般没问题（open_docx 用绝对路径）
    word = win32com.client.DispatchEx('Word.Application')
    word.Visible = False
    word.DisplayAlerts = 0
    doc = None
    try:
        doc = word.Documents.Open(src, ConfirmConversions=False,
                                  ReadOnly=False, AddToRecentFiles=False,
                                  Visible=False)
        if update_fields:
            try:
                doc.Fields.Update()
            except Exception as e:  # noqa: BLE001
                print('[warn] Fields.Update: %s' % e, file=sys.stderr)
        if update_toc:
            try:
                for i in range(1, doc.TablesOfContents.Count + 1):
                    doc.TablesOfContents(i).Update()
            except Exception as e:  # noqa: BLE001
                print('[warn] TablesOfContents.Update: %s' % e, file=sys.stderr)
            if update_fields:
                try:
                    doc.Fields.Update()
                except Exception:  # noqa: BLE001
                    pass
        try:
            doc.Repaginate()
        except Exception:  # noqa: BLE001
            pass
        n_rev = None
        try:
            n_rev = doc.Revisions.Count
        except Exception:  # noqa: BLE001
            pass
        if accept and n_rev:
            try:
                doc.Revisions.AcceptAll()
            except Exception as e:  # noqa: BLE001
                print('[warn] Revisions.AcceptAll: %s' % e, file=sys.stderr)
        pages = None
        try:
            pages = doc.ComputeStatistics(2)  # wdStatisticPages
        except Exception:  # noqa: BLE001
            pass
        if out:
            out_abs = os.path.abspath(out)
            doc.SaveAs2(out_abs, FileFormat=16)   # 16 = docx
        else:
            doc.Save()
        if pdf:
            pdf_abs = os.path.abspath(pdf)
            if os.path.exists(pdf_abs):
                try:
                    os.remove(pdf_abs)
                except OSError:
                    pass
            doc.ExportAsFixedFormat(
                OutputFileName=pdf_abs, ExportFormat=17, OpenAfterExport=False,
                OptimizeFor=0, Range=0, Item=0)
        return {'pages': pages, 'revisions_accepted': n_rev or 0,
                'out': os.path.abspath(out) if out else src,
                'pdf': os.path.abspath(pdf) if pdf else None}
    finally:
        _com_quit(word, doc)


def main(argv=None) -> int:
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:  # noqa: BLE001
        pass
    ap = argparse.ArgumentParser(description='Word COM 收尾：更新域/接受修订/另存/导PDF')
    ap.add_argument('docx')
    ap.add_argument('--out')
    ap.add_argument('--pdf')
    ap.add_argument('--no-toc', action='store_true')
    ap.add_argument('--no-accept', action='store_true')
    ap.add_argument('--no-fields', action='store_true')
    args = ap.parse_args(argv)
    try:
        r = run(args.docx, out=args.out, pdf=args.pdf,
                update_toc=not args.no_toc, accept=not args.no_accept,
                update_fields=not args.no_fields)
        print('[ok] Word 收尾完成: 页数=%s 接受修订=%s' % (r['pages'], r['revisions_accepted']))
        print('     docx: %s' % r['out'])
        if r['pdf']:
            print('     pdf : %s' % r['pdf'])
        return 0
    except ImportError as e:
        print('缺少 pywin32: %s（换带 pywin32 的解释器）' % e, file=sys.stderr)
        return 2
    except Exception as e:  # noqa: BLE001
        print('Word COM 失败: %r' % e, file=sys.stderr)
        print('提示：必须在非沙箱环境跑；确认无打开的 Word 对话框 / ~$ 锁文件。',
              file=sys.stderr)
        return 1


if __name__ == '__main__':
    sys.exit(main())
