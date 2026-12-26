# Word COM 收尾（pywin32）

> 依据项目日志 2026-10 ~ 2026-12；脚本实现见 `scripts/word_update.py`。

## 铁律

1. **只能用 Python + pywin32 调 Word**：PowerShell 调 Word COM 导出 PDF 会静默崩溃。
2. **必须 `win32com.client.DispatchEx('Word.Application')`** 起独立实例；
   `Dispatch` 会贴到用户已打开的 Word/WPS 被拒。
3. **必须在非沙箱环境运行**（沙箱里所有调用 RPC 拒绝，并留下 `~$` 锁文件）。
4. 跑前清掉无窗口的 WINWORD 僵尸：`Get-Process WINWORD | ? MainWindowTitle -eq '' | Stop-Process -Force`。
5. `.doc` 模板转 docx **只用 Word COM `SaveAs2(path, 16)`**；不要用 LibreOffice（字体名会写成 `黑体;SimHei` 脏值）。
6. 导出 PDF 用 `ExportAsFixedFormat`，`Range`/第 5 参**必须 0**（全文）；传 3 只导 1 页还照样报成功。
7. 导出目标已存在/被占用会报"只读文件" → 换新文件名，或先删旧 PDF。
8. 页码/页数**只信 Word**：`doc.ComputeStatistics(2)`；LibreOffice 系统性偏多，带 TOC 域的文档渲染目录完全错乱。
9. `doc.Repaginate()` 在 DispatchEx 实例上偶报「宏正在运行」，可直接跳过或 try/except。
10. **顺序只能是**：`TablesOfContents.Update()` + `Fields.Update()` → `Revisions.AcceptAll()` → `SaveAs2/Save` → 导出 PDF。
    先接受修订再更新域 = 更新域新产生的修订没被接受，且 `TablesOfContents.Update()` 自己会生成修订（author=当前用户）。

## word_update.py 用法

```bash
PY="C:/Users/Tang/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
"$PY" -X utf8 scripts/word_update.py 修改稿.docx --out 修改稿_定稿.docx --pdf 修改稿_定稿.pdf
# 选项: --no-toc  --no-accept  --no-fields
```

流程：`Documents.Open` → `Fields.Update` → 逐个 `TablesOfContents(i).Update` → 再 `Fields.Update`
→ `Repaginate` → `Revisions.AcceptAll` → `ComputeStatistics(2)` → `SaveAs2(16)`（或 Save）→ `ExportAsFixedFormat`

## 更新域后的常见现象（不是 bug）

- 目录样式被换成 Word 的 TOC1/TOC2/TOC3（pPr/tabs 全丢、条目带超链接 → 蓝字下划线）→ 见 xml-patterns.md「目录」。
- `_Toc` 书签被重排、`_GoBack` 书签消失 → `verify_revision.py` 只把「有效书签（不含 _Toc/_GoBack）」减少判 FAIL。
- 目录条目页码变化 → `doc.text_diff` 报几十段文本变化属正常（就是目录页码）。
- Word 保存后 pStyle id 重映射（4/5/6→1/2/3）、相邻上标 run 合并 → 看 run 文本别看 run 数。

## 视觉验收

```
Word(pywin32) 出 PDF → fitz 渲染 PNG → ViewImage 目视
# fitz 1.28.2 已可用: import fitz; fitz.open(pdf)[i].get_pixmap(dpi=96).save(png)
# 备选 Ghostscript: /e/Octave/Octave-11.3.0/mingw64/bin/gs -dNOPAUSE -dBATCH -sDEVICE=png16m -r130 -sOutputFile=pg%d.png out.pdf
```
带 TOC 域的文档目视只能用 Word 出的 PDF（LibO 的目录渲染不可信）。
