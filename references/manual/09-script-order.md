<!-- 派生文件：由 scripts/sync_from_source.py 从真源 SKILL.md 自动切分，不要直接编辑。
     要改内容请改真源：C:\Users\Tang\Desktop\论文修改\paper-revision
     本文件对应真源第 2128–2188 行；真源 SKILL.md 最后修改：2026-12-04 17:42:38 -->

# 脚本执行顺序

> 以下是真源 SKILL.md 对应章节的原样切分（第 2128–2188 行）。

## 脚本执行顺序

`inspect_docx.py`（探查）→ task.json → **格式脚本**（统一标题/正文/题注/文献格式）→ 内容修改脚本  
（增补内容、上标引用、图表交叉引用、参考文献替换）→ 字体脚本 → **图片替换脚本** →  
`verify_revision.py`（含 `docCounts` 结构不变量与 `formatChecks` 段落级格式）→  
**结构合法性校验**（`docxlib.check_nested_runs()` 必须为 0；  
`docxlib.check_citation_placement()` 必须返回空列表——它同时管"角标在标点前"和"上标不嵌进 run"）→  
`check_captions.py` / `check_toc.py`（图表编号、目录与正文逐项核对）→  `check_figures.py`（图-题注-引用顺序逐图核对，见陷阱八十七、八十八）→  
**脚注核对**（`check_footnotes.py --comments <改前带批注的docx>`：逐条对照批注锚点与脚注落点，  
并校验 id 连续、定义顺序 == 引用顺序；见陷阱四十五、四十六）→  
**批注逐条覆盖率自检**（`check_comment_coverage.py --reviewed <带批注原稿> --log <编辑台账>   --note <逐条结论>`：每条批注都必须查得到编辑动作或书面结论，退出码 0 才继续；见陷阱一百零一）→  
**转 PDF 实测分页并回写目录缓存页码**（`fix_toc_pages.py` 写 + `--check` 做不动点校验，  
见陷阱四十二；**WPS 型目录（超链接 + 纯文本页码）改用 `fix_toc_entries.py`**，见陷阱六十一）→  
**反向自测**（对改前备份跑同一份 config，必须 FAIL）→  
**交付闸门**（`delivery-no-pseudoblock/scripts/gate.py delivery.json --rerun`，D1–D12 全 PASS 才交付；  
把上面每条命令的真实退出码、产物与检查器 sha256、批注覆盖率、反向自测结果一起写进 `delivery.json`）。

**"脚注总数对"完全不能证明"脚注落点对"**（2026-10-06 汤吉斯任务被用户截图退回）：  
`verify_revision.py` 只数引用个数，插错段落的脚注照样 PASS。必须跑 `check_footnotes.py`  
把批注锚点与脚注落点逐条对照，并**转 PDF 看脚注出现在哪一页**。

**结构校验不可省**：LibreOffice 能容忍非法的 `<w:r>` 嵌套并渲染出正确顺序，  
所以只做"渲染 + 文本检查"会给出假 PASS，而 Word/WPS 打开时会修复并把角标挪位  
（2026-10-05 邹卫星任务被用户连续退回两次的根因）。

顺序不能反：格式脚本与内容脚本都会重新打包 zip，**图片替换必须最后**。  
推荐把它固化成一个 `run_pipeline.py`：一键从备份重建 → 三项验收 → 反向自测，  
任何一步退出码非 0 即停。这样"重新生成丢格式"（见"交付前必读"）不可能悄悄溜过去。

**渲染后端**：优先 office-docx 技能指定的内置 `libreoffice-kit`  
（`node <cli> convert --input x.docx --output x.pdf`）；受限沙箱下它会以 `spawn EPERM`  
失败，此时回退系统 `soffice.com`，但 **user profile 必须放在工作区内**（见陷阱五十四）。  
两者同为 26.8、分页一致，交付前最好各跑一次互为交叉验证。

**要"Word 更新域"就只能用 Word COM**（LibreOffice 的域刷新不可信，见陷阱九十四）：  
本机没有 pywin32 且装不上时，用 `powershell.exe -NoProfile -ExecutionPolicy Bypass  
-File x.ps1` 驱动，`ExportAsFixedFormat` 的实参必须 `[string]/[int]/[bool]` 显式转型，  
否则静默挂住（见陷阱一百）。**Word 另存一遍之后所有计数基线要重测**，并在这一步之后  
再补 `updateFields`、重写页脚域（见陷阱九十九）。

**更新域之后必须做两件收尾**：① 全文 grep `错误!未找到引用源` / `Error! Reference source not found`，  
非 0 说明有书签缺失的 REF 域被刷爆，先固化域结果（见陷阱一百零三）；② 目录页码要"更新→保存→  
关闭重开→逐条比对 TOC 与标题 `Information(1)`"，不到 0 差异就再更新一轮，收敛后才写  
`updateFields` 并导 PDF（见陷阱一百零四）。

**收尾再加一步**：`check_balance.py <成稿> --start 摘要`（章节字数均衡 / 直引号 /  
上标编号 / 文献编号，见验证清单 25）——这几项都是批注里不写、导师一看就看得见的硬伤。

**开题报告 / 任务书走另一条更短的路**（正文全在表格里，没有目录/页眉/上标/脚注要管）：

```powershell
.\run.ps1 dump_table_row.py "开题报告.docx" --rows 6 --runs          # 1. 定位行与格式模板
.\run.ps1 rebuild_cell.py "开题报告.docx" "开题报告_已修改.docx" `
    --spec row6_spec.txt --find "研究的主要内容和思路" --keep-first 1 `
    --replace "残缺碎片" --replace-with "。"                          # 2. 重建该单元格
# 3. 逐段 diff 证明"只有目标行变了" + convert 成 PDF 量行距（见验证清单 24）
```

`.doc` 交稿的用 kit `convert` 转 `.docx` 后再改；**kit 不支持 docx → doc**  
（报 `unsupported-format`），所以产物是 `.docx`，交付说明里提示学生自行"另存为 .doc"。
