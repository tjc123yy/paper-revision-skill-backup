---
name: paper-revision
description: 按导师批注或修改意见修订毕业论文/学术论文 docx，交付可直接提交的修改版。触发词：论文修改、改论文、按批注改论文、按修改意见改论文、参考文献替换、论文格式、批注处理、论文降重改写、修改稿写回原文档。覆盖批注逐条修改、参考文献换成近5年真实可查文献、标题去加粗、分节页码、目录更新、图表编号与题注、脚注、插图替换；脚本由 task.json 配置驱动，验收看真实退出码。
---

# 论文修改（paper-revision）

本文件是精简入口。真源手册有两千多行、一百余条陷阱，已按章节切分放在 `references/manual/`，**按需读，不要一次全读**。先判断走哪条线：

| 情况 | 走法 |
|---|---|
| A. 稿子带导师批注，或要在原 docx 上逐条落实意见（改内容、换参考文献、整格式） | **主线**，见下文，脚本齐全 |
| B. 只有《修改意见》，要按意见重写章节再写回原 docx，保留格式、表格、图片 | **支线**，见文末 |
| C. 只润色现有文字，不增删内容 | 用 `doubao-academic-polish` 的 paper-shape，不写回 docx |

## 交付铁律（历史被退回的根因）

1. **不把"计划要做"说成"已做完"**。每个结论对应一条实跑命令和真实退出码；工具返回 `pending`、空、错误，都算"未取得结果"，只能报"待验证"。《修改说明》只贴本次跑出的输出。
2. **重新生成或重新打包过的稿子，必须重跑全部验收并看到退出码 0**。`updateFields`、分节页码、图片替换最容易在重打包时静默丢失。
3. **渲染通过不等于文件合法**。LibreOffice 能容忍非法的 `<w:r>` 嵌套并渲染正确，Word/WPS 打开却报修复。结构校验必做。
4. **忠于原意**。不编造数据、文献、结论；文献页码拿不到就留缺并告知用户。
5. **批注锚点逐字核对**，取 `commentRangeStart..commentRangeEnd` 的原文，不用"语义相近的句子"。每条批注都要有编辑动作或书面结论。
6. **分母为 0 的 PASS 是假 PASS**。覆盖率类检查必须先确认批注数大于 0。
7. **任务开始先取当前时间**，收尾自检的 `--since` 要用真实开始时刻。
8. **交付时交代技能侧结果**：这次总结了哪几条、新增了什么脚本。用户看不到技能目录，不说明等于没做。

## 主线工作流（按批注修改）

命令都在本技能的 `scripts\` 目录下执行，`python` 可直接用。

| 步 | 做什么 | 命令与要点 |
|---|---|---|
| 1 | 导出批注 | `python dump_comments.py 原稿.docx --out comments.json`，**先列全批注清单再动手** |
| 2 | 探查基线 | `python inspect_docx.py 原稿.docx`，得到 `原稿.inspect.json`，其中 `suggestedConfig` 是 task.json 的草稿 |
| 3 | 备份 | 复制为 `原名_备份.docx`，后续脚本一律从备份重新生成 |
| 4 | 建 task.json | 记录"改前事实"与"改后期望"，键的含义见 `references/manual/03-task-json.md`。缺的键记 SKIP，不算失败 |
| 5 | 修改 | 顺序固定：格式脚本 → 内容脚本（补内容、上标引用、脚注）→ 字体 → **图片替换最后**。XML 操作统一 `import docxlib as D`。每改一处记进 `edits_log.json`：`{"kind": "sub", "pid": 85, "tag": "结果章标题"}`，pid 是带批注原稿里段落的序号，从 0 起，含表格内段落 |
| 6 | 验收 | 走下面的验收链，退出码非 0 就停 |
| 7 | 交付 | `present_files` 交付 docx，附《修改对照说明》和参考文献清单 |
| 8 | 回写 | 见「维护与进化」，不可跳过 |

### 验收链（顺序不能反）

```text
python verify_revision.py 成稿.docx --config task.json
python check_captions.py 成稿.docx --allow-uncaptioned N          # N = 封面、页眉等本就不需题注的图数
python check_toc.py 成稿.docx --body-start 绪言 --expect-missing "本次新增的标题" --toc-only-ok "摘要,Abstract,目录,参考文献,致谢"
python check_figures.py 成稿.docx --allow-uncaptioned N          # 图号整体错位时 check_captions 仍会 PASS，必须跑它
python check_footnotes.py 成稿.docx --comments 原稿.docx         # 有脚注任务时：逐条对照批注锚点与脚注落点
python check_comment_coverage.py --reviewed 原稿.docx --log edits_log.json --markdown 修改对照.md
python check_balance.py 成稿.docx --start 摘要                   # 章节字数、直引号、上标与文献编号
```

- **结构校验（必做）**，在本目录执行：

  ```powershell
  python -X utf8 -c "import docxlib as D; z, root, _ = D.open_docx(r'<成稿.docx 的绝对路径>'); print('nested_runs', D.check_nested_runs(root)); print('bad_citations', D.check_citation_placement(root))"
  ```

  `nested_runs` 必须为 0，`bad_citations` 必须是空列表。
- **反向自测**：同一份 task.json 对改前的备份跑 `verify_revision.py`，必须 FAIL。检查没有区分度，等于没检查。
- **Word 刷域与分页**：`python word_refresh.py 成稿.docx` 生成 `成稿_word.docx` 与 `成稿_word.pdf`，并打印 Word 口径的页数。随后必做两件事：
  - `python word_post_fix.py 成稿_word.docx 成稿_final.docx`，再重测全部计数基线。Word 另存会合并相邻上标 run、删掉 `updateFields`、重映射 styleId。
  - 目录样式是 `toc 1` / `toc 2` 且要保留行距的稿子，改用 `--pdf-only`，只借 Word 的分页回写缓存页码。
- **目录页码**：**Word 的分页才是唯一依据**，LibreOffice 可能多出近一倍页数。Word 型目录用 `fix_toc_pages.py` 回写并加 `--check` 做不动点校验；WPS 型目录用 `fix_toc_entries.py --pdf`。
- **页脚两位数页码被裁成一位**：`python fix_footer_page_field.py 成稿.docx 输出.docx`，再逐页抽页脚确认 1 到 N 连续。
- **转 PDF 目视复核**：用 `pymupdf` 逐页 `get_pixmap(dpi=40)` 拼缩略图，找空白页、孤行、图题掉页；确认细节再回到 100dpi 单页。

## 运行环境（豆包）

- 当前 PATH 里的 Python 3.13 缺少 `fitz`、Pillow、pywin32，不要直接用它跑本技能脚本。统一使用已验证依赖齐全的虚拟环境解释器：`F:\论文修改\.venv-docx\Scripts\python.exe`（Python 3.12，含 lxml、python-docx、PyMuPDF、Pillow、pywin32）；下文中的 `python` 均指该解释器。
- Word 与 WPS 的 COM 都已注册，`word_refresh.py` 走的是 Word COM。
- LibreOffice 在 `C:\Program Files\LibreOffice\program\soffice.com`，不在 PATH。无界面转 PDF 时把 user profile 指到纯 ASCII 路径：

  ```text
  soffice.com --headless --norestore --nolockcheck --nodefault "-env:UserInstallation=file:///C:/Users/Tang/AppData/Local/Temp/lo_profile" --convert-to pdf --outdir <输出目录> <docx>
  ```

- 原稿被 Word/WPS 占用写不进去时，输出 `原名_已修改.docx`。
- JSON 配置一律 UTF-8 无 BOM。`Set-Content -Encoding UTF8` 会写 BOM 让 `json.load` 报错，改用 Python 写。
- **删除不一定生效**：实测在本环境里，对项目文件夹内的文件或目录调用删除（`Remove-Item`、.NET 的 `Delete`）会返回成功但东西还在，系统临时目录里则正常。清理临时文件后必须用 `Test-Path` 回查；回查不通过就如实告诉用户、请其手动删除，不要换写法反复尝试。`Remove-Item -Recurse` 对非空目录还会误报「目录不是空的」。

## 文档地图（按需读）

| 文件 | 什么时候读 |
|---|---|
| `references/manual/07-pitfalls-index.md` | **动手前先扫一遍**。主题速查加全部条目行号，命中后用 Read 的 offset/limit 读 `07-pitfalls.md` 对应的几行 |
| `references/manual/05-docx-conventions.md` | 写任何改 docx 的脚本之前：上标、角标位置、脚注、三线表、页脚域、run 嵌套 |
| `references/manual/09-script-order.md` | 流水线细则、Word COM 收尾顺序、开题报告与任务书的短路流程 |
| `references/manual/08-checklist.md` | 交付前逐项核对 |
| `references/manual/03-task-json.md` | 建 task.json 时 |
| `references/manual/02-workflow.md` | 主线每一步的细则 |
| `references/manual/12-topics.md` | 专题：Word 分页与目录、开题报告 5 行表模板、顺序编码制、代码块排版、在既有 docx 里新增图与节 |
| `references/manual/11-resource-index.md` | 每个脚本的用途、参数与对应陷阱 |
| `references/manual/10-maintenance.md`、`references/manual/06-corpus-evolution.md` | 收尾回写、语料采集与进化的细则 |
| `references/manual/01-quick-start.md` | 三步快速开始 |
| `references/manual/04-interpreter.md` | 换机器，或报 lxml/etree 导入错误时 |
| `references/docx-xml-patterns.md` | docx XML 代码模式 |
| `references/reference-verification.md` | 参考文献真实性核验与检索词构造 |
| `references/learned-patterns.md` | 「专业 × 批注类型」统计归纳。样本不足时结论不稳，看它的诚实提示 |
| `references/evolution-log.md` | 进化日志，只追加 |
| `references/revision-tactics.md`、`references/pitfalls.md` | **支线专用**：按意见重写的打法与踩坑 |
| `references/manual/00-full-skill.md` | 真源 SKILL.md 原文。切分文件里查不到时用 Grep 搜它 |

## 维护与进化（每篇必做，不可跳过）

**当前唯一使用与维护目录**：`C:\Users\Tang\AppData\Local\Doubao\User Data\Default\.doubao\agent_mode\workspace\.user_skills\paper-revision`。直接使用并原位维护这一份（不再依赖已不存在的桌面目录，也不与 `F:\论文修改\paper-revision` 合并或互相覆盖）。只交付 docx 而不回写，这次的经验就只活在本会话里。

收尾四件事（都在上述当前目录内完成）：

1. **新问题与解法**：在该目录的 `references\evolution-log.md` 追加一条，再提炼成陷阱写进该目录 `SKILL.md` 的「关键陷阱」。
2. **新造的通用工具**：放该目录的 `scripts\`，要求参数化、无硬编码，并在该目录 SKILL.md 的「资源索引」登记。只能用一次的脚本留在任务目录。
3. **手册本身**：新验收项进该目录 SKILL.md 的「验证清单」，流水线步骤进「脚本执行顺序」。
4. **语料**：**在该目录里跑**，顺序不能反（`python` 使用 `F:\论文修改\.venv-docx\Scripts\python.exe`）：

   ```text
   python "C:\Users\Tang\AppData\Local\Doubao\User Data\Default\.doubao\agent_mode\workspace\.user_skills\paper-revision\scripts\record_task.py" 成稿.docx --opinions <意见目录> --student <姓名> --major <专业> --verify-exit 0
   python "C:\Users\Tang\AppData\Local\Doubao\User Data\Default\.doubao\agent_mode\workspace\.user_skills\paper-revision\scripts\evolve.py"
   ```

自检：

```text
python "C:\Users\Tang\AppData\Local\Doubao\User Data\Default\.doubao\agent_mode\workspace\.user_skills\paper-revision\scripts\check_skill_updated.py" --student <姓名> --docx <成稿> --since <任务开始时间>
```

`check_skill_updated.py` 退出码 0 才算回写完成。当前目录已直接作为唯一维护副本，不再执行 `sync_from_source.py` 从外部目录覆盖它。

## 支线：按意见重写并写回原 docx

1. **建工作目录** `.workflow\`：`meta.json`（`mode=final`、`task_scope=revise`、`output_target=markdown_only`）、`revision_contract.json`。
2. **提取原稿**：`python writeback_docx.py 原稿.docx --extract-only --orig .workflow\original_draft.md`。每行对应 docx 一个段落，行号从 0 起，表格内段落也算。
3. **写修改稿** `.workflow\paper_draft.md`。打法见 `references/revision-tactics.md`（章节过渡句、表前引导句与表后分析段、低 AI 痕迹），踩坑见 `references/pitfalls.md`。不编造数据、文献，参考文献只改格式。
4. **建行映射** `line_map.json`，格式 `{"原稿行号": "修改稿行号"}`。可用 `--auto-map` 生成后人工核对数字、括号引用所在的行。
5. **保真门禁**：

   ```text
   python <豆包技能目录>\doubao-academic-polish\paper-write-zh\scripts\check_draft.py --input .workflow\paper_draft.md --meta .workflow\meta.json --original .workflow\original_draft.md --revision-contract .workflow\revision_contract.json
   ```

   对每个失败项，把完整原行与新行登记进 `revision_contract.json` 的 `approved_changes`（from、to、reason、`user_authorized: true`），直到退出码 0。不改检查脚本，不伪造报告。
6. **写回**：

   ```text
   python writeback_docx.py 原稿.docx -o 修改稿.docx --orig .workflow\original_draft.md --rev .workflow\paper_draft.md --map .workflow\line_map.json --report .workflow\writeback_report.json
   ```

   增补段落用 `--insert`，可多次传入：`{"before_line": 501, "template_line": 478, "text": "新增分析段"}`。`template_line` 选相邻正文段，选标题段会让新段继承标题样式。
7. **验证**：重新提取成稿文本逐段比对，再走一遍主线的结构校验。原稿保留不动。

`<豆包技能目录>` 指 `C:\Users\Tang\AppData\Local\Doubao\User Data\Default\.doubao\agent_mode\workspace\.skills`。
