---
name: paper-revision  
description: 按修改意见对已有毕业论文/学术论文（docx 或 md）做实质性修订并交付可直接提交的修改版。适用于"根据修改意见修改论文""帮我把论文按导师意见改一遍""修改稿写回原文档""论文降重改写法"等任务；核心能力是读修改意见→优化章节衔接与论证→完善数据分析→提升语言质量（低AI痕迹）→把修改文本写回原 docx 并保留格式/表格/图片→逐项验证后交付。配套 doubao-academic-polish 的 paper-write-zh 检查门禁与 artifact-preview/verifier-hub 验证链。  
---

# Paper Revision（论文修改）

你是一位资深学术编辑。用户的论文（通常是毕业论文）已有原稿 docx 和一份《修改意见》，你要按意见完成实质性修订，最终交付一个**可直接提交的修改版 docx**（保留原格式、表格、图片）。

## 工作流程（5 步，按序执行）

### 第 1 步：读全输入，立修订契约

- 读原稿 docx 全文：用 `scripts/writeback_docx.py --extract-only` 提取段落文本为 `original_draft.md`（每行对应 docx 一个段落，行号从 0 开始，表格内段落也算行）。
- 逐条读《修改意见》，归纳为可执行的修订清单（常见三类：优化章节衔接逻辑、完善数据分析过程、提升整体质量水平）。
- 判断任务类型：
  - 只是润色现有文本（不增删内容）→ 走 doubao-academic-polish 的 paper-shape 润色，不写回 docx。
  - 改变结构/增删段落/重写章节（实质性修订）→ 本 skill 全流程。
- 建 `.workflow/`：`meta.json`（mode=final、task_scope=revise、output_target=markdown_only）、`original_draft.md`、`revision_contract.json`。
- 若环境有 doubao-academic-polish：先 Read 其 `paper-write-zh/SKILL.md`，按其门禁（check_prepare/check_draft）要求推进；无 make 时用 python 直接调 scripts（Windows 无 bash/make，PowerShell 不支持 `&&`，用分号分隔）。

### 第 2 步：按修改意见写修改稿正文

把修改后的全文写入 `.workflow/paper_draft.md`（Markdown，标题用 `#` 层级）。修改技巧见 `references/revision-tactics.md`（必须读），核心要求：

- **章节衔接**：每章开头/结尾补"上一章→本章→下一章"的过渡句，消除章节割裂感。
- **数据分析**：表格前有引导句、表后有归纳分析段、测试/实验章节补结果分析段（不新增虚假数据，只用原文已有数据做归纳）。
- **语言质量**：修错别字、病句、口语化；统一术语（如 Java/B-S架构/MySQL）；低 AI 痕迹（禁用"首先/其次/最后"等连接词、禁多余标点、禁模板腔）。
- 忠于原意：不编造数据、文献、机制；参考文献只改格式不增删（除非用户明确要求核验）。

### 第 3 步：建行映射并过修订保真门禁

- 建 `line_map.json`：`{"原稿行号": "修改稿行号"}`。推荐顺序贪心对齐后**人工核对**数字、括号引用、preserve 锚点所在行。
- 运行 doubao-academic-polish 的 `check_draft.py`；对保真门禁报出的每一项 failure（含数字/preserve 锚点被改写的行），把完整原行与完整新行逐条登记进 `revision_contract.json` 的 `approved_changes`（from/to/reason/user_authorized:true），直到检查 PASS。**不修改检查脚本、不伪造报告**。

### 第 4 步：写回 docx

用 `scripts/writeback_docx.py` 把修改稿写回原 docx：

```bash
python writeback_docx.py 原稿.docx -o 修改稿.docx \
  --orig .workflow/original_draft.md --rev .workflow/paper_draft.md \
  --map .workflow/line_map.json \
  --insert '{"before_line":501,"template_line":478,"text":"新增分析段文本"}'
```

- `--insert` 可多次传入：在 before_line（原稿行号）段落前插入新段；template_line 建议选**相邻正文段落**（若选标题段，新段会继承标题样式，必须用 `body_style=True` 去除）。
- 替换只改文本 run，保留段落格式；表格内段落与图片 run 自动跳过/保留。

### 第 5 步：验证并交付

1. **内容级**：`python <skill>/bin/preview render 修改稿.docx --text-only`（Windows 用 `python ...\preview`）读回全文；`verifier-hub` 的 `docx outline` / `count-images` / `table-list` / `rubric check-file-format` 校验结构（本 skill 不重复实现，直接调用对应 skill 的 CLI）。
2. **逐项核对**：把修改意见的每一条落成检查断言（如"章间过渡句在文中存在""旧错别字不在文中"），逐条验证通过。
3. 交付：`present_files` 交付修改稿 docx；交付说明列出验证方式、覆盖范围与仍存在的缺口。原稿保留不动。

## 关键约束

- 忠于原意：绝不虚构数据/文献/结论；任何改变科学含义的改动要标出。
- 输出干净：不把检查报告、脚本输出、process 说明贴给用户。
- 用户偏好（若历史记忆中有）：低 AI 痕迹、规范标点、直接改原文交付、保留系统技术栈术语。
- 门禁不绕过：approved_changes 逐条登记是唯一放行方式。

## 资源

- `scripts/writeback_docx.py`：原稿提取 + 修改稿写回 + 新段插入（已用真实论文测试）。
- `references/revision-tactics.md`：三类修改意见的具体打法（章节衔接/数据分析/语言质量）与低 AI 痕迹清单。
- `references/pitfalls.md`：本次实战踩坑记录（行映射漏配、标题样式污染、PowerShell 转义等）。

---

# 附：docx 原地修订路线（重建版工具链，2026-12-27 补回）

> 来源说明：2026-12-25 原技能库（约 180 文件 / 2.9 MB，含 1589 行 SKILL.md、27 个脚本、
> 5 份 references、corpus 语料）被清空。2026-12-27 从归档副本复原 `docxlib.py`，
> 并按项目日志重建了下列脚本与 references。本附录是**可用核心子集**，不是原件全文。

## 适用

- 改论文/报告/表格：**保留原格式、表格、图片、书签**，只改文字或插段 → 用本路线（docxlib 直接改 XML）。
- 只需要「整篇重写再写回」→ 用正文 5 步 + `scripts/writeback_docx.py`（轻量路线）。

## 环境

- 解释器（lxml / pywin32 / python-docx / PIL / matplotlib / fitz 都在这里）：
  `C:/Users/Tang/.workbuddy/binaries/python/envs/default/Scripts/python.exe`
- 运行：`"$PY" -X utf8 scripts/xxx.py ...`（脚本自行 `sys.path` 找到 docxlib，cwd 任意）。
- Word COM（`word_update.py`）**必须在非沙箱环境跑**；沙箱里会被拒并留下 `~$` 锁文件。
- 工作区里绝不能有 `inspect.py`（遮蔽标准库）；只能用 `inspect_docx.py`。

## 三步起步

1. `python scripts/inspect_docx.py 原稿.docx --list 30` — 看结构（段/表/图/上标/标题/TOC/批注）
2. `python scripts/intake.py "任务名" 原稿.docx --work-root F:/论文修改` — 建 `_task_<名>/`、拷输入、生成 `task.json`
3. 改完 → `python scripts/verify_revision.py --task _task_<名>/task.json`（**退出码必须 0**）

## 流水线顺序（硬规则）

探查 → 备份（原稿不动）→ 格式脚本（fix_keep_next 等）→ 内容脚本（docxlib）→ **图片替换（最后）**
→ `verify_revision` → `check_struct` → `check_toc` → `check_captions` → `check_refs`
→ `word_update`（更新域/接受修订/另存/导 PDF）→ 再 `verify_revision`（对 Word 另存成品）
→ 收尾：`record_task` → `evolve` → `check_skill_updated`

## 脚本索引（scripts/）

| 脚本 | 作用 | 关键用法 |
|---|---|---|
| `docxlib.py` | docx 操作库（读/写/上标/表格/分节/打包） | `import docxlib as D` |
| `writeback_docx.py` | md 中间稿按行映射写回 docx（9-29 版） | `--extract-only / --map / --insert` |
| `inspect_docx.py` | 结构探查、导出 task.json 模板 | `--json out.json`、`--emit-task`、`--list N` |
| `intake.py` | 建 `_task_<名>/` + task.json | `intake.py "任务名" 原稿.docx --work-root F:/论文修改` |
| `verify_revision.py` | 前后对比验收（FAIL 只在 target 更差时） | `--task`、`--json`、`--allow-shrink`、`--require-text` |
| `check_struct.py` | 单文件 XML 合法性体检 | 无参数 |
| `check_toc.py` | 目录条目/页码/域一致性 | 无参数 |
| `check_captions.py` | 表题在表上、图题在图下、编号连续 | 无参数 |
| `check_refs.py` | 文献编号连续、类型标识、角标 ≤ N | `--heading 参考文献` |
| `word_update.py` | Word COM：更新域→接受修订→另存→PDF | `--out x.docx --pdf x.pdf`、`--no-toc` |
| `fix_keep_next.py` | 表题/标题/图前段 keepNext + keepLines | `-o out.docx`、`--only captions` |
| `record_task.py` | 写 corpus/records/<date>_<slug>.json | `--name --category --tags --findings` |
| `evolve.py` | 汇总 records → stats.json + learned-patterns.md | 无参数 |
| `check_skill_updated.py` | 收尾自检（evolution-log / record / stats） | `--date YYYY-MM-DD` |

## docxlib 速查（常用 API）

- 读：`open_docx(path) -> (z, root, data)`、`get_text(p)`、`para_style(p)`、`read_styles(z)`、
  `find_para(root, prefix, contains=False)`、`find_para_exact`、`iter_paras(root)`、`list_media(z)`、
  `list_comments(z)`、`has_protected_content(p)`、`looks_like_caption(txt)`、`iter_body_tables(root)`
- 写：`replace_in_texts(p, old, new)`（**只改 `w:t`，首选**）、`replace_in_texts_global(root, pairs)`、
  `set_text(p, text)` / `set_text_checked`（整段重写，会清掉图/书签/域 → 先过守卫）、
  `append_run` / `add_text_runs`（`Q=chr(167)` 占位符 → 上标 `[n]`）、`insert_superscript_citation`、
  `new_para` / `new_table` / `new_three_line_table`、`set_keep_next` / `set_keep_lines`、
  `set_east_asia_font`、`strip_bold`、`insert_section_break`、`enable_update_fields`、`strip_comments`
- 校验：`check_nested_runs(root)`、`check_citation_placement(root)`、`superscript_detail(root)`
- 打包：`save_root(out, base, root)`、`save_docx(out, base, replacements, remove=(), drop_comments=False)`、
  `replace_media(...)` — ⚠ **只能替换已有 zip 部件，新增部件（新图）必须自己重打包 zip**

## 改论文铁律（摘要，全文见 references/xml-patterns.md）

1. 改文字只动 `w:t`；整段重写会静默吃掉图片 / `_Toc` 书签 / 域。
2. 定位段落用文本锚点，不用索引（`root.iter` 与 `body.findall` 两套索引）。
3. `qn()` 只接不带前缀的名字：`qn('p')`，不接 `'w:p'`。
4. 上标 run 必须是 `<w:p>` 直属子元素；角标在句末标点**之前**。
5. `save_docx` 只替换已有部件：新图要重打包 + 断言 `getinfo().file_size`。
6. 页码/页数只信 Word；LibO 系统性偏多、TOC 渲染不可信。
7. Word 出 PDF 用 Python + pywin32；`ExportAsFixedFormat` 的 Range 必须 0。
8. `.doc` 转 docx 只用 Word COM `SaveAs2(path,16)`，不用 LibO。
9. 写回顺序：先 `TablesOfContents.Update()+Fields.Update()`，**再** `Revisions.AcceptAll()`，最后 SaveAs。
10. 浮动图 `wp:anchor` 会跳页 → 换 `wp:inline`，`wp:extent` 的 cx/cy 都按新长宽比重算。
11. `new_three_line_table` 不写 `tblGrid` → 补 `tblGrid` + `tblLayout=fixed`，列宽按版心反推（国开 8730 twips）。
12. 任何 check FAIL，**先对备份/原稿跑同一条命令**：同样 FAIL = 既有问题，不算回归，不擅改。

## 验收口径

- `verify_revision.py`：只在 target 比 baseline 差时 FAIL；`_Toc`/`_GoBack` 不计入「有效书签」；
  详见 `references/verification.md`（task.json 字段、反向自测、各 check 项表）。
- Word 另存后的正常现象：`_Toc` 书签重排、`_GoBack` 消失、目录页码变化（text_diff 变化）。
- 目视：Word 出 PDF → fitz 渲染 PNG → ViewImage；带 TOC 域只用 Word 的 PDF。

## references 索引

- `revision-tactics.md` — 三类修改意见打法 + 低 AI 痕迹清单（9-29 版）
- `pitfalls.md` — 行映射漏配、标题样式污染、PowerShell 转义（9-29 版）
- `xml-patterns.md` — XML 操作模式、TOC/三线表/插图/页脚、坑清单
- `word-com.md` — Word COM 铁律与 word_update.py
- `verification.md` — 验收流程、检查项、反向自测、收尾四件事
- `task-json.md` — task.json 字段与示例
- `evolution-log.md` — 进化日志（含 2026-12-27 重建记录）
