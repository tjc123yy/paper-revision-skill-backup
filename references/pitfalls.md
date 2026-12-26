# 实战踩坑记录（pitfalls）

来自许峻华论文修改实战中真实遇到并解决的问题。执行类似任务时先扫一遍，避免重复踩坑。

## 1. 行映射漏配导致段落没被替换

**现象**：写回后预览发现某段仍是原文（如界面测试正文段"主要使用黑盒测试尽快的……"），因为 line_map 中漏了该行（478→858 的映射在首轮写回后才补录）。

**规则**：

- 写完修改稿后，用顺序贪心对齐生成映射，再**逐段核对未被映射的行**——尤其是正文段落（不只是标题）。
- 核对方法：遍历原稿所有行，凡修改稿对应位置文本不同的，确认都在映射里。
- 补映射后**必须重跑写回脚本**（基于原 docx 从头跑，不要在已改过的 docx 上叠加，否则重复插入/双份替换）。

## 2. 插入新段继承了标题样式

**现象**：用 `make_para_like` 深拷贝模板段时选了标题段（如"部分功能测试"），导致插入的分析段被 verifier `docx outline` 识别为 heading（level 2），污染大纲结构。

**规则**：

- 模板段落优先选**相邻的正文段落**（如上一段正文），而不是标题段。
- 深拷贝后必须移除 `w:pPr` 中的 `w:pStyle` 与 `w:outlineLvl`（脚本 `make_para_like(body_style=True)` 已内置）。
- 验证：`verifier docx outline` 中新增段不应出现在 headings 列表。

## 3. PowerShell / Windows 环境差异

**现象**：

- `&&` 不是 PowerShell 的有效语句分隔符 → 改用分号或直接在 python 内 `subprocess.run`。
- 内联 python `-c` 中中文/JSON 引号易被 shell 转义破坏（`--insert` 的 JSON 参数）→ 把插入规格写成 JSON 文件，用 python 包装调用。
- 无 make/bash：doubao-academic-polish 的 Makefile 无法直接跑，需手动按依赖顺序调用 scripts（check_prepare.py → check_draft.py → status.py）。

## 4. check_draft 修订保真门禁 FAIL

**现象**：首跑 FAIL，failures 分 4 类：含数字/preserve 锚点的行被改写未授权、摘要/特定段被改写未授权、新增数字、删除数字。

**规则**：

- 读 check_draft.py 输出的 failures 清单（JSON），逐条找到原稿对应行。
- 把**完整原行**与**完整新行**（含所有数字/锚点）写入 `revision_contract.json` 的 `approved_changes`，每条约 from/to/reason/user_authorized:true。
- 片段、跨行拼接、不存在的上下文不能授权；授权只证明确定性字面信息未被静默改写，语言收尾后仍需按 doubao-academic-polish 的 polish.md 做语义保真复读。
- 如果正文本身把"表6-1"这类引用改成了"如下表所示"，数字差异也会触发门禁——要么保留原引用，要么逐条授权。

## 5. docx 段落索引与表格内段落

**现象**：`python-docx` 的 `doc.paragraphs` 不含表格内段落，直接用会错位。

**规则**：

- 用 `iter_paragraphs`（脚本内置）递归遍历 `w:tbl` 内单元格段落，保证行号与 `original_draft.md` 一一对应。
- 表格内段落不参与文本替换（结构化数据另行处理），写回时跳过并统计 `skipped_table_paras`。

## 6. 验证链的使用

- **结构**：`verifier docx outline / count-images / table-list / rubric check-file-format`（来自 verifier-hub skill）。
- **内容**：`artifact-preview bin/preview render <docx> --text-only`（docx 按设计不出图，只出文本）。
- **逐项断言**：把修改意见落成 python 断言（"新分析段在文中""旧错别字不在文中"），全部通过才算完成。
- 写回后必须重新 preview（内容 hash 变化会落到新缓存目录），不要引用旧的预览。
