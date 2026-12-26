# 验收速查（补充工具版）

> 主验收链路以 `SKILL.md`「核心工作流 / 验证清单 / 脚本执行顺序」为准（原版脚本：
> `verify_revision.py --config task.json`、`check_captions.py`、`check_toc.py`、`check_footnotes.py` …）。
> 本文件补充 2026-12-27 重建版新增的检查工具怎么用（原版仓库里没有这些文件名）。

## 1. 原版验收（canonical）

```bash
PY="C:/Users/Tang/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
S="F:/论文修改/paper-revision/scripts"

"$PY" -X utf8 "$S/inspect_docx.py" 论文.docx                 # 写出 <名>.inspect.json（含 suggestedConfig），存成 task.json
"$PY" -X utf8 "$S/verify_revision.py" 修改稿.docx --config task.json   # 退出码必须 0（PASS/SKIP 可，FAIL 不可）
"$PY" -X utf8 "$S/check_captions.py" 修改稿.docx --allow-uncaptioned 5
"$PY" -X utf8 "$S/check_toc.py" 修改稿.docx --body-start 绪论 --expect-missing "新增标题" --toc-only-ok "摘要,Abstract,目录,参考文献,致谢"
"$PY" -X utf8 "$S/check_footnotes.py" 修改稿.docx
"$PY" -X utf8 "$S/check_balance.py" 修改稿.docx
"$PY" -X utf8 "$S/fix_toc_pages.py" 修改稿.docx 实测.pdf --body-first-page 1
```

（各脚本参数以 `--help` 为准；旧版 task.json 字段表见 `SKILL.md`「参数化：task.json」与 `scripts/task_config.example.json`。）

## 2. 补充：两文件前后对比验收 `verify_diff.py`

原版 `verify_revision.py` 是「对照 task.json 的绝对期望」；`verify_diff.py` 是「原稿 vs 修改稿」对比：
**只在修改稿比原稿差时判 FAIL**，原稿已有的老毛病只记 PASS/WARN，不算本次回归（对应"FAIL 先对备份跑同一条命令"）。

```bash
"$PY" -X utf8 "$S/verify_diff.py" 原稿.docx 修改稿.docx                  # 对比验收
"$PY" -X utf8 "$S/verify_diff.py" 原稿.docx 修改稿.docx --json r.json --allow-shrink
"$PY" -X utf8 "$S/verify_diff.py" --task task.json                       # 新 schema（见 task-json.md）
"$PY" -X utf8 "$S/verify_diff.py" 修改稿.docx --config task.json         # 单文件模式（旧 camelCase 配置）
```

检查项：xml.parses、doc.no_nested_runs、tables/sections/有效书签（不含 `_Toc`/`_GoBack`）/图片/media/汉字数/上标数不减少、
角标落点不增多、`§n§` 占位符为 0、原稿有目录段则成品必须有、body 末元素是 sectPr、修订标记提示、
文字改动数、expect 期望与 require/forbid 文本。退出码 0/1/2。
旧 `--config` 兼容支持：refCount / refHeadingText / refEndMarkers / superscripts / sections / expectTables /
tables / media / fontChecks / commentFilesExpectZero / docCounts / requireHeadingsNotBold / headingStyles；
`formatChecks`、`refHeadingStyle`、`refFirst`、`refLast` 记 SKIP（这些请用原版 `verify_revision.py`）。

## 3. 补充：单文件结构与一致性工具

| 脚本 | 查什么 | 用法 |
|---|---|---|
| `check_struct.py` | XML 可解析、无嵌套 run、上标父节点、书签 id 配对、表格形状、pPr/rPr 首置、占位符 | `check_struct.py 文件.docx` |
| `check_refs.py` | 文献 `[n]` 编号连续、类型标识 `[J]/[M]/…`、角标 ≤ N、未引用、首次引用顺序 | `check_refs.py 文件.docx [--heading 参考文献]` |
| `fix_keep_next.py` | 表题/图题/标题/图前段批量 keepNext + keepLines | `fix_keep_next.py 文件.docx -o out.docx` |
| `word_update.py` | Word COM：更新域→接受修订→另存→PDF（非沙箱跑） | `word_update.py x.docx --out y.docx --pdf y.pdf` |
| `inspect_struct.py` | 结构要点 JSON（段/表/图/上标(按 run 全部数字)/目录/批注/脚注） | `inspect_struct.py x.docx [--json out.json]` |

## 4. 收尾（原版三件套）

```bash
"$PY" -X utf8 "$S/record_task.py" 论文.docx --major 专业 --student 姓名 --verify-exit 0
"$PY" -X utf8 "$S/evolve.py"
"$PY" -X utf8 "$S/check_skill_updated.py" --student 姓名 --docx 论文.docx
```
