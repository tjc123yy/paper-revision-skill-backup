# task.json 两种 schema

> 原版 `verify_revision.py --config task.json` 使用 camelCase schema，字段表见 `SKILL.md`「参数化：task.json」
> 与示例 `scripts/task_config.example.json`。本文件只记录补充工具 `verify_diff.py` 的新 schema（2026-12-27 约定）。

## 新 schema（`verify_diff.py --task task.json`）

```json
{
  "task": "任务短名",
  "created": "2026-12-27T01:11:23",
  "source_docx": "F:/.../原稿.docx",
  "baseline_docx": "F:/.../原稿.docx",
  "target_docx": "F:/.../原稿_修改稿.docx",
  "expect": {
    "tables_min": 21,
    "sections": 6,
    "bookmarks_min": 104,
    "media_min": 22,
    "chars_cn_min": 20938,
    "superscript_min": 6
  },
  "require_text": [],
  "forbid_text": [],
  "allow_shrink": false,
  "allow_sup_decrease": false,
  "notes": ""
}
```

| 字段 | 说明 |
|---|---|
| source_docx / baseline_docx | 原稿（对比基线） |
| target_docx | 修改稿 |
| expect.tables_min / sections / bookmarks_min / media_min / chars_cn_min / superscript_min | 期望下限（`sections` 同时校验 ≥） |
| expect.tables / bookmarks / media_count / chars_cn | 期望精确值（相等） |
| require_text[] | 修改稿必须出现（反向自测锚点，别用原稿已有的句子） |
| forbid_text[] | 修改稿必须消失（如旧错别字） |
| allow_shrink | true = 允许汉字数减少 |
| allow_sup_decrease | true = 允许上标减少 |

也可不用 json，直接命令行：`verify_diff.py 原稿 修改稿 --expect tables_min=21 --require-text "新句子" --forbid-text "旧错字"`。

## 与旧 schema 的关系

`verify_diff.py` 也接受 `--config 旧task.json`（把 refCount / superscripts / sections / expectTables / tables /
media / fontChecks / commentFilesExpectZero / docCounts / requireHeadingsNotBold 当作 target 的绝对期望检查），
完整旧 schema 请仍用原版 `verify_revision.py --config`。
