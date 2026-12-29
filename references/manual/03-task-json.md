<!-- 派生文件：由 scripts/sync_from_source.py 从真源 SKILL.md 自动切分，不要直接编辑。
     要改内容请改真源：C:\Users\Tang\Desktop\论文修改\paper-revision
     本文件对应真源第 87–126 行；真源 SKILL.md 最后修改：2026-12-04 17:42:38 -->

# task.json 参数

> 以下是真源 SKILL.md 对应章节的原样切分（第 87–126 行）。

## 参数化：task.json

`verify_revision.py` 的每一项检查都由配置驱动；**缺失的键记为 SKIP，不算失败**，所以可以从最小配置起步逐步收紧。

| 键                                                           | 含义                                                                                                | 对应检查                           |
| ----------------------------------------------------------- | ------------------------------------------------------------------------------------------------- | ------------------------------ |
| `refCount`                                                  | 参考文献条数                                                                                            | 条数                             |
| `refHeadingText` / `refHeadingStyle`                        | 参考文献标题文本与样式号                                                                                      | 标题存在性与样式                       |
| `refEndMarkers`                                             | 参考文献区间结束标记（如 `["评语","致谢"]`）                                                                       | 区间切分                           |
| `sections.count` / `sections.expected`                      | sectPr 数与各节 `{fmt,start}`                                                                         | 分节页码                           |
| `superscripts.expectCount`                                  | 上标引用总数                                                                                            | 上标数                            |
| `superscripts.expectCoverage`                               | 编号应覆盖 `1..N`                                                                                      | 编号连续性                          |
| `superscripts.maxEmpty`                                     | 允许的空文本上标数（默认 0）                                                                                   | 空上标                            |
| `expectTables[]`                                            | `{captionContains, rows}`；**按题注定位，推荐**                                                            | 关键表格存在性与行数                     |
| `tables[]`                                                  | `{index, label, rows}`；`index` 为 body 内表格序号（文本框表格会错位）                                             | 同上（退路）                         |
| `formatChecks.paragraphs[]`                                 | `{role, styleId?, contains?, expect:{line,lineRule,before,after,firstLine,jc,eastAsia,ascii,sz}}` | **段落级格式验收**（学校格式检查器读的就是这些值）    |
| `formatChecks.tocStyles` / `formatChecks.bodyStartContains` | 目录样式号 / 正文起始标记                                                                                    | 排除封面与目录这两个"伪标题"来源              |
| `media`                                                     | `{"word/media/image5.png": 字节数}`                                                                  | 替换图字节一致                        |
| `fontChecks[]`                                              | `{paragraphContains, expectEastAsia}`                                                             | 字体抽查                           |
| `headingStyles`                                             | 额外标题样式号（样式名非 heading/标题 时用）                                                                       | 标题判定                           |
| `requireHeadingsNotBold`                                    | 是否要求标题不加粗                                                                                         | 去加粗                            |
| `docCounts`                                                 | `{"<w:drawing>": 32, "<w:bookmarkStart": 142, ...}`                                               | document.xml 结构不变量（防重新打包静默丢内容） |

所有键都能用命令行覆盖（`--refs`、`--ref-heading`、`--ref-style`、`--ref-end`、`--heading-styles`、`--sect-count`、`--sup-count`、`--coverage`），便于一次性核对。模板见 `scripts/task_config.example.json`。

`check_captions.py` 与 `check_toc.py` 有各自**必须显式给**的参数——不显式给就等于放宽检查：

```powershell
# 封面校徽/页眉装饰/签名图本就不需要题注 -> 显式豁免，而不是删掉这条检查
.\run.ps1 check_captions.py "论文_已修改.docx" --allow-uncaptioned 5

# 目录是 Word 域、缓存不会自动更新：
#   --expect-missing  本次新增的标题（目录里暂时还没有）；一旦出现在目录里会报 NOTE 要求移出白名单
#   --toc-only-ok     合法地"只在目录、正文没有"的条目（摘要/Abstract/目录/参考文献/致谢）
#   --body-start      从其后的标题开始比对，排除封面题目
.\run.ps1 check_toc.py "论文_已修改.docx" --body-start 绪言 `
    --expect-missing "研究内容与研究方法,性能测试" `
    --toc-only-ok "摘要,Abstract,目录,参考文献,致谢"
```
