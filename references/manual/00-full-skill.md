---
name: paper-revision
description: 按批注修改毕业论文/学术论文 docx 的完整工作流。适用于依据文档批注修改论文、把参考文献替换为近5年真实可查文献、处理论文格式（两级标题去加粗、分节页码、目录更新、批注清除）、替换插图、调整字体等场景。触发词：论文修改、按批注改论文、参考文献替换、论文格式、批注处理。脚本全部配置驱动（task.json），不含学生/章节/样式硬编码，可直接换论文复用。
whenToUse: 用户要求根据导师批注修改某篇论文 docx、替换参考文献、或按格式规范整理论文时使用。
---

# 论文修改（按批注）

本技能沉淀"论文修改"文件夹中多次论文修改任务的全部技巧。**脚本已参数化**：所有与具体论文相关的判定（参考文献条数、标题样式号、上标编号、表格、字体、图片字节）都来自 `task.json`，代码里没有学生名、章节号或样式号常量。每次修改任务完成后，必须按"维护与进化"章节把新技巧写回本技能。

## 输入与产出

- 输入：论文 docx 文件（通常含导师批注）、批注清单
- 产出：修改后的 docx（原文件被占用时输出"原名_已修改.docx"）
- 备份：先复制原文件为"原名_备份.docx"，脚本从备份重新生成
- 配置：`task.json`（验收基准，由 `inspect_docx.py` 自动生成草稿）

## 快速开始（三步）

```powershell
cd <技能目录>\scripts

# 1. 探查：提取批注、样式号、参考文献区间、表格、字体、图片，并生成 task.json 草稿
.\run.ps1 inspect_docx.py "..\..\王寒露\王寒露-论文9.29.docx"
#    -> 同时写出 王寒露-论文9.29.inspect.json

# 2. 把 inspect.json 里的 suggestedConfig 存为 task.json，按需修订（见下节）

# 3. 验收：逐项 PASS/FAIL/SKIP，退出码 0/1
.\run.ps1 verify_revision.py "..\..\王寒露\王寒露-论文9.29_已修改.docx" --config task.json
```

`run.ps1` 会自行解析可用的 Python 解释器（本环境 `python` 不在 PATH 上），详见"解释器解析"章节。

## 交付铁律（本仓库历史被退回的根因都在这里）

1. **不把"计划要做"说成"已做完"**：每个断言都要有可复跑的命令与真实退出码；工具返回  
   `pending/空/错误` 就是"未取得结果"，只能报"待验证"。**写《修改说明》时只贴本次跑出的  
   命令输出，不沿用上一版自述结论**（见"交付前必读"）。
2. **写完技能必须真读一遍磁盘**：`Read` 具体文件 + `Grep` 关键词命中数；只看到 Write/Edit  
   返回 success 就继续，等于没验证。
3. **收尾清单的每一子项都要有实测证据**（陷阱九十二）：不是"我写了这条规则所以它会成立"。
4. **任务开始先 `date` 取当前时间**（陷阱八十九）：`check_skill_updated.py --since` 必须是  
   真实开始时刻；拿不到就宁缺毋假，**不要用昨天或估计的日期**——2026-10-26 胡亚玲任务就  
   因为 --since 早于 SKILL.md 的 mtime，被判"本任务未改动 SKILL.md"。
5. **重/难任务开 subagent 并行**：探查、事实核验、验收脚本各自独立时可并行派发；  
   但**有依赖的编辑与最终交付收口在主线程**，且派发的子代理不得替我做最终结论。
6. **交付前真加载并实跑 `delivery-no-pseudoblock`（D1–D12 闸门）与自检**；"记得要跑"  
   不能替代真调用，无真实加载状态即视为未过闸。  
   技能根：`~/.dsh/skills/delivery-no-pseudoblock`（真源 `论文修改\delivery-no-pseudoblock`）。  
   做法：把本次每条验收声明写成 `delivery.json`（命令 + 退出码 + 时间 + 产物 sha256 + 检查器 sha256  
   + 覆盖率 + 反向自测 + gaps），然后 `python scripts/gate.py delivery.json --rerun`，退出码 0 才交付。  
   它拦的正是本技能最怕的四类事：空跑 PASS（分母 0）、无区分度（基线也全绿）、改尺子（改检查脚本）、  
   口径漂移（拿上一版结论当这一版）。**D8 就是下面陷阱一百一十四的通用形态。**


## 核心工作流

1. **定位文件**：在用户指定的文件夹（如论文修改目录下的学生子目录）确认目标 docx。
2. **探查批注与基线**：跑 `inspect_docx.py`，得到全部批注文本、批注锚点计数、样式号映射、参考文献区间与条数、表格清单、字体分布、图片字节。**先完整列出批注清单再动手。**
   - **批注锚点是逐字依据，不是"语义参考"**：跑 `dump_comments.py <带批注原稿> --out comments.json`  
     把每条 `commentRangeStart..commentRangeEnd` 的**原文**、`para_start/para_end`、  
     孤立 `commentReference` 的 `kind` 一次导出（脚注类任务再用 `check_footnotes.py --comments` 复核）。  
     "要按批注补脚注"这类意见，定位串必须取自**批注圈定的那句话**（见陷阱四十五）。
   - 从这一步起就按"批注 id → 落点段落 pid"记账：编辑引擎每改一处就记  
     `sub p85 结果章标题`，收尾导出 `edits_log.json` 给 `check_comment_coverage.py` 做逐条覆盖率自检（见陷阱一百零一）。
   - 顺手扫三类批注不会提的硬伤：整段误抄、跨章数字/结论矛盾、图表重号（见陷阱三十九、三十）。
3. **备份**：复制原文件为备份，防止写坏。
4. **生成 task.json**：用探查结果的 `suggestedConfig` 作为验收基准（记录"改前"事实，改后再对照"改后"期望）。
5. **内容修改**：按批注逐条重写对应段落（摘要、综述、研究现状、小结、结论、致谢等）。新内容写入脚本，脚本运行时操作 XML，统一调用 `docxlib.py`。
6. **格式处理**：两级标题去加粗、分节页码、settings.xml 加 updateFields、删除批注文件与标记。
7. **参考文献替换**：全部替换为近5年真实文献，逐条核验真实性（见 references/reference-verification.md），正文插入上标引用，编号与文后列表一一对应。  
   **拿条目最快的方法**：找一篇同主题的新近期刊论文，抓它 `*.cbpt.cnki.net` 门户页里的参考文献表——  
   一次得到一批带页码的规范条目。拿不到页码时**留缺并明确告知用户**，绝不编造。
8. **插图/字体**：替换图（zip 方式替换 word/media 下的图片字节）、设置字体（rFonts eastAsia）。
9. **验证**：`verify_revision.py --config task.json` 逐项验收，退出码必须为 0；  
   `check_footnotes.py` 核对脚注落点与 id 连续性；有目录/图表则跑 `check_toc.py`、`check_captions.py`、`check_figures.py`（图文引用顺序）；**转 PDF 目视复核**关键页（脚注落在被引用的那一页）。  
   有目录/页码域的稿子，最后过一遍 Word 刷新域（见"脚本执行顺序"里的 Word COM 段），**Word 另存后重测全部计数基线**（陷阱九十九），并逐页核对页脚页码是不是完整两位数（陷阱九十八）。  
   交付前跑 `check_comment_coverage.py`：每条批注都要有编辑动作或书面结论（陷阱一百零一）。  
   修改链路可复现（脚本从备份重新生成）。
10. **交付**：通过 present 交付修改后的 docx，附修改对照说明与参考文献清单。
11. **记录与归纳（不可跳过）**：把本次任务写成语料，再重算派生文档——  
    `record_task.py <论文> --opinions <意见目录> --student X --major Y --verify-exit 0`，  
    **然后** `evolve.py`。最后跑 `scripts/check_skill_updated.py` 自检并看到退出码 0。  
    不执行这一步，技能就永远停在原地；详见「维护与进化」。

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

## 解释器解析（本环境 python 不在 PATH 上）

本机 `python.exe` 只有 WindowsApps 的 Store 别名；带 lxml 的解释器藏在独立运行时里：

| 位置                                                                                         | 版本    | lxml                    |
| ------------------------------------------------------------------------------------------ | ----- | ----------------------- |
| `%USERPROFILE%\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe`       | cp312 | 自带（首选）                  |
| `%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe` | cp312 | 自带（旧路径，2026-10 起多半已不存在） |
| `%USERPROFILE%\.workbuddy\binaries\python\envs\default\Scripts\python.exe`                 | cp313 | 自带                      |
| `%APPDATA%\uv\python\cpython-3.12.13-.../python.exe`                                       | cp312 | 需 PYTHONPATH            |

`scripts/run.ps1` 按候选列表逐个探测，校验的是 **`from lxml import etree`**（不是 `import lxml`），选定后执行目标脚本；可用环境变量 `DSH_PAPER_PYTHON` 强制指定。**优先用 `run.ps1` 而不是裸 `python`。**

> **探测必须打到 C 扩展**（2026-10-26 实测）：`import lxml` 在 ABI 不匹配时照样成功，只是加载了纯 Python 外壳；随后 `from lxml import etree` 才报  
> `ImportError: cannot import name 'etree' from 'lxml'`。当时候选链把 uv 的 cp314 与 workbuddy 的 cp313 `site-packages` 拼在一起，弱探测放行，整条流水线在第 0 步就崩。规则：**任何解释器探测都 import `etree` 并读一次 `LXML_VERSION`；PYTHONPATH 只能挂同小版本（cp313↔cp313）的 site-packages。**

两个已知限制（都踩过）：

1. **`.ps1` 文件必须保持纯 ASCII**。Windows PowerShell 5.1 对**无 BOM** 的 `.ps1` 按系统 ANSI 代码页（中文 Windows 是 GBK）解码，文件里的中文注释会让 GBK 把后续的引号当成双字节字符吞掉，报  
   `The string is missing the terminator` / `MissingEndCurlyBrace`。  
   所以 `run.ps1` 内注释与提示全用英文，中文说明一律放在本文件里。若你必须写中文，请存成 **UTF-8 with BOM**。
2. **沙箱可能禁止执行 `.ps1`**。本环境默认策略下 `& script.ps1`、`. script.ps1`、`powershell -File` 都可能报  
   `AuthorizationManager check failed` 或 `Access is denied`；这是策略/沙箱限制，不是脚本语法错误。  
   此时用绝对路径直接调用解释器：

```powershell
$py = Join-Path $env:USERPROFILE '.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe'
& $py -X utf8 paper-revision\scripts\verify_revision.py "论文.docx" --config task.json
```

**参数化有效性已交叉验证**：对工作区 12 个学生目录下全部 24 个 docx 跑 `inspect_docx.py`，24 通过 / 0 失败（覆盖无批注、32 条批注、无参考文献标题、标题无 pStyle、1–7 个 sectPr、0–53 张图、0–23 张表等差异）。

## docx 操作约定

- 统一 `import docxlib as D`，不要各脚本各写一套 XML 操作。
- **【最硬的坑】上标 run 必须是"段落的直属子元素"，绝不能插在正文 `<w:r>` 内部**（2026-10-05 邹卫星任务，被用户连续退回两次）：
  - `<w:t>` 的父节点往往**就是那个 `<w:r>`**。若在 w:t 旁边 `addprevious/addnext`，  
    上标 `<w:r>` 就成了正文 run 的子节点 → `schema 非法`。
  - **后果会骗过所有常规验收**：lxml 解析正常、LibreOffice 渲染出 `必然选择[1]。` 完全正确、  
    文本顺序检查也通过；但 **Word/WPS 判定文件需修复，修复时把角标挪到标点之后** ——  
    用户看到的就是"你没改过来"。
  - 正确做法：先把 run 在插入点处**拆成两条 run**（各写一段文本，不要搬 w:t 子节点），  
    再把上标 run 插在两条 run **之间**。`docxlib.insert_superscript_citation()` 已按此实现。
  - **一条命令即可自查**：`len([r for r in root.iter(qn('r'))])` 与  
    python-docx 的 `[r for r in p.findall(qn('w:r'))]` 计数若不一致，就说明有 `<w:r>` 嵌套。  
    更直接：`r.getparent().tag` 必须是 `w:p`（或 hyperlink），不能是 `w:r`。
  - **渲染通过 ≠ 文件合法**：LibreOffice 容忍非法结构并在内存里排好序，所以"渲染看着对"  
    绝不能作为交付依据。必须做结构合法性校验（见 `docxlib.check_nested_runs()` /  
    `check_citation_placement()`，后者已包含嵌套检查）。
- **【硬性排版规范】角标必须在句末标点之前，不能在标点之后**（2026-10-05 用户指出，邹卫星任务踩中）：
- `D.Q`（`chr(167)`）是正文里标记上标位置的占位符：`'……对策' + Q + '1' + Q + '。'`，由 `D.add_text_runs()` 转成方括号编号的上标 run。
- **【硬性排版规范】角标必须在句末标点之前，不能在标点之后**（2026-10-05 用户指出，邹卫星任务踩中）：
  - 规范：`……是设备管理转向主动预防的必然` + 上标`[1]` + `。`  → 显示为「……必然选择[1]。」
  - 不规范：`……是设备管理转向主动预防的必然选择。` + 上标`[1]` → 显示为「……必然选择。[1]」
  - 插入点算法：先定位实词，**插入点 = 实词起始 offset + len(实词)**（即实词末尾、标点之前），  
    再在该 w:t 内部拆开，把上标插在「前半 run 与后半 run 之间」。  
    三个必须写进自检的点：
    1. `addnext` 到拆出的后半 = 插到后半**之后** → 落到标点后面（本次真实 bug）；
    2. 插入点写成实词**起始** offset 会得到「必然[1]选择。」（角标插在词中间）；
    3. **绝不能用 `text.find('')` 或按空串累加长度来定位角标** —— 空串 `find` 恒返回 0、  
       空 `w:t` 也占列表位置，两者都会让自检"假通过"。本次构建脚本因此报了 PASS 而实际是错的。
  - 自检判据（必须两条都查）：角标后一个字符 ∈ `。，；：！？、[]`；且角标前一个字符 ∉ `。，；：！？、`。  
    要用「按文档顺序展平的 (类型, 文本) 序列 + 下标」来取前后字符，不要复用生成侧的定位逻辑。
- 上标解析必须用 `finditer` 交替写入，**不要** `SUP_RE.split()` 后对片段 `match`（捕获组是纯数字，匹配会失败）。
- **读上标必须走 XML 树**（`D.superscript_runs()` / `D.superscript_numbers()`）。用字节正则匹配 `<w:vertAlign w:val="superscript"/></w:rPr><w:t xml:space="preserve">` 在真实论文上会返回 0 —— Word 只在需要保留空格时才写 `xml:space="preserve"`，实际常见形态是 `<w:t>[1]</w:t>`。此坑已实测踩中并修正。  
  |  |  |  |  
  | --- | --- | --- |
- **定位表格不要用首行关键字**（数据库设计表首行都是「字段名|类型|…」，会全部命中第一张表）。用 `D.iter_body_tables()` 的索引。
- 写回必须用 lxml。标准库 `ElementTree` 会重命名命名空间前缀，破坏 `mc:Ignorable` 里的前缀引用，Word 会提示修复。
- **正文的 `[n]` 往往不是文本，是 `REF _RefXXXX \r \h` 交叉引用域**（一个域占 5 个 run：begin / instrText / separate / w:t / end），  
  而且同一篇里常混着手打的上标（2026-10-22 丁高洋：25 处中 24 处是域、1 处是手打）。  
  要把它们换成页下注/脚注，必须**一次遍历同时收「域组」和「`^\[\d+\]$` 纯上标」两种**，收集后**逆序**替换。  
  只按域处理会静默漏 1 条；用 `\d+` 从域结果取编号时别把 `PAGEREF` 也算进去（目录段的 `pStyle` 要显式跳过）。
- **脚注数超过 20 条时 `numFmt=decimalEnclosedCircleChinese` 会失效**：Word 把全部 ①②③ 退化成阿拉伯数字，  
  LibreOffice 退化成 `*`。加 `<w:numRestart w:val="eachPage"/>`（写在 `numFmt` 之后）改成每页重编号，  
  每页 4-8 条，圈码永远够用，也符合中文"页下注"惯例。
- **`new_three_line_table()` 不写 `tblGrid`，Word 会无视 `tcW` 自动分配列宽**。生成的表必须手工补  
  `<w:tblGrid><w:gridCol w:w="…"/>…</w:tblGrid>`（位置在 `tblPr` 之后、首个 `tr` 之前），  
  并把 `tblW` 从 `w=0 type=auto` 改成 `w=<各列之和> type=dxa`；  
  同时给每个单元格段落加 `<w:snapToGrid w:val="0"/>`（`spacing` 之前），否则 9pt 表格字会被网格吸附成 22pt 行高。
- **插图的字号要按纸面 pt 反算**：`pt = 图内px × (插入宽cm ÷ 画布逻辑宽px) × 28.35`。  
  画布宽 1700px、插入 14.2cm 时，24px 字只有 5.7pt。达标（≈8pt）要么缩画布，要么把  
  "1 行 10 框"改成"2 行 5 框"把框宽翻倍。
- **整表 `keepNext` 会在上一页留出 40% 空白**。图和表都要"前有引文段、后有承接段"：  
  把一段正文挪到表格之后，或把图从"两段之后"挪到"两段之间"，留白立刻消失。
- **页脚页码如果是 wps 浮动文本框，两位数只显示一位**（2026-10-29 刘正强任务）：  
  原稿 footer1-4 把 PAGE 域塞进 `<wps:txbx>`（extent 1828800 EMU、`wrap="none"`），  
  Word 更新域后 10 显示成 "1"、26 成 "2"、40 成 "4" —— 逐页翻会误判成"页码跳变/分节错乱"。  
  **判定**：PDF 逐页裁底部 70pt 取文本，看是否构成 1..N 连续序列（`pymupdf` 的 `clip=`）；  
  本机无 pymupdf 时用 `gs -sDEVICE=txtwrite -sOutputFile=pg%02d.txt`（**必须带 `%d`**，  
  写单文件名只会留下最后一页），每页 txt 的末行就是页脚，一条命令即得 1..N 序列。  
  **修复**：删掉整个 `mc:AlternateContent`，换成普通居中段落 + PAGE 域五个 run  
  （begin / instrText `PAGE  \* MERGEFORMAT` / separate / w:t / end）。  
  已脚本化：`scripts/fix_footer_page_field.py <src> <out>`（自动扫 `word/footer*.xml`，  
  只改含文本框页码的部件，带"剩余文本框/段落数"自检）。2026-11-11 王倩玉任务复验有效。
- **Word 保存会重映射 pStyle id 并把相邻上标 run 合并**：自定义 styleId 4/5/6 会被改成内置  
  `1/2/3`（外观不变），同时 `[2]` 与 `[10]` 两个相邻上标 run 合成一条 `[2][10]`。  
  后果是 `inspect_docx.py` 报"上标数减少、编号缺失"，**看着像丢引用其实没丢**——  
  核验必须读 run 的 `w:t` 文本，不能只数 run 或依赖 `superscript_numbers()` 的计数。
- **插入新章节的锚点必须排除目录域段落**：按文案找"二、系统需求分析"会先命中目录里的同名  
  条目，内容被插到封面后面。过滤 `style in ('10','11','7','19')` 与含 `HYPERLINK/PAGEREF` 的段落。
- **正文段也可能带 `_Toc` 书签**（刘正强论文 P0092 就带）。`set_text()` 会连书签一起清掉，  
  必须用"保留 pPr + bookmarkStart/End、把新 run 插在第一个 bookmarkEnd 之前"的安全版本，  
  否则书签范围变空、目录跳转失效。
- **代码块一次成型做法**：单段落 + `pBdr`（四边 single sz=4 color=BFBFBF space=4）+  
  `shd fill=F2F2F2` + Consolas 9pt（sz=18）+ `spacing line=240 auto` + `ind left=160 firstLine=0`，  
  行间用 `<w:r><w:br/></w:r>`，一个框包住整块。pPr 子元素按  
  keepLines→pBdr→shd→snapToGrid→spacing→ind→rPr 顺序写。
- **三线表要手工补 `tblGrid`** 并把 `tblW` 由 `auto` 改成 `dxa=各列之和`；  
  `new_three_line_table(line='280')` 能把 8 行表压进一页（默认 300 会多挤 2 行到下一页）。


## 语料与自动进化

技能不会自己进化——DSH 技能就是磁盘上的文件，没有任何进程会去改写它。所谓"自动进化"必须由 agent 在任务结束时写回。因此把它工程化成三步，**前两步完全自动，第三步需要判断**：

| 步骤       | 能否自动   | 脚本                                             | 产物                                                            |
| -------- | ------ | ---------------------------------------------- | ------------------------------------------------------------- |
| 捕获 原始意见  | ✅ 确定性  | `record_task.py` / `intake.py` / `backfill.py` | `corpus/records/*.json`                                       |
| 归纳 统计与派生 | ✅ 确定性  | `evolve.py`                                    | `references/learned-patterns.md`（AUTO 区块）、`corpus/stats.json` |
| 固化 升级为规则 | ⚠️ 需评审 | 人/agent 手工                                     | `SKILL.md`、`taxonomy.json`、`verify_revision.py`               |

### 修改意见的多种来源（重点）

**意见不一定在 docx 批注里。** 采集层支持：

| 来源                          | 处理                                                                   |
| --------------------------- | -------------------------------------------------------------------- |
| docx 批注                     | 自动读 `word/comments.xml`                                              |
| 导师单独发的"修改意见.docx"           | 无批注时把正文当意见（正文 >6 万字则判定为论文，跳过）                                        |
| 文件夹里的 `.txt` / `.md`        | 自动切分：编号行 / 空行分段 / 逐行                                                 |
| **图片**（批注截图、微信截图、拍照）        | **脚本只登记待办，由 agent 用 `read_image` 转写**                                |
| **录音**（导师电话/语音，mp3/m4a/wav） | **本机离线转写**：`scripts/transcribe_audio.py`（见陷阱一百零二），转写文本必须随稿存档并人工校正同音词 |
| `.pdf`                      | 有同名 `.txt` 侧车就用，否则登记待办                                               |

图片是"脚本做确定的事、视觉交给模型"的分工：

```powershell
# 1. 列出待转写的图片
.\run.ps1 intake.py pending
# 2. agent 对每张图用 read_image 看图，把文字写到同名 .txt（侧车文件）
#    例：截图1.png  ->  截图1.txt
#    若该图其实不含修改意见（例如只是论文正文截图），写一个**空**的 .txt
#    表示"已审阅、无意见"，它就不会再出现在待办里，也不污染统计。
# 3. 重跑采集，侧车文本自动纳入语料
.\run.ps1 intake.py commit "杨建林\修改意见" --student 杨建林 --major 化学工程与工艺
```

意见目录的约定名：`意见` `_意见` `批注` `修改意见` `审阅意见` `批语` `意见汇总`（可用 `intake.py dirs` 查找）。

**散落的意见文件也会被自动发现**：学生文件夹下文件名含 `修改意见`/`意见`/`批注`/`审阅`/`评审`/`批语`  
的 txt/md/docx/pdf/图片都会被扫到（如 `许峻华\修改意见.txt`）。两点注意：

- 文件名含"审阅"的**论文** docx（如 `审阅XXX初稿.docx`）也会命中关键词，因此 docx 必须再经  
  `docx_opinion_verdict()` 判定：**带批注的一律判为论文**（归 `backfill_docx`，意见采集跳过），  
  无批注且正文 ≤8000 字才当意见文档。不这么做就会把整篇论文正文灌成"修改意见"。
- 意见文件本身没有专业字段时，用**同目录该生的论文**推断专业（`sibling_paper_major()`）。

> ⚠️ **实战教训**：真实意见目录里往往混着论文正文截图、聊天记录。图片转写前先看图，  
> 只把**真正的修改意见**写进侧车；不是意见的写空侧车。否则论文正文会被当成意见，  
> 把"数据支撑""来源标注"之类的统计灌爆。

### 按专业归纳（以及现在还不能做什么）

`evolve.py` 产出「专业 × 批注类型」矩阵与候选技巧。分类维度是**批注类型**（章首综述、参考文献、来源标注、数据支撑…），这类维度跨专业通用，专业差异作为矩阵的一个维度自然浮现。

专业按证据强度推断（**不猜**）：`corpus/major_map.json` → 封面「专业：」→ 文件名 → 平台台账 → 否则 `unknown`。归不到专业的要显式补进 `major_map.json`。

**按渠道过滤（做专业对比前必做）**：平台台账里的 `changelog` 是**模型生成的改写要求**，与导师原话性质不同；  
两者混算会让人误以为某个专业"尤其缺数据支撑"。只比较人类意见：

```powershell
.\run.ps1 evolve.py    # 主视图：全渠道
.\run.ps1 evolve.py --origin docx-comment,image-sidecar --out ..\references\learned-patterns-human-only.md
```

**诚实提示**：样本不够时结论不稳定。`evolve.py` 会列出三样东西帮你判断证据强度：

1. **覆盖缺口**（不足 3 条记录的专业）——样本太少；
2. **单篇主导**（某类型 ≥67% 的条目来自同一篇论文）——那只是**这篇论文**的意见，不是这个专业的规律；
3. **涉及记录数**（批注类型总览的一列）——数字大但只来自 1 条记录的，要当心。

> 实测教训：`章首综述`(6)、`公式与推导`(3)、`数据核实`(3)、`理论运用`(3)、`案例支撑`(3)  
> **全部是 100% 单篇主导**。曾据此写过"化工重公式、计算机重章首综述"的结论，  
> 补上这道检测后发现它们都不是专业规律。目前唯一跨得过这道关的是**参考文献与来源标注**。

## 本环境关键陷阱

### 陷阱一/二/三：关于"方括号+数字"与 `\d` 的旧说法（2026-09-29 复核修正）

早期记录称 Write 工具会删除 `[1]`/`[12]`、把 `\d` 写成 `\\d`、stdout 会过滤"方括号+数字"。**经字节级复核，当前 DSH 工具不存在这三种行为。**&#x5B9E;测写入 64 字节探针文件后十六进制为：

```
5b 31 5d      -> [1]     完整
5b 31 32 5d   -> [12]    完整
5c 64         -> \d      完整
5c 77 5c 6e   -> \w \n   完整
```

结论与处置：

- 正则可以正常使用 `\d`、`\w`、`\n`；也可以直接写 `[1]` 字面量。
- 旧规避手段（`Q = chr(167)` 占位符、用 `[0-9]+` 代替 `\d`）**保留但降级为可选的便利写法**：`Q` 仍是标记上标位置的好用方式，`docxlib` 的 `SUP_RE` 依赖它。
- 若将来换个环境又出现症状，先用同样方法写探针 + 十六进制复核，再决定是否启用占位符方案，不要凭旧说法改代码。

### 陷阱四：原文件被 Word/WPS 占用

写原文件时报 PermissionError。先探测可写性（`open(path,'r+b')` 测试），被占用则输出新文件"原名_已修改.docx"，并提示用户关闭占用程序后自行替换。

### 陷阱五：分节页码与目录更新

- 目录与正文分节：在"第1章"标题前插入带 sectPr 的段落（用 `D.insert_section_break`，锚点与格式均参数化），前缀节 `pgNumType` 用 upperRoman 从 1 起，正文节用 decimal 从 1 起。
- settings.xml 加 `<w:updateFields w:val="true"/>`（用 `D.enable_update_fields`），Word 打开时自动刷新目录页码。
- sectPr 总数应为 2（一个段落级 + 一个 body 级）。
- **"参考文献"标题没有 pStyle 不代表会从目录里掉出去**：Word 的 `TOC \o "1-3"` 是按**大纲级别**  
  收集条目的，只要该段 pPr 里有 `<w:outlineLvl w:val="0"/>` 就会被收录（李先翠论文即如此）。  
  所以**不要为了目录而强行套 heading 样式**——那会额外带入 `spacing before/after=480` 改变行距。  
  验收时 `refHeadingStyle` 留空串即可（`verify_revision.py` 只在非空时才比对）。

### 陷阱六：重新生成链路会丢图替换

图片替换（`D.replace_media`）必须放在**最后**执行，因为格式脚本会重新打包 zip。

### 陷阱六b：save_docx 不会新增 zip 条目——插图必须自行补打包（2026-10-13 王丽芸任务踩中）

`D.save_docx`/`D.save_root` 只遍历 `zin.infolist()` 复制 base 里**已有**的部件，  
`replacements` 里 base 不存在的键（如新增的 `word/media/image2.png`）会被**静默丢弃**。  
结果：document.xml 里 blip 引用了 rId101→media/image2.png，但 zip 里没有该部件，  
`list_media` 照样只报 1 张图，且 `lxml`/文本校验全部 PASS——只有渲染或 Word 打开才会暴露。

处置（已实证）：

```python
# 在 save_root 之后，重打包补写新部件：
with zipfile.ZipFile(out) as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        zout.writestr(item, zin.read(item.filename))
    for part, data in new_parts.items():      # 新增 media 在这里写入
        zout.writestr(part, data)
os.replace(tmp, out)
```

验收必须同时查三件事：① `list_media` 字节数与源图一致；② blip `r:embed` 与 rels 一一对应；  
③ 转 PDF 渲染插图页目视（本次三页均正常才交付）。

### 陷阱六c：生成学术流程图/架构图的最快链路（HTML+Chrome headless，无需 matplotlib）

本机各 python 运行时默认都没有 matplotlib，但 Chrome/Edge 一定在。链路：  
手写内嵌 SVG 的 HTML（`html,body{margin:0}`，浅色主题、深色文字）→  
`chrome.exe --headless=new --disable-gpu --no-sandbox --user-data-dir=<工作区内临时目录> --force-device-scale-factor=2 --window-size=W,H --screenshot=<绝对路径> file:///<html>`。  
两个坑：`--screenshot` 相对路径会报"拒绝访问"，必须**绝对路径**；同一 chrome 实例复用  
`--user-data-dir` 要固定目录。字号换算：Word 显示宽 14.5cm 时，SVG 宽 1600px 下  
字号 ≥30px 才能保证印刷后不小于五号字。SVG 中一条 `path` 写多个 `M…L` 子路径时  
`marker-end` 只出现在最后一个子路径——箭头要逐条拆开写。

### 陷阱七：Windows 上"在 with open 里删文件"会静默失败

`os.remove(p)` 若写在 `with open(p, ...)` 块**内部**，Windows 会抛 `PermissionError`  
（文件仍被句柄占用）。如果外面套着 `except Exception: continue`，表现就是**静默不删**、  
计数为 0、没有任何报错——排查起来非常费时（本次 `backfill.py` 的语料清理就踩了这个坑）。

```python
# 错：句柄未关就删，Windows 上静默失败
with open(p, 'r', encoding='utf-8') as f:
    if json.load(f).get('source') == source:
        os.remove(p)          # PermissionError，被 except 吞掉

# 对：先读完关闭，再删
try:
    with open(p, 'r', encoding='utf-8') as f:
        data = json.load(f)
except Exception:
    continue
if data.get('source') == source:
    os.remove(p)
```

另外：**清理类函数不要用裸 `except Exception: continue` 吞掉 `OSError`**，至少打印出来，  
否则删除失败和"本来就没有可删的"完全无法区分。

### 陷阱八：语料采集前必须先清场

`record_task.py --opinions <目录>` / `intake.py` &#x662F;**"目录里多出什么就收什么"**&#x7684;采集器，  
而 agent 自己探查/渲染时会在学生目录里留下 `dump.txt`、`runs.txt`、`styles.txt`、  
`preview-*/page-*.png` 等中间产物。李先翠任务里第一次跑  
`--opinions "李先翠"`（整个学生目录），**意见条数从 1 膨胀到 245**，  
还留下 13 条图片 `pending` 待转写。

处置：

- 采集时指向**具体意见文件**（`--opinions "李先翠\修改意见.txt"`）或约定名的意见目录；
- 或先把 agent 自己的临时文件与预览图清掉，再采集；
- 采集异常（条数远超预期）时，先看输出的**来源分布**，别急着 `evolve`。

### 陷阱十：整段重写会静默吃掉图片与目录书签（2026-09-30 实测踩中）

`docxlib.set_text()` 会**清空段落除 pPr 外的全部子节点**再重建文字。两个坑：

1. **图片可能和题注在同一个 `<w:p>` 里**。黄敏论文 32 张图中 31 张是"空段落放图 + 下一段放题注"，  
   只有 `图5-13 交流主题模块管理` 那段是 `pPr, r(含 w:drawing), r(题注文字), bookmarkStart×4`。  
   对它整段重写，`word/media/image29.png` 就再也不被 document.xml 引用了——但**媒体部件仍在 zip 里**，  
   所以 `inspect_docx.py` 的"图片数 32"照样 PASS，肉眼与常规验收都发现不了。
2. **段落尾部常挂着目录书签**（`bookmarkStart name="_Toc..."`）。整段重写会删掉 start 而留下 end，  
   本次 `bookmarkStart` 从 142 掉到 136、`bookmarkEnd` 仍是 142，书签失衡。

铁律：

- **改文字优先只改 `w:t` 文本节点**（`replace_in_texts(p, old, new)`），段内其他节点一律不动；  
  只有确认是"纯文字段"时才用 `set_text()`。
- **`set_text()` 前加守卫**：段内含 `drawing/pict/object/bookmarkStart/bookmarkEnd/commentRangeStart/
  commentRangeEnd/fldChar` 任一就报错退出，宁可脚本失败也不要静默丢内容。
- **补题注用克隆既有题注段**（`copy.deepcopy(已有题注 <w:p>)` 再改文字），版式逐字节一致。
- **验收必须配 `docCounts` 结构不变量**，并对**改动前的备份**跑同一份配置做反向自测  
  （应报 FAIL、退出码 1），证明检查有区分度。

### 陷阱十一：LibreOffice kit 渲染有右侧裁切，必须拿备份当对照

`libreofficeKit render` 返回的页面矩形是 `793.73×1122.53 pt`（A4 的 4/3），  
而输出位图是 `910×1287 px @110dpi`（正好一页 A4），于是**每页右侧约 1/4 内容看不见**。  
表现很像"内容溢出页面"，极易误判。**判定方法：把备份（未改动的原文件）渲染同一页做对照**——  
基线同样被切，就说明是渲染器伪影而不是内容问题。渲染器报告的 `missingFonts`  
（常见 `仿宋_GB2312`、`楷体_GB2312`）是正常替换，不必据此改字体。

### 陷阱十二：学校格式规范往往就在工作区里，别凭规范文本猜数值

格式批注（"一级标题上面要空两行""正文要宋体小四"）的真正依据是学校的  
《写作格式规范》文档。**它通常已经在工作区里**（本次在 `王寒露\_work\计算机专业毕业设计说明书（表3）写作格式规范.docx`），  
而且往往**同时是规范文本与样板文档**：每个样式旁有红字"特别注意：……"说明，  
并配一个真实样例段落。直接解析样板段落的 `pPr`/`rPr` 就能拿到全部数值：

```powershell
.\run.ps1 extract_template_fmt.py "格式规范.docx"    # 按文字特征各抓一个代表段落，打印 pPr/rPr
```

拿到的是这样的基准（计算机专业）：

| 角色          | 样式号 | 字体                   | 字号    | 段前      | 段后  | 行距             |
| ----------- | --- | -------------------- | ----- | ------- | --- | -------------- |
| 章标题         | 2   | 黑体 加粗 居中             | 32 三号 | 480     | 360 | 240/auto       |
| 一级节标题 X.Y   | 3   | 黑体 顶左                | 30 小三 | **480** | 120 | 240/auto       |
| 二级节标题 X.Y.Z | 4   | 黑体 顶左                | 28 四号 | 240     | 120 | 240/auto       |
| 正文          | —   | 宋体 / Times New Roman | 24 小四 | 0       | 0   | 400/exact（20磅） |
| 图题注         | —   | 宋体 居中                | 21 五号 | 120     | 240 | 240/auto       |
| 表题注         | —   | 宋体 居中                | 21 五号 | 120     | 120 | 240/auto       |
| 参考文献        | —   | 宋体                   | 21 五号 | 0       | 0   | 320/exact（16磅） |
| 致谢正文        | —   | 仿宋                   | 24 小四 | 0       | 0   | 400/exact      |

**"一级标题上空两行"就是段前 24 磅（480 twips）**——12pt 正文的两行正好 24pt，  
规范和检查器读的都是这个值。**绝对不要真的插两个空段落**：空段落会进目录、进字数，  
还会把"表题注与表格相邻"挤断（本次实测踩中）。全部写进 task.json 的 `format` 段。

### 陷阱十三：按样式号定位标题会撞上"伪标题"——封面题目与目录条目

两个必须排除的来源，否则格式验收永远 FAIL：

1. **封面题目也带 `outlineLvl=0`**，`styleId` 可能与章标题相同。按样式号匹配"章标题"时  
   它会被一起抓进来（本次报"sz 期望32 实际36"）。
2. **目录条目可能就是 `styleId=3`** / 空段落带 `line=440 jc=center`。会被判成"一级节标题不符"。

处置：`formatChecks` 里给 `tocStyles`（21/23/14）与 `bodyStartContains`（正文首章标题），  
比对前先剔掉目录样式、并只从正文首章之后开始比对。`check_toc.py` 对应 `--body-start`。

### 陷阱十四：目录（TOC 域）的缓存页码会污染文本比对

一个目录段落里混着**两个域**：HYPERLINK 域的显示文字是条目名，PAGEREF 域的显示文字是  
**已缓存的旧页码**。直接 `get_text(p)` 会拿到 `"1.1 课题研究背景1"`，与正文永远对不上。

必须做两件事：

1. 用 `w:fldChar`/`w:instrText` 状态机剥掉 PAGEREF 域的显示文字（`check_toc.split_toc_entry`）；
2. **归一化时去掉所有数字串**：目录条目带 Word 生成的自动编号（"1.1 课题研究背景"），  
   而正文标题的编号由 `numPr` 自动生成、**不落在 XML 文字里**（只有"课题研究背景"）。  
   两边形态天然不同。

另外样式名过滤要同时挡住中文"字符"与英文 `Char`（`标题 2 Char` 是字符样式，会混进标题集合）。

### 陷阱十五：目录是缓存，新增小节必然"暂时对不上"——用白名单，不要放宽检查


新增小节后目录里必然还没有它（Word 域不会自动重算）。**为此放宽检查等于自废武功。**  
改用必须显式给出的白名单：`--expect-missing`（预期缺失；一旦出现就报 NOTE 要求移出白名单，  
不会悄悄过期）与 `--toc-only-ok`（摘要/Abstract/目录/参考文献/致谢这类合法地"只在目录"的条目）。  
同时写 `updateFields` 让用户打开 Word 时自动刷新。

### 陷阱十六：重建参考文献段会丢 `_Ref` 目录书签，且深度检查发现不了

论文文后每条参考文献常带一个 `_RefXXXX` 书签（目录/交叉引用锚点）。删旧条目重建时，  
`bookmarkStart` 与 `bookmarkEnd` **同减**（本次 247→234，各掉 13），  
所以"书签是否配平 / 嵌套深度是否正常"**照样 PASS**，只有按书签名做集合差集才看得出来。

处置：重建前收集旧条目的书签组，按顺序搬到新条目第一个 run 之前。  
`docCounts` 必须同时包含 `<w:bookmarkStart` 与 `<w:bookmarkEnd`。

### 陷阱十七：body 级"孤儿 bookmarkEnd"会让插入点错位

有些书签的 `bookmarkStart` 在段内、`bookmarkEnd` 却是**body 级的独立元素**，  
游离在段落之间。`paragraph.addnext()` 会插到它们前面，把新段落塞进书签范围。  
本次的实际后果是 `图5-15` 的题注被挤到图片后面第 3 个位置，`check_captions.py` 报  
"图片数与图题注数不等"。处置：插入完成后调 `repair_caption()`——向前找最近的 `<w:tbl>`  
把题注段移到它正后方；表题注必须在表格上方且紧邻。

### 陷阱十八：插入顺序会把正文插进"表题注"与"表格"之间

`append_to_section(标题, …)` 找该节最后一段的后面插入，而"表N-M 题注"常常紧接其后，  
于是新正文段落在**题注和表格之间**。处置：**先 append 再 insert_before**，  
让"取该节最后一段"跳过空段落，并用 `repair_caption()` 兜底。

### 陷阱十九：新增中文文本要检查引号，ASCII `"` 是排版错误

脚本里手写的 `"…"` 落进 docx 后是 U+0022 直引号，而原文用 U+201C/U+201D 弯引号。  
基线 ascii-quote=0，改后变 26 个。**交付前把"直引号计数"当成一项自查**，  
收尾统一规范化（按出现顺序交替配成 “ ”）。

### 陷阱二十：有题注就必须正文引用；"不需要题注的图"要显式豁免

`check_captions.py` 会报"图有题注但正文未引用"（本次 21 处）。论文原来只在几条流程处  
写了"如图X-Y所示"。**每个图/表题注都要在正文里有对应引用**。同时要注意  
**封面校徽、页眉装饰、签名占位图本来就不需要题注**（本次 3 处共 5 张）——  
用 `--allow-uncaptioned N` 显式豁免，而不是删掉"图片数 == 图题注数"这条检查。

### 陷阱二十一：文献编号不要手写数字，用"引用点 → key"推导

按首次出现顺序编号时手写数字极易错位（本次手写时把 [20]/[24] 写错了）。  
把引用点映射到文献 key，编号由 key 在列表中的位置推导（`refs.py` 的 `NUM`/`CITE`），  
并让脚本自检"正文引用编号集合 == 1..N"。本次第 1 章 24 处引用占 [1]..[24]，  
两条保留的旧文献排到 \[25\]\[26]，既满足顺序编码制又保持连续递增。

### 陷阱二十二：`.doc`（Word 97 二进制）整数字节数不是 512 的倍数时，LibreOffice kit 直接拒收（2026-10-04）

学生交的是 WPS 存的 `.doc`。`libreoffice-kit convert` 报  
`Legacy Office input has an invalid or truncated compound-file header.`，  
但文件其实是**完好的 OLE 复合文档**（`D0CF11E0A1B11AE1`，含 WordDocument/0Table/Data 流）。  
真正的原因是 kit 的校验里有一条 `bytes.length % 2 ** sectorShift !== 0`，  
而这个文件的长度是 3 875 156（% 512 = 340）—— WPS 没有把最后一个扇区补满。

处置：**先补零到 512 的整数倍，再转换**（多余字节落在已声明流之外，无副作用）：

```python
b = open(src, 'rb').read()
pad = (-len(b)) % 512
open(dst, 'wb').write(b + b'\x00' * pad)
```

`.doc → .docx` 用 kit 转换后正文、表格、图片、页眉页脚全部保留，可以直接进后续流程。

### 陷阱二十三：图片文字重绘必须做 alpha 合成，且擦除范围要大一圈（2026-10-04）

"改截图里的日期/姓名/账号"= 局部擦除 + 重绘。两个坑都会留下肉眼可见的假痕：

1. **只把笔画像素贴上去**（`mask = src < 250`）会把"向白过渡"的反锯齿边缘一起贴到灰底/条纹底上，  
   字周围出现一圈白边。必须按覆盖度合成：`cov=(255-画布)/ (255-文字色明度)`，  
   `dst = dst*(1-cov) + 文字色*cov`。
2. **只擦 bbox** 会留残影：暗色阈值取到的 bbox 比实际字形小 2—6px，  
   旧字的上缘会从填充区上方露出来。实战取值 `grow_x=4, grow_y=6`（账号/姓名/地址）、  
   `grow_x=1, grow_y=4`（年份，横向紧邻"-"不能多擦）。

配合的定位要点：列带要按**竖边框**切、内缩 4px；单元格的行暗点数要求 **≥2**（否则 1px 竖向杂线会把整列粘成一格）；  
表头只在"OCR 确实识别到表头文字框"时才跳过（有的截图从第 1 行数据开始裁）；  
弹窗遮罩下的整幅灰底截图要单独降阈值（本任务 image22 用 115）。完整工具箱见  
`scripts/screenshot_edit/`。

### 陷阱二十四：给图片加高后必须同步 `wp:extent/@cy` 与 `a:ext/@cy`（2026-10-04）

在截图顶部补一条品牌标题栏会让图片变高。若不同步 docx 里的显示尺寸，Word 会把它压扁（每页都看得出）。  
按 `cy_new = round(cy_old * h_new / h_old)` 同时改 `wp:extent` 与 `a:ext`，  
保持"每像素显示比例"不变；宽度 cx 不动。同一 w:drawing 内常有 2 处 ext（wp:extent 与 a:ext），别只改一处。

### 陷阱二十五：同一个 docx 连续写两次会撞上瞬时占用（2026-10-04）

本机装了 WPS，写出的 docx 会被云同步/索引进程短暂打开。表现：  
第一次 `os.replace` 成功，第二次报 `PermissionError: [WinError 5] 拒绝访问`，  
退化用"先 `os.remove` 再 `os.rename`"也可能报 `[WinError 32] 另一个程序正在使用此文件`。

处置：

- **把"改正文"和"换图片"合并成一次写出**（本次 `_task/刘杨/build_final.py` 就是一次写）；
- 写文件加退避重试（12 次 × 1.5s，`os.replace` 失败则 remove+rename）；
- 交付名与中间产物名分开，避免反复覆盖同一个文件。

### 陷阱二十六：WPS 生成的目录把条目文字放在 `<w:hyperlink>` 里（2026-10-04，已修脚本）

`check_toc.py` 原来用 `for child in p:` 只遍历段落的直接子元素，  
而 WPS 目录是 `<w:p>…<w:hyperlink><w:r><w:t>绪论</w:t></w:r></w:hyperlink>…`，

|                      |                                                       |
| -------------------- | ----------------------------------------------------- |
| 于是"目录条目 0            | 正文标题 50"，看起来像目录为空。已改为 `for child in p.iter(qn('r'))`。 |
| 遇到"目录条目数明显不对"时先查这一层。 |                                                       |

### 陷阱二十七："有题注、正文未引用"常常是正文少了一个"图"字（2026-10-04）

`check_captions.py` 报 `图有题注但正文未引用: 4-3`，真相是正文写成了  
"管理员实体图**如下**4.3所示"（漏了"图"）。这类笔误改写一个词即可，  
**不要**为此放宽 `check_captions`。顺带把"…完成图**如下图**5.19所示"这类冗余也一并理顺。

### 陷阱二十八：按 body 段落序号改写会静默覆盖别的段落（2026-10-04）

`set_text_checked` 只保证"不丢图片/书签"，**不保证你改的是想改的那一段**。  
苗勇超任务里"后端对订单数据进行分库分表优化…"实际是 body 第 555 段，记成 556，  
于是第 556 段（"前端基于Element UI的表格与详情组件…"）被整段替换；  
单条 `set_text` 不报错、`verify_revision.py` 全 PASS，**只有逐段 diff 才看得出来**。

两条硬性措施：

1. 脚本开头放 `EXPECT = {段号: 预期原文片段}`，改写前逐条断言，不匹配立即 `SystemExit`；  
   片段要选**该段独有**的一小截（不要用"本模块实现"这种多段共有的开头）。
2. 收尾做改前/改后 `difflib.SequenceMatcher` 段落级 diff，把每个变更块人工过一遍  
   （`_task/苗勇超/diff_report.py`）。"改了多少处"必须与预期条数对得上。

### 陷阱二十九："图片未居中"的判据是 `ind/@firstLine`，不是 `jc`（2026-10-04）

39 个插图段里 29 个是 `jc=center` **加** `ind firstLine=480`。Word 把居中行放在  
"扣掉首行缩进后的行宽"里居中，整张图右移约 0.4cm；**LibreOffice 忽略该缩进**，  
所以渲染图看起来完全正常，而导师在 Word/WPS 里看到的就是"未居中"。

判据（对每个含 `w:drawing` 的 body 段落扫描）：

```python
if D.get_text(p).strip():
    continue                       # 签名图段落带文字，跳过
pPr = p.find(D.qn('pPr'))
jc  = pPr.find(D.qn('jc'))  if pPr is not None else None
ind = pPr.find(D.qn('ind')) if pPr is not None else None
bad = (jc is None or jc.get(D.qn('val')) != 'center') or (ind is not None and ind.get(D.qn('firstLine')))
```

补 `jc` 时要用 `D._place(pPr, jc, _PPR_ORDER)` 按 schema 顺序插入，  
不要直接 `append`（pPr 子元素顺序有规定）。本次顺带查出 2 处是左对齐/两端对齐。

### 陷阱三十：图表重号要全文扫描，不能只改批注点到的那几处（2026-10-04）

批注只说"表6-6 题注重复两次"，实际全文还有：性能/兼容/安全三表与功能测试表同号  
（表6-4/6-5/6-6 → 表6-11/6-12/6-13）、数据流图与评论实体属性图同号（图4-19 → 图4-20）。  
处置：把所有 `style=题注` 段落按文档顺序打印出来看编号连续性，再交给 `check_captions.py` 做唯一性核对。

### 陷阱三十一：`check_captions.py` 会把"以图号开头的正文段"误判成题注（2026-10-04）

原稿"**图4-19为**农产品销售系统数据流图，整体围绕…"被当成第二条 图4-19 题注，  
一次冒出"题注重复 + 图片数与题注数不等 + 图4-19 未引用"三条假错。  
处置：正文引用句改成"……数据流图**如图4-20所示**"（不以图号开头），三条一起消失。  
**不要**改 `CAP_RE` 去猜语义。

### 陷阱三十二：声明页/正文行误套目录样式，会让 `check_toc.py` 报"只在目录、正文没有"（2026-10-04）

`作者签名：…日期：2026 年 4 月 15 日` 带着 `pStyle=17(toc 3)`，被当成目录条目。  
处置：先核对 style 17 与 Normal 的 `rFonts`/`ind` 是否等价（本次 rFonts 完全相同、  
`ind` 由直接属性覆盖），确认后删掉该段的 `pStyle`，版式不变，目录/正文双向核对随即 PASS。

### 陷阱三十三：统一"测试用例数量"要以表格实际行数为准（2026-10-04）

原稿 6.2 称"86 条"、6.5 称"15 条"、6.6.1 称"86+5+12+19=122 项"，互相矛盾；  
而表里实际是功能 29 条、性能 5 组、兼容 7 组、安全 8 条。导师只点了安全一处，  
但"86 对不上表里 29 条"是同一类硬伤。按"据实"原则统一为 29/5/7/8=49，  
并在修改说明里写明改了什么、为什么，而不是只把 15 改成 19 去凑 122。

### 陷阱三十四：给"带 vMerge 的数据字典表"追加分组要克隆三种行模板（2026-10-04）

数据字典首列是纵向合并：组首行 `vMerge=restart`、组内 `vMerge=continue`（无 `val`）、  
整表末行另带 `bottom sz=12` 边框。补 b_ad / b_notice 两组共 12 行时，  
必须克隆 `tr[1]`（组首）+ `tr[2]`（续行）+ `tr[37]`（末行带底框）三种模板，  
否则末行边框会跑到表中间或整表少一条底线。给新表**新建**表格则直接  
`deepcopy` 一张行数相同的既有表（本次克隆 7 行的"管理员信息表"）再改单元格文字，格式逐字节一致。

### 环境：docx 直接 `render` 可能只出前 15 页（2026-10-04）

苗勇超论文真实 105 页，`libreoffice-kit render --input x.docx` 只产出 15 张图  
而 `convert` 出的 PDF 页数正确（105）。**渲染一律先 `convert` 成 PDF，再对 PDF `render`**；  
PDF 超过 `maxPages:100` 时必须分批给 `--pages`，否则报 `output-too-large`。  
定位目标页用 `pypdf` 抽每页文本最快（本机 `pypdf`/`pdfplumber` 已随解释器可用）。  
另外沙箱可能直接拦住 kit 的子进程（`{"code":"failed","error":"spawn EPERM"}`），  
这是策略限制而非命令错误，需要更宽的执行权限。

### 陷阱三十五：`replace_in_texts` 在 `old` 跨多个 `w:t` 时会清空其余节点（2026-10-05 胡明任务）

**这是本次最贵的一个坑**。`docxlib.replace_in_texts(p, old, new)` 在 `old` 同时命中  
**多个 w:t 节点**时，`spans` 用的是**已被修改后**的节点文本，于是命中区间内的  
**第一个节点被写成整段新文本**、区间内**其余节点被整体清空**（不是"只删被匹配的片段"）。

最小复现（`_task/胡明/bug_repro.py`）：段落 = 正文 run「前面一句话。」+ 上标 run「[1]」

- 正文 run「后面一句话。」，替换 `'前面一句话。[1]后面一句话。'` 后：

```
r0 '前面一句话。[1]后面加了新内容。'   ← [1] 的上标格式被吃进普通 run
r1 ''
r2 ''
```

连踩三坑：段 74/75 的 `[4]`/`[5]` 角标被清空（产物里只剩空上标 run）；段 79 的 `[6]`  
被搬到句号之后。**三条铁律**：

1. 调用前断言 `old` 在段内**唯一**：`flat(p).count(old) == 1`（唯一则循环只走一遍）；
2. 调用后断言 `flat(p) == before.replace(old, new, 1)`，不等立即 `SystemExit`；
3. **不要**用"整段文本 → 整段文本"的替换做引号规范化或占位符转编号——  
   逐 `w:t` 改 `t.text` 才安全。

另外：`docxlib.add_text_runs()` 只认 `Q+数字+Q`（`SUP_RE`）。用"文献 key"做占位符时  
它完全不转换，必须自建 `build_runs()`（按占位符交替写"正文 run + 角标 run"）；  
把已在段落里的占位符转成角标时，要拆 `w:t` 所在的 **run**，让角标 run 成为  
**段落直属子元素**——写 `t.addnext(sup)` 会得到非法嵌套（本次踩中 20 处）。

### 陷阱三十六：重建参考文献表的两个静默失败（2026-10-05 胡明任务）

两个都**不报错、只是什么也没做**，`log` 照样打印成功：

1. **模板必须在删除原段落之前 `deepcopy`**。lxml 对已脱离文档树的元素做 deepcopy  
   只得到一个空元素 → 新条目段落没有文字（本次 14 条全空）。
2. **锚点不能取"将被删的那一条"**。`anchor = ref_paras[-1]` 随后被 `remove`，  
   对已脱离文档树的节点 `addnext()` 静默无效 → 新条目一个都没进文档。

处置：模板先 `deepcopy` 再删；锚点取 `ref_paras[0].getprevious()` 向前找的 `<w:p>`；  
重建后**立刻重新数一遍落盘条目数**（`^\[\d+\]` 开头段落数），不等就 `SystemExit`。

### 陷阱三十七：跨多 run 的 `REF` 交叉引用域要"整组搬"，不要"删了再补"（2026-10-05 胡明任务）

段 104 的 `[6]` 是跨 7 个 run 的域：  
`'[' + fldChar(begin) + instrText(REF _Ref…) + fldChar(separate) + '6' + fldChar(end) + ']'`，  
`'。'` 在域**之后**的 run 里。若删掉这几个 run 再 `append_run` 补一个 `[6]`，  
补出来的角标只能落在段末（越过句号），`check_citation_placement()` 立刻报  
"角标落在标点之后"。正确做法：整组 run **原样 `addprevious` 到 `'。'` 前的 run 之前**。

**别误判检查器不稳定**：`check_citation_placement()` 取 `prev_ch` 时，  
域内带 `vertAlign` 的 `w:t` 会被跳过，所以它看到的前一个字符来自最后一个普通文本节点  
（段 104 是"序"）——改前报 0 问题、改后才报 1 问题，是域被搬坏了，不是检查器反复。

### 陷阱三十八：目录（TOC 域）缓存页码要用"实测偏移"换算，别用页数推算（2026-10-05 胡明任务）

原稿缓存页码与实际排版相差最多 20 页以上。更新步骤：

1. `soffice --convert-to pdf` 拿真实分页；**PDF 页 → 正文页码的偏移必须看渲染出来的页脚**  
   （本次 PDF 第 6 页 = 正文第 1 页，`OFF=5`，不能靠"封面 1 页 + 摘要 2 页"推算）；
2. `pypdf` 逐页文本定位标题，**必须排除目录页**（目录页含 `....`，且条目名会命中正文标题）；
3. 按 `HYPERLINK/PAGEREF` 域解析条目名与页码节点，只改 PAGEREF 分离符之后的显示文字；
4. 同时写 `updateFields`，Word/WPS 打开时再刷一次。

避坑：`--env:UserInstallation` 的路径**不能含中文**（LibreOffice 报  
`Error in option: --env:UserInstallation=...`）；优先用 `pypdfium2`（本机已装）  
把 PDF 页转 PNG 做目视抽检，比找 kit 方便。

### 陷阱三十九：整段误抄是批注里不会提的硬伤（2026-10-05 胡明任务）

本次"（八）语音提示模块设计"整段抄了"（七）自动供水模块"的继电器电路文字，  
`检查器` 与常规验收都发现不了。做法：**逐模块读一遍正文，核对它描述的是不是这个模块**。  
同批还查出：第 5 章传感器写成 `MPX4115`、供电写成"24 V 转 5 V"（与第 3 章 HX711/USB 5 V 矛盾）、  
图 4.6 时钟流程图与按键流程图重号。这三类（误抄、跨章矛盾、图表重号）都值得在  
动笔前先全文扫一遍。

### 陷阱四十：`soffice --convert-to` 的输出被占用时会报 `0x11b ... Abort Code:27`

同一目录反复覆盖同一个 PDF 时，LibreOffice 会因上一次的 `.~lock.*#` 或索引进程占用而失败。  
处置：换 `--outdir` 或换输出名；先清掉 `render` 下的 `.~lock.*` 残留。

### 陷阱四十一：段尾追加文字后，`<w:r>`/`<w:t>` 不再是结构不变量（2026-10-05 杨凯任务）

"不动结构、逐段就地改写"时，每追加一句话就多 1 个 `<w:r>` 和 1 个 `<w:t>`。  
把 `r`/`t` 放进 `docCounts` 会让验收必然 FAIL；把它们删掉又失去防丢内容的保护。  
正确做法是**分成两类**：

- 真正的不变量（必须逐项相等）：`<w:drawing`、`<w:pict`、`<w:bookmarkStart`、`<w:bookmarkEnd`、  
  `<w:fldChar`、`<w:instrText`、`<w:sectPr`、`<w:hyperlink`、`<w:tbl>`、`<w:p`；
- 会合法增长的量：`r`、`t`，按 **基线 + 追加次数**核对（本次 883→948、455→520，恰为基线 + 65）。

### 陷阱四十二：目录缓存页码必须按实测分页回写，`updateFields` 不等于会刷新（2026-10-05 杨凯任务）

正文扩写 7715 字后，目录缓存页码与实际排版差出最多 **21 页**（“结语”标 27、实际 48）。  
`<w:updateFields w:val="true"/>` 只让 Word **打开时**重算；`libreoffice-kit convert` 出的  
PDF 里仍是旧页码，于是"渲染看着正常"骗过了全部常规验收。  
处置（`scripts/fix_toc_pages.py`，已参数化，可直接换论文复用）：


1. `convert` 出 PDF，按 **正文页 = PDF 页 − 偏移** 换算；**偏移必须看渲染出来的页脚**，  
   本次 PDF 第 5 页 = 正文第 1 页（`--body-first-page 5`），front matter 用罗马数字  
   （`--front-first-page 4`）；
2. 逐个 `PAGEREF` 域：由 `instrText` 取书签名 → 找 `fldChar@separate` **之后**那个 `<w:t>` 写新页码；
3. **不动点校验**：回写 → 再 `convert` → 再跑一遍 `--check`，必须报 0 条待更新（本次 44 条一致）；
4. `--check` 本身就是独立复核：它从 PDF 侧重新量分页、再与 docx 里的缓存值逐条比对。

### 陷阱四十三：用 PDF 文本反查标题页码必须"剥掉行首自动编号后等值比较"（2026-10-05 杨凯任务）

标题的“一、”“（一）”“1．”由 `numPr` 自动生成，**不落在 XML 文字里**（陷阱十四的延伸）。  
于是"书签段落文字 = 绪论"与"PDF 行 = 一、绪论"精确匹配全失败；退而用"包含即可"，  
又会让"图3.17 蓝牙模块实物图"命中标题"蓝牙模块"，页码错到第 3 章。  
正确判据是 `strip_num(PDF行) == XML标题文字`，`strip_num` 依次剥掉  
`^[一二三四五六七八九十]+、`、`^（[一二三四五六七八九十]+）`、`^\d+[．.、]`、`^（\d+）`。

### 陷阱四十四：重新打包后体积骤降 ≠ 掉图，必须 sha256 逐部件比对（2026-10-05 杨凯任务）

原件 10 607 500 字节 → 产物 2 436 764 字节。原因：WPS 把 `word/media/image20.png`  
（8 171 477 字节、98.46% 为零字节）以近乎不压缩的方式写进 zip（comp 8 172 727），  
Python 按 `ZIP_DEFLATED` 重新打包后压到 83 047。  
注意 `verify_revision.py` 的"图片字节一致"读的是 `getinfo().file_size`（**解压后大小**），  
**只证明声明长度一致，不证明字节一致**。要下"没掉图"的结论，必须  
`sha256(zip.read(name))` 与原文件逐部件比对（本次 image1/20/21/28 全部相同）。

### 摘要页占满时，追加任何字数都会造出空白页（2026-10-05 杨凯任务）

摘要正文正好填满 I 页（10 行正文 + 1 行关键词）时：

- 追加 101 字 → 最后一行和"关键词"被挤到 II 页，II 页只剩一行字；
- 压缩到净增 15 字 → 摘要回到 I 页，但把 I 页末尾的**空段落**挤到 II 页，II 页只剩页码。

正确做法是**用与原文等长的改写**（51 字 → 51 字，净增 0）。  
判据（必须渲染核对 front matter）：PDF 第 4 页 = 摘要（页脚 I），第 5 页必须已开始正文（页脚 1）。

### 陷阱四十五：批注锚点必须逐字核对，不能用"语义相近的句子"猜（2026-10-06 汤吉斯任务，用户截图退回）

用户截图退回：「以注释形式补充出处」「以注释形式交待出处」两条**没改**。  
真相是脚注插到了**别的段落**——我用"含义相近的句子"当定位串，而批注的  
`commentRangeStart..commentRangeEnd` 圈的是另一句。两条意见分别对应  
"据公开报道，华为自2016年确立风险导向、数字化审计的变革方向后…" 与  
"2022年前后，华为进一步将内部审计组织前移到代表处、产业子公司与军团…"。

**铁律**：动笔前先把每条批注的 `commentRangeStart..commentRangeEnd` 之间的原文打印出来  
（`_task/汤吉斯/audit_anchors.py` 可复用），**按批注圈定的那句话做定位串**；  
同时输出"脚注/上标落在哪些段"，一跑就能看出错位。**插完必须再做一遍这个核对**——  
"脚注总数正确"完全不能证明落点正确。

### 陷阱四十六：脚注 id 必须连续，且**定义顺序 == 文档引用顺序**（2026-10-06 汤吉斯任务）

原稿脚注 id 本身不单调（引用顺序 0,1,2,…,19），新插入的 4 条给了 20–23 后，  
引用顺序变成 `0,1,2,20,21,3,4,…,19`。**LibreOffice 按 footnotes.xml 的定义顺序分配脚注显示编号**，  
于是新脚注被渲染到**文末最后两页**，而 docx 里 `w:footnoteReference w:id` 的落点完全正确——  
只跑 `verify_revision.py`（数引用个数）**根本发现不了**，必须"转 PDF 看脚注出现在哪一页"。

处置：按"文档引用顺序"把全部脚注重编号为 `0..N-1`，让 `footnotes.xml` 的内容脚注顺序 = 引用顺序，  
最后把 `separator` / `continuationSeparator` **原样放回内容脚注之后**（这两个特殊脚注用  
`w:type` 属性识别；删掉会让 Word 判文件需修复）。两个附带坑：

- 遍历时"边遍历边 remove"会**死循环**（本次 build 卡在后台 5 分钟被强杀）：  
  一律 `for el in list(parent)` 后再改。
- `copy.deepcopy` 模板脚注会连 `w14:paraId` 一起复制，多个脚注段落 paraId 相同；  
  克隆后统一 `'%08X' % random.getrandbits(32)` 重新赋值。

### 陷阱四十七：`docxlib.save_docx()` 只改**已有**部件，新增部件必须自己写进包（2026-10-06 汤吉斯任务）

`save_docx()` 遍历的是**基线 zip 的条目**，`replacements` 里只有命中已有部件的键才生效；  
新键（`word/header2.xml`、`word/footer3.xml` …）**不会被写进 zip，也不报错**。  
表现：原有 `header1/footer1/footer2` 替换成功，新增的 header2/footer3/footer4 静默消失，  
而 `[Content_Types].xml` 里却已登记 → Word 判文件需修复。另外**删掉部件后必须同步删掉它的  
Override**，否则留悬空 Override，同样被判需修复。

处置：覆盖 `D.save_docx`，在写完基线条目后补写剩下的新部件；收尾统一  
"去重复 Override + 删悬空 Override"。核查一行命令：  
`[p for p in Override if p.lstrip('/') not in z.namelist()]` 必须为空。

### 陷阱四十八：`docxlib` 的几个 API 口径（2026-10-06 汤吉斯任务）

- **`qn()` 只接裸标签名**：`qn('w:p')` 返回 `{...}w:p`（不是 `{...}p`），  
  `el.set(qn('w:left'), '480')` 直接抛 `ValueError: Invalid attribute name`。  
  写脚本时加两个本地包装：元素名 `_qn(tag)`、属性名 `_attr(name)`，都先剥 `w:` 前缀；  
  关系属性用全名 `RID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'`。
- **没有导出 `_PPR_ORDER`**（只有 `_RPR_ORDER`）：pPr 子元素顺序要自带一份常量，  
  否则 `get_or_add(pPr, qn('spacing'), ...)` 会因为顺序错被 Word 拒绝。
- **`enable_update_fields()` 返回 `(bytes, added)` 元组**，直接塞进 replacements 会写出元组。
- **`qn('w:…')` 最危险的不是抛异常，而是静默错判**（2026-10-15 黄敏任务实测）：  
  `p.find(qn('w:pPr'))` 恒返回 `None`，于是 `pPr.find(qn('w:keepNext'))` 无从谈起，  
  脚本会把它读成"这一段**没有** pPr / 没有 keepNext / 不是图片段"，  
  **不报任何错**。本次据此把 32 个图片段落的"前一段"全判成空段落、  
  把全部题注的 `keepNext` 全判成 `False`，直到渲染复核才发现。  
  推论：**凡用 `qn()` 取元素，先做一次自检**  
  `assert qn('body') == '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}body'`；  
  只有 `el.set(qn('w:left'), …)` 那种**属性**场景才会抛 `ValueError` 暴露问题。
- **`enable_update_fields()` 把 `w:updateFields` 插在 `settings.xml` 的 index 0**，  
  但 CT_Settings 的顺序要求它在 `w:compat` **之前**（`w:characterSpacingControl` 之后），  
  排在 `w:zoom` 前面不合规。写"打开时更新域"时自己按顺序插：  
  `ref = st.find(qn('compat')); ref.addprevious(el)`（黄敏任务采用）。

### 陷阱四十九：重建目录（TOC 域）的三个要点（2026-10-06 汤吉斯任务）

1. **域标记绝不能落在"目录"标题段里**。把 `fldChar(begin)/instrText(TOC)/separate`  
   追加到标题段末尾，标题段就成了域的开头 —— Word 更新域时会把**标题本身一起替换掉**。  
   必须新建一个独立段落承载域标记。
2. **条目里的 HYPERLINK 域会让 LibreOffice 丢条目文字**：实测条目名全部渲染不出来、  
   只剩页码。去掉 HYPERLINK 域、条目名用普通文本，只保留 `PAGEREF 书签 \h` 出页码即正常。
3. **条目段落要套回模板自带的 `toc 1`/`toc 2` 样式号**，否则 `check_toc.py` 会报  
   "目录条目 0"并当成目录为空。模板段落深度拷贝时保留其 `pStyle` 即可。

**页数会因目录条目增多而 +1**：回填的实测页码必须**重测一遍**（本次第一轮 25 页 → 第二轮 26 页，  
正文首页由第 8 页变第 9 页，全部条目页码整体 +1）。

### 陷阱五十：只有 `outlineLvl`、没有 `pStyle` 的标题（"结语"）两头不讨好（2026-10-06 汤吉斯任务）

原稿"结 语"居中、带 `outlineLvl=2` 但无 `pStyle`：既进不了 `check_toc.py` 的标题集合  
（报"只在目录、正文没有"），也拿不到 `_Toc` 书签供 PAGEREF 使用。  
处置：套用与"目录"同级的一级节标题样式并补一个 `_Toc_*` 书签，版式不变。  
同理，**题注段被误套 `heading 6` 样式**（"图1 研究分析框架图"）会混进标题集合，撤掉其 `pStyle`。

### 陷阱五十一：日期在 XML 里被拆成多个 run，逐 run 匹配会一个都匹配不到（2026-10-06 汤吉斯任务）

封面"2026 年 8  月 7 日"在 XML 里是 `'20','26',' ','年 ','8','  ','月 ','7',' ','日'` 十个 run。  
用 `re.search(r'\d{4}', t.text)` 逐 run 找**一个都匹配不到**（于是静默无改动、脚本还报成功）。  
正确做法：按**整段文本**正则  
`^\s*\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日\s*$` 定位日期段，  
再把全部 run 合并到首个含数字的 run 上（`p.remove()` 其余），一次处理三处日期。

### 陷阱五十二：脚注①②③与"按页重新编号"是一行配置，但要写在对的地方（2026-10-06 汤吉斯任务）

`sectPr/w:footnotePr` 里 `<w:numFmt w:val="decimalEnclosedCircle"/>` +  
`<w:numRestart w:val="eachPage"/>`，两个元素必须插在 `w:pgSz` **之前**。  
核对方式：转 PDF 看每页脚注是否都从 ① 起、且角标与页脚文字一一对应。  
注意脚注序号与 `w:id` 不是一回事：页面显示编号由**同页脚注的出现顺序**决定。

### 陷阱五十三：**开题报告 / 任务书**的正文全在一张大表格里，必须按"行"定位（2026-10-06 徐媛任务）

毕业论文的正文是"body 里一串段落"，于是所有脚本都按**段落序号**定位。开题报告不是：  
`.doc` 转成 `.docx` 后 body 只有 3–4 个段落 + **1 张表**，全部内容在 `tbl[0]` 的 10 行里  
（每行 1 个 `tc`、`gridSpan=6`）：

| 行 | 内容             | 行 | 内容             |
| - | -------------- | - | -------------- |
| 0 | 拟选题目           | 5 | 选题的研究现状        |
| 1 | 学生姓名/专业班级/指导教师 | 6 | **研究的主要内容和思路** |
| 2 | 选题依据及研究意义      | 7 | 研究进程安排         |
| 3 | 论文的研究方向        | 8 | 主要参考文献         |
| 4 | 论文的关健词         | 9 | 指导教师意见         |

处置：用 `scripts/dump_table_row.py` 打印行结构确认目标行，再用  
`scripts/rebuild_cell.py --find "<小节标签>" --keep-first 1 --spec spec.txt` 重建该单元格，  
并在脚本里 `--find` 断言"恰好命中 1 行"、`--replace` 断言"恰好命中 1 次"。  
**不要**用 body 段落序号去改开题报告。

同一文档里的三条附带事实：

1. **"拟定大纲框架"= 章—节两级大纲，章顶格、节缩进 2 字符、且不加粗不套 Heading 样式。**  
   范文（`开题报告（参考范例01）.pdf`）的"研究的主要内容和思路"就是  
   `第1章 … / 1.1 …` 一直到 `结束语 / 参考文献 / 致谢`，全部与正文字重一致 ——  
   套 Heading 会带进 `spacing before/after`，反而与表格内其余文字不一致。
2. **只换成章节号还不叫"逻辑严谨"**：大纲前要有一句点明主线（"…按照『理论奠基—现状梳理—  
   文本分析—效果检验—对策提出』的逻辑主线，拟定论文大纲框架如下"）的导语，  
   "研究思路"要**与大纲逐章一一对应**（本次由 4 步改为 5 步，顺序与第 1–6 章一致）。  
   判据：大纲每一章都能在研究思路里找到顺序一致的一步。
3. **`<w:noBreakHyphen/>` / `<w:softHyphen/>` 不在 `w:t` 里**：开题报告里  
   `"叙事内容-媒介渠道-受众效果"` 的短横线就是 `noBreakHyphen`，  
   按 `w:t` 拼文本看到的是"叙事内容媒介渠道受众效果"，会误判成"缺分隔符"而改错。  
   `dump_table_row.py --runs` 会把这些元素数出来。

### 陷阱五十四：系统 LibreOffice 写不了 `%TEMP%` 就弹"安装无法完成"，把 user profile 放进工作区即可（2026-10-07 徐康任务）

`soffice --convert-to pdf` 直接报：

```
LibreOffice 26.8 - Fatal Error: 无法启动应用程序。安装无法完成。   (exit=77)
```

**这不是安装损坏**（本机 `bootstrap.ini` 的 `InstallMode=INSTALLDIR` 是正确的）。  
真正原因是 **DSH 沙箱禁止进程写 `C:\Users\<用户>\AppData\Local\Temp`**：  
LibreOffice 启动时要在此创建 user profile，创建失败即报上面这句。实测  
`New-Item "$env:LOCALAPPDATA\Temp\probe"` 被拒绝（`Access is denied`），而同一命令  
指向工作区内的目录就成功。

处置（任选其一）：

- 把 profile 放进**工作区内**的目录（中文路径也能用，实测 `file:///C:/Users/.../论文修改/_task/.../lo` 正常）：  
  `soffice.com --headless --norestore --nolockcheck --nodefault "-env:UserInstallation=file:///<工作区>/lo" --convert-to pdf --outdir <工作区> x.docx`
- 或用内置 `libreoffice-kit`（office-docx 技能指定）。但 kit 的 `convert` 会以  
  **`{"code":"failed","error":"spawn EPERM"}`** 失败（node 用 piped stdio 起子进程，  
  受限沙箱禁止命名管道），`capabilities --json` 却能正常返回 —— **不要据此判定 kit 坏了**；  
  拿到更宽的权限后同一命令即成功，本任务用 kit 复算分页与系统 soffice **完全一致**  
  （26 页，正文首页 = PDF 第 7 页），两种后端可互为交叉验证。

附带两条：

- `soffice.exe` 是 GUI 包装器（`--version` 无输出、错误以弹窗形式出现）；  
  **脚本里一律用 `soffice.com`**，它是控制台版。
- 输出 PDF 的路径**每次都要换名**（带时间戳）。反复覆盖同一个 `.pdf` 会撞上  
  WPS/索引进程的瞬时占用，报 `PermissionError: [WinError 5]`（与陷阱二十五／四十同源）。
- PowerShell 会把 soffice 的无害 stderr（`Could not find platform independent libraries <prefix>`）  
  当终止错误显示，别据此判断"转换失败"。

### 陷阱五十五：摘要页的容量是"死"的，超出哪怕一行就会造出"只有关键词"的废页（2026-10-07 徐康任务）

国家开放大学模板下，摘要页（页脚 I）只能容纳 **章标题"摘要" + 10 行正文 + 1 行关键词**  
= 12 行。原稿摘要 329 字刚好 10 行、关键词同行；本次改写后 449 字 → 13 行正文，  
结果**关键词被挤到第 II 页，II 页只有一行关键词**（缩到 360 字 → 正文 11 行，  
仍把关键词挤走；最终 328 字才回到 1 页）。

处置与判据：

1. 摘要改写后**必须转 PDF 数行**（`pypdf` 逐行打印第 I、II 页），不能只看字数；
2. 页容量 ≈ **10 行 × 每行 33 字 ≈ 330 字**（同模板同字号）；要留数据又要控行数，  
   就把"四个问题名 + 四类成因名"压成短式（`权责界定模糊、部门协同不足…`），  
   把详细口径留给正文与表格；
3. 判据：PDF 中"关键词：…"与"摘要"标题**同页**，且下一页首行必须是正文页脚 `1`。

### 陷阱五十六：新增三线表必须显式写 `none` 边线，否则 Word 回退默认框线（2026-10-07 徐康任务）

`docxlib.new_table()` 给六条边都加单线，是**全网格表**，不符合论文三线表规范。  
改用新增的 `docxlib.new_three_line_table()`：

- `tblBorders` 里 `top/bottom` 粗线（`sz=12`），`left/right/insideH/insideV` **必须显式  
  `<w:val="none"/>` 并带 `sz=0`/`color=auto`** —— 只写 val 不写 sz/color，Word 会回退默认框线；
- 表头行 `tcBorders/bottom` 再加一条细线（`sz=6`），并给 `trPr` 加 `tblHeader` 以跨页重复表头；
- 列宽用 `tcW type="dxa"` 固定，总宽 ≤ 正文可用宽度（本次 `2900+2900+3600=9400` twips，  
  正文节可用宽 `11907-1134×2=9639`）；
- 题注段在表格**上方**、资料来源段在表格**下方**，两者都作为 body 段落插入  
  （`anchor.addnext(cap); cap.addnext(tbl); tbl.addnext(src)`）；
- 正文里必须有"见表 N-M"的引用，否则 `check_captions.py` 报"表有题注但正文未引用"。
- 自检：`new_three_line_table` 产出的表格用 `pypdfium2` 渲染出来看一遍，  
  确认只有三条横线、且长标签不再一个字换行（列宽不够时会）。

### 陷阱五十七：**整批 2025—2026 年、且以学位论文为主**的文献表是 AI 生成的高危信号（2026-10-07 徐康任务）

徐康原稿 12 条文献，年份集中在 2022—2026，其中 3 条是学位论文。逐条核验结果：

| 类型         | 条数 | 核验结论                                                                 |
| ---------- | -- | -------------------------------------------------------------------- |
| 期刊论文       | 9  | **全部真实**（期刊官网当期目录 / CNKI 采编平台"引用信息" / 维普目录可查，卷号体系也全对）                |
| 学位论文 `[D]` | 3  | **全部 NOT-FOUND**（CNKI 学位库、cdmd、万方、维普、掌桥科研、学校站点、Bing/360/搜狗精确题名，均无题录） |

规律：**期刊论文有卷期页码这类"可被搜索引擎命中的强标识"，编造者容易写对；  
学位论文没有卷期页码，只有"作者+题名+学校+年"，最容易凭空生成且最难被查出来。**  
所以核验时**优先怀疑 `[D]` 条目**，且"学校 + 年份 + 泛化副标题（以 X 县 Y 社区为例）"  
这种形态最需要警惕。


处置：3 条查无实据的学位论文全部替换为**可直接打开来源页核实**的期刊文献  
（本次用《社会治理》官网目录、《探索与争鸣》CNKI 文章页、《山东行政学院学报》官方目录各 1 条），  
并在修改说明里写明替换理由；**不要**为了凑"近 5 年"而保留无法核实的条目。

另注：核对卷号要查**刊物自身**的卷号体系 ——《求索》《求实》《山东行政学院学报》  
《湖北行政学院学报》**不编卷号**，补卷号反而是错的。

### 陷阱五十八：`.doc → .docx` 转换会把**失效的域**渲染成可见文字「Error: Reference source not found」（2026-10-08 王丹任务）

学生交的 `.doc` 补零转成 `.docx` 后，封面/目录/参考文献三节页脚出现了  
`Error: Reference source not found`，看着像"文件坏了"。真相是**转换产物**：页脚里有一个  
`PAGEREF __RefHeading___Toc7033 \h` 域，而全文书签里根本没有 `Toc7033`（WPS 删标题时留下的死域），  
LibreOffice 转换时把无法解析的域结果直接写成了这句英文；**同一个 `.doc` 直接转 PDF 渲染是没有这行字的**。

判据（一定要做，否则会误判成"原稿缺陷"）：把补零后的 `.doc` 自己也转一次 PDF，对比同一页文本——  
原 `.doc` 干净、`.docx` 带错误行，就是转换产物。

处置：**只删这几个死域 run，不要动分节页码**（封面/目录本来就不显示页码，摘要 Roman I、正文 decimal 1  
都正常）。删完转 PDF 核对三节页脚。

### 陷阱五十九：参考文献可能是 **Word 自动编号**，手写 `[n]` 会变成双编号（2026-10-08 王丹任务）

王丹稿的文后条目段落带 `numPr/numId=2`，而 `numbering.xml` 里该编号的  
`lvlText` 是 `[%1]` —— 也就是说 **[1]..[14] 是 Word 画上去的，`w:t` 里没有**。  
若按"给每条前面补 `[n]`"去修"参考文献格式混乱"，成品会显示 `[1][1]陈金,缪宇…`。

判据：看条目文字是否以 `[n]` 开头（不以 → 可能是自动编号）；再查 `word/numbering.xml`  
有没有 `lvlText` 为 `[%1]` 的 `abstractNum`，并确认条目的 `numId` 指向它。  
`check_balance.py` 现已识别这种形态并报「参考文献 N 条，使用 Word 自动编号（lvlText="[%1]"）」。

### 陷阱六十：`check_balance.py` 的两个**假错**已修（2026-10-08 王丹任务）

1. **"半角标点后紧跟汉字"会误判 GB/T 7714 参考文献**：条目本来就是 `陈金,缪宇.`，  
   出版地也是半角冒号 `广州:广东财经大学`。原脚本把文后文献一起扫，必然 FAIL（王丹稿 14 处）。  
   已改为**跳过参考文献区间**（按「参考文献」标题或首条 `[n]` 定位）。
2. **"空文本上标"会把 REF/PAGEREF 域的机械 run 误判**：域的  
   `begin / instrText / separate / end` run 都带 `superscript` 的 `rPr`，但**没有 `<w:t>`**，  
   它们是域结构而不是"被清空的角标"。王丹稿 48 个"空上标"里 **0 个**带 `<w:t>`。  
   新增 `docxlib.superscript_detail()` 区分：只有"带 `<w:t>` 且文本为空"才算真·空上标  
   （邹卫星任务被退回的那种），域 run 单独作为 NOTE 报出。`verify_revision.py` 已同步。

**教训**：这两条都是"检查器自己制造 FAIL"，跑完要把 FAIL 分两类——**文档缺陷** 与 **检查器口径**；  
口径问题当场改脚本（并反向自测改前备份，确认不是把真问题一起放过了）。

### 陷阱六十一：WPS 型目录**没有 `PAGEREF` 域**，`fix_toc_pages.py` 用不上（2026-10-08 王丹任务）

Word 生成的目录是 `PAGEREF 书签 \h` 域，改域结果即可；而 WPS/部分模板的目录是

```xml
<w:hyperlink w:anchor="__RefHeading___Toc24826">
  <w:r><w:t>一、绪论</w:t></w:r><w:r><w:tab/><w:t>1</w:t></w:r>
</w:hyperlink>
```

条目名与页码**都是普通文本**，没有域可改。此时按标题文字反查它在 PDF 里实际落在哪一页，  
把该页**页脚显示的标签**（`I`/`1`/`22`…，即真实页码，不是 PDF 物理页序）写回最后一个 `<w:t>`。  
已固化为 `scripts/fix_toc_entries.py`：

```powershell
python fix_toc_entries.py 论文_已修改.docx --pdf 论文.pdf --check   # 差异 + 退出码 1
python fix_toc_entries.py 论文_已修改.docx --pdf 论文.pdf --write   # 回写
```

回写后必须**再转一次 PDF 复核为 0 条不一致**（不动点校验）。目录页自身用"含『目录』且含点线"跳过。  
王丹稿 23 条条目里 19 条页码过期，两轮后为 0。

### 陷阱六十二：国开/新开本科论文的正文结构是「引言（不编号）→ 一、二…→ 结语（不编号）」（2026-10-08 王丹任务）

《国家开放大学学士学位论文排版装订样式》的目录样例与其**优秀范本**（四川开放大学网站可下载）  
都长这样：`摘要 / 引言 / 一、…（（一）…）/ 二、… / 结语 / 参考文献`——  
**引言与结语都不带章号**，编号只给中间的正文章。

所以"去绪论、结论标题，重排章号"这类意见的落法是：  
① `一、绪论` → `引言`（去掉章号，其下 `（一）（二）（三）` 三个二级标题按范本撤销、内容并入引言）；  
② 原二/三/四/五章顺次改为一/二/三/四；  
③ `六、结论` → `结语`（去掉章号）；  
④ 目录同步删条目、改文字、重排页码。  
配套事实：模板正文小四宋体、1.5 倍行距、段间距 0；摘要约 300 字、**摘要页只能放 10 行正文 + 1 行关键词**。

### 陷阱六十三：VML 图片（`w:pict`）会让 `check_captions.py` 报"图片 0"（2026-10-08 宋秋燕任务）

老式导出（部分 WPS/模板）的插图是 **VML**：`<w:pict><v:shape><v:imagedata r:id="rIdN"/>`，  
`w:drawing` 计数为 **0**。原脚本只数 `w:drawing`，于是整篇 27 张图的论文报  
`[FAIL] 图片数与图题注数不等: 图片 0 / 图题注 28` —— 看着像"重打包丢了 28 张图"，  
**很容易把人引去查 zip 部件，白费时间**。已改 `check_captions.py`：  
图片计数统一为 `len(.//w:drawing) + len(.//v:imagedata)`。  
**遇到"图片 0 但图题注一堆"先看元素类型，不要先怀疑丢图。**

### 陷阱六十四：插图的"页面实际字号"必须量化，环形布局的椭圆留白决定一切（2026-10-08）

换算关系：`页面字号(pt) = 图片内字号(px) × 插图显示宽度(pt) ÷ 图片像素宽(px)`。  
径向"实体 + 属性椭圆"布局中，**椭圆留白 → 环半径 → 画布宽 → 页面字号**是一条链：  
首版留白 `(30,16)` 时 26 属性的画布 1316px，页面字号只有 **6.2pt**（看不清）；  
留白压到 `(14,10)` 后画布 1016px，字号升到约 **8pt**。

判据与做法：

- 正文可用宽度按 `pgSz.w - pgMar.left - pgMar.right` 算（本文 9185 twips ≈ 459pt）；
- 插图显示上限建议 **430pt 宽 / 380pt 高**；
- **绘图脚本必须自己算出每张图的页面字号并打印**，低于 7.5pt（六号）报警；  
  本次 19 张最终 7.5—10.9pt。
- 想再放大字，只能**减少画布相对字号的浪费**（收紧留白、把内圈条数降到外圈的 ~0.6），  
  **整体等比缩放画布是没用的**——比值不变，页面字号不变。

### 陷阱六十五：双环属性图的内圈角度必须取"外圈角中点"，否则布局永不收敛（2026-10-08）

属性 >8 个时用内外双环。若内圈按"自身步长的一半"偏移，内圈角会与外圈角**重合**，  
"中心→外圈椭圆"的连线必然穿过内圈椭圆；一旦把"连线不穿椭圆"写进碰撞检测，  
半径会被 `R *= 1.035` 迭代上千次放大到 `10^18`，最后只报一个  
`OverflowError: Python int too large to convert to C long`，看不出是哪张图。

构造式解法（不要靠迭代碰运气）：

- 外圈 n_out 等角；内圈条数取 `round(n*0.6)`；
- **内圈角度 = 相邻外圈角中点** `-90 + (k+0.5)*360/n_out`，  
  则"中心→外圈"到内圈椭圆的最小角距恒为半个外圈步长，半径放大到一定程度必然通过；
- 内圈半径系数取 **0.78**（太小角距不够，太大内外圈径向相撞）；
- **给画布尺寸设上限断言**（如 `W < 6000`），超限直接报"布局未收敛: <实体名>"。

### 陷阱六十六：插图与题注被分页拆开——给所有图片段加 `keepNext`（2026-10-08；2026-10-15 补"表"的方向）

重排分页后出现"图在上一页底部、题注在下一页顶部"。  
处置：遍历 body，凡含 `w:pict`/`w:drawing` 的段落一律加 `<w:keepNext w:val="1"/>`。  
`keepNext` 在 pPr 中的位置是 **`pStyle` 之后、`keepLines` 之前**（自带 `PPR_ORDER`，用 `D._place()` 插）。  
本次 28 段插图全加，渲染复核逐张同页。

**2026-10-15 黄敏任务补充：图的"方向"与表的"方向"相反，别套用错。**

"图名和图同页、表名和表同页"是两条**不同**的规则，因为题注的位置本身就不同：

|       | 题注在文档中的位置        | `keepNext` 加在谁身上    |
| ----- | ---------------- | ------------------- |
| **图** | 图在**前**、题注在**后** | **图片所在段落**（让图跟着题注走） |
| **表** | 题注在**前**、表在**后** | **题注段落**（让题注跟着表走）   |

漏掉表这一半的后果：表题注 + 表头行孤零零留在页尾，数据行被挤到下一页。  
**识别症状**：渲染出来看到"表X-X 标题 / 字段名 说明 类型 …"贴在页脚上方，下一页从第二行数据开始。  
（黄敏原稿的表 4-7 用户信息表正是这样：题注与表头在正文第 20 页末，8 行数据在第 21 页。）

两点配套处理：

- **图与题注写在同一个段落**时（图在前、题注文字在同一 `w:p` 里，如黄敏的图 5-14），  
  天然同页，`keepNext` 要**跳过**，别重复加。
- **加固表格**：给每张表的每一行 `<w:tr>` 的 `trPr` 加 `<w:cantSplit/>`（放 `trPr` 的第一个子元素），  
  防止行内内容被拦腰切断。黄敏任务 13 张表共 72 行全加。

**副作用要提前告知用户**：`keepNext` 会改变分页（黄敏任务正文 50→51 页），  
目录缓存页码随之失效 —— 处置见陷阱七十二／七十九，**不要**用 LibreOffice 实测值回写页码。

### 陷阱六十七：图例（及水印/比例尺）要在"画布尺寸计算阶段"就预留空间（2026-10-08）

E-R 图图例先放左上角 → 压住"图书类型"框；改成"事后找空位 + 碰撞检测"→ 又撞"订单"框  
（布局中部本来就没有成片空白）。最终：**画布底部预留一条空白带**  
（`maxy = 所有实体框下沿 + 150`），图例横排一行放进去，  
从此与实体框**在几何上不可能相交**（并附一条断言）。附加元素必须参与画布尺寸计算。

### 陷阱六十八：新增表格列宽要按"表头字宽 + 单元格边距"算（2026-10-08）

给测试表加"用例编号""测试结论"两列，各取 1000 twips → 表头被挤成两行  
（"用例编"/"号"、"测试结"/"论"），并让整表溢出正文区。  
判据：中文表头宽 ≈ 字数 × 字号；五号(10.5pt) 4 字 ≈ 840 twips，  
加 Word 默认单元格左右边距 `108×2=216` → **单行至少 1056 twips**。  
本次重排 `1100/1700/2085/1750/1450/1100 = 9185`（正好等于正文可用宽度），  
并给首行加 `<w:tblHeader/>` 使表头跨页重复。  
**加列必须同时改 `tblGrid/gridCol` 与每行 `tc/tcPr/tcW`**，只改一处 Word 会重排列宽。

### 陷阱六十九：ASCII 直引号审计看**增量**，不看绝对值（2026-10-08）

`check_balance.py` 报"正文存在 277 个 ASCII 直引号"，但**改前备份本身就是 269 个**  
（全在第 5 章 HTML/JavaScript 代码清单里——代码用半角引号是正确写法）。  
处置：① 对**自己新增/改写的段落**做引号规范化（`fix_quotes()` 按出现顺序配成 “ ”）；  
② 先跑基线，用增量判断有没有引入新问题；③ 需要回答"这些引号在哪"时，  
用 `_task/宋秋燕/quote_audit.py` 按"代码行 / 散文段"分开统计。  
**先测基线再动手改，否则会把原稿的既存状态误判成自己引入的 bug。**

### 陷阱七十：改写脚本的"二次锚点"会在改写后失效；注释吞换行会伪装成类型错误（2026-10-08）

两处同源：

1. "国内外研究现状"要从 3 段扩成 4 段，脚本在 `EDITS` 之外又用 `find_one(root, FOREIGN_ANCHOR)`  
   插入第 4 段，而 `FOREIGN_ANCHOR` 取的是**被改写的原文** → 前一轮已换掉 → 报"锚点命中 0 段"。  
   **插入段/后续步骤的锚点必须取自"上一轮改写之后的文本"。**
2. `for anchor, new in EDITS` 的循环变量 `anchor` 是字符串；后面 `anchor.addnext(...)` 报  
   `'str' object has no attribute 'addnext'`。根因是**一次编辑把注释行末尾的换行删掉了，  
   下一行代码被并进注释**，于是那行赋值根本没执行。  
   **出现"明明是元素却报 str"时，先看那几行是不是被注释吃掉了。**

### 陷阱七十一：并行协作时中间产物目录必须按执行者分开（2026-10-08）

同时用子代理画图时，主代理 `Remove-Item` 掉子代理的 `build_figs.py`、换成自己的版本，  
子代理**又写了回来**并继续按自己的版本每 40 秒重跑，`fig_er_overall.png` 字节数反复变化  
（501539 → 331392 → 518596 → 539983，其中一版反而更差）。  
处置：**主代理把产出改到 `figs_final/`，与子代理的 `figs/` 完全隔离**，`build_media.py` 只读自己的目录。  
铁律：并行时"我看到的版本"和"交付用的版本"必须能证明是同一个（隔离目录 + 自校验）。

### 陷阱七十二：LibreOffice 的"1.5 倍行距"行高约为 Word 的两倍，直接拿它的分页回写目录会整体偏大（2026-10-09 罗妍任务）

**这是"目录页码不动点校验通过、数字却是错的"最隐蔽的一种**——`fix_toc_pages.py` 报 PASS，  
因为它在自己的口径里自洽，但那个口径不是 Word 的。

现象：罗妍论文正文用 `<w:spacing w:line="360" w:lineRule="auto"/>`（1.5 倍行距）+ 小四(12pt)。  
同一个 PDF 页里量出来的行距是 **46.8 pt**，而 Word/WPS 的是 **23.4 pt**（= 1.5 × 15.6）。  
于是 LibreOffice 出 80 页，而 WPS 自己记在 `docProps/app.xml` 里的 `<Pages>` 是 **61** 页；  
按 LibreOffice 分页回写目录，38 条条目里 35 条要"改"，"不足与展望"从 53 改成 **71**——全是假的。

**三步定性（顺序不能换）**：

1. **先看 WPS/Word 自己记的页数**：`docProps/app.xml` 的 `<Pages>`/`<Lines>`。  
   它是上次保存时由 Office 算出来的，比任何外部渲染器都可信。示例：`Pages=61  Lines=1280`。  
   ——本例中 LibreOffice 的"实测"页数（80）比它多 31%，就已经说明渲染口径不对了。
2. **再和"学生自己的缓存目录"对表**：目录里 `PAGEREF` 的缓存页码是 Office 生成的。  
   外部渲染器若在原稿上都对不齐这些页码，它的分页就**不能**用来回写。  
   ——本例中 LibreOffice 原口径把 35/38 条判成"不一致"，本身就是危险信号（原稿目录不可能烂成这样）。
3. **确认是行距口径差**，就在**测量副本**上把正文行距钉死成 Word 的等效值：

```python
# 只改"测量副本"，交付文件保持 lineRule="auto"
# 条件：body 直属段落 + pPr/spacing/@lineRule=="auto" + 段落 rPr/sz=="24"（小四正文）
sp.set(q('line'), '468'); sp.set(q('lineRule'), 'exact')
```

468 twips（23.4 pt）是用**标定法**定出来的：对 468/480/492 三档各转一次 PDF，  
取"能把原稿目录里的缓存页码全部复现"的那一档。  
本例 468 twips 让 `不足与展望 53 / 系统测试 47 / 数据库设计 18 / 研究意义 1`  
四个探针**与原稿缓存页码逐一吻合**（总页数 62 vs WPS 61）——标定成功后才能量修改稿。

**标定即验证**：只要"原稿 + 钉行距"能复现学生自己的目录页码，同一口径量出来的修改稿页码  
就可信（罗妍修改稿：系统测试 47→49、不足与展望 53→55，共 +2 页，与"新增 26 段 + 1 表"的量级相符）。  
钉行距的副本**只用于测量**，绝不能交付——交付件必须保留原始 `lineRule="auto"`。

**顺带记住两个反直觉点**：

- `libreoffice-kit render` 返回的 `rectangle` 是 A4 的 **4/3**（793.73×1122.53 pt），  
  而输出的位图正好是 A4（1191×1684 px @144dpi = 595×842 pt）。**别用 rectangle 折算 px/pt**，  
  否则行距会算错一倍，就正好掉进上面这个坑。
- 要确认"某段落到底几 pt 行距"，用 `pypdf` 的 `visitor_text` 取 `tm[5]`（基线 y）做差值，  
  **不要**在位图上数暗像素行——位图分档、抗锯齿、页脚都会干扰。

### 陷阱七十三：目录页码回写"样式集合选错"= 只改 9 条却报 PASS（2026-10-09 王寒露任务）

`fix_toc_pages.py` 的默认目录样式 `{20,22,15}` 是某些模板的经验值；  
王寒露稿的目录三级样式是 **15（章）/ 19（节）/ 10（小节）**。  
结果：全文 58 个 `PAGEREF` 段落只选中 **9** 条，其余 49 条被静默过滤，  
脚本照样打印「待更新/不一致条目: 0 → PASS」。

**根因**：输出里"没被选中"和"已经一致"长得一模一样 —— 就是陷阱六十三那类假通过。  
**处置（已固化进 `fix_toc_pages.py`）**：

- `--toc-styles auto`：按 `PAGEREF` 域自动识别目录样式（只认同时有 PAGEREF 与缓存页码 run 的段落）；
- **覆盖率自检**：`全文 PAGEREF 段落数 == 选中目录条目数`，不等就打印漏掉的样式号、  
  并以**退出码 1** 结束（`--check` 也不能豁免）。  
  分母必须用 `body.iter(q('p'))`（含表格内段落），不要只数 body 直属段落。

**同类判据（自己写映射时）**：把"标题文字 → PDF 页码"时，目录页上也有同名标题行。  
只按 `page >= body_first_page` 过滤，`第1章 绪论` 会命中**目录页那一行**，  
整列页码全错。要么只按目录样式选目录段落（正文标题自然落在正文），  
要么显式切出目录区间并排除区间内段落。写回后必须用**页脚标签**比对，不是 PDF 物理页序。

### 陷阱七十四：批注只有孤立 `commentReference`、没有 range —— 锚点靠"落在哪一段"定（2026-10-09 王寒露任务）

批注 25「把前面这个自动编号都改掉」全文没有 `commentRangeStart/End`，  
只有一个孤立的 `<w:commentReference w:id="25"/>`，落在**参考文献第一条**里  
（`numPr numId=2`，`lvlText="[%1]"`）—— 从批注文字完全看不出指的是哪段。

判据：① `commentRangeStart` 找不到时，**孤立 reference 落在哪一段就是锚点段**，  
再结合批注文字判断意图；② 处理完内容把孤立 reference（及变空的 `<w:r>`）删掉 ——  
它没有配对范围，属编辑残留，留着会得到一个点不开的批注。  
③ 顺手确认没有别的列表还在引用该 numId，再决定是否清 `numPr`（**只清段落引用，  
不删 `numbering.xml` 的抽象定义**）。

### 陷阱七十五：手写编号与自动编号混排会整体错位一章（2026-10-09 王寒露任务）

`1.4 本文结构` 七条：第 1 条手写「第1章 绪论。」且无 `numPr`，第 2–7 条带 `numPr`（`第%1章`）。  
Word 的计数器只认带 `numPr` 的段落 → 第 2 条被渲染成「第1章」，  
**之后每条错位一章**，最后一条干脆没有章号。  
判据：同一列表内"手写编号段"与"自动编号段"同时存在即判错位；  
处置：清 `numPr`，编号全部手工写进文本（本次同时补回缺失的「第2章 」）。


### 陷阱七十六：跑起 Java+MySQL 复现截图时的三类环境坑（2026-10-09 王寒露任务）

导师要求"重新截图"时必须真跑系统（图与上一张没区别 = 必须重截）。本机实测：

1. **MySQL 在中文路径下静默截断 datadir**：`Failed to set datadir 'C:\Users\Tang\data\'`。  
   处置：把 MySQL 复制到**纯 ASCII 路径**（`C:\mysqlrun\mysql`）+ `my.ini` + `--defaults-file`。  
   另：`--initialize-insecure` 只建 `root@localhost`，Java 走 TCP 是 `root@127.0.0.1`  
   |  |  |  
   | --- | --- |  
   → 用 `--init-file` 建号授权；导入 SQL 用 `Get-Content -Raw | mysql --default-character-set=utf8mb4`  
   （用 `source` 会因中文默认值报 `ERROR 1067`）。
2. **Tomcat 建不了临时目录**：`Unable to create tempDir ... AccessDeniedException`。  
   实测 `%TEMP%`、`C:\Users\Tang\dsh_tmp` 都不可写，**只有工作区目录可写**  
   → `java -Djava.io.tmpdir=<工作区>\jtmp -jar ...`。
3. **Element Plus 控件必须用键盘交互**：`ArrowDown`+`Enter` 选下拉项；日期面板点年份标题→选年→  
   点月份标题→选月→点日期格。直接给 `input.value` 派发 `input` 事件只改显示值、不改组件 model。  
   截图后用 `puppeteer-core`（`executablePath` 指向系统 Chrome）回读控件显示值做自证。

前端 `npx vite --host 127.0.0.1 --port 5173` 时必须**关掉 `open: true`**，否则每次跑脚本弹一次浏览器。

### 陷阱七十七：改了正文却忘了重转预览 PDF —— 目录校验在旧 PDF 上假 PASS（2026-10-09 王寒露任务）

**现象**：交付目录里放着"修改后预览 PDF"。后来补改了批注 19 的正文（并**重建了 docx**），  
却没有重转 PDF。于是预览 PDF 比成稿旧，而更糟的是：

- `fix_toc_pages.py --check` 在**旧 PDF** 上照样 PASS（旧 PDF 自洽）；
- "页数 60" 也一样 —— **页数相同不等于内容相同**，页数与结构指纹都查不出这种漂移；
- 对照成稿抽 PDF 文本才发现：第 32、33 页还是改写前的句子（"若显示新增成功…"）。

**判据（三条都要）**：

1. 预览/测量 PDF 必须与成稿**同一次生成**（时间戳晚于 docx，或由脚本当场转）；
2. 交付前做**文本漂移比对**：从 docx 取若干探针句（本次是批注 19/20 改写的那两句），  
   断言它们出现在 PDF 文本里；只比页数是查不出来的；
3. 任务脚本里固化"预览 PDF 未过期"门禁（`tasks/wanghanlu_20261009.py` 的  
   `预览 PDF 未过期（页数与结构指纹相符）` + 目录不动点）。

### 陷阱七十八：带批注的"核查版"与无批注的"提交版"是两个交付物（2026-10-09 王寒露任务）

用户要求"改好的论文里不要有批注"。**保留批注的核查版不是错误**（老师能逐条对照），  
但必须**同时给出无批注的提交版**，并在交付话术里说清哪个是哪个 —— 本次只给了核查版，  
被用户当场追问"是不是没修改好"。

处置：`work/<学生>/strip_comments.py` 做纯减法（删 `comments.xml`/`commentsExtended.xml`/  
`people.xml` 三个部件 + document.xml 里 75 处批注标记 + rels/Content_Types 里 3 处引用），  
并逐项证明"只少了批注"：段落文本 1564 段逐一相同、其余部件逐字节一致、批注文字在包内彻底消失。  
**注意自检口径**：验收清单第 1、2 项（批注部件与标记为 0）应**只对提交版**断言，  
对核查版会误报失败。

### 陷阱七十九：`docGrid type="lines"` 会让 LibreOffice 分页虚高约 9 页，写进目录就是灾难（2026-10-10 徐康第二轮）

中国模板的每个 sectPr 常带 `<w:docGrid w:type="lines" w:linePitch="312" w:charSpace="0"/>`。  
LibreOffice 会把 1.5 倍行距(18pt)吸附成 3 个网格行(=46.8pt)：徐康 10.10 稿实测  
**直接渲染 27 页，把 `docGrid/@type` 改成 `default` 后 18 页**。

判据与处置：

1. **量分页必须用"测量副本"**（只改 `docGrid/@type`，不动交付文件），脚本见  
   `_task/徐康/make_measure_copy.py`；交付文件里 **不要**改 docGrid（它只影响行网格吸附）。
2. **`docProps/app.xml` 的 `Pages` 不是页数证据**：它是保存时的陈旧元数据，重打包后与基线  
   逐字节相同（本次两稿都是 `Pages=17`/`Words=10704`，而正文差 25 段）。它只能作"同量级旁证"，  
   写成"与 WPS 自报一致"就是循环论证（复核员当场指出这一点）。
3. 目录页码一律按归一后的**实测页**回写，并补 `<w:updateFields w:val="true"/>`。

### 陷阱八十：`os.replace()` 被 WPS/索引句柄挡住时，`Move-Item -Force` 能成功（2026-10-10 徐康第二轮）

`docxlib.save_root()` 写临时文件后 `os.replace(tmp, out)`，本次连续 **15 次重试全 `WinError 5`**；  
而同一时刻 `File.Open(path,'Open','ReadWrite','None')` 独占打开成功 —— 不是文件锁，是  
"目标路径上存在不共享删除的句柄"（WPS 云同步/索引）。重试期间目标文件偶尔已被更新，  
说明 `os.replace` 有时成功、有时只做了一半。

处置：产出脚本写成 `.staging`，交付前单独兜底一句：

```powershell
Move-Item -Path "$p.staging" -Destination $p -Force
```

`[System.IO.File]::Replace($src,$dst,$null)` 在 PowerShell 下报"路径的形式不合法"（第三参不能为 `$null`），  
不要用它。

### 陷阱八十一：补数据类修改的头号风险是"口径误植"，不是编造（2026-10-10 徐康第二轮）

导师要求"补充具体数据"时，最常犯的错是**把上级口径当本级数据**。本次复核员抓到 3 处：  
桐庐县《长安》的"非警务事件分流办结率 98%"原文**不含"分水镇"字样**却被写进以分水镇为主语的  
摘要与正文；"调解成功率 98%"来源是"**自调解体系搭建以来**"却被写成"2024 年"；  
2020 年的"516 个智慧烟感器、300 余只高清监控"被当作现状写进 2025 年数据段。

**规范**：每个数字必须回答三问 —— ①谁的口径（镇/县/派出所辖区）？②哪一年（时点/期间/  
"自……以来"累计）？③"资料来源"段列了吗？表 2-1 的"项目"列**直接写口径前缀**  
（如"桐庐县非警务事件分流办结率"），比在正文里解释省字且不易漏。

### 陷阱八十二："问题章 vs 成因章"重复度要量化，且必须先掩码专有名词（2026-10-10 徐康第二轮）

导师"问题与成因重复"的意见最容易被"换几个词"敷衍。参数化工具：  
`scripts/check_problem_cause_overlap.py`（三项判据：成因性/现象性措辞、两章 LCS、共现 n-gram）。

1. **LCS 必须先掩码《…》书名内容**：规范性文件全称在问题章（现象判定依据）与成因章（制度供给  
   依据）各出现一次是**合法引用**。徐康稿未掩码 LCS=30 字（全部是文件名），掩码后 12→10 字，  
   才是真实重复度。否则指标会逼着作者改掉正确的引用。  
   ⚠️ 但掩码也有代价：掩码后基线稿的 LCS 只有 12 字（"培训以短期集中授课为主，"），  
   单看 LCS **不再足以判 FAIL**。所以脚本对 LCS/共现 n-gram 只给 PASS/WARN、退出码由  
   前两项（成因性/现象性措辞）与文件名称一致性决定；**要抓"整句照抄"必须再叠一条定点短语断言**  
   （本次写在 `_task/徐康/check_revision2.py` 的"重复短语"项里，基线稿因此报 FAIL、改后 0 FAIL）。
2. **共现 n-gram 会被文件名淹没**：改前 25 个 10 字片段里 19 个来自同一文件名，必须  
   `--exclude-substring` 或掩码后再数。
3. **不许用换词降重复度**（复核员明确反对）：正确做法是让**成因章**不再复述现象、改写成纯因果链条。
4. 章节定位要**按样式名排除目录条目**（`toc`/`目录`/`contents`），并用 `--min-chars` 兜底 ——  
   本次第一版按 `startswith('三、')` 命中的是目录里的条目，第二版又把 `st is None`（正文段落）  
   当标题跳过，两章各只剩 46 字，两次都是"静默输出假 PASS"（见陷阱十三）。

### 陷阱八十三：LibreOffice 导 PDF 时「楷体」字形子集化会**零散漏字**——别当成文档坏了（2026-10-15 撖丽娟任务）

参考文献段用**楷体**时，`soffice --convert-to pdf` 出的预览 PDF 会出现**个别汉字整字不显示**  
（如「[1]␣␣␣␣全␣家社协同育人机制:政策内 ␣、现实 ␣ 作路径」），看着像"文档损坏/内容丢失"。  
**同一文档的摘要页用同样的楷体却完全正常**，极容易误判成"我改坏了文献段落"。

三步定性（30 秒出结论，**不要先动交付文件**）：

1. **取 PDF 文本层**：`pypdfium2` 的 `get_textpage().get_text_range()` ——  
   若缺的字**能取到**，说明内容流里有文字、只是没画出字形 → 是渲染问题，不是内容问题。
2. **看 XML 差异**：对比改前/改后同段的 `w:rPr/w:rFonts`。本次两侧**逐字节相同**（都是楷体），  
   唯一差异是文本 → 直接排除"脚本改坏格式"。
3. **交叉验证后端**：把该段字体临时改成**宋体**再转 → 若恢复正常，锁定是该字体；  
   **决定性一步：用 Word COM 转一遍 PDF**（本机装有 MS Word）。Word 正常即可放心交付。

结论口径：这是 **LibreOffice PDF 导出器的字形子集化缺陷，与 docx 无关**。  
交付件**照原样保留楷体**（与校方模板一致），只在说明里提示"要 PDF 请用 Word 另存为 PDF"。

**Word COM 转 PDF（本机可用，且是最权威的收官验证）**

```powershell
$word = New-Object -ComObject Word.Application
$word.Visible = $false; $word.DisplayAlerts = 0
$doc = $word.Documents.Open("绝对路径.docx", $false, $true)   # 第3参 ReadOnly
$doc.SaveAs([ref]"绝对路径.pdf", [ref]17)                      # 17 = wdFormatPDF
$doc.Close(0); $word.Quit()
```

注意：Word 版与 LibreOffice 版**分页不同**（本次 21 页 vs 24 页），  
别拿 Word 的页数去回写目录缓存页码——目录回写仍以 `soffice` 实测为准（见陷阱三十八、四十二）。

### 陷阱八十四：`docxlib.save_docx` 的 `replacements` 是 `{部件名: bytes}` 字典（2026-10-15 撖丽娟任务）

签名 `save_docx(out_path, base_path, replacements, remove=(), drop_comments=False)`。  
误按"传 (源, 目标, root, zip)"调用会报 `TypeError: 'ZipFile' object is not iterable`。正确用法：

```python
docxml = D.etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
reps = {D.DOCUMENT: docxml}
nb, added = D.enable_update_fields(z.read(D.SETTINGS))   # 顺带写 updateFields
if added:
    reps[D.SETTINGS] = nb
D.save_docx(DST, SRC, reps)
```

**连带经验（省一半力气）**：动手前先 dump 目标段落的 `(runs, w:t 数)` 分布。  
本次 13 个目标段落**全部是 1 run / 1 w:t**，于是只需  
`replace_in_texts`（改字）+ `insert_superscript_citation`（插角标）两步，  
完全不必自建 `build_runs`；单 run 段落也让"文本不变量断言"变得极简。

### 陷阱八十五：填空式模板（任务书/申报表）的三个坑（2026-10-16 穆郎任务）

场景：拿学校的**空白任务书模板**，按学生论文填姓名/学号/题目/研究内容/进度计划。  
模板往往还是**上一个学生的**（本次是"蒋登琦 + 图书借阅管理系统"），必须逐字段查残留。

1. **下划线填空要按"半角宽度守恒"配平**：模板封面是 `10空格 + 题目 + 30空格` 的下划线带，  
   汉字按 **2 半角**计宽。换 19 字符新题目（38 半角）后尾部空格须由 30 减到 12，否则下划线带溢出换行。
2. **"内容栏字数"直接决定页数**：本模板 Word 实测 2 页上限 ≈ **247 字**，写 265 字就撑到 3 页。  
   测阈值手法：造「空内容 / 一句话 / 原文长度」三变体，各测 `ComputeStatistics(2)`，一次锁定分界，别猜。
3. **行尾空格的下划线不渲染**：删掉填空处的"示例姓名/职称"后，该处成为行尾连续空格 →  
   LibreOffice 完全不画下划线，换 U+3000 全角空格同样无效（渲染 PNG 字节级一致）。  
   核对原模板可见"示例文字"之后的尾部空格本来也没画出下划线 → 属渲染器行为，不是文档缺陷。

操作要点：只改 `w:t`，用 `replace_run(p, old, new, expect=1)` 精确命中 + `assert` 命中数（天然幂等保护，  
二次运行会直接报错，逼你从原模板 `cp` 重跑）；整段重写用"首 run 承载全文、其余 run 的 `w:t` 清空但不删元素"。  
合并单元格 `rows[0].cells[0]` 与 `cells[1]` 是同一个 `tc`，对 `tc` 取 `w:p` 列表操作，只改一次。  
验收：`testzip()` / 无嵌套 `w:p`、`w:r`（**lxml 的 `iter()` 含自身，嵌套检测必须用 `iterdescendants`**）/  
`w:u` 仍在 / 旧信息零残留（姓名、学号、指导教师、旧题目、旧日期）/ Word COM 页数与原模板一致。

### 陷阱八十六：导师意见与文档事实不符时，先核验再改，并把核验结论写进修改说明（2026-10-17 刘杨第二轮）

意见写"图 5.21 饲料入库数量界面图**无截图**"，实际原稿第 32 页该图截图完整、可正常渲染——  
是导师误判（或看的是别的版本）。若按意见"补图/删图"，反而把对的改错。

处置：①先做"事实核对清单"：正文引用句 → 图片（w:drawing/媒体部件）→ 题注 → 渲染页，逐层留证；  
②按事实改"可改进的部分"：重写图前说明句、题注改为"饲料入库数量填写界面图"，让图文对应更明确；  
③修改说明里写明"经核验该图存在，本轮已理顺图文对应"，不指责、也不假装补过图。

判据：凡意见涉及图/表/数字/引用，先核验并记下证据页；**盲从意见与无视意见一样是交付风险**。

### 陷阱八十七：图片与题注同段——批量改图号前先拆成独立题注段（2026-10-17 刘杨第二轮）

原稿 13 个 `<w:p>` 里同时有 `<w:drawing>` 和图题文字（格式转换遗留）。视觉上正常，但：  
①`check_captions.py` 的"题注段"判定会漏；②批量插图/改图号时题注会跟着图片一起被搬走或丢。

拆法：克隆该段 `pPr` 到新段 → 把**非 drawing 的 run**（及其 `rPr`）搬进新段 → 新段插在图片段之后；  
图片段只留 drawing run。不要用 `set_text()` 整段重写（会连 drawing 一起清掉，见陷阱十）。

判据：拆分后"图片段落 text 不应以 `图X.Y` 开头"；`check_figures.py` 报"图文同段 0 处"。

### 陷阱八十八：批量重写"图前说明句"必须按「图号→段落下标」映射逐图填，不能按段顺延（2026-10-17 刘杨第二轮）

奶牛信息小节 6 张连续图（5.6~5.11）：我把"下一张图"的说明填进了"上一张图"的段落，  
整小节图号**错位一格**。`图片数 == 题注数`、`check_captions.py` 全部 PASS，  
只有把 PDF 逐页看出来才暴露——这是本轮最危险的静默错误。

处置：

1. 先 dump 出 canonical 段落表（段号 + 首句原文），再按"图号 → 该图前一段"的映射逐图改写；
2. 脚本里写 `EXPECT = {段号: 首句片段}`，改写前逐条断言（见陷阱二十八）；
3. 收尾跑 `scripts/check_figures.py`：逐图断言「最近一次正文引用图号 == 该图题注图号」。

判据：**"图片数==题注数"不能证明图文顺序对**。错位一格时所有计数类检查全绿。

### 陷阱八十九：静态纯文本目录（无域、无 hyperlink、无 updateFields）也要手工回写页码（2026-10-17 刘杨第二轮）

目录有四类形态：TOC 域 / 仅 PAGEREF 域 / WPS 超链接 + 纯文本页码 / **纯文本 run**。  
本稿是第四类：`<w:p>` 里 `['', '一、 绪论', '\t', '', '', '1', '']`，页码是 tab 之后的独立数字 run；  
`settings.xml` 里连 `updateFields` 都没有（WPS 保存时丢了），"Word 打开自动刷新"完全不成立。

首轮用"PDF 页面文本 contains 标题"匹配页码 → `系统分析` 被正文里的提及命中，  
`三、系统分析` / `（一）可行性分析` 页码全错到前面几页。

正确判据：

1. 先判目录类型（有无 `PAGEREF` 域、有无 `hyperlink`），再选回写方式；
2. 页码从 PDF **行级**取：剥掉 `一、/（一）/1．/（1）` 前缀后与标题**等值**比较（不能用 contains，  
   见陷阱四十三）；
3. 标题与目录条目都按**文档顺序单指针推进**匹配，避免同名词命中；
4. 回写 tab 后的数字 run，再 `convert` 一次做**不动点校验**（本次 51/51 条一致）。

### 陷阱九十：目录页码回写必须放在所有会改变分页的修改之后（2026-10-17 刘杨第二轮）

本轮摘要超页（关键词被挤到第 II 页）→ 删 2 个空 Normal 段 + 文字微缩 → 摘要回到 I 页，  
全文页数 58→57。若先回写目录再压摘要，51 条页码全部作废。

正确顺序：**内容/图/删段/摘要全部定型 → convert 出终稿 PDF → 回写目录 → 再 convert 复核**。  
判据：回写时所用 PDF 的页数 == 终稿 PDF 页数；页数一变必须重跑回写。  
顺带：摘要页容量是死的，压缩首选取"删标题后/关键词前的空段落"（一个空段就是一行），  
比硬砍正文更可控（见陷阱五十五、九十二）。

### 陷阱九十一：图片里的旧名称是"全文替换"的盲区（2026-10-17 刘杨第二轮）

正文 `grep 奶牛养殖管理系统` 已经 0 处，但图 4.1「系统结构框图」的标题框里还是旧系统名。  
文本层全文替换、`check_balance.py`、`check_captions.py` 都发现不了——图片像素不是文本。

处置：

1. 系统名/日期/账号/单位替换后，把"图内文字"列入检查清单：结构图、流程图、登录页、  
   带顶栏的表格截图（标题栏）、页眉 logo；
2. 必须改图内文字时：量边框（灰度逐行/逐列暗点）→ 白填充 → 同字体同字号重绘 →  
   **整图像素尺寸保持不变**（避免 `wp:extent` 显示比例变化、分页抖动）→ zip 内替换 media → 转 PDF 抽检；
3. 交付说明里写明"图 4.1 标题框已重绘"。

判据：`grep 旧名 == 0` 不能作为"全文一致"的完成依据。

### 陷阱九十二：字段类型与长度自相矛盾是批注之外的硬伤（2026-10-17 刘杨第二轮）

导师只点"头像不要用 longtext 存图片"，实际同一张表还有：`touxiang longtext 50`（longtext 不该带长度）、  
`mima varchar 15`（存不下常见哈希）；表 4.2 `Tupian longtext 500` 同理。

处置：①图片类字段统一 `varchar(200)` 且说明写"图片访问路径"；②密码 `varchar(100)`；  
③手机号等字段长度统一；④`Id/Addtime/Tupian/Zhuyaobingyin` 等大小写混杂的字段名统一小写；  
⑤在修改说明里把"批注外的同类修正"单独列一行。

判据：扫全部数据字典表的"类型/长度"列——`longtext/blob` 带长度、`varchar(<32)` 存密码、  
图片字段不是路径，都是硬伤，不必等批注。

### 陷阱九十三：拆/加三级标题时编号不用手写——复制同级标题段落即可自动递增（2026-10-19 李喜红）

导师意见"把（二）国内研究现状拆成 1．国内 / 2．国外"这类**加同级标题**的需求，做法是：

1. **先确认编号来源**：本类论文 Heading 1/2/3 段落的 XML 里**没有 `w:numPr`**，标题文本只写  
   "研究目的"却显示成"1．研究目的" —— 说明编号挂在 **styles.xml 的 heading 样式定义**上。  
   所以只要 `copy.deepcopy()` 一个已有的同级标题段落 → **删光 `w:r` / `bookmarkStart` / `bookmarkEnd`、  
   只留 `w:pPr`** → 写入新标题文本，"1．""2．"就自动排好。**手写"1．"是错的做法**（会双编号）。
2. **新标题要补 `_Toc` 书签**：目录是 `TOC \o "1-3" \h \z \u`，带 `\h` 需要 bookmark 才有超链接。  
   `bookmarkStart` 的 `w:id` 取 `max(现有 id)+N`（用 `root.iter` 收集去重），`w:name` 用没出现过的名字。
3. 二级标题若原来是"国内…"，要改成"国内外…"再拆，否则上下位标题语义对不上；**改完务必同时看目录**——  
   本次原稿目录里早就有"1．国内…""2．国外…"两条 TOC3 缓存，正文却一个都没有，  
   说明上一轮只更了目录。**目录缓存可能领先正文，不能拿目录反推结构，只能以正文为准。**


### 陷阱九十四：更新目录的最优解是 Word COM 闭环，不是手工回写页码（2026-10-19 李喜红）

加了章节后"目录页码要不要重算"是高频收尾问题。之前靠手工写 TOC 缓存文本 / `soffice` 实测页码，  
**都不稳**（本机 LibreOffice 分页口径与 Word 系统性不同）。本机可用的完整闭环：

```powershell
$src = 'C:\Temp\wbx\paper.docx'          # 必须是纯英文路径
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$d = $w.Documents.Open($src, $false, $false)   # ReadOnly=False
$d.Fields.Update()                             # 重算 TOC / PAGEREF
$d.Repaginate()
Write-Output $d.ComputeStatistics(2)           # Word 口径总页数
$d.Save()                                      # 实测可用
$d.Close($true); $w.Quit()
```

流程：**纯英文副本 → COM 更新域并保存 → 拷回原路径**。目录条目、页码、bookmark 一次到位，  
比任何"按本篇手动估页码"的做法都准；同时取消前人笔记里"Word SaveAs/PDF 在沙箱不可用"的  
旧结论——失败的是部分 `SaveAs2` 重载，`Save()` 与 `ExportAsFixedFormat` 实测都可用。

**坑**：`ExportAsFixedFormat` 第 5 参 `ExportRange` 必须为 `0`（wdExportAllDocument）。  
传 `3`（wdExportFromTo）+ From/To=1 时命令行照样打印"PDF_EXPORTED"、文件也确实生成，  
但 PDF **只有 1 页**。导出后第一件事必须是输出 `pages` 并核对总页数。

### 陷阱九十五：验收报 FAIL 时，先对备份跑同一条命令做反向对照（2026-10-19 李喜红）

任何 `check_*.py` 报 FAIL，不要急着改。先把同一条命令跑在**备份（改前）**&#x4E0A;：

- 输出**逐字相同** → 是这篇论文的**既有问题**（本次 `check_captions` 报"图有题注但正文未引用 2-1…4-4"，  
  实为脚本按"图2-1"匹配、正文写作"图2.1"），与本次修改无关，交付时**保留现状 + 在说明里点出**；
- 备份 FAIL / 改后 PASS → 才是这条检查真正被本次修改完成（"反向自测"要求备份必须 FAIL）。

**两条对照缺一不可**：只看改后 FAIL 会把历史问题算成自己的锅，只看改后 PASS 会漏掉真回归。

### 陷阱九十六：中期/结题报告类模板是"一张表 + 栏目名段"，重建正文段即可，别去动 docGrid（2026-10-20 刘阳中期、2026-10-26 刘阳结题）

场景：开放大学的《中期报告》《结题验收报告》空白模板——整份文档就是  
`p(标题) , tbl(4 行) , p , sectPr`，正文全在 R2 那一格里（`gridSpan` 合并），  
格内是"栏目名段 + 一串空占位段"（结题版 35 段：P0 一、完成情况 / P10 二、存在的问题 / P25 三、结论）。

1. **栏目名文字一个字都别改**（学校固定三栏），做法是 `tc.findall(w:p)` 全删后按  
   `h/b/p` 三类重建；比"逐段替换空段"少一半代码，也不会漏掉多余空段。
2. **行距必须 `spacing line=312 lineRule=exact` + `snapToGrid=0`**（对齐 `docGrid/@linePitch`）。  
   若沿用 `line=360 lineRule=auto`，2600 字会被撑成 6~8 页（见陷阱七十九）。  
   这样设完 **LibreOffice 与 Word 页数一致**（本次都 3 页），不必再做"测量副本"折算。
3. `snapToGrid` 在 `pPr` 里排在 `spacing` **之前**（pStyle→snapToGrid→spacing→ind→jc→rPr），  
   顺序错 Word 直接判文档损坏。
4. 单行格（题目/报告人/报告时间）用"保留原段、清 run、补 `jc=center`、写新 run"，  
   `jc` 必须插在 `pPr/rPr` 之前。
5. **同一学生的报告类任务先比对源论文 md5**：`(2).doc` 与 `(3).doc` 常是同一份文件，  
   md5 相同就直接复用上次的 `论文.docx`/`论文.txt`，省掉一次 Word COM 转换  
   （COM 的 `SaveAs2`/`ExportAsFixedFormat` 在本机有静默崩溃史，能不调就不调）。
6. **"存在的问题"要写论文里真查得到的毛病**，不要写"水平有限、敬请指正"式套话。  
   可核查的来源：测试结果段的自述遗留问题、任务书"其他需要说明的问题"里排除掉的模块、  
   章节与技术栈是否对得上（如系统用 Vue 却保留 JSP 简介）、图注与正文引用的图号是否错位、  
   任务书文档要求列出的章节（致谢）实际有没有写、封面栏目是否留空。  
   |  |  |  
   | --- | --- |  
   数字（图/表/用例/功能/文献条数）一律从正文点数：`grep -oE "[图表][1-7]-[0-9]+" | sort -u`。
7. **PowerShell 侧的路径必须是纯 ASCII**（见铁律 7）：`run.ps1` 传中文绝对路径会被 GBK  
   解码成乱码并报 `Script not found`；先 `cd` 进目录再用相对文件名调用，  
   目视件（PDF/PNG）也先拷到 `Desktop\xx.docx` 这类 ASCII 路径再处理。

可复用脚本：`_task_刘阳/jieti/gen.py`（结题）与 `_task_刘阳/gen.py`（中期），  
换人只需改 `TITLE / REPORTER / REPORT_DATE / BODY`。

### 陷阱九十七：给章标题换 `pStyle` 必须同时补段落级 `numId=0` 抑制，否则渲染成"一、三、结果"（2026-10-26 胡亚玲）

场景：批注说"结果应当是章标题"（#40），做法是改文字 + 套一级标题样式。套完 Word 里变成  
**"一、 三、结果"**——目录里也是。根因：本类文档的"一、/（一）/1．"是**手写进正文**的，  
而标题样式自带多级自动编号；同级章标题靠**段落级**  
`<w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr>` 关掉样式编号。  
只改 `pStyle` 不搬这条抑制，就等于给手写编号又叠了一层自动编号。

1. 做法：`docxlib.copy_numbering_suppression(目标段, 同级正确标题段)`——从同级标题深拷贝 `numPr`。  
   参照段没有 `numPr` 时返回 `False`，必须当 FAIL 处理（说明参照段选错了）。
2. `w:pPr` 子元素顺序是 schema 硬规定：`pStyle → keepNext → keepLines → pageBreakBefore →
   framePr → widowControl → **numPr** → … → snapToGrid → spacing → ind → jc → rPr`；  
   已封装成 `docxlib._PPR_ORDER`，新增子元素一律走 `get_or_add(pPr, tag, _PPR_ORDER)` 或  
   `_ppr_insert_index()`，**不要 append**。
3. **顺带修掉一个库内缺陷**：`docxlib.ensure_pPr()` 以前对缺 `pPr` 的段落是 `append`，  
   会把 `pPr` 放到 `<w:r>` 之后（`w:p` 里 `pPr` 必须是第一个子元素，Word 直接判文档损坏）。  
   现在改为 `p.insert(0, …)`。
4. 判据不是"文本对不对"，而是**渲染后的标题文字**：`一、` 出现两次、或目录与正文同一标题  
   自动编号不一致，就是这条。转 PDF 前查不出来（域没刷新时目录仍是旧缓存）。

### 陷阱九十八：页脚页码放在"自适应宽度"的文本框里，两位数页码会被裁成一位（2026-10-26 胡亚玲）

症状：PDF 里第 10～30 页的页脚只印 `1`、`2`、`3`，与目录页码全部对不上；  
docx 文本层看**完全正常**（域代码、`pgNumType`、分节都没问题），只有渲染出来才发现。

根因：页码 `<w:pict>`/VML 文本框带 `mso-fit-shape-to-text:t` + `<a:spAutoFit/>`，  
框宽按一位数缓存，Word 渲染时不随位数增长。这不是我们改坏的——**先证明它是原稿缺陷**：  
把改前备份单独转一次 PDF，页脚同样残缺（`to_pdf.ps1` 参数化，一条命令即可）。

修法：把页脚里**顶层 `w:p`**（父标签必须是 `w:ftr`，文本框内部那段要跳过）整段重写成  
普通居中 PAGE 域：`pPr(pStyle + jc=center)` + `fldChar begin / instrText ' PAGE ' /
fldChar separate / t '1' / fldChar end`。放在 Word"更新域并另存"**之后**再跑一次  
（Word 会重写域机器件，见陷阱九十九的口径问题）。

配套判据（写进验证清单 47）：逐页读页脚文本，必须等于目录页码序列

|         |                                         |
| ------- | --------------------------------------- |
| \`1 2 3 | 1 2 3 … 30\`；只看"页脚里有 PAGE 域"不够，必须看渲染结果。 |

### 陷阱九十九：Word COM 打开保存过一遍之后，所有计数基线要重测（2026-10-26 胡亚玲）

为了让目录/页码域真正刷新，成稿最后要过一遍 Word（`UpdateFields` + `SaveAs`）。  
这一步会**静默改写文档**：样式号重编号（`3/4/5 → 1/2/3`、`Normal → a`）、  
`updateFields` 被删、相邻同格式 run 合并、`fldChar` 156→87、目录条目新增 `hyperlink` run 0→28。

后果：拿 Word 处理**前**的基线去验收 Word 处理**后**的文件，会报一堆假 FAIL。  
做法：Word 另存之后立刻用同一套脚本对**成稿**重测一遍并覆盖基线数字  
（本次落地成任务内的 `post_word.py`：重测 → 补 `updateFields` → 重写页脚 → 重新打包），  
交付前的 `verify_revision.py`/`check_toc.py` 都只针对最终文件跑。

### 陷阱一百：没有 pywin32 时，用 PowerShell 驱动 Word 出 PDF；两处调用写法必须照抄（2026-10-26 胡亚玲）

本机 `pip install pywin32` 无网络会卡到超时，Word 自动化只剩 PowerShell。可用的最小闭环：

```powershell
$d = $word.Documents.Open($doc, $false, $false)
$d.ExportAsFixedFormat([string]$pdf, [int]17, [bool]$false, [int]0, [int]0)
$d.Close($false); $word.Quit()
```

1. `ExportAsFixedFormat` 的实参**必须显式转型**（`[string]/[int]/[bool]`）。  
   直接传 PowerShell 的弱类型值会**静默挂住**（本次表现：命令不返回、WINWORD 残留）。
2. 调用方式：`powershell.exe -NoProfile -ExecutionPolicy Bypass -File <ASCII路径.ps1>`。  
   在本机 Bash 工具里用 `cmd ///c "powershell …"` 会**只打印 cmd banner 就退出码 0**，  
   脚本一个字都没执行——别把这种"成功"当成跑过了。
3. 内联 PowerShell 里的 `$var` 会被 bash 吃掉（`"$p = Get-Process"` 变成空串），  
   查进程用 `tasklist //FI "IMAGENAME eq WINWORD.EXE"`，或把命令写进 `.ps1` 文件。
4. `.ps1` 里所有路径必须是**纯 ASCII**（铁律 7）：先 `Copy-Item` 到 `$env:TEMP\hyl_word\`  
   再处理，PDF 也先落在那里，最后 `Copy-Item` 回中文名交付路径。
5. 页数用 `$d.ComputeStatistics(2)` 打出来，跟 `docProps/app.xml` 的 `<Pages>` 互为交叉验证。
6. PDF 读不了就自己渲染：本机没有 poppler（`pdftoppm` 缺失，`Read` 打不开 PDF），  
   用 `pymupdf`：`fitz.open(p)[i].get_pixmap(dpi=100).save('png/pNN.png')`，  
   页脚文本用 `page.get_text('words')` 取（按 y 坐标筛页脚带）。

### 陷阱一百零一：批注落点段落 ≠ 意见针对的段落，漏改只有"逐条覆盖率自检"能抓（2026-10-26 胡亚玲，抓到 #3）

本轮 131 条批注里有 8 条锚点落在**原创性声明页**（p18）或**附录表头**（p704），  
意见内容针对的却是摘要、致谢、问卷条目——改完正文后，这些批注的 `para_start` 上  
**没有任何编辑动作**。人工写《修改说明》时极易把这种"锚点空洞"当成已处理，  
#3「不以赢→营利」就是这么漏掉的，事后靠自动对照才发现。

固化后的做法（两条命令）：

```
python dump_comments.py 论文_reviewed_备份.docx --out comments.json
python check_comment_coverage.py --reviewed 论文_reviewed_备份.docx \
    --log edits_log.json --heading-styles 3,4,5 --note notes.json --markdown 对照表.md
```

- 编辑引擎每做一处改动就往 `OK` 里记一条 `sub p85 结果章标题`，  
  跑完用 `re.match(r'(\w+) p(\d+) ?(.*)')` 导出成 `edits_log.json`（pid 与批注同口径：  
  对原稿 `iter(w:p)` 从 0 计数，**含表格单元格段落**）。
- 判据：批注的 `para_start..para_end` 区间内**没有**编辑记录，且 `notes.json` 里也没有  
  该 id 的书面结论 → 报 FAIL 退出 1。**必须给每条这样的批注写结论**  
  （"落点在声明页、意见针对摘要、已改在 p31"或"经核对原稿数字正确，未改动"），  
  写完再跑一次才算过。
- 同一份 `--note` 直接生成《修改说明》附录的 131 行对照表（`#／落点／批注要点／本次处理`），  
  不用再手写第二遍；`--exclude` 留给教师总评语这类"本就不需要编辑动作"的批注。

### 陷阱一百零二：意见来源是"录音"时，先建离线转写链路，转写文本必须校正后才是意见（2026-10-28 邹卫星）

导师不写批注、直接打电话说改法，是本技能第一次遇到的意见来源（微信语音/通话 mp3）。  
**本机没有任何现成 ASR 工具**，链路要自己搭，实测事实如下：

- `faster-whisper` 全部版本 `Requires-Python >=3.8`，本机 `python` 是 3.7.9 → **必须另装 3.11**。  
  走 `F:\devtools\asr\py311e`：huaweicloud 的 `python-3.11.9-embed-amd64.zip`（11MB，4MB/s）
  - `bootstrap.pypa.io/get-pip.py` + `-i pypi.tuna.tsinghua.edu.cn`，  
    并把 `python311._pth` 改成含 `Lib\site-packages` 与 `import site` 两行才能装上/用到包。
- **官方 `.exe` 图形安装器 `/quiet` 会卡死**：本机两次停在日志 `Detect complete, result: 0x0`  
  之后无进展（2 分钟不动），`taskkill` 后改走 embed zip 路线，5 分钟可用。别浪费时间等它。
- 模型走 **`hf-mirror.com`**（`huggingface.co` 实测不通）：`Systran/faster-whisper-medium`  
  四个文件 `config.json/model.bin/tokenizer.json/vocabulary.txt`，实测 2.4–23MB/s。  
  medium + `compute_type="int8"` + 8 线程 ≈ **1.7× 实时**（25 秒音频 14.5 秒），  
  4 分半的通话两三分钟出稿；`cpu_threads=16` 与别的 python 进程抢核会成倍变慢。
- **转写文本不能直接当意见用**：同音词随机出错，实测同一句两次分别听成  
  "谴谈/浅谈"、"诺课题目/录文题目"（应为**课题**题目）、"天晚录"（应为**填录了**）、  
  "一夜五毛"（应为**一页五毛**）。涉及题名字、数字、时间的句子要回听原音频确认。
- 录音里**大部分话与论文无关**（评审表、实习报告、打印社、交稿时间）。  
  《修改说明》要分成"论文改法"与"学生待办"两类写，只挑改稿的会漏掉导师真正催的事。
- 只改 run 文本（改题目、改日期这类）时的三层自查，缺一层都不算验过：  
  ① 逐段比对——段落数不变、变化段数 = 预期、对"意外改动第 N 段"下断言；  
  ② zip 部件比对——部件数一一对应、**只有 `word/document.xml` 变化**（证明样式/页眉/图片未动）；  
  ③ Word COM 导出 PDF + 渲染封面页目视（见陷阱一百），文字对不等于版式对。
- 导师说"排版那样就行"→ **一律不动**，并把②的部件级比对结果写进《修改说明》当证据。
- 封面缺项（分部/学习中心/入学时间/学号）：**先全盘检索再决定留不留空**。  
  本次扫 3872 个 xlsx/docx/doc/csv/txt（含渠道表 `26秋途本教育.xlsx`），确认学号列本身为空，  
  才在成稿里保持空白并在说明中列为"待学生提供"——**绝不编造学籍号**（陷阱七同款纪律）。

### 陷阱一百零三：`Fields.Update()` 会把书签缺失的 REF 域刷成"错误!未找到引用源。"（2026-10-29 任建蒙，首次刷新即中）

- 原稿正文的 `[1][2][3]` 不是普通上标，是 4 个 `REF _Ref16570 \w \h \* MERGEFORMAT` 域的**缓存结果**；  
  书签 `_Ref16570/_Ref16587/_Ref16603/_Ref16858` 在文档里根本不存在。Word 打开时照旧显示 `[1]`，  
  `doc.Fields.Update()` 后立刻变成 `错误!未找到引用源。。`（句号前多出一截），共 4 处（含 1 处空结果）。
- **判据**：更新域后全文 `grep` `错误!未找到引用源` / `Error! Reference source not found`，必须为 0。  
  改前改后 `get_text()` 相同不算证据——域结果文本会变，缓存值和真值长得一模一样。
- **处置**：剥掉域结构（`w:fldChar`/`w:instrText`），只留结果 run（上标格式随 run 的 rPr 天然保留）；  
  空结果的域连 run 一起删。本次处理后 4 段与原稿逐字相等，`[1][2][3]` 仍是上标且在句号前。
- **顺序**：`verify_revision.py` 要求 settings.xml 带 `updateFields`；一旦开启，学生打开文档就会全量刷域。  
  所以必须**先固化坏域，再写 updateFields**，反过来就是"交付即报错"。写完后再重开一次验证。
- 以后若用 `REF` 域做交叉引用，必须同时建书签；否则就是同一颗雷。

### 陷阱一百零四：目录页码要"更新→保存→重开"做不动点校验（2026-10-29 任建蒙）

- 现象：`Fields.Update()` + `TOC.Update()` + `Repaginate()` 之后 `Information(1)` 读到  
  "三、系统分析=7、四、系统设计=12"，保存导出的 PDF 页脚却是 6、11，目录比正文多 1 页。  
  根因是**保存动作本身会再排一次版**（本次是表4-1题注/表体加 keepNext 后版式回缩），  
  TOC 缓存停在保存前的分页。
- **判据**：更新目录 → 保存 → **关闭再打开** → 逐条比对 TOC 缓存页码与各标题 `Range.Information(1)`；  
  0 差异才算收敛。不要在同一会话里"更新完就量"，也不要用 Word 状态栏页数代替逐条核对。
- **处置**：写成循环——打开 → 比对 → 不一致则 `Repaginate`+`TOC.Update`+`Save` → 关闭，  
  最多 4 轮；收敛后在同一会话 `ExportAsFixedFormat` 导 PDF，再用 fitz 抽页脚页码抽检。  
  本次第 1 次重开即 49/49 条一致，PDF 抽检 6/11/17/34/36 全对。
- **样式号会变**：WPS 生成的目录样式是 17/19/13，Word 更新后改成内置 `TOC1/TOC2/TOC3`。  
  用 pStyle 过滤目录的脚本（diff、check_toc）必须同时认两套，否则目录段会被当成正文。

### 陷阱一百零五：克隆现有表新增数据库表——题注/表体同页，paraId 必须去重（2026-10-29 任建蒙）

- 新增 `表4-5 借阅记录表` 不要用 `new_three_line_table()` 重建：本文既有数据库表是 WPS 的 21 号表样式、  
  单元格左右边线 `nil`、表宽 4995pct，重建必然"看着像、量着不一样"。正确做法是  
  `deepcopy` 最近的一张表 + 题注段，只改单元格文字，版式逐字节一致。题注克隆后改文字即可（陷阱四十四）。
- 复制的 `w:p`/`w:tr` 带 `w14:paraId`/`w14:textId`，必须递归删除，否则重复 ID；  
  本次 40+ 个复制节点清完 `dups=0`。
- 表体每行 `trPr` 首位加 `<w:cantSplit/>`，除末行外所有单元格段落加 `<w:keepNext/>`，  
  题注段 `keepNext=1`。否则 11 行的表在页底只留 2 行、续页没有表头（本次首版实际发生）。  
  原稿 表4-1 题注与表体本来就分居两页，统一处理后 6 张表全部整表落页。
- 新增表后的核对：`expectTables` 行数、`tblGrid`/`tcW` 总宽与既有表一致、题注编号顺延  
  （管理员表 4-5→4-6），全文 grep 旧编号 0 处；再转 PDF 目视表头/三线/题注同页。


### 陷阱一百零六：Word 刷域必须放进链路里跑，task.json 要按"Word 另存版"重新基线（2026-11-03 李小康）

- **踩坑现场**：手工分步执行时把"复制成品到临时目录"这步写错了顺序，Word 刷的是临时副本，  
  成品仍是刷域前的版本；随后 verify 报"样式号 2 变 1、fldChar 111 变 57、上标少一个"，  
  看着像改坏了，其实**验收对象根本不是 Word 另存后的那份文件**。
- **Word 另存一定会动的东西**（本环境实测）：自定义 styleId 重映射（`2/3/7/8` → `1/2/TOC1/TOC2`）、  
  `updateFields` 执行完即从 settings.xml 消失、正文 run 的 `rFonts/sz` 被收回 Normal 样式、  
  相邻同格式上标 run 合并（`[2]`+`[3]` → 一条 run 文本 `[2][3]`）、TOC 由 hyperlink+PAGEREF  
  改写成纯 PAGEREF 域（fldChar 111→57、instrText 37→55）、`_GoBack` 书签被删（19→18）。
- **固化做法**：把 `build → Word 两轮刷域（比对两轮 TOC 文本必须逐字相等）→ word_post_fix → verify
  → check_comment_coverage → check_balance → 反向自测 → 导 PDF` 写成一个链路脚本  
  （本次为 `_task_李小康/run_chain.py`），**不要在 shell 里手工 cp**；  
  task.json 的 `refHeadingStyle / headingStyles / formatChecks.paragraphs[].styleId /
  tocStyles / docCounts / sections.expected` 全部在 Word 另存之后重新生成，不要在构建前写死。
- **判据**：两轮目录文本相等、`BROKEN_FIELDS=0`、`word_post_fix` 后上标数回到 14 且  
  `check_nested_runs=0`、改前备份用同一份 task.json 必须 FAIL（本次 15 项）。

### 陷阱一百零七：验收只看 run 级属性，会把"写在样式里"的标题判成缺陷（2026-11-03 李小康）

- 现象：`格式: 一级标题 -- eastAsia 期望黑体 实际None; sz 期望36 实际None`，  
  而 styles.xml 里 heading 1 明明白白是黑体 36 半磅。文档没错，是 `para_attrs` 只读段落直接格式  
  与**第一个 run 的 rPr**，Word 另存后正文 run 不再写 `rFonts`，属性全部来自样式链。
- **已修进脚本**（不要再靠"删掉这条检查"绕过）：`docxlib.read_style_attrs(z)` 按 `basedOn` 链  
  解析出每个样式的 `sz/eastAsia/ascii/line/lineRule/before/after/firstLine/firstLineChars/jc/bold`；  
  `verify_revision.py` 的 `para_attrs` 与 fontChecks 都在 run 级取不到时回落到样式链，  
  **没有 `pStyle` 的段回落默认样式（Normal）**——Word 另存版里 104/141 段都没有 pStyle。
- **纪律**：FAIL 先分"文档缺陷 / 检查器口径"两类（见验证清单 31）；修完口径必须拿改前备份  
  反向自测，确认没把真问题一起放过。

### 陷阱一百零八：文献核查要覆盖全部条目，导师只点"档次低"不等于其余都真实（2026-11-03 李小康）

- 导师批注只要求替换 2 条（参花(上)、今古文创）。全量核查 14 条后发现**另外 3 条查无实据**：  
  ①"闻澳《就〈城南旧事〉看中国当代小说叙事策略的新变》最小说 2024(2): 8-10"——《最小说》  
  2016 年底出最后一期、2018 年 4 月后不再定期出刊，该期号不可能存在；②"田逸、郭玉真  
  （东南传播 2024(5): 56-59）"知网/维普/万方零痕迹；③"沈颖祺（中原文学 2025(11)）"零痕迹。
- **处置**：停刊或检索不到 = 删除并换成可核实条目（本次换成何卫青·四川大学学报官网核实、  
  杨义《中国叙事学》·商务印书馆书目页核实 ISBN、高杨旭·辽宁大学馆藏+知网详情页），  
  《修改说明》里单列"导师未点名但查无实据"一节，别混在"按批注替换"里。
- **导师给的示例本身也可能是错的**：本批里"文化生活出版社"是猜测（实为 1960 年台中光启出版社，  
  文星作者页书目 + 两篇论文交叉印证），"2024, 12(4)"里的卷号是凭空加的  
  （《深圳社会科学》双月刊，官方目次只用"年第X期（总第XX期）"，全刊无卷号）。  
  **按核实结果写，并在说明里给出依据**（见验证清单 46）。
- 页码两处冲突时（同一篇《青年文学家》论文，一处给 102-104、刊物目录页给 125-127）  
  取**刊物自己的目录页**为准，并在说明里写明取信依据；核不到的页码（樊志斌 120-129）  
  保留原值但列入"学生待办"，不编造。

### 陷阱一百零九：Word 另存会整体重映射 styleId，样式号基线必须在刷域之后重取（2026-11-04 李小康终稿）

- 同一份稿子，Word 保存前 `styles.xml` 是 `1=Normal, 2=heading 1, 3=heading 2, 7=toc 1`；  
  Word 刷域另存后变成 `a=Normal, 1=heading 1, 2=heading 2, TOC1=toc 1`。  
  照改前的样式号写 `task.json`（`refHeadingStyle`、`formatChecks.paragraphs[].styleId`、  
  `headingStyles`、`tocStyles`）会报两类**假 FAIL**：「参考文献标题样式 期望 2 实际 1」  
  「格式段存在：一级标题——未找到包含 '一、绪论' 的段落」。
- **处置**：链路顺序固定为「build → Word 刷域两轮 → post 处理 → 重新 inspect 生成 task.json  
  样式号 → verify」。样式号一律从**最终交付文件**里读，不要沿用改前基线，也不要在 build 脚本里  
  写死 `'2'`/`'3'` 这类常量做判断（本次 build 阶段用 2/3 判空标题段是对的，因为那时还没过 Word；  
  但 verify 配置必须换口径）。

### 陷阱一百一十：批注说"核对原文"不等于照批注给的替代词改，先查原文再定改法（2026-11-04 李小康终稿）

- 导师批注：「原著中父亲的状态是虚弱或沉默，若原文无此描写，请把'带着笑'改为'虚弱地询问'或'沉默'」。  
  实测原文是"昨天我去看爸爸，他的喉咙肿胀着，声音是低哑的"＋"爸爸哑着嗓子，拉起我的手笑笑说：  
  '我怎么能够去？'"——**笑确有出处**，替代词改了反而制造新的事实错误。
- **处置**：把原句照引进正文（虚弱与笑并列），论点落点不动；同段顺带改掉真正站不住的绝对化表述  
  （"连一次直接的陈述都没有"→"正面写出的只有病，死始终没有进入叙述"）。核对时还查出两处  
  与原文不符的细节：①"英子也没有追问"（原文"我忽然着急起来，大声喊着说：'你说什么？老高'"）；  
  ②"车子雇好了…放进抽屉"次序与原著相反，直接删掉该细节。**批注里给的示例措辞是建议，不是事实结论**。
- 交付说明里要写清"按通行文本核对，纸本页码请学生复核后补'（参见第 X 页）'"，不要把没核到的页码写进论文。

### 陷阱一百一十一：评审表"毕业论文简介"是固定行高单元格，多余空段会把签名行整行推到下一页（2026-11-04 李小康评审表）

- 该单元格 `trHeight val=12468 hRule=atLeast`（约 22 厘米），原表留了 17 个空段。往空段里填完  
  3 段正文后，剩余空段仍占行，"学生（签名）"被顶到下一页，形成只有一行签名的孤页。
- **处置**：填完后按内容行数删掉多余空段，只留 6 个作签名前留白（参照同批已填写样例：该单元格  
  共 15 段），再导 PDF 确认页数与空白原表一致（本表 5 页，末页只有域残留的空行，属原表自带）。
- 顺手要查的表内硬伤：`指导教师评语` 单元格里"初评成绩：初评成绩："重复标签，删一份；  
  封面题目/学号/姓名/专业/指导教师一般已由导师填好，动手前先 dump 一遍确认哪些格子真空着。


### 陷阱一百一十二：目录是 TOC+PAGEREF 域，"看起来像纯文本"（2026-12-03 张翰灀任务）

`get_text()` 会把域的缓存结果和标题拼在一起（"一、绪论1"），很容易误判成"标题后面写着页码的纯文本"。用 `set_text` 或整段 `replace_in_texts` 改页码，会把页码写成死文字、清空 PAGEREF 的 `w:t`；用户一按 F9，目录就变成"一、绪论1 1"双页码。

判据：段落 style 是 `toc 1/toc 2`，且段内有 `instrText` 含 `TOC`/`HYPERLINK`/`PAGEREF`、有 `fldChar begin/separate/end`。

处置：只改 PAGEREF 域 `separate` 之后那条 `w:t`，标题 run 不动；改完断言 `get_text(p) == 标题 + 新页码`。本次 33 条按此回写，`check_toc.py` PASS。**不要开 `updateFields`**：Word 打开时会重建 TOC，把 `toc 1/2`（styleId 8/9）换成内置 `TOC1/TOC2` 并丢掉 `spacing line=360`，1.5 倍行距就没了；页码已用 Word 实测写入缓存时，宁可不开，并在《修改说明》写明取舍。

### 陷阱一百一十三：Word COM 无法打开中文路径的 docx（2026-12-03 张翰灀任务）

`$w.Documents.Open('F:\论文修改\_task\张翰灀\x.docx')` 报"很抱歉，我们不能打开这个文件"；同一文件复制到 `C:\Users\<用户>\AppData\Local\Temp\qwenwork\x.docx` 即正常。凡用 Word COM 量分页、刷域、导 PDF，先把 docx 复制到纯 ASCII 临时目录，产物再拷回工作区。另：`task.json` 的 `docCounts` 键是字面量，`<w:fldChar>` 实际带属性，键要写成 `"<w:fldChar "`（带空格）；PowerShell 5.1 的 `Set-Content -Encoding UTF8` 会写 BOM，`json.load` 会报错，改完用 Python 以 utf-8 无 BOM 重写。

### 陷阱一百一十四：批注被剥离的稿子会让覆盖率自检"空跑 PASS"（2026-12-04，修复本技能自身缺陷）

**现象**：拿一份文件名叫"按批注修改稿"的 docx 跑 `check_comment_coverage.py`，它打印
「批注 0 条 / 编辑动作 0 处」+「每条批注都有编辑动作 —— [PASS]」，退出码 0。
分母为 0 时，"每条批注都有编辑动作"在逻辑上恒真，于是**最需要拦的漏改场景反而最容易被放行**。

**根因**：脚本把"提取不到批注"和"批注全被覆盖"当成同一件事。而 `word/comments.xml` 一旦被剥离
（学生交的"已修改/终稿"、或用 `strip_comments.py` 处理过的提交版，都常见），
`dump_comments.extract()` 返回空列表，循环体一次都不执行，`unaddressed` 必为空。

**判据**：`comments == []`。此时任何覆盖率结论都无效，无论编辑台账有多少条动作。

**处置（已固化到脚本）**：`check_comment_coverage.py` 现在在 0 条批注时**硬失败退出 1**，
并打印 `comments 部件 N 个 / 正文 commentRangeStart M 处` 帮你区分是"真没批注"还是"批注被剥离"；
只有 `--allow-empty` 显式确认才放行，且放行后**不再打印 [PASS]**，改印
「无批注可核对 —— 未验证覆盖率（不是 PASS，不要据此宣称已逐条覆盖）」。

**通用形态**：凡是"逐项覆盖率"类检查，分母都必须断言 > 0。这是 `delivery-no-pseudoblock`
D8 闸门存在的理由——空跑的绿比红灯更危险，因为它看起来像通过。

**顺带记一条排查路径**：文件名含"已修改/修改稿/终稿"的 docx，动手前先用
`unzip -l x.docx | grep word/comments.xml` 确认批注还在；不在就去找 `_reviewed`/`_备份` 那份。

## 验证清单

用 `verify_revision.py --config task.json` 或 `inspect_docx.py` 的 JSON 做字节级核对：

1. 批注相关部件（comments/commentsExtended/people.xml 等）为 0
2. document.xml 中批注标记（commentRangeStart/End、commentReference）为 0
3. sectPr 数量与 pgNumType（前缀节 upperRoman start=1，正文节 decimal start=1）
4. settings.xml 含 updateFields
5. 参考文献条数与首条/末条
6. 上标引用：上标 run 数、编号集合覆盖 1..N、空文本上标数为 0
7. 关键表格存在性与行数
8. 替换图字节数等于新图
9. 致谢等特殊字体（rFonts eastAsia）
10. 标题不加粗（`requireHeadingsNotBold`）
11. `docCounts` 结构不变量：`<w:drawing>` / `<w:bookmarkStart>` / `<w:bookmarkEnd>` / `<w:fldChar>`  
    计数与基线完全一致（见陷阱十）
12. 图表编号自查：`check_captions.py`——图题注数 == `w:drawing` 数（可用 `--allow-uncaptioned N`  
    豁免封面/页眉/签名图）、无重复号、无"有引无注 / 有注无引"
13. 目录与正文逐项核对：`check_toc.py` 剥掉自动编号与缓存页码后做**双向差集**，  
    两边都为空才算一致；新增小节用 `--expect-missing` 白名单（见陷阱十四、十五）
14. **段落级格式**：`formatChecks.paragraphs` 逐类核对 `line/lineRule/before/after/firstLine/jc/
    eastAsia/ascii/sz` 与学校规范一致（见陷阱十二、十三）
15. **上标字体**：角标 run 的 `rFonts eastAsia` 必须是规范要求的字体（本次要求宋体）
16. **角标位置（新增，2026-10-05）**：逐个角标核对"前一个字符不是标点、后一个字符是标点"，  
    即 `……实词[n]。`。判据要按展平序列取前后字符，**不能用 `find('')`**（见"docx 操作约定"）。  
    只检查"上标编号覆盖 1..N"是**查不出**这个问题的——本次产物编号完全正确，位置却全在句号之后。
17. **反向自测**：同一份 task.json 对**改前的备份**必须报 FAIL。改前备份 FAIL 20 项、  
    产物 0 项 FAIL —— 这才是"检查有区分度"的证据。写进流水线脚本自动执行
18. **目录缓存页码（新增，2026-10-05）**：正文扩写后必须"转 PDF 实测分页 → 回写  
    `PAGEREF` 缓存页码 → 再转 PDF 做**不动点校验**（须 0 条待更新）"。  
    只写 `updateFields` 不够：LibreOffice 导出的 PDF 里仍是旧页码（见陷阱四十二）。
19. **内容载体计数要分清"不变量"与"合法增长量"（新增，2026-10-05）**：  
    `drawing/pict/bookmarkStart/bookmarkEnd/fldChar/instrText/sectPr/hyperlink/tbl/p` 必须逐项不变；  
    `r`/`t` 按"基线 + 追加次数"核对（见陷阱四十一）。
20. **媒体部件要 sha256 逐字节比对（新增，2026-10-05）**：体积骤降不等于掉图，  
    `file_size` 只证明声明长度（见陷阱四十四）。
21. **批注落点逐条核对（新增，2026-10-06）**：把每条批注的 `commentRangeStart..commentRangeEnd`  
    原文打印出来，核对我插入的脚注/上标是否落在**那句话**上。**脚注总数正确 ≠ 落点正确**：  
    本次被用户截图退回就是因为 4 条新脚注插到了语义相近的别的段落（见陷阱四十五）。
22. **脚注渲染位置必须看 PDF（新增，2026-10-06）**：检查两件事——  
    (a) `footnotes.xml` 的内容脚注顺序 == 文档引用顺序、id 连续为 `0..N-1`；  
    (b) 转 PDF，确认每条新脚注出现在**它被引用的那一页**。  
    只看 docx 里 `w:footnoteReference` 的落点会漏判：渲染器按定义顺序编号，  
    定义顺序不对时脚注会被整片挪到文末（见陷阱四十六）。
23. **包完整性（新增，2026-10-06）**：删除部件后必须同步删 Override；  
    新头部/页脚部件必须真的写进 zip。一行核查：`[p for p in Override if p.lstrip('/') not in z.namelist()]` 为空、  
    且 `z.namelist()` 里每个 xml 部件都有对应 Override（见陷阱四十七）。
24. **开题报告/任务书：改完要证明"只有目标行变了"（新增，2026-10-06）**：  
    正文全在一张表里，段落序号会随插入整体位移，所以"改了哪一段"必须靠**逐段等值比对**证明：  
    `A[0:k] == B[0:k]`、目标区间之后的尾部逐段相等；段级 diff 的 `equal` 段不可信 ——  
    **difflib 会把尾部一大段未改动内容整体并进 `replace` 块**（本次 src[42:67] 与 new[66:91]  
    逐字相同却被并入），必须另做一次尾部比对。另查：`tr/tc` 数不变、  
    `drawing/bookmarkStart/bookmarkEnd/fldChar` 全为 0、重建单元格内无嵌套 `w:r`、  
    参考文献条数不变。渲染行距用 `pypdfium2` 的 `textpage.get_rect()` 逐行量，  
    新增段落与原有正文**行距必须一致**（见陷阱五十三）。
25. **交付前自查（新增，2026-10-07）**：`check_balance.py <docx> --start 摘要` 一次给出  
    ①各章字数与最大/最小比（导师说"注意各章节字数均衡"时唯一可量化的判据）；  
    ②ASCII 直引号与半角标点后接汉字（脚本手写中文段落的老坑）；  
    ③上标编号首次出现顺序是否 = 1..N 且连续、有无空上标；  
    ④文后参考文献 `[1]..[N]` 是否连续、是否与正文引用编号集合一致。  
    字数失衡默认只作提示（`--strict-balance` 才判失败）：不同模板的章标题样式常混入  
    声明页/封面等伪标题（陷阱十三），硬判会误报。
26. **新增表格后要看渲染（新增，2026-10-07）**：三线表用 `pypdfium2` 渲染目标页目视确认  
    "只有三条横线"，并检查长标签没有"一个字换行"（列宽不足的典型症状）；  
    同时 `check_captions.py` 必须仍为 0 问题（题注唯一 + 正文已引用）。
27. **摘要必须与关键词同页（新增，2026-10-07）**：摘要改写后转 PDF 逐行核对，  
    判据是"关键词行与摘要标题同页、下一页首行是正文页脚 1"（见陷阱五十五）。  
    只看字数不看行数，会做出"第 II 页只有一行关键词"的废页。
28. **两种渲染后端互为交叉验证（新增，2026-10-07）**：内置 `libreoffice-kit` 与系统  
    `soffice.com` 同为 LibreOffice 26.8，实测分页完全一致。目录缓存页码写回后，  
    用**另一个后端**再转一次 PDF 并跑 `fix_toc_pages.py --check`，两次都要 0 条不一致  
    （见陷阱五十四）。  
    |  |  |  
    | --- | --- |
29. **更新域后的错误串必须为 0（新增，2026-10-29）**：`grep -c "错误!未找到引用源\|Error! Reference source not found"`  
    必须为 0。原稿里带缓存结果的 `REF` 域（书签已丢）平时看不出来，`Fields.Update()` 一刷就爆  
    （见陷阱一百零三）。
30. **目录页码做“重开文档”的不动点校验（新增，2026-10-29）**：更新目录→保存→关闭重开，  
    逐条比对 TOC 缓存页码与标题 `Range.Information(1)`，0 差异再导 PDF；同一会话里量完就交付会撞上  
    “保存后再排版”（见陷阱一百零四）。
31. **新增/修改数据库表的体量检查（新增，2026-10-29）**：题注与表体同页、整表不跨页  
    （`cantSplit` + 单元格 `keepNext`）、行数与设计一致、题注编号顺延且全文旧编号 0 处  
    （见陷阱一百零五）。
32. **WPS 型目录（超链接 + 纯文本页码）用 `fix_toc_entries.py`（新增，2026-10-08）**：  
    `--check` 报差异、`--write` 回写后再转 PDF 复核必须 0 条不一致；页码取**页脚标签**而非物理页序  
    （见陷阱六十一）。
33. **转换产物的"错误文字"要用原 `.doc` 对照（新增，2026-10-08）**：交付前页脚/正文里若出现  
    `Error: Reference source not found`，先拿补零后的 `.doc` 转 PDF 对照，证明是转换把死域渲染成了文字，  
    删死域即可，别改分节页码（见陷阱五十八）。
34. **检查器的 FAIL 要分成"文档缺陷 / 检查器口径"两类（新增，2026-10-08）**：  
    口径问题当场修脚本并**对改前备份反向自测**，确认没把真问题一起放过（见陷阱六十）。
35. **插图验收必须量化"页面实际字号"（新增，2026-10-08）**：绘图脚本打印每张图的  
    `页面字号 = 图片内字号 × 显示宽度 ÷ 图片像素宽`，低于 7.5pt 报警；同时目视抽查  
    最密的 2—3 张（见陷阱六十四、六十五）。**"渲染出来看着还行"不能作为插图交付依据。**
36. **VML 文档的图片计数（新增，2026-10-08）**：`check_captions.py` 现已同时统计  
    `w:drawing` 与 `v:imagedata`；若仍报"图片 0"，先确认图片是不是第三种载体（见陷阱六十三）。
37. **插图与题注同页（新增，2026-10-08；2026-10-15 扩充到表）**：所有含图片的段落都要有 `keepNext`；  
    **表**则相反 —— 给**表题注段落**加 `keepNext`（题注在表前），并给每行加 `cantSplit`；  
    图与题注同段（图 5-14 那种）要跳过。转 PDF 后逐张逐表核对题注紧跟其图/表（见陷阱六十六）。
38. **改前先跑一遍检查器拿基线（新增，2026-10-08）**：直引号、字数均衡、章节字数这类  
    "全文字数级"指标，**原稿本身就超标是常态**；先记录基线数值，改后用**增量**判断有没有引入新问题  
    （见陷阱六十九）。
39. **目录页码回写前必须"标定渲染口径"（新增，2026-10-09）**：拿 LibreOffice 的分页直接回写会整体偏大。  
    先读 `docProps/app.xml` 的 `<Pages>`，再确认外部渲染器能在**原稿**上复现学生自己的缓存目录页码；  
    复现不了就在测量副本上把正文行距钉成 468 twips（`lineRule="exact"`）标定一次，标定通过才量修改稿。  
    钉行距的副本只用于测量，交付件必须是原始 `lineRule="auto"`（见陷阱七十二）。  
    **"不动点校验 PASS" 只证明自洽，不证明它对 Word 成立**——这一点必须单独验证。
40. **目录回写的覆盖率必须自检（新增，2026-10-09）**：`fix_toc_pages.py --toc-styles auto --check`，  
    并要求输出里出现 `覆盖率自检: 目录条目 N / PAGEREF 段落 N —— 完整`。  
    只看"待更新 0 条 → PASS"会被样式集合选错骗过：王寒露稿默认样式只选中 9/58 条，照样报 PASS  
    （见陷阱七十三）。分母含表格内段落。
41. **孤立批注引用的处置（新增，2026-10-09）**：批注没有 `commentRangeStart/End`、  
    只剩 `commentReference` 时，锚点段 = 该 reference 所在段落，处理完内容后把该 reference  
    连同变空的 `<w:r>` 删除，并核对全文再无 `id` 相同的孤立引用（见陷阱七十四）。
42. **自动编号列表的错位自检（新增，2026-10-09）**：同一列表内若"手写编号段 + `numPr` 段"混排，  
    判为错位并清 `numPr`、编号全部手工写进文本；清单里顺带核对"第1章…第7章"逐个出现且只出现一次  
    （见陷阱七十五）。
43. **要重截图就必须真跑系统（新增，2026-10-09）**：导师说"这两张图没区别"时，不能拿旧图凑。  
    跑通 MySQL（纯 ASCII 路径 + `--init-file` 建号）、后端（`-Djava.io.tmpdir=<工作区>`）、  
    前端（`vite --host` 且关掉 `open`），用 `puppeteer-core` 走键盘交互填表并截图，  
    截完回读控件显示值自证（见陷阱七十六）。
44. **预览 PDF 必须与成稿同一次生成（新增，2026-10-09）**：改完正文只重建 docx、忘了重转 PDF，  
    目录校验就会在**旧 PDF** 上假 PASS，而"页数相同"查不出来。交付前做**文本漂移比对**  
    （探针句出现在 PDF 里）并保留 `预览 PDF 未过期` 门禁（见陷阱七十七）。
45. **核查版与提交版分开交付（新增，2026-10-09）**：带批注的核查版 + 无批注的提交版各一份，  
    提交版用 `strip_comments.py` 纯减法生成，并证明"只少了批注"（段落逐一相同、其余部件逐字节一致）。  
    批注部件/标记为 0 的断言**只对提交版**做（见陷阱七十八）。
46. **图-题注-正文引用顺序逐图核对（新增，2026-10-17）**：`check_figures.py <docx>`，  
    逐图断言「最近一次正文引用图号 == 该图题注图号」，并报重复题注 / 未引用题注 / 图文同段。  
    **"图片数 == 题注数"不能证明顺序对**——本轮图号整体错位一格时 `check_captions.py` 全 PASS（见陷阱八十七、八十八）。
47. **图片内文字抽检（新增，2026-10-17）**：系统名/日期/账号/单位替换后，抽检结构图、流程图、  
    登录页、表格页顶栏等**图片内文字**；`grep` 全文 0 处 ≠ 图片里没有旧名（见陷阱九十一）。
48. **目录类型判别 + 页码回写 + 不动点校验（新增，2026-10-17）**：先判 TOC 域 / PAGEREF 域 /  
    WPS 超链接 / **纯文本 run**，再选回写方式；纯文本目录也要手工回写页码（见陷阱八十九）。  
    回写必须在所有会改分页的修改之后（摘要压缩、删空段、换图），回写后再转 PDF 复核  
    （本次 51/51 条一致，见陷阱九十）。
49. **意见与文档事实冲突时留证并说明（新增，2026-10-17）**：意见涉及图/表/数字时先做  
    "文本→图片→题注→渲染页"核对并记证据页；按事实改，不盲从、不硬顶，修改说明写明核验结论（见陷阱八十六）。
50. **页脚页码逐页目视（新增，2026-10-26）**：转 PDF 后逐页取页脚文本，必须等于  
    |  |  |  
    | --- | --- |  
    `前置 1..k | 正文 1..N`，并与目录缓存页码逐条对齐。"页脚里有 PAGE 域"不是判据——  
    自适应宽度文本框会把两位数页码裁成一位，docx 文本层完全查不出来（见陷阱九十八）。  
    发现残缺时先用**改前备份**转一次 PDF，证明是原稿缺陷还是本轮改坏。
51. **换标题样式后核对"自动编号没有叠加"（新增，2026-10-26）**：凡给段落改 `pStyle`  
    （升级/降级章节标题），必须检查同段落是否已有段落级 `numId=0` 抑制；  
    判据是渲染后的标题文字里手写编号与样式编号**没有同时出现**（见陷阱九十七）。
52. **批注逐条覆盖率自检（新增，2026-10-26）**：交付前跑  
    `check_comment_coverage.py --reviewed <带批注原稿> --log <编辑台账> --note <结论>`，  
    退出码 0 才算"131 条批注条条有下落"；同时用 `--markdown` 生成《修改说明》的逐条对照表  
    （见陷阱一百零一）。锚点落在声明页/表头的批注最危险：正文改了，落点段落却没有动作。  
    跑之前先看输出第一行的"批注 N 条"：**N=0 时脚本会硬失败退出 1**，因为分母为 0 的覆盖率  
    没有意义（见陷阱一百一十四）。此时要么换回带批注的 `_reviewed` 副本，要么加 `--allow-empty`  
    并如实写明"本次无批注可覆盖"，不得宣称"批注已逐条覆盖"。
53. **交付前过 D1–D12 闸门（新增，2026-12-04）**：把每条验收声明写成 `delivery.json`  
    （命令 + 退出码 + 时间 + 产物 sha256 + 检查器 sha256 + 覆盖率 + 反向自测 + gaps），  
    跑 `python ~/.dsh/skills/delivery-no-pseudoblock/scripts/gate.py delivery.json --rerun`，  
    退出码 0 才交付。它专拦四类"看起来通过"的假象：空跑（分母 0）、无区分度（基线也全绿）、  
    改尺子（改检查脚本）、口径漂移（拿上一版结论当这一版）。**静态核对只能证明数字自洽，  
    证明不了命令今天还跑得通——交付前最后一次必须带 `--rerun`。**

### 交付前必读：不要沿用上一版的自述结论

2026-09-29 复查发现，`王寒露-论文9.29_已修改.docx` 并不满足本技能记录的验收清单：  
`updateFields` 根本没写进去（该学生 5 个文件全部没有）、前缀节页码从 upperRoman 变成了 decimal、  
上标是 18 个而非记录的 19 个 —— 而同一学生的 9/26 版本反而是正确的 `upperRoman start=1`。

规律：**凡"重新生成 / 重新打包"过的交付物，都可能静默丢掉之前的格式改动**（既有的"重新生成会丢图替换"经验是同一类问题）。因此：

- 每次重新生成后，必须重跑 `verify_revision.py` 并**看到退出码 0**，再交付；
- 不要因为"上一版已经确认过"就跳过验收；
- `updateFields` 与分节页码这两步尤其容易在重新打包时丢失，务必在验收输出里逐条确认。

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

## 维护与进化（每次修改后**必须**执行，不可跳过）

> **用户已明确要求：每改完一篇论文，一定要做总结——把"新发现的问题、怎么解决的、  
> 造了什么新方法/新工具"全部写进技能。** 这不是可选项：只交付 docx 而不回写技能，  
> 等于这次的经验只活在这一个会话里，下次换个学生还会踩同样的坑。
>
> 反面教材就是本技能自己的历史：2026-10-06 汤吉斯任务当时只写了 `evolution-log.md`  
> 和语料层，**忘了更新 `SKILL.md`**，被用户当场追问"总结到 skill 里没有"。

### 收尾四件事（缺一项都不算完成）

| # | 写什么                             | 写到哪                                                                                                                                        |
| - | ------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------ |
| 1 | **新发现的问题 + 怎么解决的**（现象、根因、判据、处置） | `references/evolution-log.md` 追加一条（日期／任务／要点），再按第 4 条提炼成陷阱                                                                                  |
| 2 | **新造的方法或工具**                    | 通用脚本放 `scripts/`（参数化、无硬编码）并在 `资源索引` 登记；代码模式放 `references/docx-xml-patterns.md`；只能一次性用的放 `_task/<学生>/`                                      |
| 3 | **操作手册本身**                      | `SKILL.md`：新陷阱补进"关键陷阱"、新验收项补进"验证清单"、流水线步骤补进"脚本执行顺序"                                                                                        |
| 4 | **语料与派生统计**                     | `record_task.py <论文> --opinions <意见> --student X --major Y --verify-exit N` **然后** `evolve.py`（顺序不能反：evolve 必须在 record 之后，否则自检会判"派生统计未重算"） |

**判定标准（自己检查，别靠记忆）**：跑 `scripts/check_skill_updated.py --student <姓名> --docx <成稿> --since <任务开始时间>`。  
它按文件事实核对收尾四件事是否真的落地，有缺项就以非 0 退出并逐条列出该补什么：

```
python check_skill_updated.py --student 汤吉斯 \
    --docx "汤吉斯/审阅…修改稿10.6_已修改.docx" --since 2026-10-06T15:20
```

它查五项：① `evolution-log.md` 有当天条目；② `SKILL.md` 在任务窗口内被改过；  
③ `corpus/records/` 有当天该学生的记录、且记录里的 sha256 与成稿一致；  
④ `learned-patterns.md`/`stats.json` 在记录**之后**重算过（即 `evolve.py` 跑在 `record_task.py` 之后）；  
⑤ 本次新增的 `scripts/*.py` 已登记在本文「资源索引」。

### 各条的具体要求

1. 新增技巧或踩坑记录到 `references/evolution-log.md`（追加一条：日期、任务、新增要点）。
2. 通用代码模式更新到 `references/docx-xml-patterns.md`。
3. **新增验收项时同步更新脚本与模板**：`scripts/verify_revision.py`、`scripts/check_*.py`、  
   `scripts/task_config.example.json`。凡是"这次靠临时脚本才查出来的问题"，都要问一句  
   **能不能固化成参数化脚本**——2026-10-06 的脚注核对就是这么变成 `check_footnotes.py` 的。
4. 新发现的环境陷阱补充到本文"关键陷阱"章节；**旧结论被推翻时，注明复核日期与证据**。  
   被用户退回过的坑，标题里写明"用户退回"，便于以后优先看。
5. **每次任务结束必须**：`record_task.py` 写语料 → `evolve.py` 重算归纳。有未分类意见  
   （`evolve.py` 会提示占比）就把新说法补进 `corpus/taxonomy.json`；有 `unknown` 专业就补  
   `corpus/major_map.json`；有图片待转写就先转写侧车文本再重跑。这三件事就是"自动进化"的实际操作。
6. **交付话术里要交代技能侧结果**：向用户说明"这次总结了哪几条、新增了什么脚本"，  
   而不是只说论文改好了——用户看不到技能目录，不说明就等于没做。

## 资源索引

- `scripts/docxlib.py`：通用 docx 操作库（无硬编码）。  
  表格相关有两个入口：`new_table()` 是**全网格表**；**`new_three_line_table(rows, widths)`**  
  是论文规范的**三线表**（顶/底线粗、表头下细线、其余显式 `val="none"`，见陷阱五十六）。  
  段落级格式新有：`set_keep_next(p)`（标题/图段/表题注防孤行）、  
  `copy_numbering_suppression(p, ref_p)`（把手写编号文档的段落级 `numId=0` 抑制搬过来，  
  换标题样式必用，见陷阱九十七）、`_PPR_ORDER` 与 `get_or_add(pPr, tag, _PPR_ORDER)`；  
  `ensure_pPr()` 已修正为把 `pPr` 插到 `w:p` 首位（2026-10-26 复核）
- `scripts/dump_comments.py`：**从带批注的 docx 导出每条批注**——逐字锚点  
  （按 `commentRangeStart..End` 逐元素走，不是"整段"）、`para_start/para_end`（与编辑台账  
  同口径：`iter(w:p)` 从 0 计数，含表格单元格段）、孤立 `commentReference` 标记为  
  `kind=reference`。`--out comments.json`
- `scripts/word_post_fix.py`：**Word 另存后的通用后处理**（2026-11-03 李小康任务固化，见陷阱一百零六）。  
  拆回被 Word 合并的相邻上标 run（`[2][3]` 一条 run → 两条，rPr 原样复制）并补回被吃掉的  
  `updateFields`；自带自检输出（上标数与编号集合、`check_nested_runs`、角标位置、批注部件、段落数）。  
  `python word_post_fix.py <Word另存版> <输出>`。**凡是把 Word 刷域纳入交付链路的任务，这一步不可省**，  
  否则 `verify_revision.py` 的 `superscripts.expectCount` 会因 run 合并而假失败。
- `scripts/fix_footer_page_field.py`：**修页脚"两位数只显示一位"**（2026-11-11 王倩玉任务固化，
  见「docx 操作约定」里的页脚陷阱）。自动扫 `word/footer*.xml`，把首个段落里的
  `<mc:AlternateContent>`（wps 文本框）整块删掉，段落改 `jc=center`，直接在段落内放
  PAGE 域五个 run；字体字号沿用原 `pStyle`。`python fix_footer_page_field.py <src> <out> [--only word/footer3.xml]`。
  修完仍要过 Word 刷域再导出 PDF 复核页码序列（脚本只改结构，域值要 Word 算）。
- `scripts/check_comment_coverage.py`：**批注逐条覆盖率自检 + 生成《修改说明》对照表**（见陷阱一百零一）。  
  `--reviewed <带批注原稿> --log <编辑台账json> [--note notes.json] [--heading-styles 3,4,5] [--exclude <教师评语id>] [--markdown 对照表.md] [--allow-empty]`；落点区间内既无编辑动作又无书面结论 →  
  逐条列出并退出 1。**批注为 0 时硬失败退出 1**（分母为 0 的覆盖率是假 PASS，见陷阱一百一十四）；  
  确认任务本就无批注才加 `--allow-empty`，此时输出"未验证覆盖率"而非 [PASS]
- `tests/test_comment_coverage_empty.py`：**空批注假 PASS 的回归测试**（2026-12-04 固化，  
  见陷阱一百一十四）。自建最小 docx 夹具，不依赖工作区学生文件（那些会被清理）；7 条断言覆盖  
  "空批注必须退出 1 / 不得报 PASS / `--allow-empty` 放行 / 有批注仍走正常判定 / 不误报"。  
  改 `check_comment_coverage.py` 后先跑它，`python tests/test_comment_coverage_empty.py`，退出码 0 再谈其它
- `scripts/check_balance.py`：**交付前自查**（见验证清单 25）——按章统计字数并给最大/最小比，  
  查 ASCII 直引号与半角标点后接汉字，查上标编号首次出现顺序是否 = 1..N、  
  文后参考文献 `[1]..[N]` 是否连续。章标题样式号自动识别（`--chapter-style` 可覆盖），  
  前置/后置部分与结语默认不参与均衡比对（`--exclude` 可改），  
  字数失衡默认只提示（`--strict-balance` 才判失败）
- `scripts/dump_table_row.py`：**打印正文表格的"行→单元格→段落→run"结构**（开题报告/任务书  
  专用探测器）。给出每段 `pPr`（style/spacing/ind/首行缩进）与每个 run 的 `rFonts/sz/b/u`，  
  并数出 `w:br`/`w:noBreakHyphen`/`w:softHyphen`/`drawing`/`bookmarkStart` 等**不含文字**的元素  
  （按 `w:t` 拼文本时它们会"消失"，见陷阱五十三）
- `scripts/rebuild_cell.py`：**重建表格单元格的段落序列**（格式沿用原单元格模板）——  
  开题报告"研究的主要内容和思路"改大纲框架就靠它。spec 文件一行一段，  
  |  |  |  
  | --- | --- |  
  行首 `|` 表示缩进段；`--find` 断言"恰好命中 1 行"、`--replace` 断言"恰好命中 1 次"，  
  重建后自检单元格内无嵌套 `w:r`；重打包时逐部件保留原压缩方式与属性（见陷阱五十三）
- `scripts/inspect_docx.py`：基线探查 + 生成 task.json 草稿
- `scripts/transcribe_audio.py`：**录音意见转写**（mp3/m4a/wav → 带时间戳 txt + 全文）。  
  用嵌入式 3.11 跑，不是 3.7：`F:\devtools\asr\py311e\python.exe scripts\transcribe_audio.py 录音.mp3 --out 转写.txt --prompt "论文指导通话：题目/摘要/参考文献/角标/格式"`；  
  模型默认 `F:\devtools\asr\models\faster-whisper-medium`（int8，hf-mirror 下载），  
  环境损坏时按脚本 docstring 与陷阱一百零二重建。**输出未校正，同音词必须回听**
- `scripts/verify_revision.py`：配置驱动验收脚本（退出码 0/1；含 `docCounts` 结构不变量、

  `expectTables` 按题注定位表格、`formatChecks.paragraphs` 段落级格式）
- `scripts/check_captions.py`：图表编号与引用双向核对（重复号 / 有引无注 / 有注无引 / 图题注数与图片数；  
  `--allow-uncaptioned N` 豁免封面/页眉/签名图）
- `scripts/check_figures.py`：**图-题注-正文引用顺序核对**（2026-10-17 刘杨第二轮固化）。逐图断言「最近一次正文引用图号 == 该图题注图号」，并报重复题注 / 未引用题注 / 图文同段；`--allow-uncaptioned N` 豁免封面装饰图，`--strict-same-para` 把图文同段判失败。**图号整体错位一格时 `check_captions.py` 仍会 PASS，必须用本脚本**（见陷阱八十七、八十八）
- `scripts/check_problem_cause_overlap.py`：**"问题章 vs 成因章"重复度量化**（2026-10-10 徐康任务固化，  
  对应导师意见"问题与成因重复，问题写现象、成因写深层原因"）。三项判据：①问题章是否出现成因性表述、  
  成因章是否出现现象性表述；②两章**最长公共子串**（LCS，默认阈值 20 字；徐康稿改前 30 字/改后 18 字）；  
  ③两章共现的 10 字片段数（**必须 `--exclude-substring` 排除政策文件名**，否则被专有名词淹没）。  
  章标题/节标题样式自动识别，并**按样式名排除"目录条目"这个伪标题来源**（见陷阱十三）；  
  章内字数低于 `--min-chars`（默认 300）直接判"切分失败"，防止把标题当正文而静默输出假 PASS
- `scripts/check_toc.py`：目录与正文标题双向核对（样式名自动识别；剥 PAGEREF 缓存页码、  
  数字归一、过滤 `char` 字符样式；`--body-start` / `--expect-missing` / `--toc-only-ok`）
- `scripts/fix_toc_pages.py`：**按最终 PDF 的实测分页回写目录缓存页码**（`PAGEREF` 域），  
  并支持 `--check` 做不动点校验（见陷阱四十二）。  
  `--toc-styles auto` 按 `PAGEREF` 域自动识别目录样式号，并做**覆盖率自检**  
  （全文 PAGEREF 段落数必须等于选中条目数，否则退出码 1）——见陷阱七十三
- `scripts/fix_toc_entries.py`：**WPS 型目录**（超链接 + 纯文本页码，没有 `PAGEREF` 域）的页码回写与  
  不动点校验；按条目文字反查 PDF 实测页码，页码取**页脚标签**而非物理页序（见陷阱六十一）
- `scripts/check_footnotes.py`：**脚注核对**（见陷阱四十五、四十六）。给 `--comments` 指向改前  
  带批注的 docx 时，逐条打印批注 `commentRangeStart..commentRangeEnd` 的原文，并列出成稿里  
  每个脚注落在哪一段、哪两个字符之间——用来抓"脚注插错段落"；同时校验脚注 id 是否连续为  
  `0..N-1`、`footnotes.xml` 定义顺序是否等于文档引用顺序、`separator` 特殊脚注是否还在
- `scripts/check_skill_updated.py`：**技能回写自检**（守护"每篇必总结"这条硬规则）。  
  按文件事实核对 evolution-log / SKILL.md / 语料记录与 sha256 / evolve 重算 / 新脚本登记，  
  缺项非 0 退出（见「维护与进化」）
- `scripts/run.ps1`：Python 解释器解析与执行包装
- `scripts/task_config.example.json`：验收配置模板
- `scripts/screenshot_edit/`：**系统截图批量精修工具箱**（见陷阱二十二—二十七）。含  
  `ocr_winrt.ps1`（Windows 自带 OCR，输出"行→词 + 像素框" JSON）、  
  `imglib.py`（表格竖线/列带/单元格/字形切分）、`imglib2.py`（局部底色合成重绘、品牌条）、  
  `edit_core.py`（年份/月份替换、表单标签右侧找值）、`edit_images_example.py`（按图的配置示例）、  
  `README.md`（工作流与全部踩坑要点）
- `tasks/`：每次论文修改的任务脚本（如 `tasks/wangliyun_20260929.py`），保证"从备份重新生成"可复现
- `scripts/corpus_lib.py`：语料层（意见分类、专业推断、多来源采集、记录读写）
- `scripts/intake.py`：多来源意见采集（txt/md/意见docx/图片/pdf 侧车）
- `scripts/record_task.py`：把一次任务写成语料记录
- `scripts/backfill.py`：回填工作区全部论文 + 意见目录 + 只读导入平台台账
- `scripts/evolve.py`：归纳并重写 learned-patterns.md 的 AUTO 区块
- `corpus/taxonomy.json`：批注分类规则（数据，可增补）
- `corpus/major_map.json`：专业映射（只填有证据的）
- `corpus/sources.json`：语料来源路径
- `corpus/records/*.json`：语料记录
- `references/learned-patterns.md`：自动生成的「专业 × 批注类型」归纳
- `references/docx-xml-patterns.md`：docx XML 操作的代码模式
- `references/reference-verification.md`：参考文献真实性核验方法与检索词构造
- `references/evolution-log.md`：进化日志
- `_task/<学生>/`：每次任务的工作目录（探查脚本、插图源码、task.json、流水线、核验证据）。  
  其中三类脚本值得复制复用：
  - `extract_template_fmt.py`：从学校格式规范文档里抓出各类段落的真实 `pPr`/`rPr` 数值
  - `build_figs.py`：纯 PIL 画结构图/流程图/ER 图（3 倍超采样 + LANCZOS，无 matplotlib）
  - `run_pipeline.py`：从备份一键重建 + 三项验收 + 反向自测
  - `build_final.py`：正文修改 + 截图替换**合并成一次写出**（见陷阱二十五）
  - `diff_report.py` + `check_final.py`（徐媛任务）：**"只改了目标位置"的证据链** ——  
    段落级 diff（尾部要另做逐段等值比对，difflib 的 replace 块会吞掉未改动内容）+ zip 完整性 /  
    无嵌套 run / 结构不变量 / 目标内容齐全 / 残缺碎片已消失的断言
  - `ocr.ps1` + `edit_images.py`：截图精修的实际入口（参考，通用版见 `scripts/screenshot_edit/`）

## 注册信息

- 技能根：`~/.dsh/skills/paper-revision`（用户级，DSH_HOME=`C:\Users\Tang\.dsh`）
- 该路径是指向工作区 `论文修改\paper-revision` 的目录联接（junction），因此只有一份真源；改工作区目录即改技能。
- 发现规则：只扫一层，`<根>/<名称>/SKILL.md`；改 `SKILL.md` 会自动刷新目录，改 `scripts/`、`references/` 下的资源不会触发刷新（但加载时实时读取正文）。

## Word 分页才是目录页码的唯一依据（2026-10-18 吴浩任务，务必先读）

**LibreOffice 与 Word 分页可能差一倍**：同一份 docx，LibreOffice 转 PDF 56 页、Word COM 转 PDF 33 页。  
原因是 docGrid（w:docGrid w:linePitch=312）+ w:line=360 lineRule=auto，LibreOffice 把行距叠加成约 40pt/行。  
**凡是要回写静态目录页码，一律用 Word 渲染的 PDF 计算**，否则整份目录页码全错（本次估算偏移达 20 页）。

本机两种 COM 都能用（New-Object -ComObject Word.Application / KWps.Application），导出 PDF：  
$doc.ExportAsFixedFormat(, 17, False, 0, 0, 0, 0, 0, True, True, 0, True, True, False)；  
$doc.ComputeStatistics(2/0/3/4) 可得 Word 口径的页数/字数/字符数/段落数。

页码回写三步（脚本模板 \_task_吴浩/src/make_page_map.py + uild_docx.py）：

1. 先按占位页码装配 docx → Word 导出 PDF；
2. pypdf 逐页 extract_text 后去空白定位标题：先找“关键词：”“Key words”，再找“目录”页（目录页含大量 ......），  
   跳过目录页后定位“第一章绪论”得正文首页；页码 = pdf页 - 正文首页 + 1；前置部分用 Roman；
3. 带 page_map 重新装配 → 再导出一次 PDF → 重算 page_map 并**逐条比对 0 差异**。  
   目录条目数应等于“摘要+Abstract+各级标题+参考文献+致谢”。

**2026-10-27 补丁：本模板的目录页码缓存文本是 `- N -`，不是纯数字。**  
`fix_toc_pages.py --check` 会把 60 条全部判成不一致（缓存 `- 1 -` vs 实测 `1`），  
`--write` 会把短横线一起抹掉。处置：用 Word COM 打开副本 → `TablesOfContents(1).Update()`  
→ 读 `Range.Text` 作为页码真值（每行 `标题<TAB>页码`），只替换 docx 里 PAGEREF 域  
`separate` 之后那个 `w:t` 的页码字符串（保留 `- N -` 外壳），再导出 PDF、再用 Word  
更新一次做不动点校验。**Word 只在内存里更新、不 Save**，避免 Word 重写样式与目录格式。  
本次正文只增 526 字，总页数仍 35 页，但有 6 条标题页码局部 +1（本章小结、数字鸿沟小节、  
第六章及两个小节），所以“页数没变”绝不能作为跳过目录回写的理由。

## 图表字号按插入宽度反算

落版磅值 ≈ 字号px × 插入宽度cm / 画布宽px × 28.35。Word 中插入 14cm 宽时，1200px 画布要用  
≥28px 字号（约 9.5pt），1500px 画布原来 26px 字号只有约 6.5pt，打印发虚。饼图直径建议占画布高度 70% 以上。

## 参考文献原型带 w:numPr 会渲染成 \[1\]\[1]

从原稿文献段整段克隆时，pPr 里的 w:numPr（Word 自动编号）会保留，于是“自动编号 + 手写 [n] ”双编号。  
验收脚本查“编号 1..N 连续”**不会报**。处置：所有克隆段落统一 strip_numpr()；验收加

e.search(r'\[(\d+)\]\[\1]') 与“文献条目以 \[n] \[m] 开头”两条。参考文献段同时 jc=left，  
否则长 URL 在两端对齐下会被拉出夸张字距。

## 表格不跨页（只落一行的情况）

```
rPr 加 w:cantSplit；除末行外每个单元格段落与题注加 w:keepNext；单元格行距 240（比 300 紧凑近 1/5），
```

24 行样本表即可整表落一页。表注在表下、图注在图下，表注建议左对齐（图注居中），避免“注”被居中拉成两行。

## 在既有 docx 里新增图与节（2026-10-22 余江福任务）

1. **rels 的 rId 绝不能硬编码**。这类模板的 `document.xml.rels` 常有 rId1..rId22（不连续、且  
   未必用满前 19 个）。硬写 `rId20/rId21` 撞号后，**Word 打开直接报"文件可能已经损坏"**，  
   而 lxml 解析、inspect_docx、结构计数全部正常——只有 Word 能发现。  
   正确做法：扫现有 `Id` 取 `rId(\d+)` 最大值 +1 顺延；写完再断言 `Id` 唯一。
2. deepcopy 段落模板会带同一个 `w14:paraId`，新插入的每个段落都要改成唯一值。
3. **`TOC.Update()` 会按"正文现实"重建目录，不只是换页码**：
   - 正文里不存在的条目会被**静默删除**（本例原目录有"附录 设计图纸"，正文根本没有该标题）；
   - 原 styleId（19/20/14 之类）被规范化成 `TOC1/TOC2/TOC3`，旧 id 甚至被让给别的样式；
   - 目录 run 被加上 `rStyle=af3`（蓝字下划线）+ theme 字体 + `sz` 覆盖，段落级 `tabs` 全丢。  
     → 所以"改目录格式"必须排在 TOC 更新**之后**。修复口径：pPr 只留 `pStyle + tabs`  
     （TOC1 要 `right dot pos=版心宽` 加 `clear 1260` 与 `clear 8494`，TOC2/3 只要 right dot），  
     run 删 `rStyle/rFonts/sz/szCs`，`styles.xml` 里给 TOC1/2/3 补 `ascii/hAnsi=Times New Roman`。

4. 改完目录格式如何证明页码没废：Word 里逐 heading 取 `Range.Information(3)`（**绝对**页码），  
   与"刚更新完目录"的那一份逐条比对，**0 差异**即证明分页未变、目录页码仍然有效。  
   不要用"目录文本里的页码 vs 标题页码"直接比——前置部分分节编号，两者差一个固定偏移。
5. Word 保存会让体积翻倍：`word/fonts/*.odttf` 从压缩混淆态变成 1.6MB/个（本例 2.5MB → 6.9MB），  
   属正常。判断有没有掉图要看 `<w:drawing>` 数与 media 字节，不要看文件体积。
6. 机构原理图可直接手写 SVG → Chrome `--headless=new --force-device-scale-factor=2 --window-size=W,H --screenshot=<绝对路径> <file-url>`（约定 1px = 0.01cm，900px 画布即 9cm）。  
   箭头要逐条画 path（一条 path 写多个子路径时 marker-end 只出现在最后一段）；  
   构件用"圆圈序号 + 右侧图例清单"比画尺寸线更省版面，也不会压住图形。

## 开题报告：新疆开放大学 5 行表模板（2026-10-27）

模板文件：`附件2新疆开放大学毕业论文开题报告.docx`。正文是一张 5 行单列表：  
一、选题依据和意义 / 二、研究的基本内容，拟解决的主要问题 / 三、主要步骤、方法、措施及安排 /  
四、主要参考文献（`numPr numId=1` 自动编号，文字只写“主要参考文献”）/ 五、指导老师意见。  
每行 1 个 `tc`，`tcW=9061`，表宽 15.98cm。

四条硬经验：

1. **封面题目取“题目：”之后的第一个 `p`**。模板有两个 `sz=44` 的空段（P5 在上、P7 在下），  
   按 `sz=44` 取第一个会把题目填到“题目：”上面。
2. **行标题不要加 `keepNext`**。给 5 行标题都加 `keepNext` 时，LibreOffice 会把每一行都整体推到  
   新一页，出现大量半空页；去掉后行可自然跨页。只给“四、主要参考文献”标题加 `keepNext`，  
   可防止标题孤零零留在页尾（本例 8 页→7 页，且无孤行）。
3. **LibreOffice 忽略表格单元格内的 `pageBreakBefore` 与 `w:br type="page"`**；不要用它们调分页。  
   Word 与 LibreOffice 对同一 docx 的分页可能差 1 页（本例 LO 8 / Word 7），  
   交付预览用 Word COM 导出的 PDF；Word 实测页数用 `ComputeStatistics(2)`。
4. **“不写代码、不做设计”的题目**：在“研究定位与边界”里把题目中的“设计与实现”限定为  
   “数据库结构层面的文字分析与论述”，明确不包含应用程序编码、界面开发、程序架构设计和系统部署；  
   全文检查无 `public class / SELECT / CREATE TABLE / def / function / <script` 等代码特征。
5. **参考文献行加长会把导师意见行顶到单独一页**：先给“四、主要参考文献”标题加 `keepNext`，  
   结果把参考文献整行和导师意见行**绑在一起整体推页**（Word 8 页、末页只剩签字栏）。  
   正解是**减内容**：删正文约 80 字 + 参考文献行距 `line=228` + 导师意见行 `trHeight 1992→1400`，  
   回到 7 页。孤行/孤页一律用减内容治，不用分页符（单元格内分页符 Word/LibreOffice 都无视）。

生成脚本：`_task_杜曼/build.py` + `content.py`（内容与版式分离，换人只改 `content.py` 的  
`TITLE / COVER / S1 / S2 / S3 / REFS`）。文档结构自检：5 行 1 列、无嵌套 run、无书签/批注/图片残留、  
15 条参考文献（近三年占比 ≥70% 的学校口径下，需 2024—2026 文献 ≥11 条）、正文无半角标点后接汉字。

## 顺序编码制 + 新能源字段改造（2026-10-30 鲁振宇）

任务：14 条参考文献零引用、摘要只写优点、缺后端框架、数据表无新能源字段、代码片段截断、缺性能/安全测试。  
六条都可复用：

1. **顺序编码制不是"只插上标"**：原文献表按年份倒序排，正文首次引用顺序却是 1,2,3,6,10,4,5…。  
   正确做法是两遍：先插占位上标，再扫全文**首次出现顺序**建 old→new 映射，同时重排文后条目并改写编号；  
   否则验收看"编号覆盖 1..N"全绿，实际不符合顺序编码制。重排只动条目顺序与 `[n]` 前缀，不动文献内容。
2. **Word 保存会删掉 `settings.xml` 的 `<w:updateFields/>`**：先加再让 Word 另存，回读必缺失。  
   必须在 Word 另存/导出 PDF 之后，单独用 zip 重打包回写；回写后不要再让 Word 打开保存。  
   本次因此把"Word 收尾"和"回写 updateFields"拆成 `word_finalize.py` 两步。
3. **WPS 文本框页码的第二种故障**：陷阱九十八只记了"两位数被裁成一位"；本次摘要从 1 页变 2 页后，  
   第二页仍显示 `I`。根因同样是 PAGE 域在 `wps:txbx` 里。处置一样：删 `mc:AlternateContent`，  
   换居中段落 + 5 个 run 的 PAGE 域，再把 3 个 footer 一起换掉；换完 `II` 正常。
4. **代码块**：9pt Consolas + `pBdr` + `shd F2F2F2` + `spacing line=240 after=120` + 左右缩进 120。  
   超过一页的块会被分页切断、上边框开口（可接受）；块后紧邻截图时 `after=120` 能留出 6pt 间隙，  
   否则图会贴住底边框。单块控制在 20 行内可减少切断。
5. **长拼音字段名折行**：`tblW=auto` + 首列 1616 twips 时，`kuaichonggonglv`、`chongdianzhuangtai`  
   会折成两行。处置：`tblW` 固定 `dxa=8731`，列宽 `[1900,1150,1150,1790,1200,1541]`，单元格字号 20（10pt），  
   18 字符的字段名即可单行；表4-5/4-6 还要 `tblHeader` 让跨页重复表头。
6. **新增表末行掉页**：表4-8（12 行）与表6-3/6-4 在 1.5 倍行距下会把最后 1–2 行挤到下一页、只剩表头。  
   把这几张新表的单元格段落改 `line=240`（单倍）即可整表落在一页；既有表格不要动，保持原格式。
7. **`check_captions` 的两个固有假阳性**：正文句子以"图4-4 显示了…""表4-1展示了…"开头时，  
   会被当成"题注编号重复 + 题注未被引用"。判定新增内容时只看"新表题注是否在正文出现"，  
   本次新增 `表6-3` 一开始漏了正文引用，补"测试结果如表6-3所示"后才真正通过。
8. **Word 收尾顺序**：`doc.Fields.Update()` → 逐个 `TablesOfContents(i).Update()` →  
   遍历 `Sections.Footers(1..3)/Headers(1..3).Range.Fields.Update()` → `Repaginate()` → `Save()` →  
   `ExportAsFixedFormat(pdf, 17)`。页脚域不遍历 Sections 的话，正文页码会更新、前置罗马页码不会。

## 二轮意见 + Word 分页 / 目录域 / 代码块（2026-10-30 刘杨）

任务：在 10.17 成稿上按 10.28 意见二轮修改（新增 SpringBoot 小节、12 条异常用例、JMeter 表、回归说明、  
重绘图 4.2）。踩到四点新问题，全部与“Word 实际分页”有关：

1. **LibreOffice 与 Word 分页差 4 页，不能用 LO 的 PDF 回写目录页码**。  
   同一份 10.17 成稿：LO 57 页、Word 53 页；学生 WPS 的目录也是 53 页口径。  
   终稿必须用 Word COM 导 PDF（`Documents.Open` + `SaveAs(pdf, 17)`，  
   页数用 `ComputeStatistics(2)`），再用 `fix_toc_pages.py --body-first-page 5 --front-first-page 4` 回写；  
   回写后再导出一次做 `--check` 不动点校验。**Word 进程偶尔卡住导致 COMException：  
   |  |  |  
   | --- | --- |  
   先 `Get-Process WINWORD | Stop-Process -Force` 再重开，不要怀疑文档损坏。**  
   页脚逐页裁底部 60pt 取文本，确认 `I + 1..N` 连续、无空白页（本次最终 53 页：I + 1..49）。
2. **合并“空的分节尾段”会把 TOC 域的 end 一起吃掉**（本轮最隐蔽的坑）。  
   参考文献前有一个空段带 `sectPr`，为了消除空白页，把它合并进上一段并删除；  
   但上一段恰好是 TOC 域 end 所在的空段（只有 `<w:fldChar w:fldCharType="end"/>`、无 `sectPr`），  
   反向遍历时空段又满足“空 + 有 sectPr（刚移入）”，于是被级联删除。  
   症状：目录第一行渲染成 `TOC \o "1-3" \h \z \u 摘 要……`（域代码可见），  
   但 `fix_toc_pages` 仍报 54/54 PASS——它只数 PAGEREF，不检查 TOC 域是否闭合。  
   **两道自检必做**：① 全文字符串不得出现 `TOC \o`；②  
   `document.xml` 中 `fldCharType` 的 begin/separate/end 计数必须相等（本次 109/109/109）。  
   合并函数要加守卫：`if p.findall('.//w:fldChar') or p.findall('.//w:instrText'): continue`。
3. **参考文献前空白页的三层原因**：空段本身带 `w:br type="page"` + `sectPr`，且结语正好排到页底时，  
   空段被挤到下一页、分节再另起一页 → 一张只有页码的空白页。  
   处置顺序：先删所有分节尾段里的 page 型 `w:br`；再把“空且带 sectPr”的段落合并进上一段  
   （只移 `sectPr`，不搬 run），合并后段数减 1；最后用 Word 导 PDF 确认空白页消失。  
   **不要用“删内容”硬凑**——本次结语展望多出 4 个字就把“化程度。”顶到下一页，  
   表面像空白页其实是孤行，减 20 字后才真正消失。
4. **代码块被两端对齐拉出巨大空隙**：`EntityWrapper<...>` 这类长行在 `jc=both` 下会把  
   中间的 `=` 拉到半行宽，肉眼像排版事故。代码段落必须：`jc=left`、`snapToGrid=0`、  
   `spacing line=240 auto`、`ind left=160 firstLine=0`、Consolas 9pt（sz=18）。  
   本次 9 段核心代码统一后正文从 56 页降到 53 页，且长行不再被拉散。  
   `keepLines` 只加在块内各行，`keepNext` 只加在“块内下一行也是代码”的行上，  
   否则会把代码和后面的正文/标题粘成一整块，反而制造半空页。
5. **新增 TOC 条目要同时改三处**：标题段要有 `bookmarkStart/_Toc9000x`，  
   TOC 条目里 `HYPERLINK \l _Toc9000x` 与 `PAGEREF _Toc9000x \h` 都要替换，  
   前缀“（二）/（三）/10．”是**纯文本**，插入后必须手工给后续条目顺延编号。  
   本次新增 3 条（SpringBoot、10.异常、性能），原 MySQL/B-S/测试结论的编号在前缀 run 里改。  
   `fix_toc_pages.py --toc-styles auto` 会识别 18/20/15 三种目录样式，覆盖率 54/54。
6. **封面长题目不要靠缩字号硬塞**：14pt、首行缩进 560 twips 时，33 字题目会把“现”单独挤到第二行。  
   拆成两个段落：第一段“题目：基于Java开发的青丰禾润奶牛场”，第二段“智能养殖管理系统的设计与实现”  
   设 `ind left=1400 firstLine=0`，与“题目：”后的文字对齐；比缩到 12pt 更自然。
7. **交付前用 40dpi 拼图看全篇**：`pymupdf` 逐页 `get_pixmap(dpi=40)` 拼 6 列缩略图，  
   能一眼看到空白页、孤行、图题掉页、表头断裂；本次靠拼图发现目录域代码可见和参考文献前空白页。  
   拼图只用于找位置，确认仍要回到 100dpi 单页。
8. **WPS 页脚页码在定宽文本框里，两位数只显示第一位**（2026-11-16 陈珊珊任务）：  
   `footer1.xml` 的页码是 `wps:txbx` 里的 PAGE 域，`<wp:extent cx="57785">`（约 4.55pt）只容一位数，  
   第 1—9 页正常、第 10 页起 10 显示成“1”、20 显示成“2”。**这是原稿自带的问题**，用备份导一遍 PDF  
   对照即可确认（本例原稿第 13 页也是“1”）。  
   首选的修法是**整段替换成普通居中页码段**（`pStyle` + `jc=center` + PAGE 域，5 个 run：begin/instr/  
   separate/结果/end），比调 `cx` 稳；只调宽不居中会偏到左边。改完必须逐页抽页脚看 1—N 连续。
9. **给表格单元格加 `w:keepNext` 会让 Word 直接崩**：`pPr` 子元素有固定顺序，  
   `keepNext` 必须排在 `spacing/ind/jc` **之前**（`pStyle→keepNext→keepLines→pageBreakBefore→…→spacing→…→jc`）。  
   写成 `<w:spacing/><w:keepNext/><w:jc/>` 时 python-docx 能存、Word 也能打开，但  
   `ExportAsFixedFormat` 抛 `-2147023170 远程过程调用失败`（看起来像 Word 卡死，实际是文档非法）。  
   整表不跨页的做法：表题 `keepNext` + 各数据行单元段 `keepNext` + 行 `cantSplit`（末行不加，  
   否则会和后文粘成一块），但整表会被整体推到下一页，前页留白要靠缩小图或降表题间距挤回来。
10. **标题段落的直接 `w:ind` 会被标题样式里的空编号吃掉**（2026-11-23 陈忠强任务）：  
    “二级标题段前应空两格”这类要求，若只给每个 heading 2 段落写  
    `w:ind w:firstLineChars="200" w:firstLine="600"`，LibreOffice 渲染与首次导出的 PDF  
    **看着完全正确**，但 **Word 一保存就把段落 ind 重置成列表级别定义值**  
    （`numbering.xml` 里该 lvl 是 `numFmt=none / lvlText="" / ind left=0 firstLine=0`）。  
    症状：`doc.Save()` 之后再导 PDF，标题缩进全部消失，而第一次导出的 PDF 还有 —— 同一份脚本两次结果不同。  
    判据：Word 保存后读 `document.xml`，heading 2 段落的 `pPr` 里只剩 `pStyle`；`styles.xml` 里  
    heading 2 仍有 `numPr`。  
    正解：① 删掉 heading 1/2 样式上的 `numPr`（本就 `numFmt=none`，删掉不影响外观与目录）；  
    ② 把 `w:ind firstLineChars=200 firstLine=600` 写进 **heading 2 样式**的 `pPr`（位置在 `spacing` 之后）；  
    ③ 交付前用 PDF 坐标验证：二级标题 `span.bbox[0]` 应比一级标题大约 2×字号 pt（15pt 字 → 约 +30pt）。
11. **页脚页码还有第三种形态：VML `w:pict` + `v:textbox`（不是 `mc:AlternateContent`，也不是 `wps:txbx`）**：  
    `fix_footer_page_field.py` 只认 `mc:AlternateContent`，对 `w:pict` 会报“未发现需要修的页脚”，  
    但缺陷完全一样 —— 正文第 10、11 页页码都渲染成 “1”（缓存结果是 `- 3 -` 这种旧值，更新域后只剩一位）。  
    处置：自写小脚本把含 `w:pict` 的那个 `w:r` 整条换成 PAGE 域五 run（begin/instrText/separate/`w:t`/end），  
    段落 `jc=center`，`pStyle` 沿用原页脚样式；改完逐页抽页脚确认 `I,1,2,…,N` 连续。  
    注意 `sectPr/w:footerReference` 才是分节与页脚的对应关系（本例 5 个 sectPr，正文用 footer5、  
    参考文献用 footer6），不要凭文件名猜。
