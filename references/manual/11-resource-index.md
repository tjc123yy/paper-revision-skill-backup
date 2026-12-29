<!-- 派生文件：由 scripts/sync_from_source.py 从真源 SKILL.md 自动切分，不要直接编辑。
     要改内容请改真源：C:\Users\Tang\Desktop\论文修改\paper-revision
     本文件对应真源第 2235–2344 行；真源 SKILL.md 最后修改：2026-12-04 17:42:38 -->

# 资源索引

> 以下是真源 SKILL.md 对应章节的原样切分（第 2235–2344 行）。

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
