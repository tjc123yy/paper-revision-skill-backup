<!-- 派生文件：由 scripts/sync_from_source.py 从真源 SKILL.md 自动切分，不要直接编辑。
     要改内容请改真源：C:\Users\Tang\Desktop\论文修改\paper-revision
     本文件对应真源第 159–238 行；真源 SKILL.md 最后修改：2026-12-04 17:42:38 -->

# docx 操作约定

> 以下是真源 SKILL.md 对应章节的原样切分（第 159–238 行）。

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
