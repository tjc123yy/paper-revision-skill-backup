<!-- 派生文件：由 scripts/sync_from_source.py 从真源 SKILL.md 自动切分，不要直接编辑。
     要改内容请改真源：C:\Users\Tang\Desktop\论文修改\paper-revision
     本文件对应真源第 2345–2557 行；真源 SKILL.md 最后修改：2026-12-04 17:42:38 -->

# 专题

> 以下是真源 SKILL.md 对应章节的原样切分（第 2345–2557 行）。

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
