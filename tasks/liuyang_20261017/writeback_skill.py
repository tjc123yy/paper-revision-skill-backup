# -*- coding: utf-8 -*-
"""回写技能：把 2026-10-17 刘杨第二轮任务的教训写进 paper-revision 技能。

因为 evolution-log.md 很大（~178KB），edit 工具要求先整文件读取；这里用脚本做
"断言锚点唯一 -> 插入/追加 -> 写回"，锚点不命中就 SystemExit，不会静默改错。
"""
import io
import os
import sys

SKILL_DIR = r'C:\Users\Tang\Desktop\论文修改\paper-revision'
SKILL = os.path.join(SKILL_DIR, 'SKILL.md')
LOG = os.path.join(SKILL_DIR, 'references', 'evolution-log.md')
PATTERNS = os.path.join(SKILL_DIR, 'references', 'docx-xml-patterns.md')


def read(path):
    with io.open(path, encoding='utf-8') as f:
        return f.read()


def write(path, text):
    with io.open(path, 'w', encoding='utf-8', newline='') as f:
        f.write(text)


def replace_once(text, anchor, new, label):
    n = text.count(anchor)
    if n != 1:
        sys.exit('[FAIL] 锚点 %s 命中 %d 次（要求恰好 1 次）' % (label, n))
    return text.replace(anchor, new, 1)


# =====================================================================
# 1. SKILL.md：新增陷阱 86~92 + 验证清单 43~46 + 执行顺序 + 资源索引
# =====================================================================
PITFALLS = r'''### 陷阱八十六：导师意见与文档事实不符时，先核验再改，并把核验结论写进修改说明（2026-10-17 刘杨第二轮）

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

'''

SKILL_TXT = read(SKILL)
SKILL_TXT = replace_once(SKILL_TXT, '## 验证清单\n\n用 `verify_revision.py --config task.json`',
                         PITFALLS + '## 验证清单\n\n用 `verify_revision.py --config task.json`', '验证清单标题')

VERIFY_ITEMS = r'''
43. **图-题注-正文引用顺序逐图核对（新增，2026-10-17）**：`check_figures.py <docx>`，
    逐图断言「最近一次正文引用图号 == 该图题注图号」，并报重复题注 / 未引用题注 / 图文同段。
    **"图片数 == 题注数"不能证明顺序对**——本轮图号整体错位一格时 `check_captions.py` 全 PASS（见陷阱八十七、八十八）。
44. **图片内文字抽检（新增，2026-10-17）**：系统名/日期/账号/单位替换后，抽检结构图、流程图、
    登录页、表格页顶栏等**图片内文字**；`grep` 全文 0 处 ≠ 图片里没有旧名（见陷阱九十一）。
45. **目录类型判别 + 页码回写 + 不动点校验（新增，2026-10-17）**：先判 TOC 域 / PAGEREF 域 /
    WPS 超链接 / **纯文本 run**，再选回写方式；纯文本目录也要手工回写页码（见陷阱八十九）。
    回写必须在所有会改分页的修改之后（摘要压缩、删空段、换图），回写后再转 PDF 复核
    （本次 51/51 条一致，见陷阱九十）。
46. **意见与文档事实冲突时留证并说明（新增，2026-10-17）**：意见涉及图/表/数字时先做
    "文本→图片→题注→渲染页"核对并记证据页；按事实改，不盲从、不硬顶，修改说明写明核验结论（见陷阱八十六）。

'''
SKILL_TXT = replace_once(SKILL_TXT, '\n### 交付前必读：不要沿用上一版的自述结论',
                         VERIFY_ITEMS + '\n### 交付前必读：不要沿用上一版的自述结论', '交付前必读标题')

SKILL_TXT = replace_once(
    SKILL_TXT,
    '有目录/图表则跑 `check_toc.py`、  \n   `check_captions.py`；',
    '有目录/图表则跑 `check_toc.py`、`check_captions.py`、`check_figures.py`（图文引用顺序）；',
    '核心工作流第9步')

SKILL_TXT = replace_once(
    SKILL_TXT,
    '`check_captions.py` / `check_toc.py`（图表编号、目录与正文逐项核对）→',
    '`check_captions.py` / `check_toc.py`（图表编号、目录与正文逐项核对）→  '
    '`check_figures.py`（图-题注-引用顺序逐图核对，见陷阱八十七、八十八）→',
    '脚本执行顺序')

SKILL_TXT = replace_once(
    SKILL_TXT,
    '  `--allow-uncaptioned N` 豁免封面/页眉/签名图）\n',
    '  `--allow-uncaptioned N` 豁免封面/页眉/签名图）\n'
    '- `scripts/check_figures.py`：**图-题注-正文引用顺序核对**（2026-10-17 刘杨第二轮固化）。'
    '逐图断言「最近一次正文引用图号 == 该图题注图号」，并报重复题注 / 未引用题注 / 图文同段；'
    '`--allow-uncaptioned N` 豁免封面装饰图，`--strict-same-para` 把图文同段判失败。'
    '**图号整体错位一格时 `check_captions.py` 仍会 PASS，必须用本脚本**（见陷阱八十七、八十八）\n',
    '资源索引')

write(SKILL, SKILL_TXT)
print('[OK] SKILL.md 已更新：陷阱86-92、验证清单43-46、核心工作流、脚本执行顺序、资源索引')

# =====================================================================
# 2. evolution-log.md 追加
# =====================================================================
LOG_ENTRY = r'''

## 2026-10-17 · 刘杨：按《刘杨主要存在问题及修改意见10.17》第二轮修改（新增整体 E-R 图 / 国外研究现状 / 静态目录页码回写）

任务形态：导师给出 8 部分 20 条意见（**独立意见 docx，非批注**）；原稿 `刘杨-论文10.17.docx` 与本技能
10-04 产出的正文**文字完全相同**，仅 3 张截图被作者重截（图 5.8/5.11/5.34）、表格边距被 WPS 规范化。
按"在原稿上增量改"处理，产出 **57 页**成稿（原 53 页），47 图 / 18 表 / 23 条文献 / 目录 51 条。

### 一、意见与文档事实不符：图 5.21"无截图"实际存在

核验：10.17 原稿第 32 页图 5.21（入库数量表单）截图完整，导师意见是误判。
处置：不删图、不补图，而是①重写图前说明句；②题注改为"饲料入库数量填写界面图"；
③修改说明里写明"经核验该图存在，本轮已理顺图文对应"。
**教训**：意见涉及图/表/数字时先做"事实核对清单"（文本→图片→题注→渲染页），核验后如实说明，别盲改。

### 二、批量重写"图前说明句"错位一格（本次最危险的静默错误）

奶牛信息小节 6 张连续图：把"下一图"的说明填进了"上一图"的段落，图 5.6~5.11 全错位。
"图片数 == 题注数"、`check_captions.py` 全部 PASS，只有渲染目视才看出来。
处置：先建"图号→图片段落下标"映射再逐图填；收尾新增 `scripts/check_figures.py`，
逐图断言「最近一次正文引用图号 == 该图题注图号」。本稿 47/47 PASS；原稿 46/46 PASS + 13 处图文同段 NOTE。

### 三、13 处图片与题注同段：先拆再改

原稿 13 个图片段落里自带图题文字（格式转换遗留）。拆法：克隆该段 pPr → 把**非 drawing 的 run**
搬到新段 → 新段插在图片段后，图片段只留 drawing run。拆后 47 图 == 47 题注。

### 四、静态纯文本目录：无域、无 hyperlink，`updateFields` 也不存在

本稿目录是普通 run（tab 后的独立数字 run），`settings.xml` 里**没有** `updateFields`（WPS 保存丢失），
"打开自动刷新"完全不成立。首轮用"页面文本 contains 标题"匹配 → `系统分析` 被正文提及处命中，页码错到前面。
最终判据：PDF 抽行 → 剥 `一、/（一）/1．` 前缀 → 与标题**等值**匹配 → 单指针按文档顺序推进 →
回写 tab 后的数字 run → 重转 PDF 做不动点校验（51/51 一致）。
**顺序**：分页定型（内容、图、删空段、摘要压缩）全部完成后才能回写目录；本次摘要压缩使 58→57 页。

### 五、图片里的旧系统名是"全文替换"盲区

正文 grep `奶牛养殖管理系统` 已 0 处，但图 4.1 系统结构框图标题框内仍是旧名。
处置：量边框 rows/cols → 白填充 → 同字体（simsun 21px）重绘标题框与文字 →
**保持 702x352 像素不变**（避免显示尺寸/分页变化）→ zip 内替换 `word/media/image3.png` → 重转 PDF 抽检。
**系统名/日期/账号替换后，必须把"图内文字"列入检查清单**（结构图、流程图、登录页、表格页顶栏）。

### 六、字段类型/长度自相矛盾（批注外的硬伤）

表 4.1 `touxiang longtext 50`（longtext 不该带长度、图片不该直存）、`mima varchar 15`（存不下哈希）；
表 4.2 `Tupian longtext 500`。处置：图片字段统一 `varchar(200)` 存访问路径、密码 100、手机号 20；
`Id/Addtime/Tupian/Zhuyaobingyin` 统一小写。批注只点"头像"，同类字段一并修并写进修改说明。

### 七、摘要超页的最快压缩法是删空段，但会改全文分页

摘要+关键词被挤到第 II 页；删掉标题后与关键词前的 2 个空 Normal 段 + 文字微缩 → 回到 I 页，全文 58→57 页。
因此目录回写必须放在最后（见上）。另：本稿摘要页容量实测 ≈ 350 字 + 关键词 2 行。

### 验收
47 图=47 题注（`check_figures.py` PASS）、25 处上标覆盖 [1]..[23] 且按首现顺序、23 条文献编号连续、
18 表行列不变、目录 51 条页码 51/51 与渲染一致、`check_office.py` package PASS、57 页 PDF 逐页抽查。
新增通用工具：`scripts/check_figures.py`（图-题注-引用顺序核对，见陷阱八十七、八十八）。
'''
write(LOG, read(LOG) + LOG_ENTRY)
print('[OK] evolution-log.md 已追加 2026-10-17 条目')

# =====================================================================
# 3. docx-xml-patterns.md 追加代码模式
# =====================================================================
PATTERNS_ADD = r'''

## 拆开"图片 + 题注同段"：只搬非 drawing 的 run（2026-10-17 刘杨第二轮）

老稿常见一个 `<w:p>` 里既有 `<w:drawing>` 又有图题文字（例：`图5.6 奶牛信息界面图`）。
批量改图号/插图前先拆开，否则题注会跟着图片一起被移动或丢失。

```python
import copy
from lxml import etree
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
def qn(t): return '{%s}%s' % (W, t)

def split_image_caption(p):
    """返回新题注段（已插到 p 后面）；p 只保留含 drawing/imagedata 的 run。"""
    newp = etree.Element(qn('p'))
    pPr = p.find(qn('pPr'))
    if pPr is not None:
        newp.append(copy.deepcopy(pPr))          # 题注段沿用图片段的居中/字号
    moved = 0
    for child in list(p):
        if child.tag != qn('r'):
            continue
        has_pic = child.findall('.//' + qn('drawing')) or child.findall('.//{urn:schemas-microsoft-com:vml}imagedata')
        text = ''.join(t.text or '' for t in child.findall('.//' + qn('t')))
        if not has_pic and text.strip():
            newp.append(copy.deepcopy(child))     # 只搬文字 run，保留其 rPr
            p.remove(child)
            moved += 1
    if moved:
        p.addnext(newp)
    return newp if moved else None
```

拆完用 `check_figures.py` 复核：图片段落 text 不应再以 `图X.Y` 开头；图片数 == 题注数。

## 纯文本目录（无 PAGEREF 域、无 hyperlink）的页码回写（2026-10-17 刘杨第二轮）

目录形态有四种：TOC 域 / 仅 PAGEREF 域 / WPS 超链接 + 纯文本页码 / **纯文本 run（本稿）**。
最后一种既没有域也没有 hyperlink，`settings.xml` 也可能没有 `updateFields`，只能手工回写：

```python
# 目录段 run 结构：['', '一、 绪论', '\t', '', '', '1', '']  —— 页码是 tab 之后的独立数字 run
seen_tab = False
for r in p.runs:
    if '\t' in r.text:
        seen_tab = True
        continue
    if seen_tab and re.fullmatch(r'[IVX]+|\d+', r.text.strip()):
        r.text = new_page      # 只改这一条
        break
```

页码来源：`convert` 出 PDF → 按页抽行 → 用**行级 + 剥编号前缀等值**匹配标题（不能用 `contains`，
"系统分析"会被正文提及处命中），单指针按文档顺序推进；front matter 用页脚标签 `I/II`。
回写后必须**再转一次 PDF**做不动点校验（本次 51/51）。回写时机必须在分页定型之后（见陷阱九十）。

## zip 内替换单张 media（不重新打包正文）（2026-10-17 刘杨第二轮）

只换一张图（如重绘图 4.1）时，不要用 save_docx 重打包整包：直接按条目复制、命中目标换字节：

```python
import shutil, zipfile
with zipfile.ZipFile(src, 'r') as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == 'word/media/image3.png':
            data = open(new_png, 'rb').read()
        zout.writestr(item, data)          # 保留原条目属性/压缩方式
shutil.move(tmp, src)
```

替换前后**像素尺寸保持一致**（同一 `wp:extent` 下显示大小不变，分页不受影响）；替换后必须重转 PDF 目视。

## PIL 重绘"结构图内的标题框"（2026-10-17 刘杨第二轮）

全文替换系统名时，结构图/流程图**框内的旧名称**改不到。重绘步骤：

1. 用灰度数组量出标题框边框：逐行统计暗点数，找上下横线与左右竖线（本图 702x352：框 x=141..553、y=22..54）；
2. 白填充框区（比边框大 2—3px），按原圆角/线宽重画框：`rounded_rectangle(radius=9, width=2)`；
3. **同字体**（宋体 `simsun.ttc`）按原字号（21px）重绘文字，文字宽度先 `textbbox` 量，居中放置；
4. 新框可比原框宽（字多时），但**整图像素尺寸必须与原图一致**，否则 `wp:extent` 显示比例变化、分页可能抖动；
5. 存 PNG 后按上一条 zip 方式替换；转 PDF 抽检该页。

判据：`grep 旧名` 只能证明文本层；图片内文字要**逐张抽查**（结构图、流程图、登录页、表格页顶栏）。
'''
write(PATTERNS, read(PATTERNS) + PATTERNS_ADD)
print('[OK] docx-xml-patterns.md 已追加 4 个代码模式')
