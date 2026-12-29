# -*- coding: utf-8 -*-
"""黄敏《基于Web的游戏资讯信息系统的设计与实现》—— 2026-09-30 按《修改意见9.30》修改

修改意见四条：
一、文档格式：目录与正文章节逐项核对；图表补编号（表6-1、表6-5、表6-6缺题注；
    第5章出现两个"图5-10"重号）。
二、绪论"系统概述"技术描述与后文矛盾：后端"采用Java Web开发技术实现" → "采用Spring Boot框架实现"。
三、结论提到"采用了模板引擎"但正文无对应内容 → 删除该表述。
四、参考文献逐条按 GB/T 7714-2015 规范化（补齐[5][7]出版地与页码、统一标点、
    去掉不一致的 DOI 尾巴），并在正文"国内外研究现状"补齐 10 处上标引用。

可复现：脚本从备份重新生成输出文件。
    python tasks/huangmin_20260930.py --base "<备份>" --out "<输出>"
"""
import argparse
import copy
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, '..', 'scripts'))

import docxlib as D  # noqa: E402
from lxml import etree  # noqa: E402

W = D.W
qn = D.qn
Q = D.Q  # 上标编号占位符

# --------------------------------------------------------------------------
# 意见二：绪论"系统概述"后端技术描述（Java Web → Spring Boot，与第2章、结论统一）
# --------------------------------------------------------------------------
OVERVIEW_OLD = '采用Java Web开发技术实现'
OVERVIEW_NEW = '采用Spring Boot框架实现'
OVERVIEW_PREFIX = '后端服务：采用'

# 系统需求分析里的同一处泛指（"采用Java Web框架技术"）一并统一，避免与前文再矛盾
MAINTAIN_PREFIX = '首先系统应该做到可扩展性好'
MAINTAIN_OLD = '采用Java Web框架技术'
MAINTAIN_NEW = '采用Spring Boot框架技术'

# --------------------------------------------------------------------------
# 意见三：结论删除"模板引擎"（正文无对应实现内容）
# --------------------------------------------------------------------------
TEMPLATE_ENGINE_OLD = '并采用了模板引擎和数据持久化技术'
TEMPLATE_ENGINE_NEW = '并采用了数据持久化技术'

# --------------------------------------------------------------------------
# 意见一：补齐缺失的表题注（题注在表上方，与既有 表6-2/6-3/6-4 体例一致）
#     (表上方正文段前缀, 题注文本)
# --------------------------------------------------------------------------
CAPTION_SPECS = [
    ('用户注册测试用例按照系统注册流程进行设计', '表6-1\u3000注册测试用例表'),
    ('热门游戏排行板块根据网站用户对游戏内容的浏览量', '表6-5\u3000热门游戏排行测试用例表'),
    ('用户登录网站后，可以在论坛板块选择自己感兴趣的游戏论坛进行交流', '表6-6\u3000网站论坛测试用例表'),
]
# 以既有题注段为格式模板（居中、行距360，与全文其他题注完全一致）
CAPTION_TEMPLATE_TEXT = '表6-2\u3000登录测试用例表'

# --------------------------------------------------------------------------
# 意见一：第5章图号重号修正（两个"图5-10"→ 其后依次顺延一位）
#     锚点：第1个"图5-10"题注（资讯类别管理模块）保持不动，其后全部 +1
# --------------------------------------------------------------------------
FIG_ANCHOR_TEXT = '图5-10 资讯类别管理模块'
FIG_REGION_END = '系统测试'
FIG_SHIFT = [('5-13', '5-14'), ('5-12', '5-13'), ('5-11', '5-12'), ('5-10', '5-11')]

# --------------------------------------------------------------------------
# 意见四：参考文献（GB/T 7714-2015 顺序编码制）
#     [5][7]为专著，补"出版地"与"引文页码"；[2][10]为无卷期刊，用"年(期)"；
#     统一"题名[J]."无空格、卷(期)紧排；去掉只出现在部分条目上的 DOI 尾巴。
# --------------------------------------------------------------------------
REFERENCES = [
    '[1]蒋琳,张中天,周天平,等. 基于ASP.NET Core MVC框架的智慧检查预约系统的构建与应用[J]. '
    '中国医学装备, 2026, 23(4): 96-102.',
    '[2]陈奕含. 基于Web挖掘技术的网络舆情监测系统设计[J]. 数字通信世界, 2025(12): 88-90.',
    '[3]张慧. 基于Web的学生成绩管理系统设计[J]. 信息与电脑, 2025, 37(23): 112-114.',
    '[4]贾薇,糜梅. 基于Web的定制化数据采集系统设计[J]. 电脑知识与技术, 2025, 21(27): 48-54.',
    '[5]凌财进,曾婷,吴洲. Web前端开发基础[M]. 北京: 中国铁道出版社, 2025: 16-65.',
    '[6]陈宇,李亚南. 基于Web的员工管理系统设计与实现[J]. 科技创新与应用, 2025, 15(16): 129-132.',
    '[7]吴蓓,陈桂芳,雷莹,等. 网页设计与制作项目化实训教程[M]. 成都: 西南财经大学出版社, 2025: 1-236.',
    '[8]张日花. 基于HTML5的响应式环保网站设计与实现[J]. 现代信息科技, 2023, 7(13): 88-91.',
    '[9]马鑫,严张凌. 基于Android的游戏资讯应用开发[J]. 信息与电脑(理论版), 2020, 32(15): 89-90.',
    '[10]许亮,梁晔,马楠. 游戏资讯和交流平台的设计与实现[J]. 科技广场, 2017(6): 177-183.',
]

# 正文"国内外研究现状"：按文献序号顺序补齐 10 处上标引用（Q 占位符）
LITERATURE_REVIEW = (
    '国内游戏市场规模持续扩张，游戏资讯类Web平台需求不断提升。'
    '蒋琳等（2026）基于ASP.NET Core MVC框架构建智慧检查预约系统，'
    '其分层架构设计与后端业务实现思路，可为Web信息系统的模块划分与后端开发提供参考' + Q + '1' + Q + '。'
    '陈奕含（2025）研究基于Web挖掘技术的网络舆情监测系统，'
    '其Web信息采集、内容分析思路可为游戏资讯平台的信息抓取、内容筛查提供参考' + Q + '2' + Q + '。'
    '张慧（2025）围绕基于Web的学生成绩管理系统开展设计，'
    '对B/S架构下Web信息系统的模块划分、数据库设计、增删改查业务实现给出可借鉴的实现思路' + Q + '3' + Q + '。'
    '贾薇、糜梅（2025）研究基于Web的定制化数据采集系统设计，'
    '对Web平台的数据接收、存储处理、表单交互实现有借鉴意义' + Q + '4' + Q + '。'
    '凌财进、曾婷、吴洲（2025）在Web前端开发基础著作中阐述HTML、CSS等前端技术的应用，'
    '为游戏资讯系统页面布局、轮播展示、交互效果实现提供技术理论支撑' + Q + '5' + Q + '。'
    '陈宇、李亚南（2025）完成基于Web的员工管理系统设计与实现，'
    '在后台权限管理、用户信息管控方面的设计方案，可迁移应用到本系统管理员后台模块' + Q + '6' + Q + '。'
    '吴蓓、陈桂芳、雷莹（2025）的网页设计与制作项目化实训教程，讲解Web网站整体页面设计规范，'
    '对游戏资讯网站前端页面美观性、易用性设计具备参考价值' + Q + '7' + Q + '。'
    '张日花（2023）基于HTML5实现响应式环保网站，其响应式布局与多终端适配方案，'
    '对提升游戏资讯网站的跨设备浏览体验具有参考价值' + Q + '8' + Q + '。'
    '马鑫、严张凌（2020）实现基于Android的游戏资讯应用开发，阐述游戏资讯平台的业务逻辑，'
    '为Web版游戏资讯系统的功能梳理提供思路' + Q + '9' + Q + '。'
    '许亮、梁晔、马楠（2017）设计实现游戏资讯和交流平台，完成资讯展示、玩家社区交流基础功能，'
    '为本系统的模块划分、论坛交互功能设计提供实践参考' + Q + '10' + Q + '。'
)
LITERATURE_REVIEW_PREFIX = '国内游戏市场规模持续扩张'


# --------------------------------------------------------------------------
# 定位辅助（只在 body 直属段落里找，避免命中表格单元格文本）
# --------------------------------------------------------------------------
def body(root):
    return root.find(qn('body'))


def body_paras(root):
    return [el for el in body(root) if el.tag == qn('p')]


def find_body_para(root, prefix, exact=False):
    for p in body_paras(root):
        t = D.get_text(p).strip()
        if (t == prefix) if exact else t.startswith(prefix):
            return p
    return None


def table_after_para(anchor):
    """anchor 段之后第一张表（允许中间夹空段落）。"""
    el = anchor
    while True:
        el = el.getnext()
        if el is None:
            return None
        if el.tag == qn('tbl'):
            return el
        if el.tag == qn('p') and D.get_text(el).strip():
            return None


def set_para_text(p, text):
    """整段重写，保留 pPr 与首个 run 的 rPr。

    守卫：段内若含浮动/内嵌对象（drawing/pict/object）则拒绝整段重写——
    本次实战中"图5-13 交流主题模块管理"这一段的图片与题注在**同一个段落**里，
    整段重写会把图片连同书签一起删掉。
    """
    for tag in ('drawing', 'pict', 'object', 'bookmarkStart', 'bookmarkEnd',
                'commentRangeStart', 'commentRangeEnd', 'fldChar'):
        if p.find('.//' + qn(tag)) is not None:
            raise SystemExit('段落内含 w:%s，禁止整段重写: %s'
                             % (tag, D.get_text(p)[:40]))
    D.set_text(p, text)


def replace_in_texts(p, old, new):
    """只在 w:t 文本节点内替换，段落其余内容（图片、书签、域）原样保留。"""
    n = 0
    for t in p.findall('.//' + qn('t')):
        if t.text and old in t.text:
            t.text = t.text.replace(old, new)
            n += 1
    return n


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--base', required=True)
    ap.add_argument('--out', required=True)
    args = ap.parse_args()

    z, root, _ = D.open_docx(args.base)
    report = []

    # ---------------- 意见二：绪论系统概述 ----------------
    p = find_body_para(root, OVERVIEW_PREFIX)
    if p is None:
        raise SystemExit('未找到"后端服务：采用..."段落')
    txt = D.get_text(p)
    if OVERVIEW_OLD not in txt:
        raise SystemExit('后端服务段未包含 %r，实际: %s' % (OVERVIEW_OLD, txt[:80]))
    set_para_text(p, txt.replace(OVERVIEW_OLD, OVERVIEW_NEW))
    report.append('意见二：绪论系统概述 %s → %s' % (OVERVIEW_OLD, OVERVIEW_NEW))

    p = find_body_para(root, MAINTAIN_PREFIX)
    if p is None:
        raise SystemExit('未找到系统需求分析段')
    txt = D.get_text(p)
    if MAINTAIN_OLD not in txt:
        raise SystemExit('系统需求分析段未包含 %r' % MAINTAIN_OLD)
    # 该段尾部挂有 6 个 bookmarkStart（目录书签），只能改文本节点，不能整段重写
    if not replace_in_texts(p, MAINTAIN_OLD, MAINTAIN_NEW):
        raise SystemExit('系统需求分析段文本替换未命中')
    report.append('意见二：系统需求分析 %s → %s（统一技术表述）' % (MAINTAIN_OLD, MAINTAIN_NEW))

    # ---------------- 意见三：结论删除模板引擎 ----------------
    p = find_body_para(root, '在本次系统探究中')
    if p is None:
        raise SystemExit('未找到结论首段')
    txt = D.get_text(p)
    if TEMPLATE_ENGINE_OLD not in txt:
        raise SystemExit('结论段未包含 %r' % TEMPLATE_ENGINE_OLD)
    set_para_text(p, txt.replace(TEMPLATE_ENGINE_OLD, TEMPLATE_ENGINE_NEW))
    report.append('意见三：结论删除"模板引擎"表述')

    # ---------------- 意见一：补齐表题注 ----------------
    proto = find_body_para(root, CAPTION_TEMPLATE_TEXT, exact=True)
    if proto is None:
        raise SystemExit('未找到题注模板段 %r' % CAPTION_TEMPLATE_TEXT)
    for anchor_prefix, caption in CAPTION_SPECS:
        anchor = find_body_para(root, anchor_prefix)
        if anchor is None:
            raise SystemExit('未找到表题注锚点段: %s' % anchor_prefix)
        tbl = table_after_para(anchor)
        if tbl is None:
            raise SystemExit('锚点段之后未找到表格: %s' % anchor_prefix)
        new_p = copy.deepcopy(proto)
        set_para_text(new_p, caption)
        tbl.addprevious(new_p)
        report.append('意见一：新增表题注 %s' % caption)

    # ---------------- 意见一：图5-10 重号顺延 ----------------
    paras = body_paras(root)
    anchor_idx = None
    end_idx = None
    for i, el in enumerate(paras):
        t = D.get_text(el).strip()
        if anchor_idx is None and t == FIG_ANCHOR_TEXT:
            anchor_idx = i
            continue
        if anchor_idx is not None and t == FIG_REGION_END:
            end_idx = i
            break
    if anchor_idx is None:
        raise SystemExit('未找到图号锚点 %r' % FIG_ANCHOR_TEXT)
    if end_idx is None:
        end_idx = len(paras)
    shifted = []
    for el in paras[anchor_idx + 1:end_idx]:
        t = D.get_text(el).strip()
        for old, new in FIG_SHIFT:
            if old in t:
                hits = replace_in_texts(el, old, new)
                if not hits:
                    raise SystemExit('图号替换未命中 w:t: %s' % t[:40])
                shifted.append('%s -> %s' % (t[:24], t.replace(old, new)[:24]))
                break
    if len(shifted) != 8:
        raise SystemExit('图号顺延段数异常: %d (%s)' % (len(shifted), shifted))
    report.append('意见一：图5-10重号顺延 %d 处（图5-11~图5-14）' % len(shifted))

    # ---------------- 意见四：参考文献规范化 ----------------
    ref_paras = [el for el in body_paras(root) if re.match(r'^\[[0-9]+\]', D.get_text(el).strip())]
    if len(ref_paras) != len(REFERENCES):
        raise SystemExit('参考文献条数不符: 实际 %d, 预期 %d' % (len(ref_paras), len(REFERENCES)))
    for el, new_text in zip(ref_paras, REFERENCES):
        set_para_text(el, new_text)
    report.append('意见四：参考文献 %d 条按 GB/T 7714 重排' % len(REFERENCES))

    # ---------------- 意见四：正文上标引用 ----------------
    p = find_body_para(root, LITERATURE_REVIEW_PREFIX)
    if p is None:
        raise SystemExit('未找到"国内外研究现状"正文段')
    set_para_text(p, LITERATURE_REVIEW)
    report.append('意见四：国内外研究现状补齐 10 处上标引用')

    # ---------------- 目录：打开时自动刷新（TOC 为域） ----------------
    new_settings, added = D.enable_update_fields(z.read(D.SETTINGS))
    report.append('目录：settings.xml updateFields = true（%s）' % ('新增' if added else '已存在'))
    z.close()

    D.save_root(args.out, args.base, root, extra={D.SETTINGS: new_settings})
    print('\n'.join(report))
    print('已写出: %s' % args.out)


if __name__ == '__main__':
    main()
