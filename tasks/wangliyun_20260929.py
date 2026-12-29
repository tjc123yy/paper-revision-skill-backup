# -*- coding: utf-8 -*-
"""任务脚本：王丽芸论文修改（2026-09-29）

意见（王丽芸\\修改意见.txt）：
    1. 英文摘要、关键词重新写
    2. 参考文献必须近5年、真实知网可查（原 12 条系伪造）
    3. 参考文献需要在正文中引用

做法：
    * 英文摘要按中文摘要忠实重写（原文是另一篇"运动目标检测"论文的摘要）
    * 参考文献替换为 12 条已核验的真实文献，编号按**正文首次引用顺序**（GB/T 7714 顺序编码制）
    * 正文按位置插入上标引用
    * 顺带在 settings.xml 写入 updateFields，让 Word 打开时刷新目录页码

从备份重新生成，不修改原文件：
    SRC -> BAK（备份） -> OUT（王丽芸_已修改.docx）
"""
import os
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), 'scripts'))

import docxlib as D   # noqa: E402

ROOT = os.path.dirname(HERE)                     # paper-revision/
WS = os.path.dirname(ROOT)                       # 论文修改/
SRC = os.path.join(WS, '王丽芸', '王丽芸.docx')
BAK = os.path.join(WS, '王丽芸', '王丽芸_备份.docx')
OUT = os.path.join(WS, '王丽芸', '王丽芸_已修改.docx')

# ---------------------------------------------------------------- 英文摘要

EN_ABSTRACT = (
    'Industrial production is becoming increasingly continuous and automated. '
    'As a fundamental link that ensures personal safety and stable equipment operation, '
    'the reliability of the grounding system directly affects the overall safety level of '
    'the power supply and distribution system. Focusing on the safety hazards of industrial '
    'electrical grounding systems and the corresponding optimization countermeasures, this '
    'paper systematically reviews journal articles and standards published in the past five '
    'years through a literature research method, and supplements this with on-site '
    'observation and interviews with practitioners to obtain first-hand information on the '
    'operating condition of grounding devices and to analyse typical hazard cases. The study '
    'finds that excessive grounding resistance, corrosion and ageing of grounding bodies, '
    'incomplete equipotential bonding, and inadequate detection and maintenance are the four '
    'most prominent hazards in industrial sites. Their causes can be attributed to '
    'insufficient estimation in design and selection, inadequate anti-corrosion performance '
    'of materials, lax control in construction acceptance, and the absence of operation and '
    'maintenance management systems. Accordingly, targeted optimization countermeasures are '
    'proposed, including improving resistance-reduction measures and grounding grid layout, '
    'selecting corrosion-resistant grounding materials, perfecting equipotential bonding '
    'techniques, and establishing a regular detection and maintenance management system. The '
    'conclusions can provide engineering references for the design and selection, '
    'construction acceptance, and operation and maintenance of grounding systems in similar '
    'industrial enterprises.'
)

EN_KEYWORDS = (
    'Key words: industrial electrical grounding system; safety hazard; grounding '
    'resistance; equipotential bonding; optimization countermeasures'
)

# ------------------------------------------------- 参考文献（按正文首次引用顺序）

REFERENCES = [
    '梁作放, 刘效斌, 潘华. 新型电力系统关键技术与展望[J]. 黑龙江电力, 2025, 47(1): 24-29+50.',
    '唐径. 电力系统中的接地技术应用分析[J]. 集成电路应用, 2023, 40(7): 306-308.',
    '范贤达, 黄琛. 电力系统的接地技术分析与展望[J]. 集成电路应用, 2021, 38(6): 78-79.',
    '何云春. 大型水电站接地网问题研究[D]. 昆明: 昆明理工大学, 2022.',
    '孙培良, 富豪, 李来鸿, 等. 变电站接地网扫描与腐蚀诊断技术的应用[J]. 上海电气技术, 2024, 17(4): 26-31.',
    '李志忠, 汤亮亮, 王森, 等. 基于感应视磁阻抗法的接地网拓扑结构和故障的检测系统[J]. 腐蚀与防护, 2021, 42(3): 57-63.',
    '陈梅烟. 分布式等电位接地网与变电站主接地网连接方式探讨[J]. 电子元器件与信息技术, 2024(9).',
    '国家能源局. 电力设备预防性试验规程: DL/T 596—2021[S]. 北京: 中国电力出版社, 2021.',
    '吴德勇, 方余, 陈春超, 等. 基于共面补偿瞬变电磁法的接地网检测技术研究[J]. 工程地球物理学报, 2025, 22(6): 758-766.',
    '薛炳磊, 兰峰, 张盛晰, 等. 基于改进生成对抗网络的变电站接地网故障太赫兹层析成像[J]. 红外技术, 2025, 47(2): 257-263.',
    '邓桥培. 关于低压配电设计接地和等电位联结的探讨[J]. 电气技术与经济, 2024(12).',
    '吴长有. 建筑电气安装工程防雷接地施工技术[J]. 江苏建材, 2023(5).',
]

# ------------------------------------------------- 正文引用插入点（段落文本前缀 -> 引用编号）

CITATIONS = [
    ('工业生产的连续化与自动化程度不断提高', [1, 2]),
    ('国外对工业电气接地系统的研究起步较早', [3, 4, 5, 6, 7]),
    ('工业电气接地系统的设计与施工须以现行国家标准和行业规范为依据', [8]),
    ('接地系统的检测与维护工作在实际运行中往往流于形式', [9]),
    ('土壤电阻率偏高与设计选型不当是接地电阻超标的直接来源', [10]),
    ('等电位联结应覆盖总等电位与辅助等电位两个层级', [11, 12]),
    ('检测与维护制度应明确周期、项目与责任分工', [8, 9]),
]


def find_by_prefix(root, prefix):
    for p in D.iter_paras(root):
        if D.get_text(p).strip().startswith(prefix):
            return p
    return None


def main():
    if not os.path.isfile(SRC):
        print('源文件不存在:', SRC)
        return 2

    # 1) 备份（原文件保持不动）
    if not os.path.isfile(BAK):
        shutil.copyfile(SRC, BAK)
        print('已备份 ->', os.path.basename(BAK))
    else:
        print('备份已存在，沿用 ->', os.path.basename(BAK))

    # 2) 从备份打开
    z, root, _b = D.open_docx(BAK)
    paras = list(D.iter_paras(root))
    print('段落总数:', len(paras))

    # 3) 英文摘要
    p = find_by_prefix(root, 'Moving target detection')
    if p is None:
        print('!! 未找到英文摘要段（应以上述英文开头）')
        return 3
    D.set_text(p, EN_ABSTRACT)
    print('英文摘要已重写 ->', len(EN_ABSTRACT), '字符')

    # 4) 英文关键词
    p = find_by_prefix(root, 'Keywords:')
    if p is None:
        print('!! 未找到英文关键词段')
        return 3
    D.set_text(p, EN_KEYWORDS)
    print('英文关键词已重写')

    # 5) 参考文献条目替换（原有 12 条，逐条覆盖）
    ref_paras = [q for q in D.iter_paras(root)
                 if D.get_text(q).strip().startswith('[')
                 and ']' in D.get_text(q).strip()[:6]]
    print('原有参考文献条数:', len(ref_paras))
    if len(ref_paras) != len(REFERENCES):
        print('!! 条数与预期不符（预期 %d），中止' % len(REFERENCES))
        return 3
    for i, q in enumerate(ref_paras):
        D.set_text(q, '[%d] %s' % (i + 1, REFERENCES[i]))
    print('参考文献已替换为 %d 条真实文献' % len(REFERENCES))

    # 6) 正文插入上标引用
    inserted = 0
    for prefix, nums in CITATIONS:
        q = find_by_prefix(root, prefix)
        if q is None:
            print('!! 未找到引用插入点:', prefix[:24])
            return 3
        text = D.get_text(q)
        marks = ''.join(D.Q + str(n) + D.Q for n in nums)
        D.set_text(q, text + marks)
        inserted += len(nums)
        print('  插入引用 %s -> %s…' % (nums, prefix[:20]))
    print('正文引用标记合计:', inserted)

    # 7) updateFields：让 Word 打开时刷新目录页码
    settings = z.read(D.SETTINGS)
    new_settings, added = D.enable_update_fields(settings)
    print('settings.xml updateFields:', '已写入' if added else '已存在')

    # 8) 打包输出（不动原文件）
    D.save_root(OUT, BAK, root, extra={D.SETTINGS: new_settings},
                drop_comments=False)
    print('已输出:', OUT)
    return 0


if __name__ == '__main__':
    sys.exit(main())
