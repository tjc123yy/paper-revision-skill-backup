# -*- coding: utf-8 -*-
"""引用编号方案：按正文首次出现顺序编号（GB/T 7714 顺序编码制）。

26 条文献，全部为 2022—2026 年公开发表文献，逐条经检索核验
（核验证据见 _task/lichengru/refs_evidence.md）。

关键约束（决定了编号顺序）：
  * 第 1 章的 24 处引用必须占用 [1]..[24]，这样既有的 2 条保留文献
    （原 [1] 郭林盛、原 [9] 许诺，内容与位置都合适）可以顺理成章地
    排到 [25][26]，整篇编号保持连续。
  * 第 2—6 章的引用重新绑定到这 26 条里的合适条目。
"""

# key -> (GB/T 7714 条目文本, 年份, 主题)
REFS = [
    ('fan2026',
     '樊悦芹,赵冰,王培昊. 基于SpringBoot的校园闲置物品交易系统设计与实现[J]. '
     '无线互联科技, 2026, 23(9): 109-112.', 2026, 'A'),
    ('zhang2023',
     '张娅妮,陈永春. 校园二手资源共享平台的设计与实现[J]. '
     '现代信息科技, 2023, 7(13): 6-12,7.', 2023, 'A'),
    ('song2026',
     '宋鹏,曾晓红,荆涵筠,等. 基于智能技术的高校循环商品交易共享平台构建与实践[J]. '
     '可持续发展, 2026, 16(1): 186-193.', 2026, 'C'),
    ('lin2024',
     '林可欣,闻娱. C2B2C模式下的二手交易平台研究——以多抓鱼为例[J]. '
     '电子商务评论, 2024, 13(4): 4913-4920.', 2024, 'C'),
    ('cheng2024',
     '程荟. 高校线下二手交易平台构建路径分析——以铜陵学院为例[J]. '
     '现代市场营销, 2024, 14(4): 130-136.', 2024, 'A'),
    ('mu2024',
     '慕银平,徐彦. 垂直二手交易平台商业模式价值逻辑研究——基于扎根理论的探索性'
     '案例分析[J]. 工业工程与管理, 2024, 29(5): 202-214.', 2024, 'C'),
    ('pan2023',
     '潘越,纪翔阁,杨玲玲,等. 网络司法拍卖与信贷资源供给[J]. '
     '金融研究, 2023, (11): 170-187.', 2023, 'B'),
    ('li2023',
     '李永刚,王瑞敏,安琳琳,等. 基于焦点的在线英式拍卖决策方法[J]. '
     '中国管理科学, 2023, 31(3): 92-101.', 2023, 'B'),
    ('shen2022',
     '沈玉燕,蒋长兵,钱言. 未来社区场景下共享经济平台的逆向物流运行模式——'
     '以闲鱼平台为例[J]. 商业经济研究, 2022, (4): 106-109.', 2022, 'C'),
    ('chen2024b',
     '陈思芊. 基于以太坊技术和C2B2C模式的社区式综合类二手商品交易平台研究[J]. '
     '办公自动化, 2024, 29(5): 87-90.', 2024, 'C'),
    ('lidong2023',
     '李冬. 基于ASP.NET的大学生跳蚤市场服务平台设计[J]. '
     '智能城市, 2023, 9(11): 6-8,3.', 2023, 'A'),
    ('yin2023',
     '殷梅雨,肖月,周慧珍. 基于“互联网+”的校园二手交易平台发展对策研究[J]. '
     '现代商贸工业, 2023, 44(23): 23-25.', 2023, 'C'),
    ('cao2023',
     '曹振兴,刘亚娇. 绿色校园背景下的二手交易平台[J]. '
     '数字通信世界, 2023, (1): 75-77.', 2023, 'C'),
    ('zhangxj2023',
     '张先进,李飞帆. 高校二手物品中介信息化平台良性运行路径探析[J]. '
     '中国新通信, 2023, 25(13): 51-53.', 2023, 'C'),
    ('lihm2022',
     '李浩明. 二手车交易平台的设计与实现[J]. '
     '现代信息科技, 2022, 6(23): 21-24.', 2022, 'A/B'),
    ('gong2023',
     '宫汝凯. 电力市场竞价上网的拍卖机制设计[J]. '
     '中国管理科学, 2023, 31(10): 30-39.', 2023, 'B'),
    ('ju2024',
     'JU Y, WANG Y, YANG J, et al. Optimizing reserve decisions in relief '
     'supply chains with a blockchain-supported second-hand e-commerce '
     'platform[J]. Journal of Theoretical and Applied Electronic Commerce '
     'Research, 2024, 19(3): 1869-1892.', 2024, 'F'),
    ('naboureh2023',
     'NABOUREH K, MAKUI A, SAJADI S J, et al. Online hybrid Dutch auction '
     'with both private and common value components and counteracting '
     'overpayments[J]. Electronic Commerce Research and Applications, '
     '2023, 59: 101247.', 2023, 'F'),
    ('chenq2024',
     'CHEN Q, WANG X, YANG C, et al. Reverse double auction mechanism: an '
     'efficient algorithm for e-commerce platform operations[J]. '
     'Electronic Commerce Research and Applications, 2024, 65: 101401.',
     2024, 'F'),
    ('yao2025',
     '姚佰允,张豪,杜瑞庆. 基于SpringBoot与Vue的学院人员管理系统设计与实现[J]. '
     '无线互联科技, 2025, 22(2): 78-83.', 2025, 'D'),
    ('wang2024',
     '王海涛. 基于SpringBoot的高校信息管理系统设计与实现[D]. '
     '济南: 山东大学, 2024.', 2024, 'D'),
    ('sheng2026',
     '盛昌鑫. 基于微信小程序的低压电器选型系统开发与实现[J]. '
     '无线互联科技, 2026, 23(5): 28-33.', 2026, 'D'),
    ('long2023',
     '龙芳,吴勇灵. 微信小程序购物系统的设计与实现[J]. '
     '现代信息科技, 2023, 7(23): 25-30.', 2023, 'D'),
    ('zhang2025',
     '张梦娟. 面向民办高校的生成式AI软件测试教学模式构建与路径探索[J]. '
     '无线互联科技, 2026, 23(7): 124-128.', 2026, 'E'),
    ('guo2024',
     '郭林盛,张晓艳,赵妍,等. 基于微信云开发实现校园二手交易的平台设计[J]. '
     '现代计算机, 2024, 30(22): 185-190.', 2024, 'A'),
    ('xu2022',
     '许诺,高耀,周文柱. 基于改进协同过滤算法的校园二手交易系统研究[J]. '
     '现代计算机, 2022, 28(16): 101-105.', 2022, 'A'),
]

# 正文引用点 -> 文献 key。编号由 key 在 REFS 中的位置（1-based）决定，
# 不手写数字，避免"编号与条目错位"。
CITE = {
    # ---- 1.1 课题研究背景 ----
    'bg1': 'fan2026',          # 校园闲置物品交易系统（校园场景需求）
    'bg2': 'zhang2023',        # 校园二手资源共享平台
    # ---- 1.2 国内研究现状 ----
    'dom1_1': 'song2026',      # 高校循环商品交易共享平台
    'dom1_2': 'lin2024',       # 多抓鱼 C2B2C
    'dom1_3': 'cheng2024',     # 高校线下二手交易平台
    'dom1_4': 'mu2024',        # 垂直二手平台商业模式
    'dom1_5': 'pan2023',       # 网络司法拍卖
    'dom1_6': 'li2023',        # 在线英式拍卖决策方法
    'dom1_7': 'shen2022',      # 闲鱼逆向物流
    'dom1_8': 'chen2024b',     # 区块链二手交易平台
    'dom1_9': 'lidong2023',    # 大学生跳蚤市场
    'dom1_10': 'yin2023',      # 校园二手平台发展对策
    'dom2_1': 'cao2023',       # 绿色校园二手交易平台
    'dom2_2': 'zhangxj2023',   # 高校二手中介信息化平台
    'dom2_3': 'lihm2022',      # 二手车交易平台（含竞拍模块）
    # ---- 1.2 述评 ----
    'dom_review': 'gong2023',  # 拍卖机制设计
    # ---- 1.3 国外研究现状 ----
    'intl1': 'ju2024',         # 区块链支撑的二手电商
    'intl2': 'naboureh2023',   # 混合荷兰式拍卖
    'intl3': 'chenq2024',      # 逆向双重拍卖机制
    # ---- 1.4 研究意义 ----
    'sig': 'yao2025',          # SpringBoot+Vue 管理系统
    # ---- 1.6 研究内容与研究方法 ----
    'method': 'zhang2025',     # 软件测试方法
    # ---- 第 2 章 ----
    'ch2_arch': 'long2023',    # 分层实现与前端交互
    'ch2_mybatis': 'wang2024', # SpringBoot 信息管理系统
    # ---- 第 3 章 ----
    'ch3_front': 'sheng2026',  # 前后端数据交互
    # ---- 第 4 章 ----
    'ch4_db': 'guo2024',       # 校园二手平台数据设计
    # ---- 第 5 章 ----
    'ch5_method': 'zhang2025',
    'ch5_perf': 'wang2024',
    'ch5_bug': 'zhang2025',
    # ---- 第 6 章 ----
    'ch6_value': 'xu2022',     # 智能推荐/协同过滤
    'ch6_future': 'xu2022',
}

ORDER = [k for k, _t, _y, _th in REFS]
NUM = {k: i + 1 for i, k in enumerate(ORDER)}
BY_KEY = {k: (i + 1, t, y, th) for i, (k, t, y, th) in enumerate(REFS)}


def number(key):
    return NUM[CITE[key]]


def ref_key(key):
    return CITE[key]


def entry(key):
    return BY_KEY[key]


def all_entries():
    """返回 [(编号, 条目文本)]，按编号排序。"""
    return [(i + 1, t) for i, (k, t, y, th) in enumerate(REFS)]


if __name__ == '__main__':
    import collections
    print('文献总数:', len(REFS))
    yrs = collections.Counter(r[2] for r in REFS)
    print('年份分布:', dict(sorted(yrs.items())))
    print('最早年份:', min(r[2] for r in REFS))
    dup = [k for k, c in collections.Counter(ORDER).items() if c > 1]
    print('重复 key:', dup or '无')
    used = sorted(set(NUM[k] for k in CITE.values()))
    print('正文引用编号集合:', used)
    print('覆盖 1..%d:' % len(REFS), used == list(range(1, len(REFS) + 1)))
    bad = sorted(set(k for k in CITE.values() if k not in NUM))
    print('未定义 key:', bad or '无')
    for i, txt in all_entries():
        print('[%2d] %s' % (i, txt))
