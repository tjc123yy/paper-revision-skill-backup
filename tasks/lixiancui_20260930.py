# -*- coding: utf-8 -*-
"""任务脚本：李先翠论文修改（2026-09-30）

意见（李先翠\\修改意见.txt，仅一条）：
    参考文献需要15个，知网真实可查的，近5年的

做法：
    * 原有 10 条（含 2019/2020 两条，超出"近5年"）全部替换为 15 条已核验文献，
      年份区间 2021—2026，全部来自 CNKI 收录期刊的正式参考文献表 / 期刊门户页；
    * 编号按 GB/T 7714 顺序编码制：**正文首次引用顺序**，不是按主题分组；
    * 正文按位置插入上标引用（共 24 处），编号 1..15 全部被引用到；
    * 顺带修正封面「学号 / 姓名」两栏内容互换的笔误；
    * settings.xml 写入 updateFields，让 Word 打开时刷新目录页码
      （正文未改页码，但参考文献条数由 10 增至 15，"参考文献"条目页码可能变化）。

从备份重新生成，不修改原文件：
    SRC -> BAK（备份） -> OUT（_已修改）
"""
import os
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), 'scripts'))

import docxlib as D   # noqa: E402

ROOT = os.path.dirname(HERE)                     # paper-revision/
WS = os.path.dirname(ROOT)                       # 论文修改/
SRC = os.path.join(WS, '李先翠', '李先翠-论文修改9.29.docx')
BAK = os.path.join(WS, '李先翠', '李先翠-论文修改9.29_备份.docx')
OUT = os.path.join(WS, '李先翠', '李先翠-论文修改9.29_已修改.docx')

# ---------------------------------------------------------------------------
# 参考文献（按正文首次引用顺序编号，全部近5年＝2021—2026）
# 每条的来源见交付说明：均为 CNKI 收录期刊的正式参考文献表/期刊门户著录
# ---------------------------------------------------------------------------
REFERENCES = [
    # 1  研究背景：社区药学服务开展现状
    '乔曼华, 吴文辉, 刘真伟, 等. 上海市社区药学服务开展现状[J]. 中国全科医学, 2022, 25(28): 3562-3568.',
    # 2  研究背景：老年慢病患者多重用药
    '陈晓敏, 张丽娜, 李友佳. 高龄老年2型糖尿病患者多重用药特点分析[J]. 中国全科医学, 2023, 26(10): 1271-1277.',
    # 3  研究意义：我国社区药师慢病药学服务范围综述
    '胡源晖, 李果霖, FENG Chang, 等. 我国社区药师对慢性疾病患者药学服务的范围综述[J]. 中国药房, 2024, 35(20): 2559-2564.',
    # 4  研究意义：社会药房药学服务优化
    '茅颜祺, 谢士钰, 田侃. 基于Kano理论的我国社会药房药学服务优化研究[J]. 中国药房, 2023, 34(2): 133-138.',
    # 5  概念界定：药物治疗管理（MTM）服务模式
    '武明芬, 马力, 国警月, 等. 社区慢病药物治疗管理服务模式探索与实践[J]. 医药导报, 2023, 42(6): 912-917.',
    # 6  概念界定：社区卫生服务中心药学服务现状
    '范蒋青, 申越, 程京格, 等. 南京市主城区社区卫生服务中心药学服务现状调研[J]. 医药导报, 2023, 42(11): 1697-1703.',
    # 7  现状问题一：社会药房执业药师药学服务现状
    '朱星渺, 朱思忆, 胡豪, 等. “双通道”背景下江苏省社会药房执业药师药学服务现状调研[J]. 中国药业, 2025, 34(8): 7-11.',
    # 8  现状问题二：社区临床药师能力提升
    '吴文辉, 杨燕, 唐密, 等. 上海市社区临床药师能力提升模式与建设现状[J]. 世界临床药物, 2021, 42(1): 21-24, 45.',
    # 9  现状问题三：MTM 药学服务对依从性的影响
    '李瑞强, 索朗群旦, 杰美曲珍. 基于MTM的门诊药学服务模式对2型糖尿病患者血糖控制及用药依从性的影响[J]. 临床合理用药, 2023, 16(2): 165-167.',
    # 10 现状问题四：互联网+（O2O）药学服务模式
    '李思聪, 聂小燕, 韩晟, 等. 我国互联网+背景下医院O2O药学服务模式发展研究[J]. 中国药房, 2021, 32(4): 496-501.',
    # 11 现状问题五：药事服务费与医保支付
    '钟杰, 李凤红, 黄锡金, 等. 设置药学服务费的内在逻辑与医保支付思路探析[J]. 卫生经济研究, 2024, 41(6): 53-55.',
    # 12 创新路径二：社区药学工作室（分层分类服务）
    '陈敏, 彭香婷, 李晓梅, 等. 基层社区药学工作室的构建与实践探索研究[J]. 中国全科医学, 2026, 29(5): 568-573.',
    # 13 创新路径三：SOAP 模式的药学服务
    '唐燕玲, 许燕玲, 冯时茵, 等. 基于SOAP模式的药学服务对门诊糖尿病患者用药依从性和生活质量的影响[J]. 中国处方药, 2022, 20(11): 57-59.',
    # 14 依从性：知信行模式院外延伸药学服务
    '周君, 万树平. 基于知信行模式的院外延伸药学服务对糖尿病患者用药依从性及血糖控制水平的影响[J]. 中南药学, 2022, 20(7): 1669-1673.',
    # 15 依从性：医院—社区临床药师协同管理
    '杨涛, 刘彦儒, 朱亚虹, 等. 区域中心医院与社区医院临床药师协同管理门诊糖尿病病人效果分析[J]. 安徽医药, 2023, 27(5): 1048-1053.',
]

# ---------------------------------------------------------------------------
# 正文引用插入点：段落文本前缀 -> 上标编号（引用标记插在段末句号之前）
# 编号顺序即上表顺序（第一次出现的位置决定编号）
# ---------------------------------------------------------------------------
CITATIONS = [
    ('社区药房是距离居民最近的药学服务窗口', [1, 2]),
    ('从理论意义上看，本研究将药学服务理论', [3, 4]),
    ('药学服务是药师利用药学专业知识', [5, 6]),
    ('药学服务理论为社区药房服务模式创新提供了核心理念指引', [3, 5]),
    ('当前大多数社区药房在经营理念上仍以药品销售为中心', [7]),
    ('社区药房药学服务人才队伍建设严重滞后', [8]),
    ('社区药房药学服务内容的单一是制约居民用药依从性提升的核心问题', [9]),
    ('社区药房的信息化建设水平远远落后于医疗机构', [10]),
    ('社区药房药学服务发展的制度环境尚不完善', [11]),
    ('社区药房药学服务模式创新的首要任务是实现服务理念的根本转变', [4]),
    ('社区药房应在药品调配这一基础服务之上，构建分层分类的药学服务体系', [12]),
    ('信息技术的发展为社区药房药学服务形式创新提供了新的可能', [13]),
    ('信息化建设是社区药房药学服务模式创新的技术基础', [10, 13]),
    ('社区药房药学服务模式创新离不开制度保障和政策支持', [11]),
    ('居民用药依从性的影响因素具有多层次特征', [14]),
    ('社区药房用药依从性干预应以行为改变理论为指导', [14]),
    ('用药依从性提升需要多种干预策略的组合运用', [9, 13]),
    ('社区药房在用药依从性管理中具有医疗机构所不具备的独特功能优势', [15]),
]

# ---------------------------------------------------------------------------
# 封面「学号 / 姓名」内容互换（笔误）：段落文本前缀 -> 冒号后应有的值
# 该段被拆成多个 run（"学" / 空格 / "号：李先翠"），所以只改写含冒号的那个 w:t
# ---------------------------------------------------------------------------
COVER_FIX = [
    ('学    号：', '2561001412742'),
    ('姓    名：', '李先翠'),
]


def find_by_prefix(root, prefix):
    for p in D.iter_paras(root):
        if D.get_text(p).strip().startswith(prefix):
            return p
    return None


def set_single_run_text(p, text):
    """把段落文本整体替换掉：写入第一个 w:t，其余 w:t 清空。

    只动 w:t 的文本，pPr 与各 run 的 rPr 全部保留；这样无论原段被拆成
    几个 run 都能安全改写（比 D.set_text 重建 run 更不破坏格式）。
    """
    ts = []
    for r in p.findall(D.qn('r')):
        ts.extend(r.findall(D.qn('t')))
    if not ts:
        return False
    ts[0].text = text
    for rest in ts[1:]:
        rest.text = ''
    return True


def set_after_colon(p, value):
    """把段落冒号之后的内容换成 value（段落可能被拆成多个 run）。"""
    ts = []
    for r in p.findall(D.qn('r')):
        ts.extend(r.findall(D.qn('t')))
    for k, t in enumerate(ts):
        if t.text and '：' in t.text:
            head = t.text.split('：')[0]
            t.text = head + '：' + value
            for rest in ts[k + 1:]:          # 冒号之后的残留 run 清空
                rest.text = ''
            return True
    return False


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

    # 3) 封面学号/姓名互换修正
    for prefix, value in COVER_FIX:
        p = find_by_prefix(root, prefix)
        if p is None:
            print('!! 未找到封面段:', prefix)
            return 3
        old = D.get_text(p).strip()
        if not set_after_colon(p, value):
            print('!! 封面段结构异常:', prefix)
            return 3
        print('封面修正: %r -> %r' % (old, D.get_text(p).strip()))

    # 4) 原有参考文献条目替换（10 条 -> 15 条）
    ref_paras = [q for q in D.iter_paras(root)
                 if D.get_text(q).strip().startswith('[')
                 and ']' in D.get_text(q).strip()[:6]]
    print('原有参考文献条数:', len(ref_paras))
    if len(ref_paras) < 1:
        print('!! 未识别到原有参考文献条目，中止')
        return 3

    template = ref_paras[-1]
    for i, q in enumerate(ref_paras):
        if i < len(REFERENCES):
            if not set_single_run_text(q, '[%d]%s' % (i + 1, REFERENCES[i])):
                print('!! 参考文献段 run 结构异常，序号', i + 1)
                return 3
    print('已覆盖前 %d 条' % min(len(ref_paras), len(REFERENCES)))

    # 多于原条数的部分：以原最后一条为模板追加
    if len(REFERENCES) > len(ref_paras):
        prev = ref_paras[-1]
        for i in range(len(ref_paras), len(REFERENCES)):
            newp = D.copy.deepcopy(template)
            # 清掉可能重复的 w14:paraId，避免 Word 报错
            for k in list(newp.attrib):
                if k.endswith('}paraId') or k.endswith('}textId'):
                    del newp.attrib[k]
            if not set_single_run_text(newp, '[%d]%s' % (i + 1, REFERENCES[i])):
                print('!! 新参考文献段 run 结构异常，序号', i + 1)
                return 3
            prev.addnext(newp)
            prev = newp
        print('已追加 %d 条' % (len(REFERENCES) - len(ref_paras)))
    elif len(REFERENCES) < len(ref_paras):
        for q in ref_paras[len(REFERENCES):]:
            q.getparent().remove(q)
        print('已删除多余 %d 条' % (len(ref_paras) - len(REFERENCES)))

    # 5) 正文插入上标引用（标记插在段末标点之前）
    total = 0
    for prefix, nums in CITATIONS:
        q = find_by_prefix(root, prefix)
        if q is None:
            print('!! 未找到引用插入点:', prefix[:24])
            return 3
        text = D.get_text(q)
        marks = ''.join(D.Q + str(n) + D.Q for n in nums)
        if text.endswith('。'):
            new_text = text[:-1] + marks + '。'
        else:
            new_text = text + marks
        D.set_text(q, new_text)
        total += len(nums)
        print('  插入引用 %-12s -> %s…' % (str(nums), prefix[:20]))
    print('正文引用标记合计:', total)

    # 6) updateFields：Word 打开时刷新目录页码
    settings = z.read(D.SETTINGS)
    new_settings, added = D.enable_update_fields(settings)
    print('settings.xml updateFields:', '已写入' if added else '已存在')

    # 7) 打包输出（不动原文件、不动备份）
    D.save_root(OUT, BAK, root, extra={D.SETTINGS: new_settings},
                drop_comments=False)
    print('已输出:', OUT)
    return 0


if __name__ == '__main__':
    sys.exit(main())
