# -*- coding: utf-8 -*-
"""参数化"问题章 vs 成因章"重复度检查（论文修改通用工具）。

背景（2026-10-10 徐康第二轮修改）：导师意见"问题与成因有重复，建议问题写现象、成因写深层原因"。
人工读很难判定"到底重复到什么程度"，于是固化成可量化、可对比的三项判据：

1. **章内是否混入对方内容**
   - 成因章（--cause-head）不应出现"问题章"的现象性口吻（默认提示词：调研发现/访谈/台账/反映）
   - 问题章不应出现成因性口吻（默认提示词：深层成因/根源在于/原因在于/机制缺位）
2. **两章最长公共子串（LCS）**：直接量化"照抄"。经验值——徐康稿改前 30 字（杭州文件全称＋
   "培训以短期集中授课为主"整句照抄），改后 18 字（仅剩文件名这类专有名词）。阈值默认 20。
3. **两章共现的 10 字以上片段数**：改前 25 个、改后 23 个（其中 19 个来自同一个政策文件名）——
   所以要配合 `--exclude-substring` 排除专有名词再计数，否则会被文件名淹没。

用法：
    python check_problem_cause_overlap.py 论文.docx --problem-head 三、 --cause-head 四、 \
        --next-head 五、 --lcs-max 20 --exclude-substring 指导意见

退出码：0 = 全部判据通过；1 = 存在不通过项。
"""
import sys, re, argparse
sys.stdout.reconfigure(encoding='utf-8')
from docx import Document

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
qn = lambda t: W + t

PHENOMENON_WORDS = ['调研发现', '访谈', '台账', '反映', '对照']
CAUSE_WORDS = ['深层成因', '根源在于', '原因在于']


def paragraphs(path):
    d = Document(path)
    body = d.element.body
    ps = [el for el in body if el.tag == qn('p')]

    def style(i):
        pPr = ps[i].find(qn('pPr'))
        if pPr is None:
            return None
        s = pPr.find(qn('pStyle'))
        return s.get(qn('val')) if s is not None else None

    def text(i):
        return ''.join(t.text or '' for t in ps[i].iter(qn('t')))

    return ps, style, text


def style_names(path):
    """{styleId: 样式名小写}，用于排除"目录条目"这个伪标题来源（见 SKILL 陷阱十三）。"""
    import zipfile
    from lxml import etree
    out = {}
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read('word/styles.xml'))
    for st in root.iter(qn('style')):
        sid = st.get(qn('styleId'))
        nm = st.find(qn('name'))
        if sid and nm is not None:
            out[sid] = (nm.get(qn('val')) or '').lower()
    return out


def lcs_len(a, b):
    prev = [0] * (len(b) + 1)
    best, end = 0, 0
    for i in range(1, len(a) + 1):
        cur = [0] * (len(b) + 1)
        ai = a[i - 1]
        for j in range(1, len(b) + 1):
            if ai == b[j - 1]:
                cur[j] = prev[j - 1] + 1
                if cur[j] > best:
                    best, end = cur[j], i
        prev = cur
    return best, a[end - best:end]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--problem-head', required=True, help='问题章标题（可用前缀）')
    ap.add_argument('--cause-head', required=True, help='成因章标题（可用前缀）')
    ap.add_argument('--next-head', required=True, help='成因章之后的一章标题（用于切分）')
    ap.add_argument('--lcs-max', type=int, default=20)
    ap.add_argument('--ngram', type=int, default=10)
    ap.add_argument('--sub-style', action='append', default=None,
                    help='节标题样式号（这些段落不计入章内字数），可重复；不给则自动探测')
    ap.add_argument('--min-chars', type=int, default=300,
                    help='章内字数下限，低于此值判定"切分失败"（防止把标题当正文）')
    ap.add_argument('--exclude-substring', action='append', default=[],
                    help='计数共现片段时排除包含该子串的片段（专有名词文件名等），可重复')
    a = ap.parse_args()

    ps, style, text = paragraphs(a.docx)
    n = len(ps)

    # 自动探测章标题样式：形如 "一、xxx"、不超过 40 字、样式名里不含 toc/目录
    # （目录条目也是"一、绪论"这种文本，必须靠样式名排除，见 SKILL 陷阱十三）
    names = style_names(a.docx)

    def is_toc_style(sid):
        nm = names.get(sid, '')
        return ('toc' in nm) or ('目录' in nm) or ('contents' in nm)

    def head_like(i):
        t = text(i).strip()
        sid = style(i)
        return (bool(re.match(r'^[一二三四五六七八九十]+、', t))
                and len(t) <= 40 and sid and not is_toc_style(sid))

    styles = {}
    for i in range(n):
        if head_like(i):
            styles[style(i)] = styles.get(style(i), 0) + 1
    if not styles:
        print('[FAIL] 无法探测章标题样式：正文没有"一、"式且带非目录 pStyle 的段落')
        return 1
    chapter_style = max(styles, key=styles.get)

    def find_head(prefix):
        hits = [i for i in range(n)
                if text(i).strip().startswith(prefix) and style(i) == chapter_style
                and not is_toc_style(style(i))]
        if not hits:
            return None
        if len(hits) > 1:
            print('[INFO] 前缀 %r 命中 %d 处（%s），取最后一处' % (prefix, len(hits), hits))
        return hits[-1]

    i_p = find_head(a.problem_head)
    i_c = find_head(a.cause_head)
    i_n = find_head(a.next_head)
    if None in (i_p, i_c, i_n) or not (i_p < i_c < i_n):
        print('[FAIL] 章标题定位失败: problem=%s cause=%s next=%s（章标题样式=%s）'
              % (i_p, i_c, i_n, chapter_style))
        return 1

    skip_styles = set(a.sub_style) if a.sub_style else None
    if skip_styles is None:
        # 自动探测节标题样式：形如 "（一）xxx"
        cand = {}
        for i in range(n):
            t = text(i).strip()
            if re.match(r'^（[一二三四五六七八九十]+）', t) and len(t) <= 40 and style(i):
                cand[style(i)] = cand.get(style(i), 0) + 1
        skip_styles = {max(cand, key=cand.get)} if cand else set()
    print('章标题样式=%s；节标题样式（不计入字数）=%s' % (chapter_style, sorted(skip_styles)))

    def chapter(start, stop):
        out = []
        for i in range(start + 1, stop):
            st = style(i)
            # 只跳过"标题类"段落；st 为 None（直接格式化的正文）必须计入
            if st is not None and (st == chapter_style or st in skip_styles
                                   or is_toc_style(st)):
                continue
            out.append(text(i))
        return ''.join(out)

    ch_p = chapter(i_p, i_c)
    ch_c = chapter(i_c, i_n)
    print('问题章 %d 字；成因章 %d 字' % (len(ch_p), len(ch_c)))
    if len(ch_p) < a.min_chars or len(ch_c) < a.min_chars:
        print('[FAIL] 章内字数低于下限 %d，切分可能失败（章标题样式或前缀给错？）' % a.min_chars)
        return 1

    rc = 0
    hit_cause = [w for w in CAUSE_WORDS if w in ch_p]
    if hit_cause:
        print('[FAIL] 问题章出现成因性表述: %s' % hit_cause)
        rc = 1
    else:
        print('[PASS] 问题章未出现成因性表述（%s）' % CAUSE_WORDS)

    hit_phen = [w for w in PHENOMENON_WORDS if w in ch_c]
    if hit_phen:
        print('[WARN] 成因章出现现象性表述: %s（若为"以现象引成因"可接受，请人工确认）' % hit_phen)
    else:
        print('[PASS] 成因章未出现现象性表述（%s）' % PHENOMENON_WORDS)

    # LCS 前先掩码《…》书名内容：规范性文件的**正式名称**在两章各出现一次是合法引用，
    # 不是重复论证（2026-10-10 复核员意见，见 SKILL 陷阱八十二）
    def mask_titles(s):
        return re.sub(r'《[^》]{2,60}》', '《》', s)

    ln, sub = lcs_len(mask_titles(re.sub(r'\s+', '', ch_p)),
                      mask_titles(re.sub(r'\s+', '', ch_c)))
    if ln <= a.lcs_max:
        print('[PASS] 最长公共子串 %d 字（掩码书名后；阈值 %d）：%r' % (ln, a.lcs_max, sub))
    else:
        print('[FAIL] 最长公共子串 %d 字（掩码书名后；阈值 %d）：%r' % (ln, a.lcs_max, sub))
        rc = 1

    # 同一发文机关的同名文件不应出现两种写法
    both = ch_p + ch_c
    seen = {}
    for t in re.findall(r'《[^》]*指导意见》', both):
        i = both.find(t)
        seen.setdefault(both[max(0, i - 3):i][-3:], set()).add(t)
    bad = {k: sorted(v) for k, v in seen.items() if len(v) > 1}
    if bad:
        print('[FAIL] 规范性文件名称不统一（同一发文机关出现多种写法）: %s' % bad)
        rc = 1
    else:
        print('[PASS] 规范性文件名称统一: %s'
              % {k: sorted(v)[0][:18] + '…' for k, v in seen.items()})

    def grams(s, k):
        s = re.sub(r'\s+', '', s)
        return {s[i:i + k] for i in range(len(s) - k + 1)}

    inter = grams(ch_p, a.ngram) & grams(ch_c, a.ngram)
    filtered = sorted(g for g in inter
                      if not any(x in g for x in a.exclude_substring))
    print('[INFO] %d 字共现片段 %d 个（排除 %s 后 %d 个）'
          % (a.ngram, len(inter), a.exclude_substring, len(filtered)))
    for g in filtered[:12]:
        print('        %s' % g)
    if filtered:
        print('[WARN] 上述片段两章共现，请人工确认是否属于"同一内容重复论证"')
    else:
        print('[PASS] 无（排除专有名词后）两章共现的 %d 字片段' % a.ngram)

    return rc


if __name__ == '__main__':
    sys.exit(main())
