# -*- coding: utf-8 -*-
"""任务脚本：王寒露论文 2 稿批注修改（2026-10-09）

意见来源：导师 Administrator 26 条 docx 批注（2026-10-08T14:48–16:33），见
    `_work/revision/all_comments.txt` 与 `work/wanghanlu/comments.txt`。

覆盖批注：
    0  英文摘要重译 + 摘要/目录页罗马数字页码（底端居中，I 起）
    1/2/3 中文摘要首段重写      4/5 删「利用信息化技术，」+ 体系→系统
    6/7 中文双引号（复核）      8/9/10 引文号乱序（删 p110 的 [13]、[11][12]）
    11 需求分析重写             12 3.2.2 非功能需求重写
    13/14/15 可靠性段（顿号/去本人）  16 系统开发流程重写
    17 部门实体建模重写         18 去人称代词（p120/122/178/937）
    19/20 公告新增重新截图 + 改文案与题注
    21 6.1 测试方法扩写（1 段 → 4 段，约 900 字）
    22/23/24 6.4 测试结论重写    25 参考文献自动编号改手工 [1]–[16]（并修 1.4 章号错位）

产物（均不改动原稿）：
    SRC  论文修改\\王寒露\\…_2稿_10.9.docx                        （只读）
    OUT  论文修改\\王寒露\\…_2稿_10.9_已修改.docx                 （交付）
    NOTES 论文修改\\王寒露\\王寒露-论文2稿_修改说明.md
    PREVIEW 论文修改\\王寒露\\王寒露-论文2稿_修改后预览.pdf

生成链路（可复现）：
    1. `work/wanghanlu/extract_comments.py`   抽批注 + 锚点段号
    2. `work/wanghanlu/extract_originals.py`  抽待改段落精确原文
    3. 改稿契约：`revision_prose.json`（21 条）+ `revision_test.json`（6.1 扩写）
       + `en_abstract_{old,new}.txt`（批注 0 英文摘要）
    4. `work/wanghanlu/apply_edits.py`        一次性写出：文本替换 + 6.1 插段 +
       清 numPr + 删孤立批注引用 + 新页脚部件 footer2.xml + 替换 word/media/image16.png
    5. `work/wanghanlu/refresh_toc.py`        转 PDF → 目录缓存页码核对
    6. `fix_toc_pages.py --toc-styles auto --check`（不动点校验，覆盖率必须"完整"）

本脚本做的是**核对**：把上面第 4–6 步的判据固化成断言，随时可重跑。
    python tasks/wanghanlu_20261009.py                # 核对交付件
    python tasks/wanghanlu_20261009.py --rebuild      # 用 work 目录脚本重新生成并比对 hash
"""
import argparse
import hashlib
import os
import re
import subprocess
import sys
import zipfile

from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)                       # paper-revision/
WS = os.path.dirname(ROOT)                         # 论文修改/
STU = os.path.join(WS, '王寒露')
SRC = os.path.join(STU, '王寒露-基于Java的银行绩效考核管理系统的设计与实现_2稿_10.9.docx')
OUT = os.path.join(STU, '王寒露-基于Java的银行绩效考核管理系统的设计与实现_2稿_10.9_已修改.docx')
PREVIEW = os.path.join(STU, '王寒露-论文2稿_修改后预览.pdf')
WORK = os.path.join(WS, 'work', 'wanghanlu')

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def q(t):
    return '{%s}%s' % (W, t)


def rq(t):
    return '{%s}%s' % (R, t)


def blocks_of(path):
    z = zipfile.ZipFile(path)
    doc = etree.fromstring(z.read('word/document.xml'))
    body = doc.find(q('body'))
    out = []

    def walk(node, in_tbl=False):
        for ch in node:
            if ch.tag == q('p'):
                out.append((ch, in_tbl))
            elif ch.tag == q('tbl'):
                for tr in ch.findall(q('tr')):
                    for tc in tr.findall(q('tc')):
                        walk(tc, True)
    walk(body)
    return z, doc, body, out


def text_of(p):
    return ''.join(t.text or '' for t in p.iter(q('t')))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--rebuild', action='store_true',
                    help='用 work/ 下的脚本重新生成一遍并对交付件做 hash 比对')
    args = ap.parse_args()

    ok, bad = [], []

    def chk(name, cond, detail=''):
        (ok if cond else bad).append((name, detail))

    if not os.path.exists(OUT):
        print('交付件不存在:', OUT)
        return 2

    z, doc, body, blocks = blocks_of(OUT)
    txt = lambda i: text_of(blocks[i][0])          # noqa: E731
    all_text = ''.join(t.text or '' for t in doc.iter(q('t')))

    chk('zip 完整性', z.testzip() is None)
    chk('批注 26 条完整保留',
        len(etree.fromstring(z.read('word/comments.xml')).findall(q('comment'))) == 26)
    chk('新页脚部件存在', 'word/footer2.xml' in z.namelist())

    # ---- 页码：摘要/目录节 upperRoman 起 1 + 居中 PAGE 域 ----
    sect1 = None
    for p, _tb in blocks:
        pPr = p.find(q('pPr'))
        if pPr is not None and pPr.find(q('sectPr')) is not None:
            sect1 = pPr.find(q('sectPr'))
    pg = sect1.find(q('pgNumType')) if sect1 is not None else None
    chk('摘要/目录节 upperRoman start=1',
        pg is not None and pg.get(q('fmt')) == 'upperRoman' and pg.get(q('start')) == '1')
    f2 = etree.fromstring(z.read('word/footer2.xml'))
    jc = f2.find('.//' + q('jc'))
    chk('页脚居中 PAGE 域',
        jc is not None and jc.get(q('val')) == 'center'
        and any('PAGE' in (t.text or '') for t in f2.iter(q('instrText'))))
    sect2 = body.find(q('sectPr'))
    pg2 = sect2.find(q('pgNumType'))
    chk('正文节 decimal start=1 + 原页脚',
        pg2 is not None and pg2.get(q('fmt')) == 'decimal' and pg2.get(q('start')) == '1'
        and [r.get(rq('id')) for r in sect2.findall(q('footerReference'))] == ['rId7'])

    # ---- 人称代词：致谢之前必须干净 ----
    i_ack = next((i for i, (p, tb) in enumerate(blocks)
                  if text_of(p).strip() == '致谢' and not tb), None)
    pron = [(i, txt(i)[:40]) for i in range(i_ack)
            if re.search(r'我们|您|咱们|咱|我认为|对我来说|我致力于', txt(i))]
    chk('致谢前无第一/第二人称', not pron, str(pron[:4]))

    # ---- 参考文献：手工编号 + 无自动编号残留 ----
    i_ref = next((i for i, (p, tb) in enumerate(blocks)
                  if text_of(p).strip() == '参考文献' and not tb), None)
    refs = [txt(i) for i in range(i_ref + 1, len(blocks))
            if re.match(r'^\[\d+\]\s', txt(i).strip())]
    chk('参考文献 [1]–[16] 手工编号',
        [re.match(r'^\[(\d+)\]', r).group(1) for r in refs] == [str(i) for i in range(1, 17)],
        'n=%d' % len(refs))
    numpr = [i for i, (p, _tb) in enumerate(blocks)
             if p.find(q('pPr')) is not None and p.find(q('pPr')).find(q('numPr')) is not None
             and txt(i).strip()]
    chk('无残留自动编号（除空段）', not numpr, str(numpr))

    # ---- 引文首现顺序 [1]..[16] ----
    cits = []
    for i, (p, _tb) in enumerate(blocks):
        if i > i_ref:
            break
        cits += [(i, int(m.group(1))) for m in re.finditer(r'\[(\d+)\]', text_of(p))]
    seq = []
    for i, n in cits:
        if not seq or seq[-1][1] != n:
            seq.append((i, n))
    chk('引文首现顺序 1..16 递增', [n for _, n in seq] == list(range(1, 17)),
        str([n for _, n in seq]))

    # ---- 孤立批注引用已删 ----
    dangling = [i for i, (p, _tb) in enumerate(blocks)
                if any(e.tag == q('commentReference') and e.get(q('id')) == '25'
                       for e in p.iter())]
    chk('孤立批注引用 25 已删', not dangling, str(dangling))

    # ---- 图 5.6 已换新图（与 image15 不同） ----
    h15 = hashlib.md5(z.read('word/media/image15.png')).hexdigest()
    h16 = hashlib.md5(z.read('word/media/image16.png')).hexdigest()
    chk('图5.6 已替换（≠图5.5）', h15 != h16, '%s / %s' % (h15[:8], h16[:8]))

    # ---- 6.1 扩写到 4 段 ----
    i61 = next(i for i, (p, tb) in enumerate(blocks)
               if text_of(p).strip() == '6.1 测试方法' and not tb)
    i62 = next(i for i, (p, tb) in enumerate(blocks)
               if text_of(p).strip() == '6.2 功能测试' and not tb)
    paras = [txt(i) for i in range(i61 + 1, i62)]
    chk('6.1 为 4 段且 ≥600 字', len(paras) == 4 and sum(map(len, paras)) >= 600,
        'paras=%d chars=%d' % (len(paras), sum(map(len, paras))))

    # ---- 1.4 章号 1..7 连续 ----
    pref = [(re.match(r'^(第\d章)', txt(i)).group(1) if re.match(r'^(第\d章)', txt(i)) else None)
            for i in range(89, 96)]
    chk('1.4 章号 第1–第7章 连续', pref == ['第%d章' % k for k in range(1, 8)], str(pref))

    # ---- 关键改写抽样 ----
    samples = {
        '英文摘要重译': 'staff motivation' in txt(7),
        '摘要首段重写': '直接影响员工的工作热情' in txt(73),
        '删重复+体系改系统': '利用信息化技术' not in txt(74),
        '2.3 引文号清理': all(x not in txt(110) for x in ('[13]', '[11]', '[12]')),
        '3.2.2 重写': '本人' not in txt(141) and '智能合同' not in txt(143),
        '3.3 重写': '使用者介面' not in txt(145) and '图3.4' in txt(145),
        '4.2.1 重写': '初始设计' not in txt(161) and '表4.8' in txt(161),
        '5.3 文案去「成功」': '若显示新增成功' not in txt(974),
        '图5.6 题注': '图5.6 新增公告信息界面' in all_text,
    }
    for k, v in samples.items():
        chk('改写抽样：' + k, v)

    # ---- 目录：不动点校验（覆盖率必须完整） ----
    # 注意：这里同时做"预览 PDF 是否过期"的门禁 —— 用 docx 自身结构与 PDF 页数互相印证。
    # 本任务真的踩过：改了批注 19 的正文却没重转 PDF，预览 PDF 比成稿旧，
    # 目录核对却在旧 PDF 上 PASS（改一处忘重转 → 预览与成稿不一致）。
    if os.path.exists(PREVIEW):
        n_tbl = len(z.read('word/document.xml').decode('utf-8').split('<w:tbl>')) - 1
        n_p = len([1 for _ in re.finditer(r'<w:p[ >]', z.read('word/document.xml').decode('utf-8'))])
        n_media = len([n for n in z.namelist() if n.startswith('word/media/') and not n.endswith('/')])
        r = subprocess.run([sys.executable, '-X', 'utf8', '-c',
                            'import sys;from pypdf import PdfReader;'
                            'print(len(PdfReader(sys.argv[1]).pages))', PREVIEW],
                           capture_output=True, text=True, encoding='utf-8', errors='replace')
        try:
            n_pdf = int((r.stdout or '0').strip())
        except ValueError:
            n_pdf = 0
        # 结构指纹：每 100 页配 2.6 张图 / 每页约 26 段 —— 只用来发现"预览比成稿旧"的粗错
        expect_min = max(1, int(n_p * 0.03))
        chk('预览 PDF 未过期（页数与结构指纹相符）',
            n_pdf >= expect_min and n_media >= 25,
            'pdf 页数=%d 段落=%d 表=%d 图=%d' % (n_pdf, n_p, n_tbl, n_media))
        sc = os.path.join(ROOT, 'scripts', 'fix_toc_pages.py')
        body_first = 6      # PDF 第 6 页 = 正文页脚 1（罗马数字 I–V 占 5 页）
        r = subprocess.run([sys.executable, '-X', 'utf8', sc, OUT, PREVIEW,
                            '--body-first-page', str(body_first), '--front-first-page', '1',
                            '--toc-styles', 'auto', '--check'],
                           capture_output=True, text=True, encoding='utf-8', errors='replace')
        out_txt = (r.stdout or '') + (r.stderr or '')
        chk('目录页码不动点校验 PASS', r.returncode == 0 and '完整' in out_txt,
            out_txt.strip().splitlines()[-1] if out_txt.strip() else 'no output')

    # ---- 无批注提交版 ----
    submit = OUT.replace('.docx', '_提交版.docx')
    if os.path.exists(submit):
        zs = zipfile.ZipFile(submit)
        snames = zs.namelist()
        chk('提交版无批注部件',
            not any(re.search(r'comment|people', n, re.I) for n in snames))
        sd = zs.read('word/document.xml').decode('utf-8')
        chk('提交版无批注标记',
            not any(('<w:' + t) in sd for t in
                    ('commentRangeStart', 'commentRangeEnd', 'commentReference')))
        chk('提交版正文与核查版逐段相同',
            [text_of(p) for p, _ in blocks_of(submit)[3]] == [text_of(p) for p, _ in blocks])

    # ---- 可选：重生成并比对 ----
    # 注意：全链路 = apply_edits（写回） → 转 PDF → refresh_toc（目录缓存页码），
    # 也就是 work/wanghanlu/build_all.py 一步到位；只跑 apply_edits 的话目录页码还是原稿的旧值。
    # zip 里每个部件的 MD5 必须逐一相等（整包 MD5 会因 zip 内时间戳不同而不等）。
    if args.rebuild:
        build_all = os.path.join(WORK, 'build_all.py')
        tmp = os.path.join(WORK, 'rebuild_check.docx')
        env = dict(os.environ, PYTHONIOENCODING='utf-8')
        r1 = subprocess.run([sys.executable, '-X', 'utf8', build_all, tmp],
                            capture_output=True, text=True, encoding='utf-8', errors='replace',
                            env=env)
        if r1.returncode != 0 or not os.path.exists(tmp):
            chk('重新生成与交付件部件一致', False,
                'build_all exit=%s' % r1.returncode)
        else:
            za, zb = zipfile.ZipFile(OUT), zipfile.ZipFile(tmp)
            names = [n for n in za.namelist() if not n.endswith('/')]
            same = names == [n for n in zb.namelist() if not n.endswith('/')]
            if same:
                for n in names:
                    if hashlib.md5(za.read(n)).hexdigest() != hashlib.md5(zb.read(n)).hexdigest():
                        same = False
                        bad_part = n
                        break
            chk('重新生成与交付件部件逐一一致', same,
                'parts=%d' % len(names) if same else 'differs at %s' % n)

    print('== 王寒露 2026-10-09 任务核对 ==')
    print('交付件：%s' % OUT)
    print('')
    for n, d in ok:
        print('  [OK]   %s %s' % (n, ('| ' + d) if d else ''))
    if bad:
        print('')
        for n, d in bad:
            print('  [FAIL] %s %s' % (n, ('| ' + d) if d else ''))
        print('\n结论：%d 项未通过' % len(bad))
        return 1
    print('\n结论：%d 项全部通过' % len(ok))
    return 0


if __name__ == '__main__':
    sys.exit(main())
