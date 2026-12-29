# -*- coding: utf-8 -*-
"""批注覆盖率自检：把「每条批注 → 落点段落 → 实际编辑动作」连起来，抓**漏改的批注**。

为什么需要它：批注锚点常落在声明页/摘要这类"伪段落"上，多条批注共用一个 `para_start`；
靠人工对照 131 条批注写修改说明，一定会漏（2026-10-26 胡亚玲任务就是这么抓到漏改的 #3
"赢利→营利"）。只数"改了多少处"没有用，必须**逐条**问"这条批注有没有对应的编辑动作"。

台账（`--log`）与 pid 同口径：段落序号 = 对带批注原稿 `iter(w:p)` 从 0 计数（含表格内段落）。
台账支持两种写法：
    [{"kind": "sub", "pid": 85, "tag": "结果章标题"}, ...]        # 编辑引擎导出
    ["sub p85 结果章标题", ...]                                    # 引擎的 OK 记录原样

    python check_comment_coverage.py --reviewed 论文_reviewed_备份.docx \
        --log edits_log.json --markdown 对照表.md --note notes.json
退出码：0 = 每条批注都有编辑动作；1 = 有批注零动作（逐条列出）；
        1 = 一条批注都没提取到（分母为 0，覆盖率无意义）——除非 --allow-empty。
"""
import argparse
import json
import re
import sys
import zipfile
from lxml import etree

sys.path.insert(0, __file__.rsplit('/', 1)[0].rsplit('\\', 1)[0])
import docxlib as D                      # noqa: E402
import dump_comments as DC               # noqa: E402
from docxlib import qn                   # noqa: E402

KIND_ZH = {
    'sub': '按意见改写该处文字',
    'replace': '按意见改写该处文字',
    'rewrite': '按意见整段重写',
    'insert': '按意见新增内容',
    'remove': '按意见删除该处内容',
    'style': '调整该处样式/格式',
    'set_para_style': '调整该处样式/格式',
    'suppress_numbering': '修正自动编号串号',
    'keepNext': '防止标题/图表被分页拆开',
    'keep_next': '防止标题/图表被分页拆开',
    'sup': '补齐/修正引用角标',
    'citation': '补齐/修正引用角标',
    'reference': '替换参考文献',
}
PRE_PREFIX = re.compile(r'^(写作建议|文字常识|前后不一|格式问题|内容问题|引用问题|数据问题|逻辑问题|'
                        r'表述问题|结构问题|规范性)\s*[:：]\s*')


def load_log(path):
    data = json.load(open(path, encoding='utf-8'))
    recs = []
    for item in data:
        if isinstance(item, dict):
            recs.append({'kind': item.get('kind', ''), 'pid': int(item['pid']),
                         'tag': item.get('tag', '')})
        else:
            m = re.match(r'(\w+)\s+p(\d+)\s*(.*)', str(item))
            if m:
                recs.append({'kind': m.group(1), 'pid': int(m.group(2)),
                             'tag': m.group(3)})
    return recs


def detect_heading_styles(z, override):
    if override:
        return set(x.strip() for x in override.split(',') if x.strip())
    ids = set()
    if 'word/styles.xml' not in z.namelist():
        return ids
    root = etree.fromstring(z.read('word/styles.xml'))
    for st in root.findall(qn('style')):
        name = st.find(qn('name'))
        if name is None:
            continue
        v = (name.get(qn('val')) or '').strip().lower()
        if re.match(r'^(heading\s*[1-9]|标题\s*[1-9])$', v):
            ids.add(st.get(qn('styleId')))
    return ids


def section_of(paras, heading_styles):
    """段落序号 → 它所属的最近一个标题文字。"""
    sec = {}
    cur = ''
    for i, p in enumerate(paras):
        pPr = p.find(qn('pPr'))
        st = pPr.find(qn('pStyle')) if pPr is not None else None
        v = st.get(qn('val')) if st is not None else None
        t = D.get_text(p).strip()
        if v in heading_styles and t:
            cur = t
        sec[i] = cur
    return sec


def gist(text):
    g = PRE_PREFIX.sub('', (text or '').split('\n')[0].strip())
    return re.sub(r'\s+', ' ', g)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--reviewed', help='带批注的原稿（用它现场提取批注与段落序号）')
    ap.add_argument('--comments', help='已经 dump_comments.py 导出的 comments.json')
    ap.add_argument('--log', required=True, help='编辑台账 json')
    ap.add_argument('--heading-styles', default='',
                    help='标题样式号，逗号分隔；缺省从 styles.xml 按"heading N/标题 N"识别')
    ap.add_argument('--markdown', help='输出逐条对照表（列：#／落点／批注要点／本次处理）')
    ap.add_argument('--note', help='人工撰写说明 json：{"批注id": "本次处理文字"}')
    ap.add_argument('--exclude', default='', help='无需编辑动作的批注 id，逗号分隔（如教师总评语）')
    ap.add_argument('--gist-len', type=int, default=200)
    ap.add_argument('--allow-empty', action='store_true',
                    help='确认本次任务本就无批注，显式放行（默认 0 条批注判失败）')
    args = ap.parse_args()

    if args.reviewed:
        z = zipfile.ZipFile(args.reviewed)
        comments = DC.extract(args.reviewed)
        root = etree.fromstring(z.read('word/document.xml'))
    elif args.comments:
        comments = json.load(open(args.comments, encoding='utf-8'))
        root = None
    else:
        raise SystemExit('必须给 --reviewed 或 --comments')

    # 防"空跑 PASS"（2026-12-04）：批注为 0 时，本脚本的判据"每条批注都有编辑动作"
    # 在分母为 0 的情况下必然成立，于是打印 [PASS] 并退出 0 —— 这是假 PASS。
    # 诱因：把"已修改/终稿"当带批注原稿（comments.xml 已被剥离），或误传空 json。
    # 必须硬失败，只有 --allow-empty 显式确认才放行，且结论不得计入覆盖率。
    if not comments:
        n_parts = n_ref = 0
        if args.reviewed:
            n_parts = len([n for n in z.namelist() if n.startswith('word/comments')])
            if root is not None:
                n_ref = len(list(root.iter(qn('commentRangeStart'))))
        print('!! 未提取到任何批注 —— 分母为 0，覆盖率结论无意义')
        print('   comments 部件 %d 个 / 正文 commentRangeStart %d 处' % (n_parts, n_ref))
        print('   常见原因：① 传的是"已修改/终稿"，批注已被剥离；'
              '② 批注只在另一份 _reviewed 副本里；③ 传了空 json。')
        if not args.allow_empty:
            print('   若本次任务本就无批注，加 --allow-empty 显式放行。')
            sys.exit(1)
        print('   --allow-empty 已放行，但不得据此宣称"批注已逐条覆盖"。')

    notes = json.load(open(args.note, encoding='utf-8')) if args.note else {}
    log = load_log(args.log)
    by_pid = {}
    for e in log:
        by_pid.setdefault(e['pid'], []).append(e)

    paras = list(root.iter(qn('p'))) if root is not None else []
    sec = section_of(paras, detect_heading_styles(z, args.heading_styles)) \
        if root is not None else {}
    skip = set(x.strip() for x in args.exclude.split(',') if x.strip())

    unaddressed = []
    rows = []
    for c in comments:
        cid = str(c['id'])
        pid = c.get('para_start')
        lo, hi = (pid, c.get('para_end') or pid) if pid is not None else (None, None)
        hits = [e for p in range(lo, hi + 1) for e in by_pid.get(p, [])] \
            if lo is not None else []
        edits = sorted({'%s:%s' % (e['kind'], e['tag'] or e['kind'])
                        for e in hits} | set(), key=str)
        done = notes.get(cid) or '；'.join(
            KIND_ZH.get(e['kind'], e['kind']) +
            ('（%s）' % e['tag'] if e['tag'] and e['tag'] != e['kind'] else '')
            for e in sorted(hits, key=lambda x: (x['kind'], x['tag'])))
        if not hits and cid not in skip and cid not in notes:
            unaddressed.append(c)
        rows.append({'id': cid, 'pid': pid, 'sec': sec.get(pid, ''),
                     'gist': gist(c['text'])[:args.gist_len], 'edits': edits,
                     'done': done or '（本条不需要编辑动作，属总评/确认类）'})

    print('批注 %d 条 / 编辑动作 %d 处' % (len(comments), len(log)))
    if not comments:
        # --allow-empty 放行时不得输出 [PASS]：分母为 0 的 PASS 会被下游当成覆盖率证据。
        print('无批注可核对 —— 未验证覆盖率（不是 PASS，不要据此宣称已逐条覆盖）')
    elif unaddressed:
        print('\n!! 有 %d 条批注查不到对应编辑动作：' % len(unaddressed))
        for c in unaddressed:
            print('  #%-4s p%-5s %s | %s' % (c['id'], c.get('para_start'),
                                             sec.get(c.get('para_start'), '')[:20],
                                             gist(c['text'])[:80]))
    else:
        print('每条批注都有编辑动作 —— [PASS]')

    if args.markdown:
        with open(args.markdown, 'w', encoding='utf-8') as f:
            f.write('| # | 落点 | 批注要点 | 本次处理 |\n| --- | --- | --- | --- |\n')
            for r in sorted(rows, key=lambda x: (x['pid'] if x['pid'] is not None
                                                 else 10 ** 9, int(x['id']))):
                cells = [r['id'], (r['sec'] or '—').replace('|', '／')[:24],
                         r['gist'].replace('|', '／').replace('\n', ' '),
                         r['done'].replace('|', '／')]
                f.write('| ' + ' | '.join(cells) + ' |\n')
        print('对照表 -> %s（%d 行）' % (args.markdown, len(rows)))

    sys.exit(1 if unaddressed else 0)


if __name__ == '__main__':
    main()
