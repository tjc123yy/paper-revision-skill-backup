#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""sync_from_source.py —— 把真源技能目录派生成豆包安装副本（可重复执行）。

为什么要有这个脚本
------------------
paper-revision 只有一份真源，另一个工具通过目录联接直接使用它：

    当前默认目录（与目标相同时自动跳过同步）：C:\\Users\\Tang\\AppData\\Local\\Doubao\\User Data\\Default\\.doubao\\agent_mode\\workspace\\.user_skills\\paper-revision

真源 SKILL.md 有两千多行，豆包每次加载技能都要通读它，读不完也读不起。
所以豆包这一份是**派生版**，由本脚本生成：

  1. SKILL.md             手写的精简入口（本脚本不碰）；
  2. references/manual/   把真源 SKILL.md 按 `## ` 标题自动切分成 12 个文件，
                          另存一份原样的 00-full-skill.md，保证一字不丢，
                          并生成 07-pitfalls-index.md（陷阱索引，带行号）；
  3. scripts/ corpus/ tasks/ tests/ 与 references/ 顶层文件
                          从真源原样拷贝（保留修改时间）。

真源改了以后重跑一次即可：

    python scripts/sync_from_source.py              # 同步
    python scripts/sync_from_source.py --dry-run    # 只看会改什么，不写盘
    python scripts/sync_from_source.py --source D:\\别处的\\paper-revision

真源没变时重跑不会改任何派生文件（幂等），只有 SYNC_INFO.json 记录本次时间。

本副本里手工维护、同步永不覆盖的文件（见 PROTECTED）：
    SKILL.md、scripts/sync_from_source.py、scripts/word_refresh.py、
    scripts/writeback_docx.py、references/revision-tactics.md、references/pitfalls.md

退出码：0 成功；1 真源不存在或缺 SKILL.md；2 写盘失败。
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import os
import re
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
TARGET = os.path.dirname(HERE)
DEFAULT_SOURCE = r'C:\Users\Tang\AppData\Local\Doubao\User Data\Default\.doubao\agent_mode\workspace\.user_skills\paper-revision'

SYNC_DIRS = ('scripts', 'corpus', 'tasks', 'tests')   # 递归拷贝
REF_DIR = 'references'                                # 只拷该目录下的顶层文件
MANUAL_DIR = REF_DIR + '/manual'                         # 字符串形式的相对路径
MANUAL_PATH = os.path.join(TARGET, *MANUAL_DIR.split('/'))  # 绝对路径

EXCLUDE_DIRS = {'__pycache__', '.git', '.pytest_cache'}
EXCLUDE_SUFFIX = ('.pyc', '.pyo', '.bak', '.tmp')
EXCLUDE_REL = {'scripts/comments.json'}               # 真源里的空转储（内容是 []），不是技能内容

PROTECTED = {
    'scripts/sync_from_source.py',
    'scripts/word_refresh.py',
    'scripts/writeback_docx.py',
    'references/revision-tactics.md',
    'references/pitfalls.md',
}

# (文件名主干, 中文标题, 匹配的真源 `## ` 标题前缀)
# 真源里认不出的 `## ` 章节会并入它前面那个已知章节，保证一行不丢。
SECTIONS = [
    ('01-quick-start', '入门与交付铁律', ('输入与产出', '快速开始', '交付铁律')),
    ('02-workflow', '核心工作流', ('核心工作流',)),
    ('03-task-json', 'task.json 参数', ('参数化',)),
    ('04-interpreter', '解释器解析', ('解释器解析',)),
    ('05-docx-conventions', 'docx 操作约定', ('docx 操作约定',)),
    ('06-corpus-evolution', '语料与自动进化', ('语料与自动进化',)),
    ('07-pitfalls', '本环境关键陷阱', ('本环境关键陷阱',)),
    ('08-checklist', '验证清单', ('验证清单',)),
    ('09-script-order', '脚本执行顺序', ('脚本执行顺序',)),
    ('10-maintenance', '维护与进化', ('维护与进化',)),
    ('11-resource-index', '资源索引', ('资源索引',)),
    ('12-topics', '专题', ('注册信息',)),
]
PITFALLS = '07-pitfalls'
INDEX_NAME = '07-pitfalls-index'
FULL_COPY = '00-full-skill'

# 陷阱索引里的主题速查：标题含任一关键词即归入该主题
THEMES = [
    ('目录 / 页码 / 分页', ('目录', '页码', '分页', 'TOC', '空白页', '分节')),
    ('参考文献 / 角标 / 引用', ('文献', '角标', '上标', '引用')),
    ('脚注', ('脚注',)),
    ('图片 / 题注 / 截图', ('图', '题注', '截图')),
    ('表格 / 代码块', ('表格', '三线表', '代码块')),
    ('Word / WPS / COM', ('Word', 'WPS', 'COM')),
    ('LibreOffice / 渲染 / PDF', ('LibreOffice', '渲染', 'PDF', 'soffice')),
    ('批注 / 意见 / 覆盖率', ('批注', '意见', '覆盖率')),
    ('开题 / 任务书 / 评审表 / 模板', ('开题', '任务书', '评审表', '模板')),
    ('内容质量 / 误抄 / 重复', ('误抄', '重复度', '补数据', '整段')),
    ('语料 / 环境 / 协作', ('语料', '环境', '并行', '占用', 'with open')),
]
SHORT_RE = re.compile(r'^(陷阱[一二三四五六七八九十百零〇\d]+[a-z]?|环境)')


def sha256(path: str) -> str:
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(1 << 20), b''):
            h.update(chunk)
    return h.hexdigest()


def is_excluded(rel: str) -> bool:
    return rel in EXCLUDE_REL or rel.lower().endswith(EXCLUDE_SUFFIX) or rel in PROTECTED


def iter_files(base: str, sub: str = ''):
    """产出 (相对路径用 / 分隔, 绝对路径)，按名字排序，跳过缓存目录。"""
    root_dir = os.path.join(base, sub) if sub else base
    if not os.path.isdir(root_dir):
        return
    for dirpath, dirnames, filenames in os.walk(root_dir):
        dirnames[:] = sorted(d for d in dirnames if d not in EXCLUDE_DIRS)
        for name in sorted(filenames):
            full = os.path.join(dirpath, name)
            rel = os.path.relpath(full, base).replace('\\', '/')
            yield rel, full


def plan_copy(src: str, dst: str, rel: str, actions: list, dry: bool) -> None:
    if is_excluded(rel):
        return
    sfull = os.path.join(src, *rel.split('/'))
    dfull = os.path.join(dst, *rel.split('/'))
    exists = os.path.exists(dfull)
    if exists and os.path.getsize(dfull) == os.path.getsize(sfull) and sha256(dfull) == sha256(sfull):
        return
    actions.append(('更新' if exists else '新增', rel))
    if not dry:
        os.makedirs(os.path.dirname(dfull), exist_ok=True)
        shutil.copy2(sfull, dfull)


def write_text(path: str, text: str, actions: list, dry: bool) -> None:
    new = text.encode('utf-8')
    if os.path.exists(path) and open(path, 'rb').read() == new:
        return
    actions.append(('更新' if os.path.exists(path) else '新增', os.path.relpath(path, TARGET).replace('\\', '/')))
    if not dry:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, 'wb') as f:
            f.write(new)


def split_skill(text: str):
    """按 `## ` 标题切分；返回 ({章节名: [行]}, {章节名: (首行号, 末行号)})，行号 1 起。"""
    lines = text.split('\n')
    start = 0
    if lines and lines[0].strip() == '---':
        for i in range(1, len(lines)):
            if lines[i].strip() == '---':
                start = i + 1
                break
    parts = {name: [] for name, _, _ in SECTIONS}
    spans = {name: [None, None] for name, _, _ in SECTIONS}
    cur = SECTIONS[0][0]
    fence = 0
    for idx in range(start, len(lines)):
        line = lines[idx]
        stripped = line.lstrip()
        if stripped.startswith('`'):
            run = len(stripped) - len(stripped.lstrip('`'))
            if fence == 0 and run >= 3:
                fence = run
            elif fence and run >= fence:
                fence = 0
        elif fence == 0 and line.startswith('## '):
            title = line[3:].strip()
            for name, _cn, prefixes in SECTIONS:
                if title.startswith(prefixes):
                    cur = name
                    break
        parts[cur].append(line)
        if spans[cur][0] is None:
            spans[cur][0] = idx + 1
        spans[cur][1] = idx + 1
    return parts, spans


def heading_lines(lines):
    """产出不在代码块里的 `### ` 标题：(文件内行号 1 起, 标题)。"""
    fence = 0
    for no, line in enumerate(lines, 1):
        stripped = line.lstrip()
        if stripped.startswith('`'):
            run = len(stripped) - len(stripped.lstrip('`'))
            if fence == 0 and run >= 3:
                fence = run
            elif fence and run >= fence:
                fence = 0
        elif fence == 0 and line.startswith('### '):
            yield no, line[4:].strip()


def build_manual(source_path: str, stamp: str, actions: list, dry: bool) -> dict:
    text = open(source_path, encoding='utf-8').read()
    parts, spans = split_skill(text)
    written = {}
    entries = []
    for name, cn, _prefixes in SECTIONS:
        body = parts[name]
        if not any(l.strip() for l in body):
            continue
        a, b = spans[name]
        header = [
            '<!-- 派生文件：由 scripts/sync_from_source.py 从真源 SKILL.md 自动切分，不要直接编辑。',
            '     要改内容请改真源：%s' % os.path.dirname(source_path),
            '     本文件对应真源第 %d–%d 行；真源 SKILL.md 最后修改：%s -->' % (a, b, stamp),
            '',
            '# %s' % cn,
            '',
            '> 以下是真源 SKILL.md 对应章节的原样切分（第 %d–%d 行）。' % (a, b),
            '',
        ]
        content = '\n'.join(header + body).rstrip('\n') + '\n'
        write_text(os.path.join(MANUAL_PATH, name + '.md'), content, actions, dry)
        written[name] = content

    # 陷阱索引：主题速查只列编号，全部条目带标题和行号
    n_entries = 0
    if PITFALLS in written:
        entries = list(heading_lines(written[PITFALLS].split('\n')))
        n_entries = len(entries)
        out = [
            '<!-- 派生文件：由 scripts/sync_from_source.py 生成，不要直接编辑。真源 SKILL.md 最后修改：%s -->' % stamp,
            '',
            '# 关键陷阱索引',
            '',
            '真源 SKILL.md「本环境关键陷阱」共 %d 条，全文在 `%s.md`。' % (n_entries, PITFALLS),
            '先在这里按关键词找到条目，再用 Read 的 offset/limit 只读 `%s.md` 的那几行，不要整本通读。' % PITFALLS,
            '',
            '## 按主题速查（括号内是 `%s.md` 的行号）' % PITFALLS,
            '',
        ]
        for theme, keys in THEMES:
            hits = [(no, title) for no, title in entries if any(k in title for k in keys)]
            if not hits:
                continue
            items = []
            for no, title in hits:
                m = SHORT_RE.match(title)
                items.append('%s(L%d)' % (m.group(1) if m else title[:10], no))
            out.append('- **%s**（%d 条）：%s' % (theme, len(hits), '、'.join(items)))
        out += ['', '## 全部条目（按出现顺序）', '']
        for no, title in entries:
            out.append('- L%d %s' % (no, title))
        out.append('')
        write_text(os.path.join(MANUAL_PATH, INDEX_NAME + '.md'), '\n'.join(out), actions, dry)

    # 真源原文原样留档
    full = os.path.join(MANUAL_PATH, FULL_COPY + '.md')
    exists = os.path.exists(full)
    if not (exists and sha256(full) == sha256(source_path)):
        actions.append(('更新' if exists else '新增', MANUAL_DIR + '/' + FULL_COPY + '.md'))
        if not dry:
            os.makedirs(MANUAL_PATH, exist_ok=True)
            shutil.copy2(source_path, full)
    return {'manual_files': sorted(written), 'pitfall_entries': n_entries}


def find_stale(src: str) -> list:
    """副本里有、真源里已没有的文件（只报告，不删除）。"""
    stale = []
    for sub in SYNC_DIRS:
        for rel, _full in iter_files(TARGET, sub):
            if rel in PROTECTED or rel in EXCLUDE_REL:
                continue
            if not os.path.exists(os.path.join(src, *rel.split('/'))):
                stale.append(rel)
    return stale


def main() -> int:
    ap = argparse.ArgumentParser(description='把真源 paper-revision 派生到豆包安装副本')
    ap.add_argument('--source', default=DEFAULT_SOURCE, help='真源技能目录')
    ap.add_argument('--dry-run', action='store_true', help='只报告，不写盘')
    ap.add_argument('--quiet', action='store_true', help='只打印汇总')
    args = ap.parse_args()

    src = os.path.abspath(args.source)
    source_skill = os.path.join(src, 'SKILL.md')
    if not os.path.isfile(source_skill):
        print('真源不存在或缺 SKILL.md：%s' % src)
        return 1
    if os.path.normcase(src) == os.path.normcase(TARGET):
        print('真源和副本是同一个目录，无需同步：%s' % src)
        return 0

    now = dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    stamp = dt.datetime.fromtimestamp(os.path.getmtime(source_skill)).strftime('%Y-%m-%d %H:%M:%S')
    actions: list = []
    try:
        for sub in SYNC_DIRS:
            for rel, _full in list(iter_files(src, sub)):
                plan_copy(src, TARGET, rel, actions, args.dry_run)
        ref_src = os.path.join(src, REF_DIR)
        if os.path.isdir(ref_src):
            for name in sorted(os.listdir(ref_src)):
                if os.path.isfile(os.path.join(ref_src, name)):
                    plan_copy(src, TARGET, REF_DIR + '/' + name, actions, args.dry_run)
        info = build_manual(source_skill, stamp, actions, args.dry_run)
        stale = find_stale(src)
        if not args.dry_run:
            meta = {
                'source': src,
                'synced_at': now,
                'source_skill_mtime': stamp,
                'source_skill_sha256': sha256(source_skill)[:16],
                'source_skill_lines': sum(1 for _ in open(source_skill, encoding='utf-8')),
                'changed_this_run': len(actions),
                'stale_files_in_copy': stale,
                **info,
            }
            write_text(os.path.join(TARGET, 'SYNC_INFO.json'), json.dumps(meta, ensure_ascii=False, indent=2) + '\n', actions, args.dry_run)
    except OSError as e:
        print('写盘失败：%s' % e)
        return 2

    if not args.quiet:
        for verb, rel in actions:
            print('  [%s] %s' % (verb, rel))
    print('真源：%s（SKILL.md 最后修改 %s）' % (src, stamp))
    print('%s：本次%s %d 处' % (now, '将改动' if args.dry_run else '已改动', len(actions)))
    if stale:
        print('副本里真源已不存在、未自动删除的文件（%d 个）：' % len(stale))
        for rel in stale:
            print('  [多余] %s' % rel)
    return 0


if __name__ == '__main__':
    sys.exit(main())
