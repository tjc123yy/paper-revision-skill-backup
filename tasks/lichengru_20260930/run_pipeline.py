# -*- coding: utf-8 -*-
"""李诚汝 论文修改 —— 可复现流水线（从备份一键重建 + 全量验收）。

用法：
    python run_pipeline.py            # 重建并验收
    python run_pipeline.py --verify-only   # 只验收现有产物

设计原则（见技能 SKILL.md）：
  * 一切从 _备份_终稿第五稿.docx 重新生成，绝不在上一次的产物上叠加；
  * 顺序固定：格式 -> 内容/引用/参考文献 -> 图片替换（图片必须最后，见"陷阱六"）；
  * 每一步都跑验收，退出码非 0 即停。
"""
import argparse
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
# 本文件归档在 paper-revision/tasks/lichengru_20260930/ 下，
# 但作业目录仍是工作区的 _task/lichengru/（脚本与产物都在那里）。
# HERE = <ws>/paper-revision/tasks/lichengru_20260930  -> 上溯三层才是工作区根。
WORKSPACE = os.path.abspath(os.path.join(HERE, '..', '..', '..'))
WORK = os.path.join(WORKSPACE, '_task', 'lichengru')
sys.path.insert(0, os.path.join(WORKSPACE, 'paper-revision', 'scripts'))

PY = sys.executable
BACKUP = os.path.join(WORKSPACE, '李诚汝', '_备份_终稿第五稿.docx')
FMT = os.path.join(WORK, 'lichengru_fmt.docx')
C1 = os.path.join(WORK, 'lichengru_c1.docx')
FINAL = os.path.join(WORK, 'lichengru_final.docx')
CFG = os.path.join(WORK, 'task.json')
FIGS = os.path.join(WORK, 'figs')
SCRIPTS = os.path.join(WORKSPACE, 'paper-revision', 'scripts')


def run(args, label):
    print('\n=== %s ===' % label)
    print('$ ' + ' '.join(str(a) for a in args[1:]))
    r = subprocess.run(args, cwd=WORKSPACE,
                       capture_output=True, text=True, encoding='utf-8',
                       errors='replace')
    sys.stdout.write(r.stdout or '')
    if r.stderr:
        sys.stderr.write(r.stderr)
    print('    -> exit %d' % r.returncode)
    if r.returncode != 0:
        raise SystemExit('%s 失败（exit %d）' % (label, r.returncode))
    return r.stdout


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--verify-only', action='store_true')
    ap.add_argument('--skip-build', action='store_true')
    a = ap.parse_args()

    bak = BACKUP
    if not os.path.exists(bak):
        raise SystemExit('备份不存在: ' + bak)

    if not (a.verify_only or a.skip_build):
        run([PY, '-X', 'utf8', os.path.join(WORK, 'build_figs.py')], '重建插图')
        run([PY, '-X', 'utf8', os.path.join(WORK, 'apply_format.py'),
             bak, FMT, '--config', CFG], '第1步 统一格式')
        run([PY, '-X', 'utf8', os.path.join(WORK, 'expand_content.py'),
             FMT, C1, '--config', CFG, '--figs', FIGS],
            '第2步 内容/引用/参考文献')
        run([PY, '-X', 'utf8', os.path.join(WORK, 'replace_media.py'),
             C1, FINAL, '--figs', FIGS], '第3步 图片替换（必须最后）')

    print('\n' + '=' * 62)
    print('全量验收')
    print('=' * 62)
    run([PY, '-X', 'utf8', os.path.join(SCRIPTS, 'verify_revision.py'),
         FINAL, '--config', CFG], 'verify_revision.py')
    run([PY, '-X', 'utf8', os.path.join(SCRIPTS, 'check_captions.py'),
         FINAL, '--allow-uncaptioned', '5'], 'check_captions.py')
    run([PY, '-X', 'utf8', os.path.join(SCRIPTS, 'check_toc.py'), FINAL,
         '--body-start', '绪言',
         '--expect-missing', '研究内容与研究方法,性能测试',
         '--toc-only-ok', '摘要,Abstract,目录,参考文献,致谢'], 'check_toc.py')

    # 反向自测：同一份配置对"改前的备份"应当报 FAIL，证明检查有区分度
    print('\n' + '=' * 62)
    print('反向自测（同一份 config 跑改前备份，应当 FAIL）')
    print('=' * 62)
    rr = subprocess.run([PY, '-X', 'utf8',
                         os.path.join(SCRIPTS, 'verify_revision.py'), bak,
                         '--config', CFG],
                        cwd=WORKSPACE, capture_output=True, text=True,
                        encoding='utf-8', errors='replace')
    fails = [ln for ln in (rr.stdout or '').splitlines() if ln.startswith('[FAIL]')]
    print('改前备份 FAIL 项: %d' % len(fails))
    for ln in fails[:12]:
        print('   ' + ln)
    if rr.returncode == 0:
        raise SystemExit('反向自测未报错：验收配置对改前文件没有区分度！')
    print('[PASS] 反向自测通过：改前备份确实被判 FAIL')

    print('\n全部通过。产物:', FINAL)


if __name__ == '__main__':
    main()
