# -*- coding: utf-8 -*-
"""回归测试：批注为 0 时 check_comment_coverage.py 必须硬失败，不得"空跑 PASS"。

守护的是 2026-12-04 修的缺陷（见 SKILL.md 陷阱一百一十四）：分母为 0 时
"每条批注都有编辑动作"恒真，最该拦的漏改场景反而被放行。

测试自建最小 docx 夹具，不依赖工作区里的任何学生文件——那些会被清理/移动。

    python tests/test_comment_coverage_empty.py
退出码：0 = 全部用例通过；1 = 有用例失败。
"""
import json
import os
import subprocess
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
CHECKER = os.path.join(HERE, '..', 'scripts', 'check_comment_coverage.py')
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

DOC_NO_COMMENT = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="%s"><w:body>'
    '<w:p><w:r><w:t>第一段正文</w:t></w:r></w:p>'
    '<w:p><w:r><w:t>第二段正文</w:t></w:r></w:p>'
    '</w:body></w:document>' % W)

DOC_WITH_COMMENT = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="%s"><w:body>'
    '<w:p><w:r><w:t>第一段正文</w:t></w:r></w:p>'
    '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>第二段正文</w:t></w:r>'
    '<w:commentRangeEnd w:id="0"/>'
    '<w:r><w:commentReference w:id="0"/></w:r></w:p>'
    '</w:body></w:document>' % W)

COMMENTS_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:comments xmlns:w="%s">'
    '<w:comment w:id="0" w:author="导师" w:date="2026-12-04T00:00:00Z">'
    '<w:p><w:r><w:t>这段需要改写</w:t></w:r></w:p>'
    '</w:comment></w:comments>' % W)

CT = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      '<Default Extension="xml" ContentType="application/xml"/>'
      '<Override PartName="/word/document.xml" ContentType="application/'
      'vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      '<Override PartName="/word/comments.xml" ContentType="application/'
      'vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
      '</Types>')


def make_docx(path, document_xml, with_comments):
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CT)
        z.writestr('word/document.xml', document_xml)
        if with_comments:
            z.writestr('word/comments.xml', COMMENTS_XML)


def run(args):
    r = subprocess.run([sys.executable, '-X', 'utf8', CHECKER] + args,
                       capture_output=True, text=True,
                       encoding='utf-8', errors='replace')
    return r.returncode, (r.stdout or '') + (r.stderr or '')


def main():
    tmp = tempfile.mkdtemp(prefix='covtest_')
    empty = os.path.join(tmp, 'no_comments.docx')
    full = os.path.join(tmp, 'with_comments.docx')
    make_docx(empty, DOC_NO_COMMENT, False)
    make_docx(full, DOC_WITH_COMMENT, True)
    log = os.path.join(tmp, 'log.json')
    with open(log, 'w', encoding='utf-8') as f:
        json.dump([], f)

    cases = []

    rc, out = run(['--reviewed', empty, '--log', log])
    cases.append(('空批注必须退出 1', rc == 1, 'rc=%d' % rc))
    cases.append(('空批注要给出分母诊断', '未提取到任何批注' in out,
                  '含"未提取到任何批注"'))
    cases.append(('空批注不得报 PASS', '[PASS]' not in out,
                  '不含 [PASS]'))

    rc, out = run(['--reviewed', empty, '--log', log, '--allow-empty'])
    cases.append(('--allow-empty 放行退出 0', rc == 0, 'rc=%d' % rc))
    cases.append(('放行后仍不得报 PASS', '[PASS]' not in out and '未验证覆盖率' in out,
                  '输出"未验证覆盖率"'))

    rc, out = run(['--reviewed', full, '--log', log])
    cases.append(('有批注仍走正常判定', rc == 1 and '批注 1 条' in out
                  and '条批注查不到对应编辑动作' in out,
                  'rc=%d 批注 1 条' % rc))
    cases.append(('有批注时不触发空跑守卫', '未提取到任何批注' not in out,
                  '未误报空批注'))

    bad = 0
    for name, ok, detail in cases:
        print('  %s  %-24s %s' % ('PASS' if ok else 'FAIL', name, detail))
        if not ok:
            bad += 1
    print('\n%d/%d 通过' % (len(cases) - bad, len(cases)))
    return 0 if bad == 0 else 1


if __name__ == '__main__':
    sys.exit(main())
