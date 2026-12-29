# -*- coding: utf-8 -*-
"""李诚汝 论文 —— 第 4 步：替换老师批注指出"仍是截图"的两张插图。

老师批注①：
  "流程图基本上都改成了绘制的了，但是 ER 关系图还有前端功能模块还是截图，
   有部分系统界面的截图也非常模糊"

对应关系（经像素级核验）：老师批注附的截图与论文里的图一一对应——
  * 老师批注 image1.png  = 论文 图4-1 前端功能模块（word/media/image5.png）
    → image5.png 是 1211×570 的 JPEG 压缩截图（背景主色是 254,254,254 而非纯白，
      说明被有损压缩过），并且截图上还带着 Word 的选中控制点与红色框。
  * 老师批注 image2.png  = 论文 图4-11 系统总体E-R关系图（word/media/image15.png）
    → image15.png 同样是 JPEG 压缩截图（50.6% 的像素为 254,254,254）。

本步把这两张 media 部件的字节换成 build_figs.py 生成的等比例、"绘制感"图片。
按技能"陷阱六"，图片替换必须放在最后执行（格式脚本会重新打包 zip）。
"""
import argparse
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                '..', '..', 'paper-revision', 'scripts'))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import docxlib as D

# 论文 media 部件 -> 新图片文件
REPLACEMENTS = {
    'word/media/image5.png': 'fig_frontend_module.png',   # 图4-1 前端功能模块
    'word/media/image15.png': 'fig_er_overall.png',       # 图4-11 系统总体E-R关系图
}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src')
    ap.add_argument('out')
    ap.add_argument('--figs', default='figs')
    a = ap.parse_args()

    media = {}
    for part, fname in REPLACEMENTS.items():
        path = os.path.join(a.figs, fname)
        with open(path, 'rb') as f:
            data = f.read()
        media[part] = data
        print('%-26s <- %-26s %8d bytes' % (part, fname, len(data)))

    D.replace_media(a.out, a.src, media)
    print('已写出:', a.out)

    # 复核字节确实换了
    z = D.open_docx(a.out)[0]
    for part in REPLACEMENTS:
        print('  校验 %s = %d bytes' % (part, z.getinfo(part).file_size))


if __name__ == '__main__':
    main()
