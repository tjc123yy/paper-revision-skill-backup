# -*- coding: utf-8 -*-
"""把导师语音/电话录音离线转写成带时间戳的中文文本（修改意见来源之一）。

运行解释器不是 3.7，而是本机 F 盘的嵌入式 3.11（faster-whisper 要求 Python>=3.8）：

    F:\\devtools\\asr\\py311e\\python.exe transcribe_audio.py <音频> --out <txt>

依赖与环境（一次装好、长期复用，见 SKILL.md 陷阱一百零二）：
    解释器  F:\\devtools\\asr\\py311e            （huaweicloud 的 embed-amd64.zip + get-pip）
    包      faster-whisper / ctranslate2(int8)  （pypi.tuna 镜像）
    模型    F:\\devtools\\asr\\models\\faster-whisper-medium
            （hf-mirror.com 直连下载 model.bin/config.json/tokenizer.json/vocabulary.txt，
              国内访问 huggingface.co 不通，必须走 HF_ENDPOINT=https://hf-mirror.com）

用法：
    python transcribe_audio.py "周二 11点07分论文.mp3" --out transcript.txt \
        --prompt "毕业设计指导老师与学生通话，讨论论文题目、摘要、参考文献、角标、格式"

转写结果必须人工校正后再当意见用：whisper 对同音词无判断力，实测把
"浅谈"听成"谴谈"、"课题题目"听成"诺课题目"、"填录了"听成"天晚录"、"一页五毛"听成"一夜五毛"。
"""
import argparse
import os
import sys
import time

DEFAULT_MODEL = r'F:\devtools\asr\models\faster-whisper-medium'
DEFAULT_PROMPT = (
    '以下是毕业设计指导老师与学生的通话录音，讨论毕业论文：题目、摘要、关键词、绪论、'
    '章节结构、参考文献、角标上标引用、格式排版、字数、查重、评审表、实习报告、修改与交稿时间。'
)


def decode_to_wav(src, dst):
    """有 ffmpeg 时先转 16k 单声道 wav（更稳，且能提前发现文件损坏）。失败则返回 None。"""
    import shutil
    import subprocess
    if not shutil.which('ffmpeg'):
        return None
    cmd = ['ffmpeg', '-y', '-v', 'error', '-i', src, '-ac', '1', '-ar', '16000', dst]
    try:
        subprocess.run(cmd, check=True)
        return dst if os.path.isfile(dst) and os.path.getsize(dst) > 1000 else None
    except Exception as exc:                                  # noqa: BLE001
        print('ffmpeg 预解码跳过（直接交给 PyAV）:', exc)
        return None


def main():
    ap = argparse.ArgumentParser(description='离线转写录音为带时间戳文本')
    ap.add_argument('audio')
    ap.add_argument('--out', required=True)
    ap.add_argument('--model', default=DEFAULT_MODEL)
    ap.add_argument('--language', default='zh')
    ap.add_argument('--beam', type=int, default=5)
    ap.add_argument('--threads', type=int, default=16)
    ap.add_argument('--compute-type', default='int8')
    ap.add_argument('--prompt', default=DEFAULT_PROMPT,
                    help='领域词表提示，显著降低专业术语误识')
    args = ap.parse_args()

    if not os.path.isfile(args.audio):
        print('音频不存在:', args.audio)
        return 2
    if not os.path.isdir(args.model):
        print('模型目录不存在:', args.model, '（先按 hf-mirror 下载，见本文件 docstring）')
        return 2

    from faster_whisper import WhisperModel

    t0 = time.time()
    wav = decode_to_wav(args.audio, os.path.splitext(args.audio)[0] + '_16k.wav')
    model = WhisperModel(args.model, device='cpu',
                         compute_type=args.compute_type, cpu_threads=args.threads)
    segments, info = model.transcribe(
        wav or args.audio, language=args.language, beam_size=args.beam,
        initial_prompt=args.prompt, vad_filter=True,
        vad_parameters=dict(min_silence_duration_ms=400),
        condition_on_previous_text=True, temperature=0.0)

    lines, full = [], []
    for s in segments:
        txt = (s.text or '').strip()
        if not txt:
            continue
        lines.append('[%6.2f - %6.2f] %s' % (s.start, s.end, txt))
        full.append(txt)
        sys.stdout.write('.')
        sys.stdout.flush()

    with open(args.out, 'w', encoding='utf-8') as f:
        f.write('# 转写： %s（语言=%s 置信度=%s，模型=%s，未校正，同音词需人工核对）\n\n'
                % (os.path.basename(args.audio), info.language,
                   '%.2f' % (info.language_probability or 0), os.path.basename(args.model)))
        f.write('\n'.join(lines))
        f.write('\n\n===== 全文 =====\n' + ''.join(full) + '\n')
    print('\n时长=%.1fs 段数=%d 字数=%d 耗时=%.1fs -> %s'
          % (info.duration or 0, len(lines), sum(len(x) for x in full),
             time.time() - t0, args.out))
    return 0


if __name__ == '__main__':
    sys.exit(main())
