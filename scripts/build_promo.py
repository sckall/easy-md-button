#!/usr/bin/env python3
"""宣传片产线：旁白时间轴 → 场景时间轴 → 帧序列 → 配音+硬字幕成片 → 封面。

用法：
    python3 scripts/build_promo.py timing   # 依据旁白实测时长生成时间轴与字幕
    python3 scripts/build_promo.py render  # 渲染帧序列（耗时较长）
    python3 scripts/build_promo.py mux     # 合成成片与封面

依赖：playwright（系统 Chrome）、ffmpeg/ffprobe
"""
import json
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DEMO = ROOT / 'assets/demo'
BUILD = ROOT / 'build'
AUDIO = BUILD / 'audio'
FRAMES = BUILD / 'frames/promo'

TEXTS = [
    '这是一个放在 Mac 桌面上的小按钮，名字叫 New Markdown。',
    '双击它，立刻创建一个空白的 Markdown 文件。',
    '更常用的是，把写好的 Markdown 直接拖到图标上。',
    '松手，几秒钟后，同一个目录里就多出一份排好版的 Word 文档。',
    'A4 页面，宋体正文，表格跨页重复表头，图片自动限宽，版式固定，随时复现。',
    '开源免费，一个小按钮，评论区聊聊你的用法。',
]

LEAD = 0.6
GAP = 0.2
TAIL = 1.4
FPS = 25


def duration(path):
    out = subprocess.run(['ffprobe', '-v', 'error', '-show_entries', 'format=duration',
                          '-of', 'csv=p=0', str(path)], capture_output=True, text=True,
                         check=True).stdout.strip()
    return float(out)


def build_timing():
    lines = []
    cursor = LEAD
    for index, text in enumerate(TEXTS):
        audio = AUDIO / ('line%d.mp3' % (index + 1))
        if not audio.is_file():
            raise SystemExit('缺少旁白文件：%s' % audio)
        length = duration(audio)
        lines.append({'index': index + 1, 'text': text, 'start': round(cursor, 3),
                      'end': round(cursor + length, 3), 'duration': round(length, 3),
                      'audio': 'build/audio/line%d.mp3' % (index + 1)})
        cursor += length + GAP
    total = round(cursor - GAP + TAIL, 3)

    timing = {
        'total': total,
        'fps': FPS,
        'titleAt': round(lines[0]['start'] - 0.1, 3),
        'subAt': round(lines[0]['start'] + 1.0, 3),
        'cardsAt': [round(lines[1]['start'], 3), round(lines[2]['start'], 3),
                    round(lines[3]['start'], 3)],
        'flowAt': round(lines[3]['start'] + 1.6, 3),
        'urlAt': round(lines[5]['start'], 3),
        'lines': lines,
    }
    (DEMO / 'promo-timing.js').write_text(
        'window.PROMO_TIMING = %s;\n' % json.dumps(timing, ensure_ascii=False),
        encoding='utf-8')
    (BUILD / 'promo-timing.json').write_text(
        json.dumps(timing, ensure_ascii=False, indent=2), encoding='utf-8')
    write_subtitles(lines)
    print('总时长 %.2fs，旁白 %d 句' % (total, len(lines)))
    return timing


def write_subtitles(lines):
    ass = BUILD / 'promo.ass'
    head = '''[Script Info]
ScriptType: v4.00+
PlayResX: 1920
PlayResY: 1080
WrapStyle: 0
ScaledBorderAndShadow: yes

[V4+ Styles]
Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, Bold, Italic, Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, Alignment, MarginL, MarginR, MarginV, Encoding
Style: Default,PingFang SC,42,&H00FFFFFF,&H00FFFFFF,&H00101010,&H64000000,0,0,0,0,100,100,0,0,1,3,1,2,80,80,56,1

[Events]
Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text
'''
    rows = []
    for line in lines:
        rows.append('Dialogue: 0,%s,%s,Default,,0,0,0,,%s'
                    % (stamp(line['start']), stamp(line['end']), line['text']))
    ass.write_text(head + '\n'.join(rows) + '\n', encoding='utf-8')

    srt = DEMO / 'promo.srt'
    srt_rows = []
    for index, line in enumerate(lines, start=1):
        srt_rows.append('%d\n%s --> %s\n%s\n' % (index, srt_stamp(line['start']),
                                                 srt_stamp(line['end']), line['text']))
    srt.write_text('\n'.join(srt_rows), encoding='utf-8')


def srt_stamp(value):
    hours = int(value // 3600)
    minutes = int((value % 3600) // 60)
    seconds = value % 60
    return '%02d:%02d:%06.3f' % (hours, minutes, seconds)


def stamp(value):
    hours = int(value // 3600)
    minutes = int((value % 3600) // 60)
    seconds = value % 60
    return '%d:%02d:%05.2f' % (hours, minutes, seconds)


def render():
    timing = json.loads((BUILD / 'promo-timing.json').read_text(encoding='utf-8'))
    total = timing['total']
    count = int(total * FPS)
    from playwright.sync_api import sync_playwright

    if FRAMES.exists():
        subprocess.run(['rm', '-rf', str(FRAMES)], check=True)
    FRAMES.mkdir(parents=True)
    with sync_playwright() as p:
        browser = p.chromium.launch(channel='chrome')
        page = browser.new_page(viewport={'width': 1920, 'height': 1080},
                                device_scale_factor=1)
        page.goto((DEMO / 'scene-promo.html').as_uri())
        page.wait_for_timeout(300)
        page.set_default_timeout(60000)
        for index in range(count):
            for attempt in range(3):
                try:
                    page.evaluate('window.setFrame(%f)' % (index / FPS))
                    page.screenshot(path=str(FRAMES / ('%05d.png' % index)), timeout=60000)
                    break
                except Exception as error:  # 截图偶发超时，重试同一帧
                    print('  帧 %d 第 %d 次重试：%s' % (index, attempt + 1, error), flush=True)
                    page.wait_for_timeout(400)
            else:
                raise SystemExit('帧 %d 连续三次截图失败，终止渲染。' % index)
            if index % 50 == 0:
                print('  帧 %d/%d' % (index, count), flush=True)
        browser.close()
    print('帧序列：%d' % count)


def mux():
    timing = json.loads((BUILD / 'promo-timing.json').read_text(encoding='utf-8'))
    silent = BUILD / 'promo-silent.mp4'
    subprocess.run([
        'ffmpeg', '-y', '-loglevel', 'error', '-framerate', str(FPS),
        '-i', str(FRAMES / '%05d.png'), '-c:v', 'libx264', '-preset', 'slow',
        '-crf', '19', '-pix_fmt', 'yuv420p', str(silent),
    ], check=True)

    # 旁白按各自起点延迟后混音
    filters = []
    labels = []
    for line in timing['lines']:
        delay = int(line['start'] * 1000)
        label = 'a%d' % line['index']
        filters.append('[%d:a]adelay=%d|%d[%s]' % (line['index'] - 1, delay, delay, label))
        labels.append('[%s]' % label)
    mixed = BUILD / 'promo-voice.m4a'
    subprocess.run(['ffmpeg', '-y', '-loglevel', 'error'] +
                   [a for line in timing['lines']
                    for a in ('-i', line['audio'])] +
                   ['-filter_complex', ';'.join(filters) + ';' + ''.join(labels) +
                    'amix=inputs=%d:normalize=0[out]' % len(labels),
                    '-map', '[out]', '-c:a', 'aac', '-b:a', '160k', str(mixed)], check=True)

    final = DEMO / 'promo.mp4'
    # 字幕由场景内 DOM 直接渲染并烧进帧序列（本机 ffmpeg 为精简版，无 subtitles/drawtext 滤镜），
    # 因此这里不再叠加字幕滤镜；同时导出独立 SRT 供平台另行上传。
    subprocess.run([
        'ffmpeg', '-y', '-loglevel', 'error', '-i', str(silent), '-i', str(mixed),
        '-c:v', 'libx264', '-preset', 'slow',
        '-crf', '20', '-pix_fmt', 'yuv420p', '-c:a', 'aac', '-b:a', '160k',
        '-movflags', '+faststart', '-shortest', str(final),
    ], check=True)

    cover_at = timing['urlAt'] + 0.9
    subprocess.run([
        'ffmpeg', '-y', '-loglevel', 'error', '-ss', '%.2f' % cover_at, '-i', str(final),
        '-frames:v', '1', '-q:v', '2', str(DEMO / 'promo-cover.png'),
    ], check=True)
    print('成片：%s' % final)


def render_vertical():
    """抖音竖屏版：1080x1920，桌面元素重排并放大，字幕在外层渲染。"""
    timing = json.loads((BUILD / 'promo-timing.json').read_text(encoding='utf-8'))
    total = timing['total']
    count = int(total * FPS)
    from playwright.sync_api import sync_playwright

    frames = FRAMES / 'vertical'
    if frames.exists():
        subprocess.run(['rm', '-rf', str(frames)], check=True)
    frames.mkdir(parents=True)
    with sync_playwright() as p:
        browser = p.chromium.launch(channel='chrome')
        page = browser.new_page(viewport={'width': 1080, 'height': 1920},
                                device_scale_factor=1)
        page.goto((DEMO / 'scene-promo-vertical.html').as_uri())
        page.wait_for_timeout(500)
        page.set_default_timeout(60000)
        for index in range(count):
            for attempt in range(3):
                try:
                    page.evaluate('window.setFrame(%f)' % (index / FPS))
                    page.screenshot(path=str(frames / ('%05d.png' % index)), timeout=60000)
                    break
                except Exception as error:
                    print('  竖屏帧 %d 第 %d 次重试：%s' % (index, attempt + 1, error), flush=True)
                    page.wait_for_timeout(400)
            else:
                raise SystemExit('竖屏帧 %d 连续三次截图失败，终止渲染。' % index)
            if index % 50 == 0:
                print('  竖屏帧 %d/%d' % (index, count), flush=True)
        browser.close()
    print('竖屏帧序列：%d' % count)
    return frames, count


def mux_vertical():
    timing = json.loads((BUILD / 'promo-timing.json').read_text(encoding='utf-8'))
    frames = FRAMES / 'vertical'
    silent = BUILD / 'promo-vertical-silent.mp4'
    subprocess.run([
        'ffmpeg', '-y', '-loglevel', 'error', '-framerate', str(FPS),
        '-i', str(frames / '%05d.png'), '-c:v', 'libx264', '-preset', 'slow',
        '-crf', '20', '-pix_fmt', 'yuv420p', str(silent),
    ], check=True)

    filters = []
    labels = []
    for line in timing['lines']:
        delay = int(line['start'] * 1000)
        label = 'v%d' % line['index']
        filters.append('[%d:a]adelay=%d|%d[%s]' % (line['index'] - 1, delay, delay, label))
        labels.append('[%s]' % label)
    mixed = BUILD / 'promo-voice-vertical.m4a'
    subprocess.run(['ffmpeg', '-y', '-loglevel', 'error'] +
                   [a for line in timing['lines'] for a in ('-i', line['audio'])] +
                   ['-filter_complex', ';'.join(filters) + ';' + ''.join(labels) +
                    'amix=inputs=%d:normalize=0[out]' % len(labels),
                    '-map', '[out]', '-c:a', 'aac', '-b:a', '160k', str(mixed)], check=True)

    final = DEMO / 'promo-vertical.mp4'
    subprocess.run([
        'ffmpeg', '-y', '-loglevel', 'error', '-i', str(silent), '-i', str(mixed),
        '-c:v', 'libx264', '-preset', 'slow', '-crf', '20', '-pix_fmt', 'yuv420p',
        '-c:a', 'aac', '-b:a', '160k', '-movflags', '+faststart', '-shortest', str(final),
    ], check=True)

    cover_at = min(timing['total'] - 0.5, timing['urlAt'] + 0.6)
    subprocess.run([
        'ffmpeg', '-y', '-loglevel', 'error', '-ss', '%.2f' % cover_at, '-i', str(final),
        '-frames:v', '1', '-q:v', '2', str(DEMO / 'promo-vertical-cover.png'),
    ], check=True)
    print('竖屏成片：%s' % final)


def main():
    action = sys.argv[1] if len(sys.argv) > 1 else 'timing'
    if action == 'timing':
        build_timing()
    elif action == 'render':
        render()
    elif action == 'mux':
        mux()
    elif action == 'render-vertical':
        render_vertical()
    elif action == 'mux-vertical':
        mux_vertical()
    else:
        raise SystemExit('未知动作：%s' % action)


if __name__ == '__main__':
    main()
