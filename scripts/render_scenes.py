#!/usr/bin/env python3
"""把演示场景渲染成帧序列，再由 ffmpeg 合成 MP4 / GIF。

用法：
    python3 scripts/render_scenes.py demo            # 渲染演示场景（1280x720）
    python3 scripts/render_scenes.py promo           # 渲染宣传场景（1920x1080）
    python3 scripts/render_scenes.py shots           # 只导出 README 用静帧

依赖：playwright（使用系统 Google Chrome 渠道）、ffmpeg
"""
import argparse
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DEMO = ROOT / 'assets/demo'
FRAMES = ROOT / 'build/frames'


def render(scene_html, width, height, fps, total_seconds, prefix):
    from playwright.sync_api import sync_playwright

    out = FRAMES / prefix
    if out.exists():
        shutil.rmtree(out)
    out.mkdir(parents=True)

    count = int(total_seconds * fps)
    with sync_playwright() as p:
        browser = p.chromium.launch(channel='chrome')
        page = browser.new_page(viewport={'width': width, 'height': height},
                                device_scale_factor=1)
        page.goto(scene_html.as_uri())
        page.wait_for_timeout(300)
        for index in range(count):
            page.evaluate('window.setFrame(%f)' % (index / fps))
            page.screenshot(path=str(out / ('%05d.png' % index)))
            if index % 30 == 0:
                print('  帧 %d/%d' % (index, count), flush=True)
        browser.close()
    return out, count


def encode(out, count, fps, prefix):
    mp4 = DEMO / ('%s.mp4' % prefix)
    gif = DEMO / ('%s.gif' % prefix)
    subprocess.run([
        'ffmpeg', '-y', '-loglevel', 'error', '-framerate', str(fps),
        '-i', str(out / '%05d.png'), '-c:v', 'libx264', '-preset', 'slow',
        '-crf', '20', '-pix_fmt', 'yuv420p', '-movflags', '+faststart', str(mp4),
    ], check=True)

    scale = 1200 if prefix == 'demo' else 1200
    subprocess.run([
        'ffmpeg', '-y', '-loglevel', 'error', '-i', str(mp4),
        '-vf', ('fps=%d,scale=%d:-1:flags=lanczos,split[s0][s1];'
                '[s0]palettegen=max_colors=128[p];[s1][p]paletteuse=dither=bayer:bayer_scale=3')
        % (fps // 2, scale),
        '-loop', '0', str(gif),
    ], check=True)
    return mp4, gif


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('target', choices=['demo', 'promo', 'shots'])
    args = parser.parse_args()

    if args.target == 'demo':
        out, count = render(DEMO / 'scene-demo.html', 1600, 900, 30, 9.0, 'demo')
        mp4, gif = encode(out, count, 30, 'demo')
        print('输出：%s / %s' % (mp4, gif))
    elif args.target == 'promo':
        out, count = render(DEMO / 'scene-promo.html', 1920, 1080, 30, 12.0, 'promo')
        mp4, gif = encode(out, count, 30, 'promo')
        print('输出：%s / %s' % (mp4, gif))
    else:
        render(DEMO / 'scene-demo.html', 1600, 900, 30, 9.0, 'shots')
        print('静帧输出目录：%s' % (FRAMES / 'shots'))


if __name__ == '__main__':
    sys.exit(main())
