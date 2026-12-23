# -*- coding: utf-8 -*-
"""生成应用图标 PNG / ICO / ICNS（纯 Pillow + macOS sips/iconutil）。"""
import os
import sys
import subprocess
from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = HERE


def rounded(size, radius, box):
    m = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(m)
    d.rounded_rectangle([0, 0, size - 1, size - 1], radius=radius, fill=box)
    return m


def build_base(S=1024):
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    # 圆角蓝色底板（渐变近似：上浅下深）
    top = (47, 85, 151)      # #2F5597
    bot = (28, 52, 100)
    pad = int(S * 0.06)
    rad = int(S * 0.22)
    grad = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    gd = ImageDraw.Draw(grad)
    for y in range(S):
        t = y / S
        r = int(top[0] + (bot[0] - top[0]) * t)
        g = int(top[1] + (bot[1] - top[1]) * t)
        b = int(top[2] + (bot[2] - top[2]) * t)
        gd.line([(0, y), (S, y)], fill=(r, g, b, 255))
    mask = rounded(S, rad, (255, 255, 255, 255))
    img.paste(grad, (0, 0), mask)
    d = ImageDraw.Draw(img)

    # 白色“尺寸线 + 两端箭头 + 卡爪”图形（象征尺寸提取）
    white = (255, 255, 255, 255)
    lw = max(3, int(S * 0.022))
    ymid = int(S * 0.40)
    x0, x1 = int(S * 0.20), int(S * 0.80)
    # 尺寸线
    d.line([(x0, ymid), (x1, ymid)], fill=white, width=lw)
    # 两端竖直界线
    d.line([(x0, ymid - int(S * 0.10)), (x0, ymid + int(S * 0.10))], fill=white, width=lw)
    d.line([(x1, ymid - int(S * 0.10)), (x1, ymid + int(S * 0.10))], fill=white, width=lw)
    # 箭头（向内）
    ah = int(S * 0.05)
    d.polygon([(x0, ymid), (x0 + ah, ymid - ah), (x0 + ah, ymid + ah)], fill=white)
    d.polygon([(x1, ymid), (x1 - ah, ymid - ah), (x1 - ah, ymid + ah)], fill=white)

    # 下方文字 EVW
    try:
        font = ImageFont.truetype("/System/Library/Fonts/Helvetica.ttc", int(S * 0.20))
    except OSError:
        font = ImageFont.load_default()
    txt = "EVW"
    bb = d.textbbox((0, 0), txt, font=font)
    tw, th = bb[2] - bb[0], bb[3] - bb[1]
    d.text(((S - tw) / 2 - bb[0], S * 0.56 - bb[1]), txt, font=font, fill=white)
    return img


def main():
    base = build_base(1024)
    base.save(os.path.join(OUT, "icon_1024.png"))

    # ICO（Windows / 多尺寸）
    ico_sizes = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    base.save(os.path.join(OUT, "appicon.ico"), sizes=ico_sizes)

    # ICNS（macOS）：先生成 iconset 目录
    iconset = os.path.join(OUT, "appicon.iconset")
    os.makedirs(iconset, exist_ok=True)
    specs = {
        "icon_16x16.png": 16, "icon_16x16@2x.png": 32,
        "icon_32x32.png": 32, "icon_32x32@2x.png": 64,
        "icon_128x128.png": 128, "icon_128x128@2x.png": 256,
        "icon_256x256.png": 256, "icon_256x256@2x.png": 512,
        "icon_512x512.png": 512, "icon_512x512@2x.png": 1024,
    }
    for name, px in specs.items():
        base.resize((px, px), Image.LANCZOS).save(os.path.join(iconset, name))
    if sys.platform == "darwin":
        subprocess.run(["iconutil", "-c", "icns", iconset,
                        "-o", os.path.join(OUT, "appicon.icns")], check=True)
        print("ICNS ok")
    print("ICO/PNG ok ->", OUT)


if __name__ == "__main__":
    main()
