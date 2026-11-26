"""生成应用图标。python tools/make_icon.py"""

from __future__ import annotations

import sys
from pathlib import Path

from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "assets" / "icon.ico"

BLUE = (47, 111, 235)
BLUE_DARK = (31, 87, 195)
WHITE = (255, 255, 255)


def draw_icon(size: int) -> Image.Image:
    s = size * 4                      # 先画大图再缩小，边缘更干净
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    r = int(s * 0.22)
    d.rounded_rectangle([0, 0, s - 1, s - 1], radius=r, fill=BLUE)

    # 纸张
    px0, py0 = int(s * 0.26), int(s * 0.18)
    px1, py1 = int(s * 0.74), int(s * 0.82)
    d.rounded_rectangle([px0, py0, px1, py1], radius=int(s * 0.05), fill=WHITE)

    # 文字行
    line_h = int(s * 0.045)
    gap = int(s * 0.105)
    x0 = int(s * 0.36)
    widths = [0.28, 0.22, 0.26, 0.16]
    y = py0 + int(s * 0.10)
    for i, w in enumerate(widths):
        color = BLUE_DARK if i == 0 else (168, 186, 214)
        d.rounded_rectangle(
            [x0, y, x0 + int(s * w), y + line_h], radius=line_h // 2, fill=color
        )
        y += gap

    # 右下角对勾
    cx, cy = int(s * 0.72), int(s * 0.74)
    d.ellipse([cx - int(s * 0.14), cy - int(s * 0.14),
               cx + int(s * 0.14), cy + int(s * 0.14)], fill=(18, 128, 92))
    d.line([(cx - int(s * 0.065), cy),
            (cx - int(s * 0.015), cy + int(s * 0.05)),
            (cx + int(s * 0.07), cy - int(s * 0.06))],
           fill=WHITE, width=int(s * 0.028), joint="curve")

    return img.resize((size, size), Image.LANCZOS)


def main() -> None:
    OUT.parent.mkdir(parents=True, exist_ok=True)
    sizes = [256, 128, 64, 48, 32, 16]
    frames = [draw_icon(n) for n in sizes]
    frames[0].save(
        OUT, format="ICO", sizes=[(n, n) for n in sizes], append_images=frames[1:]
    )
    print(OUT)
    frames[0].save(ROOT / "assets" / "icon.png")


if __name__ == "__main__":
    main()
