#!/usr/bin/env python3
"""Draw the application icon and save it as icon.ico. Requires Pillow.

Usage:
    python make_icon.py
"""
from pathlib import Path

from PIL import Image, ImageDraw

K = 4  # draw at 4x and shrink, for smooth edges
BLUE = (43, 87, 154)


def s(*values):
    return [v * K for v in values]


img = Image.new("RGBA", (256 * K, 256 * K), (0, 0, 0, 0))
d = ImageDraw.Draw(img)
d.rounded_rectangle(s(8, 8, 248, 248), radius=48 * K, fill=BLUE)       # tile
d.polygon(s(72, 48, 152, 48, 184, 80, 184, 208, 72, 208), fill="white")  # page
d.polygon(s(152, 48, 152, 80, 184, 80), fill=(170, 195, 230))          # folded corner
for y in (104, 128, 152, 176):
    d.rectangle(s(92, y, 164, y + 10), fill=BLUE)                      # text lines

out = Path(__file__).with_name("icon.ico")
img = img.resize((256, 256), Image.LANCZOS)
img.save(out, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
img.save(out.with_suffix(".png"))  # for Linux, where Tk cannot load .ico
print(f"Saved {out} and {out.with_suffix('.png').name}")
