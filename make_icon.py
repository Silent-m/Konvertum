#!/usr/bin/env python3
"""Draw the application icon and save it as icon.ico and icon.png. Requires Pillow.

The icon shows a green page and a pink page with a two-headed arrow above them: one kind of file
becoming another, in both directions.

Usage:
    python make_icon.py
"""
from pathlib import Path

from PIL import Image, ImageDraw

K = 4  # draw at 4x and shrink, for smooth edges
SIZE = 256 * K
GREEN = (30, 170, 100)
PINK = (200, 50, 120)
GOLD = (240, 180, 40)


def s(*values):
    return [v * K for v in values]


# light grey tile, a little darker at the bottom
mask = Image.new("L", (SIZE, SIZE), 0)
ImageDraw.Draw(mask).rounded_rectangle(s(8, 8, 248, 248), radius=56 * K, fill=255)
shade = Image.linear_gradient("L").resize((SIZE, SIZE))  # black at the top, white at the bottom
tile = Image.composite(Image.new("RGBA", (SIZE, SIZE), (225, 225, 225, 255)),
                       Image.new("RGBA", (SIZE, SIZE), (245, 245, 245, 255)), shade)
img = Image.new("RGBA", (SIZE, SIZE), (0, 0, 0, 0))
img.paste(tile, (0, 0), mask)
d = ImageDraw.Draw(img)

# the two pages with their text lines
d.rounded_rectangle(s(36, 70, 140, 200), radius=14 * K, fill=GREEN)
d.rounded_rectangle(s(116, 84, 220, 214), radius=14 * K, fill=PINK)
for i in range(4):
    d.line(s(52, 96 + i * 22, 112, 96 + i * 22), fill="white", width=7 * K)
    d.line(s(134, 110 + i * 22, 202, 110 + i * 22), fill="white", width=7 * K)

# two-headed arrow above them
x0, x1, y, half, head, wing = 60, 200, 38, 12, 28, 12
d.polygon(s(x0, y, x0 + head, y - half - wing, x0 + head, y - half, x1 - head, y - half,
            x1 - head, y - half - wing, x1, y, x1 - head, y + half + wing, x1 - head, y + half,
            x0 + head, y + half, x0 + head, y + half + wing), fill=GOLD)

out = Path(__file__).with_name("icon.ico")
img = img.resize((256, 256), Image.LANCZOS)
img.save(out, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
img.save(out.with_suffix(".png"))  # for Linux, where Tk cannot load .ico
print(f"Saved {out} and {out.with_suffix('.png').name}")
