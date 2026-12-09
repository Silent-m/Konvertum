#!/usr/bin/env python3
"""Draw the International Stupid Machines logo and save it as ism_logo.png. Requires Pillow.

Usage:
    python make_logo.py
"""
from pathlib import Path

from PIL import Image, ImageDraw

K = 4  # draw at 4x and shrink, for smooth edges
BLUE = (43, 87, 154)
GREY = (120, 120, 120)
YELLOW = (240, 180, 40)


def s(*values):
    return [v * K for v in values]


img = Image.new("RGBA", (240 * K, 240 * K), (0, 0, 0, 0))
d = ImageDraw.Draw(img)

# wind-up key, drawn first so the globe covers the end of its stem
d.rectangle(s(170, 114, 204, 126), fill=GREY)
d.ellipse(s(198, 90, 228, 120), outline=GREY, width=7 * K)
d.ellipse(s(198, 120, 228, 150), outline=GREY, width=7 * K)

# globe
d.ellipse(s(60, 60, 180, 180), fill=BLUE)
d.ellipse(s(90, 60, 150, 180), outline="white", width=3 * K)  # meridians
d.line(s(120, 60, 120, 180), fill="white", width=3 * K)
for y, half in ((90, 52), (120, 60), (150, 52)):  # parallels
    d.line(s(120 - half, y, 120 + half, y), fill="white", width=3 * K)

# dunce cap
d.polygon(s(120, 6, 88, 70, 152, 70), fill=YELLOW)

# "ISM" as thick strokes, so no font file is needed
W = 8 * K
d.line(s(74, 192, 74, 232), fill=BLUE, width=W)
d.line(s(120, 196, 92, 196, 92, 212, 120, 212, 120, 228, 92, 228), fill=BLUE, width=W, joint="curve")
d.line(s(138, 232, 138, 196, 152, 216, 166, 196, 166, 232), fill=BLUE, width=W, joint="curve")

out = Path(__file__).with_name("ism_logo.png")
img.resize((160, 160), Image.LANCZOS).save(out)
print(f"Saved {out}")
