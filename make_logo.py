#!/usr/bin/env python3
"""Draw the International Stupid Machines logo and save it as ism_logo.png, and the same globe in a
Santa Claus hat instead of the trilby as ism_logo_santa.png (shown from 25 December to 7 January).
Requires Pillow.

Usage:
    python make_logo.py
"""
from pathlib import Path

from PIL import Image, ImageDraw

K = 4  # draw at 4x and shrink, for smooth edges
BLUE = (43, 87, 154)
GREY = (120, 120, 120)
HAT = (45, 45, 48)
HAT_SHADE = (32, 32, 35)
RIBBON = (40, 90, 210)
RIBBON_SHADE = (32, 72, 168)
SANTA_RED = (212, 32, 44)
SANTA_SHADE = (165, 20, 32)
FUR = (252, 252, 252)
FUR_SHADE = (205, 208, 215)


def s(*values):
    return [v * K for v in values]


def curve(p0, p1, p2, n=24):
    """Points along a smooth curve from p0 to p2, pulled towards p1."""
    return [((1 - t) ** 2 * p0[0] + 2 * (1 - t) * t * p1[0] + t * t * p2[0],
             (1 - t) ** 2 * p0[1] + 2 * (1 - t) * t * p1[1] + t * t * p2[1]) for t in (i / n for i in range(n + 1))]


def santa_hat(img):
    """A red Santa Claus hat with white fur and a pompom, its tip falling towards the key."""
    w = 60 * K
    hat = Image.new("RGBA", img.size, (0, 0, 0, 0))
    h = ImageDraw.Draw(hat)
    cx, by = 118 * K, 74 * K  # middle of the bottom of the fur band
    left, right, band = cx - w / 2, cx + w / 2, w * 0.30
    top = (cx - w * 0.05, by - w * 1.2)
    tip = (cx + w * 0.8, by - w * 0.35)
    start = (left + w * 0.06, by - band / 2)
    outline = ([start] + curve(start, (left + w * 0.1, top[1] + w * 0.05), top)
               + curve(top, (cx + w * 0.75, top[1] - w * 0.05), tip)
               + curve(tip, (cx + w * 0.35, by - w * 0.75), (right - w * 0.06, by - band / 2)))
    h.polygon(outline, fill=SANTA_RED)
    h.line(curve((cx + w * 0.05, by - w * 0.95), (cx + w * 0.45, by - w * 0.8), (cx + w * 0.8, by - w * 0.5)),
           fill=SANTA_SHADE, width=int(w * 0.05))
    h.rounded_rectangle((left - w * 0.04, by - band, right + w * 0.04, by), radius=band / 2, fill=FUR,
                        outline=FUR_SHADE, width=int(w * 0.025))
    r = w * 0.19
    h.ellipse((tip[0] - r, tip[1] - r, tip[0] + r, tip[1] + r), fill=FUR, outline=FUR_SHADE, width=int(w * 0.025))
    img.alpha_composite(hat.rotate(-8, center=(cx, by), resample=Image.BICUBIC))


def trilby(img):
    """A black 1930s trilby with a blue ribbon, drawn level and then tipped forward."""
    hat = Image.new("RGBA", img.size, (0, 0, 0, 0))
    h = ImageDraw.Draw(hat)
    h.polygon(s(58, 76, 76, 66, 100, 62, 140, 61, 158, 58, 170, 52, 173, 56, 166, 66, 148, 73, 120, 78, 90, 80),
              fill=HAT_SHADE)                                                       # back of the brim
    h.polygon(s(92, 68, 97, 32, 104, 26, 124, 28, 140, 32, 146, 38, 152, 68), fill=HAT)  # pinched crown
    h.line(s(104, 30, 140, 35), fill=HAT_SHADE, width=3 * K)                        # crease on top
    h.line(s(99, 40, 103, 32), fill=HAT_SHADE, width=2 * K)
    h.polygon(s(93, 54, 151, 56, 152, 66, 92, 66), fill=RIBBON)                     # ribbon
    h.rectangle(s(136, 54, 143, 67), fill=RIBBON_SHADE)                             # its loop
    h.polygon(s(54, 80, 72, 68, 92, 66, 152, 66, 162, 62, 171, 55, 175, 58, 168, 69, 150, 78, 120, 82, 86, 84, 64, 84),
              fill=HAT)                                                             # front of the brim
    h.line(s(62, 82, 88, 82, 120, 80, 150, 76, 168, 67), fill=HAT_SHADE, width=2 * K)
    img.alpha_composite(hat.rotate(8, center=(120 * K, 70 * K), resample=Image.BICUBIC))


def logo(hat):
    """The globe with its wind-up key, wearing the hat, and the letters ISM under it."""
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

    hat(img)

    # "ISM" as thick strokes, so no font file is needed
    W = 8 * K
    d.line(s(74, 192, 74, 232), fill=BLUE, width=W)
    d.line(s(120, 196, 92, 196, 92, 212, 120, 212, 120, 228, 92, 228), fill=BLUE, width=W, joint="curve")
    d.line(s(138, 232, 138, 196, 152, 216, 166, 196, 166, 232), fill=BLUE, width=W, joint="curve")

    return img.resize((160, 160), Image.LANCZOS)


for name, hat in (("ism_logo.png", trilby), ("ism_logo_santa.png", santa_hat)):
    out = Path(__file__).with_name(name)
    logo(hat).save(out)
    print(f"Saved {out}")
