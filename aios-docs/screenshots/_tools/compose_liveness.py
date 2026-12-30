# -*- coding: utf-8 -*-
"""Ghép ảnh thô của shots_liveness.cjs thành ảnh dùng trong TL1, TL2: python compose_liveness.py <thư mục ảnh thô> <thư mục ra>"""
import sys

from PIL import Image

src, out = sys.argv[1:3]


def raw(name):
    return Image.open(f"{src}/{name}.png").convert("RGB")


def join(a, b, gap, vertical=False):
    size = (max(a.width, b.width), a.height + b.height + gap) if vertical else (a.width + b.width + gap, max(a.height, b.height))
    im = Image.new("RGB", size, "white")
    im.paste(a, (0, 0))
    im.paste(b, (0, a.height + gap) if vertical else (a.width + gap, 0))
    return im


off, on = raw("admin_off").crop((22, 226, 778, 438)), raw("admin_on_full").crop((1350, 315, 2108, 625))
for name, im in (("tl1_26_liveness_steps", join(raw("mouth"), raw("turn"), 24)), ("tl1_27_liveness_policy", join(off, on, 20, True)),
                 ("tl1_28_liveness_notice", raw("self").crop((0, 0, 1008, 340))), ("tl2_08_liveness_policy", raw("admin_on_full"))):
    im.save(f"{out}/{name}.png", optimize=True)
