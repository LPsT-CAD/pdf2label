# -*- coding: utf-8 -*-
"""產生 pdf2label.ico：黃色掛牌 + QR 圖樣。執行：python src/make_icon.py"""
import random
from pathlib import Path
from PIL import Image, ImageDraw

S = 1024
img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)

# 掛牌本體（黃色、深色邊）
x0, y0, x1, y1 = 150, 90, 874, 960
d.rounded_rectangle((x0, y0, x1, y1), radius=110, fill=(250, 204, 21), outline=(30, 41, 59), width=36)
# 穿繩孔
cx, cy, r = S // 2, 200, 52
d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=(30, 41, 59))
d.ellipse((cx - r + 22, cy - r + 22, cx + r - 22, cy + r - 22), fill=(0, 0, 0, 0))

# QR 白底
qx0, qy0, qsz = 262, 330, 500
d.rounded_rectangle((qx0, qy0, qx0 + qsz, qy0 + qsz), radius=36, fill="white")
n, pad = 13, 34
m = (qsz - 2 * pad) / n
ox, oy = qx0 + pad, qy0 + pad
K = (17, 24, 39)


def cell(i, j):
    d.rectangle((ox + i * m, oy + j * m, ox + (i + 1) * m - 1, oy + (j + 1) * m - 1), fill=K)


def finder(i, j):
    d.rectangle((ox + i * m, oy + j * m, ox + (i + 4) * m - 1, oy + (j + 4) * m - 1), fill=K)
    d.rectangle((ox + (i + .7) * m, oy + (j + .7) * m, ox + (i + 3.3) * m - 1, oy + (j + 3.3) * m - 1), fill="white")
    d.rectangle((ox + (i + 1.3) * m, oy + (j + 1.3) * m, ox + (i + 2.7) * m - 1, oy + (j + 2.7) * m - 1), fill=K)


random.seed(7)
reserved = lambda i, j: (i < 5 and j < 5) or (i > 7 and j < 5) or (i < 5 and j > 7)
for i in range(n):
    for j in range(n):
        if not reserved(i, j) and random.random() < 0.45:
            cell(i, j)
finder(0, 0)
finder(9, 0)
finder(0, 9)

out = Path(__file__).resolve().parent.parent / "pdf2label.ico"
img.resize((256, 256), Image.LANCZOS).save(out, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
img.resize((256, 256), Image.LANCZOS).save(out.with_suffix(".png"))
print(out)
