"""Buat versi zoom (crop ke area otot biru) untuk kartu kecil."""
from PIL import Image
import numpy as np, sys

def zoom(src, dst, pad=1.9):
    im = Image.open(src).convert("RGBA")
    a = np.array(im).astype(int)
    r, g, b, al = a[:, :, 0], a[:, :, 1], a[:, :, 2], a[:, :, 3]
    blue = (al > 0) & (b > 150) & (b - r > 60)
    ys, xs = np.where(blue)
    x0, x1, y0, y1 = xs.min(), xs.max(), ys.min(), ys.max()
    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    side = max(x1 - x0, y1 - y0) * pad
    side = max(side, 120)
    box = (int(cx - side / 2), int(cy - side / 2), int(cx + side / 2), int(cy + side / 2))
    out = Image.new("RGBA", (int(side), int(side)), (0, 0, 0, 0))
    out.paste(im, (-box[0], -box[1]), im)
    out = out.resize((512, 512), Image.LANCZOS)
    out.save(dst)
    print(dst, box)

if __name__ == "__main__":
    zoom(sys.argv[1], sys.argv[2])
