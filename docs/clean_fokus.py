"""Potong checkerboard background dari gambar anatomi fokus -> PNG transparan."""
from PIL import Image
from collections import deque
import numpy as np
import sys, os

def clean(src, dst):
    im = Image.open(src).convert("RGB")
    a = np.array(im).astype(int)
    mx = a.max(2); mn = a.min(2)
    # background = netral (gray/white checker) ; body = biru (b tinggi) atau abu kebiruan
    neutral = (mx - mn <= 12) & (mn >= 150)
    h, w = neutral.shape
    seen = np.zeros((h, w), bool)
    dq = deque()
    for x in range(w):
        for y in (0, h - 1):
            if neutral[y, x] and not seen[y, x]:
                seen[y, x] = True; dq.append((y, x))
    for y in range(h):
        for x in (0, w - 1):
            if neutral[y, x] and not seen[y, x]:
                seen[y, x] = True; dq.append((y, x))
    while dq:
        y, x = dq.popleft()
        for dy, dx in ((1, 0), (-1, 0), (0, 1), (0, -1)):
            ny, nx = y + dy, x + dx
            if 0 <= ny < h and 0 <= nx < w and not seen[ny, nx] and neutral[ny, nx]:
                seen[ny, nx] = True; dq.append((ny, nx))
    alpha = np.where(seen, 0, 255).astype(np.uint8)
    out = np.dstack([a.astype(np.uint8), alpha])
    img = Image.fromarray(out, "RGBA")
    bbox = img.getbbox()
    img = img.crop(bbox)
    # square canvas, transparan
    side = max(img.size)
    canvas = Image.new("RGBA", (side, side), (0, 0, 0, 0))
    canvas.paste(img, ((side - img.width) // 2, (side - img.height) // 2), img)
    canvas.save(dst)
    print(dst, canvas.size, "removed", round(float(seen.mean()) * 100, 1), "%")

if __name__ == "__main__":
    clean(sys.argv[1], sys.argv[2])
