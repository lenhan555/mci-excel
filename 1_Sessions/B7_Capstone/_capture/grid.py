# grid.py <png> [hy] : in vi tri duong ke hang (cot so dong, x=3) va cot (dong tieu de cot y=hy) de tinh toa do cat
import sys
from PIL import Image
im = Image.open(sys.argv[1]).convert("RGB"); px = im.load(); W, H = im.size
hy = int(sys.argv[2]) if len(sys.argv) > 2 else 222
line = lambda p: p[0] < 239 and abs(p[0] - p[1]) < 4  # vach xam nhat giua nen 240
rows = [y for y in range(hy + 10, H - 60) if line(px[3, y])]
cols = [x for x in range(20, W - 30) if line(px[x, hy])]
print("rows", rows); print("cols", cols)
