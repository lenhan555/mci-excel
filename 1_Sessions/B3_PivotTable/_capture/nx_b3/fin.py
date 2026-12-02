"""fin.py raw.png out.png x0 y0 x1 y1 [bx0,by0,bx1,by1 ...]  (box toạ độ tính theo ảnh đã cắt)"""
import sys
from PIL import Image, ImageDraw
raw, out, *rest = sys.argv[1:]
x0, y0, x1, y1 = map(int, rest[:4])
im = Image.open(raw).convert("RGB").crop((x0, y0, x1, y1))
d = ImageDraw.Draw(im)
for b in rest[4:]:
    bx0, by0, bx1, by1 = map(int, b.split(","))
    d.rectangle((bx0, by0, bx1, by1), outline=(220, 0, 0), width=4)
# viền hairline
ImageDraw.Draw(im).rectangle((0, 0, im.width - 1, im.height - 1), outline=(190, 190, 190), width=1)
im.save(out)
print(out, im.size)
