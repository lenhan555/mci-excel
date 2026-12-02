"""compose.py raw out dx0,dy0,dx1,dy1 sx0,sy0,sx1,sy1 hx0,hx1 : ghép vùng dữ liệu (trên) + Status Bar (dưới, canh phải), tô đỏ đoạn hx0..hx1 của Status Bar"""
import sys
from PIL import Image, ImageDraw
raw,out,d,s,h=sys.argv[1:6]
im=Image.open(raw).convert("RGB")
A=im.crop(tuple(map(int,d.split(",")))); B=im.crop(tuple(map(int,s.split(","))))
W=max(A.width,B.width); gap=14
C=Image.new("RGB",(W,A.height+gap+B.height),(255,255,255))
C.paste(A,(0,0)); C.paste(B,(W-B.width,A.height+gap))
dr=ImageDraw.Draw(C)
dr.line((0,A.height+gap//2,W,A.height+gap//2),fill=(200,200,200),width=1)
hx0,hx1=map(int,h.split(","))
dr.rectangle((W-B.width+hx0,A.height+gap,W-B.width+hx1,C.height-1),outline=(220,0,0),width=4)
dr.rectangle((0,0,W-1,C.height-1),outline=(190,190,190),width=1)
C.save(out); print(out,C.size)
