# -*- coding: utf-8 -*-
"""Redraw the title box of 图4.1 system structure diagram with the correct system name."""
from PIL import Image, ImageDraw, ImageFont

SRC = r'work\imgdiff\image3.png'
DST = r'work\imgdiff\image3_new.png'

img = Image.open(SRC).convert('RGB')
d = ImageDraw.Draw(img)

# erase old title box area (box border rows 22..54, cols 141..553)
d.rectangle([130, 16, 566, 57], fill=(255, 255, 255))

box = [40, 20, 660, 54]
d.rounded_rectangle(box, radius=9, outline=(0, 0, 0), width=2, fill=(255, 255, 255))

text = '基于Java的青丰禾润奶牛场智能养殖管理系统设计与实现'
font = ImageFont.truetype(r'C:\Windows\Fonts\simsun.ttc', 21)
tb = d.textbbox((0, 0), text, font=font)
w = tb[2] - tb[0]
h = tb[3] - tb[1]
cx = (box[0] + box[2]) / 2
cy = (box[1] + box[3]) / 2
d.text((cx - w / 2 - tb[0], cy - h / 2 - tb[1]), text, font=font, fill=(0, 0, 0))

img.save(DST)
print('saved', DST, img.size, 'text width', w)
