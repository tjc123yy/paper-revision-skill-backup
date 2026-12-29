# -*- coding: utf-8 -*-
"""Draw the overall E-R diagram for the dairy farm management system."""
from PIL import Image, ImageDraw, ImageFont
import os

W, H = 2100, 1300
FONT_HEI = r'C:\Windows\Fonts\simhei.ttf'
FONT_SONG = r'C:\Windows\Fonts\simsun.ttc'
f_ent = ImageFont.truetype(FONT_HEI, 46)
f_rel = ImageFont.truetype(FONT_HEI, 36)
f_card = ImageFont.truetype(FONT_SONG, 36)

img = Image.new('RGB', (W, H), 'white')
d = ImageDraw.Draw(img)

# centers
E = {
    '管理员': (200, 130),
    '用户': (200, 450),
    '奶牛品种': (860, 130),
    '奶牛信息': (860, 450),
    '牛舍信息': (860, 770),
    '疾病信息': (1580, 130),
    '用药记录': (1580, 450),
    '饲料信息': (740, 1070),
    '饲料入库': (1350, 980),
    '饲料出库': (1350, 1180),
}
EW, EH = 230, 84

def ent(name):
    x, y = E[name]
    box = [x - EW/2, y - EH/2, x + EW/2, y + EH/2]
    d.rounded_rectangle(box, radius=12, fill=(234, 241, 251), outline=(47, 85, 151), width=5)
    tb = d.textbbox((0, 0), name, font=f_ent)
    d.text((x - (tb[2]-tb[0])/2, y - (tb[3]-tb[1])/2 - tb[1]), name, font=f_ent, fill=(0, 0, 0))

# relationships: (name, entity_a, entity_b, diamond half-w, half-h)
# order matters for label placement: 1 near entity_a, N near entity_b
RELS = [
    ('管理', '管理员', '用户', 0.5),
    ('登记', '用户', '奶牛信息', 0.5),
    ('包含', '奶牛品种', '奶牛信息', 0.5),
    ('饲养', '牛舍信息', '奶牛信息', 0.5),
    ('对应', '疾病信息', '用药记录', 0.5),
    ('产生', '奶牛信息', '用药记录', 0.5),
    ('入库', '饲料信息', '饲料入库', 0.5),
    ('出库', '饲料信息', '饲料出库', 0.5),
]

for _name in E:
    ent(_name)

def edge_points(a, b):
    """intersection of line with entity rectangles (approx via boundary scaling)."""
    ax, ay = E[a]
    bx, by = E[b]
    # shrink from centers by half box along direction: use max scale to reach box boundary
    def boundary(x, y, dx, dy):
        # find t where point hits rect boundary
        ts = []
        if dx != 0:
            ts.append((EW/2) / abs(dx))
        if dy != 0:
            ts.append((EH/2) / abs(dy))
        t = min(ts)
        return x + dx * t, y + dy * t
    dx, dy = bx - ax, by - ay
    p1 = boundary(ax, ay, dx, dy)
    p2 = boundary(bx, by, -dx, -dy)
    return p1, p2

for name, a, b, frac in RELS:
    p1, p2 = edge_points(a, b)
    x1, y1 = p1
    x2, y2 = p2
    mx, my = (x1 + x2) / 2, (y1 + y2) / 2
    hw, hh = 82, 48
    dia = [(mx, my - hh), (mx + hw, my), (mx, my + hh), (mx - hw, my)]
    # line segments (leave gap under diamond)
    # direction vector
    vx, vy = x2 - x1, y2 - y1
    L = max((vx * vx + vy * vy) ** 0.5, 1)
    ux, uy = vx / L, vy / L
    # distance from midpoint to diamond boundary along line
    s = min(hw / max(abs(ux), 1e-6), hh / max(abs(uy), 1e-6))
    d.line([x1, y1, mx - ux * s, my - uy * s], fill=(40, 40, 40), width=4)
    d.line([mx + ux * s, my + uy * s, x2, y2], fill=(40, 40, 40), width=4)
    d.polygon(dia, fill=(255, 242, 204), outline=(127, 96, 0), width=3)
    if len(name) == 2:
        tb = d.textbbox((0, 0), name, font=f_rel)
        d.text((mx - (tb[2]-tb[0])/2, my - (tb[3]-tb[1])/2 - tb[1]), name, font=f_rel, fill=(0, 0, 0))
    # cardinality labels: 1 near a-side endpoint, N near b-side endpoint
    t1 = 0.18
    t2 = 0.82
    def perp(px, py, sgn=1):
        return (-uy * sgn, ux * sgn)
    px1, py1 = x1 + (x2 - x1) * 0.16, y1 + (y2 - y1) * 0.16
    px2, py2 = x1 + (x2 - x1) * 0.84, y1 + (y2 - y1) * 0.84
    nx1, ny1 = perp(px1, py1, 1)
    d.text((px1 + nx1 * 28 - 10, py1 + ny1 * 28 - 18), '1', font=f_card, fill=(0, 0, 0))
    nx2, ny2 = perp(px2, py2, 1)
    d.text((px2 + nx2 * 28 - 12, py2 + ny2 * 28 - 18), 'N', font=f_card, fill=(0, 0, 0))

# captions inside? add title at bottom omitted; figure caption is in docx.

out = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'er_overall.png')
img.save(out, 'PNG')
print('saved', out, img.size)
