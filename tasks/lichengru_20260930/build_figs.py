# -*- coding: utf-8 -*-
"""Lichengru 2026-09-30: build the missing / screenshot-replacement figures.

Produces:
  fig_tech_route.png      研究技术路线图 (new, for 1.3 研究内容与框架结构)
  fig_er_overall.png      系统总体E-R关系图 (replaces screenshot image15.png)
  fig_frontend_module.png 前端功能模块图 (replaces screenshot image5.png)

Pure PIL + Windows TTF fonts (宋体 simsun.ttc, 黑体 simhei.ttf). No matplotlib.
Deterministic: same inputs -> byte-identical output.
"""
import os
from PIL import Image, ImageDraw, ImageFont

FONT_HEI = r'C:\Windows\Fonts\simhei.ttf'
FONT_SONG = r'C:\Windows\Fonts\simsun.ttc'

SS = 3  # supersampling factor -> smooth edges, "vector-like" output

BLACK = (0, 0, 0)
WHITE = (255, 255, 255)


def font(path, size):
    return ImageFont.truetype(path, size)


def text_size(draw, txt, f):
    box = draw.textbbox((0, 0), txt, font=f)
    return box[2] - box[0], box[3] - box[1]


def draw_center_text(draw, box, lines, f, fill=BLACK, leading=1.35):
    """box = (x0, y0, x1, y1); lines = list[str]."""
    x0, y0, x1, y1 = box
    sizes = [text_size(draw, ln, f) for ln in lines]
    lh = max(s[1] for s in sizes) * leading
    total = lh * len(lines)
    cy = (y0 + y1) / 2.0 - total / 2.0
    for i, ln in enumerate(lines):
        w, h = sizes[i]
        draw.text((x0 + (x1 - x0 - w) / 2.0, cy + i * lh), ln, font=f, fill=fill)


def box(draw, rect, lines, f, lw=2, fill=WHITE, outline=BLACK, leading=1.3):
    draw.rectangle(rect, fill=fill, outline=outline, width=lw)
    draw_center_text(draw, rect, lines, f, leading=leading)


def arrow(draw, p0, p1, lw=2, head=9):
    """Straight arrow p0 -> p1 with a solid triangular head."""
    import math
    x0, y0 = p0
    x1, y1 = p1
    draw.line([p0, p1], fill=BLACK, width=lw)
    ang = math.atan2(y1 - y0, x1 - x0)
    pts = []
    for d in (0, 2.5, -2.5):
        a = ang + math.pi + d * 0.12
        pts.append((x1 + head * math.cos(a), y1 + head * math.sin(a)))
    draw.polygon(pts, fill=BLACK)


def elbow_arrow(draw, start, end, lw=2, head=9):
    """Orthogonal connector: vertical then horizontal then vertical, arrow at end."""
    x0, y0 = start
    x1, y1 = end
    ym = (y0 + y1) / 2.0
    if y0 == y1:
        arrow(draw, start, end, lw, head)
        return
    draw.line([(x0, y0), (x0, ym)], fill=BLACK, width=lw)
    draw.line([(x0, ym), (x1, ym)], fill=BLACK, width=lw)
    draw.line([(x1, ym), (x1, y1)], fill=BLACK, width=lw)
    arrow(draw, (x1, ym), (x1, y1), lw, head)


def save(im, path):
    im = im.resize((im.width // SS, im.height // SS), Image.LANCZOS)
    im.save(path, 'PNG', optimize=True)
    return im.size


# ---------------------------------------------------------------------------
# 1. 研究技术路线图  (downward tree, matching the school's template style)
# ---------------------------------------------------------------------------
def build_tech_route(out):
    W, H = 1000 * SS, 1360 * SS
    im = Image.new('RGB', (W, H), WHITE)
    d = ImageDraw.Draw(im)
    f = font(FONT_SONG, 17 * SS)
    froot = font(FONT_SONG, 18 * SS)

    bw, bh = 150 * SS, 46 * SS
    cx = W // 2

    # (label, y) rows
    rows = [
        (['绪论'], 40),
        (['研究背景', '研究目的', '研究意义'], 150),
        (['国内外研究现状', '文献综述', '相关概念与技术'], 280),
        (['现状及问题分析'], 400),
        (['系统需求分析', '存在问题'], 500),
        (['系统设计'], 620),
        (['总体架构设计', '功能模块设计', '数据库设计', '流程设计'], 740),
        (['系统实现'], 890),
        (['前端功能实现', '后端功能实现'], 990),
        (['系统测试'], 1110),
        (['总结与展望'], 1230),
    ]

    def row_boxes(labels, y, width=bw):
        n = len(labels)
        gap = 34 * SS
        total = n * width + (n - 1) * gap
        x = cx - total // 2
        out = []
        for lb in labels:
            out.append(((x, y * SS, x + width, y * SS + bh), lb))
            x += width + gap
        return out

    # header
    header = (cx - 130 * SS, 0 * SS, cx + 130 * SS, 0 * SS)
    title_h = 0
    layout = []
    for labels, y in rows:
        layout.append((row_boxes(labels, y), y))

    # draw connectors between consecutive rows (elbow: down from parent bottom, across, into child top)
    for i in range(len(layout) - 1):
        cur_boxes, cur_y = layout[i]
        nxt_boxes, nxt_y = layout[i + 1]
        pcx = (cur_boxes[0][0][0] + cur_boxes[-1][0][2]) / 2.0
        pbottom = cur_y * SS + bh
        for r, lb in nxt_boxes:
            ncx = (r[0] + r[2]) / 2.0
            ym = (pbottom + nxt_y * SS) / 2.0
            d.line([(pcx, pbottom), (pcx, ym)], fill=BLACK, width=2 * SS)
            d.line([(pcx, ym), (ncx, ym)], fill=BLACK, width=2 * SS)
            if abs(ncx - pcx) > 1:
                d.line([(ncx, ym), (ncx, nxt_y * SS)], fill=BLACK, width=2 * SS)
            arrow(d, (ncx, ym), (ncx, nxt_y * SS), lw=2 * SS, head=8 * SS)

    for boxes, y in layout:
        for rect, lb in boxes:
            box(d, rect, [lb], f, lw=2 * SS)

    return save(im, out)


# ---------------------------------------------------------------------------
# 2. 系统总体 E-R 关系图
# ---------------------------------------------------------------------------
def build_er_overall(out):
    # entity boxes: (title, subtitle, fields, x)
    ents = [
        ('用户实体', 'user', ['user_serial_id', 'user_login_name', 'user_login_pwd',
                              'user_id_card_num', 'user_contact_phone',
                              'user_delivery_address', 'user_identity_type'], 0),
        ('拍卖记录实体', 'auctionrecord', ['bidRecordId', 'aucId', 'userId',
                                           'bidPrice', 'bidTime'], 1),
        ('拍卖品实体', 'auction', ['aucId', 'aucName', 'startPrice', 'upsetPrice',
                                   'bidBeginTime', 'bidEndTime', 'picName',
                                   'picType', 'goodsDesc'], 2),
        ('订单实体', 'order', ['orderSerialId', 'auctionItemId', 'orderOwnerUserId',
                               'finalDealPrice', 'orderCurrentStatus',
                               'orderCreateTime', 'orderPayFinishTime',
                               'orderDeliveryAddress', 'orderReceiverPhone',
                               'orderReceiverName', 'orderUserRemark',
                               'orderSystemRemark'], 3),
    ]
    rels = [('参与竞拍', '1', 'N'), ('对应拍品', 'N', '1'), ('生成订单', '1', '0..1')]

    EW = 178 * SS          # entity box width
    GAPX = 150 * SS        # gap between entity boxes (room for diamond+labels)
    PADX = 30 * SS
    TITLE_H = 54 * SS
    FIELD_H = 34 * SS
    FIELD_GAP = 6 * SS
    TOP = 40 * SS

    maxf = max(len(e[2]) for e in ents)
    boxh = TITLE_H + maxf * (FIELD_H + FIELD_GAP) + 18 * SS
    W = PADX * 2 + 4 * EW + 3 * GAPX
    H = TOP * 2 + boxh
    im = Image.new('RGB', (W, H), WHITE)
    d = ImageDraw.Draw(im)

    ft = font(FONT_HEI, 15 * SS)
    ff = font(FONT_SONG, 13 * SS)
    fr = font(FONT_SONG, 14 * SS)
    fl = font(FONT_SONG, 13 * SS)

    xs = [PADX + i * (EW + GAPX) for i in range(4)]

    for k, (title, sub, fields, idx) in enumerate(ents):
        x = xs[idx]
        rect = (x, TOP, x + EW, TOP + boxh)
        d.rectangle(rect, fill=(219, 229, 241), outline=(31, 78, 121), width=2 * SS)
        # title band
        d.rectangle((x, TOP, x + EW, TOP + TITLE_H), fill=(189, 215, 238),
                    outline=(31, 78, 121), width=2 * SS)
        draw_center_text(d, (x, TOP + 2 * SS, x + EW, TOP + TITLE_H - 2 * SS),
                         [title], ft)
        draw_center_text(d, (x, TOP + TITLE_H // 2 + 4 * SS, x + EW, TOP + TITLE_H),
                         [sub], ff)
        # fields
        y = TOP + TITLE_H + 10 * SS
        for i, fld in enumerate(fields):
            pre = 'PK ' if i == 0 else ('FK ' if (k == 1 and i in (1, 2)) or (k == 3 and i in (1, 2)) else '')
            fr_ = (x + 10 * SS, y, x + EW - 10 * SS, y + FIELD_H)
            d.rounded_rectangle(fr_, radius=8 * SS, outline=(31, 78, 121), width=1 * SS)
            txt = fld
            tw, th = text_size(d, txt, ff)
            d.text((fr_[0] + (fr_[2] - fr_[0] - tw) / 2.0,
                    fr_[1] + (FIELD_H - th) / 2.0 - 2 * SS), txt, font=ff, fill=BLACK)
            if pre:
                pw, ph = text_size(d, pre.strip(), fl)
                d.text((x - 22 * SS, fr_[1] + (FIELD_H - ph) / 2.0 - 2 * SS),
                       pre.strip(), font=fl, fill=BLACK)
            y += FIELD_H + FIELD_GAP

    # relations in the gaps
    ymid = TOP + TITLE_H // 2
    for i, (label, left, right) in enumerate(rels):
        x0 = xs[i] + EW
        x1 = xs[i + 1]
        # horizontal line
        d.line([(x0, ymid), (x1, ymid)], fill=BLACK, width=2 * SS)
        # diamond (tall enough to hold the label; horizontal space is tight)
        dw, dh = 92 * SS, 54 * SS
        dcx = (x0 + x1) / 2.0
        pts = [(dcx, ymid - dh / 2), (dcx + dw / 2, ymid),
               (dcx, ymid + dh / 2), (dcx - dw / 2, ymid)]
        d.polygon(pts, fill=(255, 242, 204), outline=(191, 143, 0))
        draw_center_text(d, (dcx - dw / 2, ymid - dh / 4, dcx + dw / 2, ymid + dh / 4),
                         [label], fr, leading=1.0)
        # cardinality labels: above the line, clear of the diamond
        lw_, lh_ = text_size(d, left, fr)
        rw_, rh_ = text_size(d, right, fr)
        d.text((x0 + 12 * SS, ymid - 30 * SS), left, font=fr, fill=BLACK)
        d.text((x1 - 12 * SS - rw_, ymid - 30 * SS), right, font=fr, fill=BLACK)

    return save(im, out)


# ---------------------------------------------------------------------------
# 3. 前端功能模块图
# ---------------------------------------------------------------------------
def build_frontend_module(out):
    """
    root -> 5 modules -> leaves, drawn crisply (replaces the screenshot).
    """
    W, H = 1240 * SS, 620 * SS
    im = Image.new('RGB', (W, H), WHITE)
    d = ImageDraw.Draw(im)
    froot = font(FONT_SONG, 18 * SS)
    fmod = font(FONT_SONG, 17 * SS)
    fleaf = font(FONT_SONG, 16 * SS)

    root_w, root_h = 300 * SS, 66 * SS
    root = ((W - root_w) // 2, 24 * SS, (W + root_w) // 2, 24 * SS + root_h)
    box(d, root, ['高校二手电子产品拍卖', '管理系统'], froot, lw=2 * SS)

    modules = [
        '商品展示', '搜索', '竞拍', '用户管理', '订单管理',
    ]
    leaves = [
        ['商品列表', '商品详情', '商品分类'],
        ['关键词搜索', '分类搜索', '高级搜索'],
        ['竞拍公告', '当前竞拍', '竞拍记录'],
        ['注册', '登录', '信息修改', '退出'],
        ['订单管理', '生成订单', '支付管理', '查询订单'],
    ]

    mod_w, mod_h = 168 * SS, 46 * SS
    n = len(modules)
    span = W - 60 * SS
    slot = span / n
    mod_x = []
    mod_y = 190 * SS
    for i, m in enumerate(modules):
        cx = 30 * SS + slot * (i + 0.5)
        r = (cx - mod_w / 2, mod_y, cx + mod_w / 2, mod_y + mod_h)
        box(d, r, [m], fmod, lw=2 * SS)
        mod_x.append(cx)

    # root -> modules bus
    rcx = W / 2.0
    rbot = root[3]
    bus_y = 140 * SS
    d.line([(rcx, rbot), (rcx, bus_y)], fill=BLACK, width=2 * SS)
    d.line([(mod_x[0], bus_y), (mod_x[-1], bus_y)], fill=BLACK, width=2 * SS)
    for cx in mod_x:
        arrow(d, (cx, bus_y), (cx, mod_y), lw=2 * SS, head=8 * SS)

    # leaves
    leaf_w, leaf_h = 40 * SS, 150 * SS
    leaf_top = 320 * SS
    for i, (cx, lv) in enumerate(zip(mod_x, leaves)):
        ll = len(lv)
        gap = 14 * SS
        total = ll * leaf_w + (ll - 1) * gap
        x0 = cx - total / 2.0
        bus2 = 268 * SS
        d.line([(cx, mod_y + mod_h), (cx, bus2)], fill=BLACK, width=2 * SS)
        if ll > 1:
            d.line([(x0 + leaf_w / 2, bus2), (x0 + total - leaf_w / 2, bus2)],
                   fill=BLACK, width=2 * SS)
        for j, lb in enumerate(lv):
            lx = x0 + j * (leaf_w + gap)
            lcx = lx + leaf_w / 2
            arrow(d, (lcx, bus2), (lcx, leaf_top), lw=2 * SS, head=8 * SS)
            r = (lx, leaf_top, lx + leaf_w, leaf_top + leaf_h)
            d.rectangle(r, fill=WHITE, outline=BLACK, width=2 * SS)
            # vertical (top-to-bottom) text like the original figure
            draw_vertical_text(d, r, lb, fleaf)

    return save(im, out)


def draw_vertical_text(d, rect, txt, f, fill=BLACK):
    """Draw characters stacked vertically, centered in rect."""
    x0, y0, x1, y1 = rect
    chars = list(txt)
    sizes = [text_size(d, c, f) for c in chars]
    lh = max(s[1] for s in sizes) * 1.16
    total = lh * len(chars)
    cy = (y0 + y1) / 2.0 - total / 2.0
    for i, c in enumerate(chars):
        w, h = sizes[i]
        d.text((x0 + (x1 - x0 - w) / 2.0, cy + i * lh), c, font=f, fill=fill)


if __name__ == '__main__':
    out = os.path.dirname(os.path.abspath(__file__))
    figs = os.path.join(out, 'figs')
    os.makedirs(figs, exist_ok=True)
    print('tech route ', build_tech_route(os.path.join(figs, 'fig_tech_route.png')))
    print('er overall ', build_er_overall(os.path.join(figs, 'fig_er_overall.png')))
    print('frontend   ', build_frontend_module(os.path.join(figs, 'fig_frontend_module.png')))
    print('out dir:', figs)
