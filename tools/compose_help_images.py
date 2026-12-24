# -*- coding: utf-8 -*-
"""v1.7.0 图文使用说明：把原始截图合成带标注的最终插图 -> help_images/*.png"""
import json, os, math
from PIL import Image, ImageDraw, ImageFont

PROJ = r"C:\Users\admin\Doubao\chats\2026-10-07\new-chat - 副本"
RAW = os.path.join(PROJ, "tools", "_help_raw")
OUT = os.path.join(PROJ, "help_images")
os.makedirs(OUT, exist_ok=True)
FONT = r"C:\Windows\Fonts\msyh.ttc"
FONT_B = r"C:\Windows\Fonts\msyhbd.ttc"

ORANGE = (232, 89, 12)
BLUE = (31, 111, 235)
INK = (33, 37, 41)
GREEN = (26, 127, 55)
RED = (209, 36, 47)
WHITE = (255, 255, 255)
PURPLE = (112, 72, 232)

_geo = json.load(open(os.path.join(RAW, "geo.json"), encoding="utf-8"))
G = _geo["rel"]


def F(size, bold=False):
    return ImageFont.truetype(FONT_B if bold else FONT, size)


def text_wh(d, s, font):
    b = d.textbbox((0, 0), s, font=font)
    return b[2] - b[0], b[3] - b[1]


def badge(d, cx, cy, num, r=13, font_size=17):
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=ORANGE, outline=WHITE, width=2)
    f = F(font_size, True)
    s = str(num)
    w, h = text_wh(d, s, f)
    b = d.textbbox((0, 0), s, font=f)
    d.text((cx - w / 2 - b[0], cy - h / 2 - b[1] - 1), s, font=f, fill=WHITE)


def rounded_box(img, box, fill=(255, 255, 255, 242), outline=BLUE, width=2, radius=12, shadow=True):
    x0, y0, x1, y1 = box
    if shadow:
        sh = Image.new("RGBA", img.size, (0, 0, 0, 0))
        ds = ImageDraw.Draw(sh)
        ds.rounded_rectangle([x0 + 3, y0 + 5, x1 + 3, y1 + 5], radius=radius, fill=(0, 0, 0, 70))
        img.alpha_composite(sh)
    d = ImageDraw.Draw(img)
    d.rounded_rectangle(box, radius=radius, fill=fill, outline=outline, width=width)


def arrow(img, p0, p1, color=(220, 38, 38), width=3, head=11):
    d = ImageDraw.Draw(img)
    d.line([p0, p1], fill=color, width=width)
    ang = math.atan2(p1[1] - p0[1], p1[0] - p0[0])
    for da in (math.radians(152), math.radians(-152)):
        x = p1[0] + head * math.cos(ang + da)
        y = p1[1] + head * math.sin(ang + da)
        d.line([p1, (x, y)], fill=color, width=width)
    r = 5
    d.ellipse([p1[0] - r, p1[1] - r, p1[0] + r, p1[1] + r], fill=color, outline=WHITE, width=2)


def callout(img, box, anchor, lines, font_size=18, line_gap=8, badge_num=None,
            color=BLUE, text_color=INK, min_w=0):
    x0, y0 = box[0], box[1]
    d = ImageDraw.Draw(img)
    f = F(font_size)
    fb = F(font_size, True)
    ws = []
    for s in lines:
        b = d.textbbox((0, 0), s[2:] if s.startswith("**") else s, font=(fb if s.startswith("**") else f))
        ws.append(b[2] - b[0])
    w = max(min_w, max(ws) + 44)
    lh = font_size + line_gap
    h = lh * len(lines) + 22
    box = (x0, y0, x0 + w, y0 + h)
    bx0, by0, bx1, by1 = box
    if anchor[0] >= bx1:
        p0 = (bx1, min(max(anchor[1], by0 + 14), by1 - 14))
    elif anchor[0] <= bx0:
        p0 = (bx0, min(max(anchor[1], by0 + 14), by1 - 14))
    elif anchor[1] >= by1:
        p0 = (min(max(anchor[0], bx0 + 14), bx1 - 14), by1)
    else:
        p0 = (min(max(anchor[0], bx0 + 14), bx1 - 14), by0)
    arrow(img, p0, anchor)
    rounded_box(img, box, outline=color)
    d = ImageDraw.Draw(img)
    ty = by0 + 12
    for s in lines:
        if s.startswith("**"):
            d.text((bx0 + 16, ty), s[2:], font=fb, fill=text_color)
        else:
            d.text((bx0 + 16, ty), s, font=f, fill=text_color)
        ty += lh
    if badge_num is not None:
        badge(d, bx0 + 2, by0 + 2, badge_num, r=14, font_size=18)
    return box


def save(img, name):
    if img.mode == "RGBA":
        img = img.convert("RGB")
    p = os.path.join(OUT, name)
    img.save(p, optimize=True)
    print("saved", name, img.size, os.path.getsize(p))


# ============================ 1. 界面总览 ============================
ov = Image.open(os.path.join(RAW, "overview.png")).convert("RGBA")
d = ImageDraw.Draw(ov)
legend = [
    ("①", "图片检查区（大图）"),
    ("②", "点位坐标列表"),
    ("③", "全景小图（点击跳转）"),
    ("④", "文件 · 搜索定位 · 亮度/对比度"),
    ("⑤", "三点对位（P1~P3）"),
    ("⑥", "检查确认（OK / NG / 备注）"),
    ("⑦", "显示选项 + 导出 XLSX"),
]
lf = F(20); lfb = F(22, True)
lbox = (18, 18, 18 + 376, 18 + 56 + len(legend) * 31 + 6)
rounded_box(ov, lbox, fill=(255, 255, 255, 240), outline=BLUE, width=2, radius=14)
d = ImageDraw.Draw(ov)
d.text((38, 30), "界面分区", font=lfb, fill=INK)
yy = 68
for num, txt in legend:
    badge(d, 52, yy + 13, num, r=12, font_size=15)
    d.text((74, yy), txt, font=lf, fill=INK)
    yy += 31
bpos = {1: (1262, 22), 2: (1866, 16), 3: (1876, 553), 4: (478, 963),
        5: (922, 965), 6: (1398, 966), 7: (1890, 966)}
for n, (bx, by) in bpos.items():
    badge(d, bx, by, n, r=15, font_size=19)
save(ov, "01_overview.png")

# ============================ 2. 三点对位弹窗 ============================
ap = Image.open(os.path.join(RAW, "align_popup_full.png")).convert("RGBA")
cw2, ch2 = 1285, 430
ap = ap.crop((0, 0, cw2, ch2))
canvas2 = Image.new("RGBA", (1640, ch2), (255, 255, 255, 255))
canvas2.paste(ap, (0, 0))
d2 = ImageDraw.Draw(canvas2)
d2.line([(cw2, 0), (cw2, ch2)], fill=(200, 205, 210, 255), width=2)
fc = _geo["feat_center"]  # 当前点位在窗口里的位置 =(642.5, 367.5)（截图为窗口内容坐标）
callout(canvas2, (26, 24), (int(fc[0]) + 14, int(fc[1]) + 5),
        ["在图片上双击该点位中心 = 完成本点", "右键单击图片 = 撤销上一点"], font_size=19, badge_num=1)
callout(canvas2, (1316, 14), (1268, 124),
        ["输入位号按回车 →", "该行变淡紫，等待双击"], font_size=18, badge_num=2)
callout(canvas2, (1316, 118), (1224, 154),
        ["右列 ×：该点还没选图像点", "双击图片后变为 √"], font_size=18, badge_num=3)
callout(canvas2, (1316, 216), (1234, 281),
        ["「开始对位」：弹出 / 继续对位", "3 点全部完成后弹窗自动关闭"], font_size=18, badge_num=4)
callout(canvas2, (1316, 326), (1048, 282),
        ["「清理」：清空 3 点重新对位", "标题栏 × = 取消本次对位"], font_size=18, badge_num=5)
save(canvas2, "02_align_popup.png")

# ============================ 3. 显示选项 + 字号/偏移 ============================
pf = Image.open(os.path.join(RAW, "panel_f4.png")).convert("RGBA")
pw, ph = pf.size
bg = (240, 240, 240, 255)
c3 = Image.new("RGBA", (960, 300), bg)
ox, oy = 14, 22
c3.paste(pf, (ox, oy))
d3 = ImageDraw.Draw(c3)
d3.rectangle([ox, oy, ox + pw - 1, oy + ph - 1], outline=(185, 190, 195, 255), width=1)
# ① 字号 Spinbox（panel 本地 (265,28)-(305,48)）
d3.rounded_rectangle([ox + 250, oy + 21, ox + 316, oy + 53], radius=8, outline=ORANGE, width=3)
badge(d3, ox + 317, oy + 20, 1, r=13, font_size=16)
# ② 已检标记（panel 本地约 (86,57)-(198,75)）
d3.rounded_rectangle([ox + 82, oy + 54, ox + 202, oy + 78], radius=8, outline=BLUE, width=3)
badge(d3, ox + 82, oy + 79, 2, r=13, font_size=16)
# ③ 丝印位号（panel 本地约 (146,26)-(230,48)）
d3.rounded_rectangle([ox + 146, oy + 24, ox + 232, oy + 52], radius=8, outline=GREEN, width=3)
badge(d3, ox + 146, oy + 52, 3, r=13, font_size=16)
items = [
    (ORANGE, "1", "字号：丝印位号文字大小 6~48，", "输入或点 ▲▼ 立即生效（实时重画标注层）"),
    (BLUE, "2", "已检标记：勾选后显示 OK 绿 √ / NG 红 ×", "只有人工确认过的点位才有标记"),
    (GREEN, "3", "位号位置：图片上 Ctrl+左键拖动可整体平移，", "「窗口 → 重置丝印位号位置」复位"),
    ((90, 96, 102), "4", "默认仅开「中心十字」+「丝印位号」，", "其余选项（方框/旋转/已检/全部点位）按需勾选"),
]
y = 26
for col, num, l1, l2 in items:
    d3.ellipse([530, y, 554, y + 24], fill=col)
    f = F(15, True)
    w, h = text_wh(d3, num, f)
    d3.text((542 - w / 2, y + 3), num, font=f, fill=WHITE)
    d3.text((562, y - 2), l1, font=F(18, True), fill=INK)
    d3.text((562, y + 25), l2, font=F(17), fill=(75, 82, 90))
    y += 62
save(c3, "03_display_panel.png")

# ============================ 4. 元件标记说明 ============================
ft = Image.open(os.path.join(RAW, "feature_close.png")).convert("RGBA")
fx, fy = ft.size
c4 = Image.new("RGBA", (fx + 420, fy), (255, 255, 255, 255))
c4.paste(ft, (0, 0))
d4 = ImageDraw.Draw(c4)
d4.line([(fx, 0), (fx, fy)], fill=(205, 210, 215), width=2)
callout(c4, (26, 48), (462, 280),
        ["**中心十字", "坐标点中心位置"], font_size=19, badge_num=1, color=RED)
callout(c4, (26, 230), (422, 240),
        ["**元件方框", "角标示意元件范围"], font_size=19, badge_num=3, color=ORANGE)
callout(c4, (26, 420), (492, 306),
        ["**已检标记", "人工确认后才有：OK 绿 √ / NG 红 ×"], font_size=19, badge_num=5, color=GREEN)
callout(c4, (fx + 22, 38), (534, 266),
        ["**丝印位号", "字号 / 偏移可调"], font_size=19, badge_num=2, color=(210, 60, 60))
callout(c4, (fx + 22, 170), (686, 492),
        ["**旋转指示线", "指向元件角度方向"], font_size=19, badge_num=4, color=BLUE)
save(c4, "04_markers.png")

# ============================ 5. 坐标列表与状态颜色 ============================
ls = Image.open(os.path.join(RAW, "list.png")).convert("RGBA")
lw, lh = ls.size            # 609 x 550
c5 = Image.new("RGBA", (lw + 470, lh), (255, 255, 255, 255))
c5.paste(ls, (0, 0))
d5 = ImageDraw.Draw(c5)
d5.line([(lw, 0), (lw, lh)], fill=(205, 210, 215), width=2)
# 行位置：第 10 行蓝底 y=257..277，行高约 20px
Y10 = 255
row_y = lambda i: Y10 + (i - 10) * 20
# 绿框：已检 OK 行 10~15
d5.rounded_rectangle([2, row_y(10) - 1, lw - 15, row_y(16) - 2], radius=8, outline=GREEN, width=3)
# 红框：NG 行 16、19
for r in (16, 19):
    d5.rounded_rectangle([2, row_y(r) - 1, lw - 15, row_y(r + 1) - 2], radius=6, outline=RED, width=3)
# 蓝框：当前行 10
d5.rounded_rectangle([2, row_y(10) + 1, lw - 15, row_y(11) - 1], radius=4, outline=(13, 110, 253), width=3)
X = lw + 22
callout(c5, (X, 16), (lw - 20, row_y(10) + 10),
        ["**当前点位", "蓝底高亮，右侧面板同步显示位号"], font_size=18, badge_num=1, color=(13, 110, 253))
callout(c5, (X, 116), (lw - 20, row_y(12) + 10),
        ["**跳点位查看即判 OK", "点击列表行 / 搜索定位 / 点图片", "该行立即变绿并写入确认时间"], font_size=18, badge_num=2, color=GREEN)
callout(c5, (X, 256), (lw - 20, row_y(16) + 10),
        ["**判 NG", "整行红字 + 备注原因，不计入 OK"], font_size=18, badge_num=3, color=RED)
save(c5, "05_list.png")
print("COMPOSE DONE")