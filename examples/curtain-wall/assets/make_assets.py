#!/usr/bin/env python3
"""生成示例所需的自绘图（不引入任何照片，避免编造项目实景）。

用法：python3 examples/curtain-wall/assets/make_assets.py
输出：同目录下 *.png（300dpi，矢量绘制后栅格化）
"""

import os

import fitz

HERE = os.path.dirname(os.path.abspath(__file__))
NOTO = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
NOTO_B = "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"

INK = (0.10, 0.10, 0.10)
GRAY = (0.72, 0.72, 0.72)
LIGHT = (0.94, 0.94, 0.94)
RED = (0.753, 0.0, 0.0)          # C00000
WHITE = (1, 1, 1)
DARK = (0.078, 0.078, 0.078)


class D:
    def __init__(self, w, h, bg=WHITE):
        self.doc = fitz.open()
        self.page = self.doc.new_page(width=w, height=h)
        self.page.draw_rect(fitz.Rect(0, 0, w, h), color=None, fill=bg)
        self.w, self.h = w, h

    # -- 基元 --
    def line(self, x1, y1, x2, y2, c=INK, w=0.6, dash=None):
        self.page.draw_line(fitz.Point(x1, y1), fitz.Point(x2, y2),
                            color=c, width=w, dashes=dash)

    def dashed(self, x1, y1, x2, y2, c=RED, w=0.7):
        self.line(x1, y1, x2, y2, c=c, w=w, dash="[2 2] 0")

    def box(self, x, y, w, h, fill=None, c=INK, lw=0.6):
        self.page.draw_rect(fitz.Rect(x, y, x + w, y + h), color=c, fill=fill,
                            width=lw)

    def text(self, x, y, s, size=8, c=INK, bold=False, align="l", rot=0):
        font = NOTO_B if bold else NOTO
        name = "nb" if bold else "nr"
        tw = fitz.get_text_length(s, fontname="helv", fontsize=size) if False else None
        if align != "l":
            approx = sum(size * (0.52 if ord(ch) < 128 else 1.0) for ch in s)
            x -= approx if align == "r" else approx / 2
        self.page.insert_text(fitz.Point(x, y), s, fontname=name, fontfile=font,
                              fontsize=size, color=c, rotate=rot)

    def dim_h(self, x1, x2, y, label=None, c=INK, size=6.5):
        self.line(x1, y, x2, y, c=c, w=0.5)
        for x in (x1, x2):
            self.line(x, y - 2.5, x, y + 2.5, c=c, w=0.5)
        if label:
            self.text((x1 + x2) / 2, y - 2.2, label, size, c, align="c")

    def dim_v(self, y1, y2, x, label=None, c=INK, size=6.5):
        self.line(x, y1, x, y2, c=c, w=0.5)
        for y in (y1, y2):
            self.line(x - 2.5, y, x + 2.5, y, c=c, w=0.5)
        if label:
            self.text(x - 3.0, (y1 + y2) / 2, label, size, c, align="r", rot=90)

    def save(self, name, dpi=300, clip=None, pad=8):
        """clip 传内容包围盒，裁掉多余白边，让图片铺满版面框。"""
        rect = None
        if clip:
            x0, y0, x1, y1 = clip
            rect = fitz.Rect(x0 - pad, y0 - pad, x1 + pad, y1 + pad)
        path = os.path.join(HERE, name)
        self.page.get_pixmap(dpi=dpi, clip=rect).save(path)
        self.doc.close()
        print("  ", name)


# --------------------------------------------------------------- 满幅立面 ----

def hero():
    """南立面展开，夜色：深底 + 白线 + 红线。左下留空给结论条。"""
    d = D(768, 432, bg=DARK)
    gy, fl = 330.0, 122.0          # 地面线 / 层高（pt）
    x0, x1 = 34.0, 734.0
    bays = 26
    bw = (x1 - x0) / bays
    for i in range(bays + 1):
        x = x0 + i * bw
        main = (i % 4 == 0)
        d.line(x, gy - 3 * fl, x, gy, c=WHITE if main else (0.55, 0.55, 0.55),
               w=0.9 if main else 0.35)
    for f in range(4):
        y = gy - f * fl
        d.box(x0, y - 7, x1 - x0, 7, fill=(0.16, 0.16, 0.16), c=None, lw=0)
        d.line(x0, y, x1, y, c=WHITE, w=0.9)
    # 玻璃分格：隔行加深，读出单元节奏
    for f in range(3):
        for i in range(bays):
            if (i + f) % 3 == 0:
                d.box(x0 + i * bw + 0.8, gy - (f + 1) * fl + 0.8, bw - 1.6,
                      fl - 8.6, fill=(0.14, 0.14, 0.14), c=None, lw=0)
    # 红色模数轴：每 8 开间一根
    for i in range(0, bays + 1, 8):
        x = x0 + i * bw
        d.line(x, gy - 3 * fl - 14, x, gy + 4, c=RED, w=1.6)
    # 视线高度
    d.dashed(x0, gy - 44, x1, gy - 44, c=RED, w=0.6)
    d.text(x1, gy - 50, "视线 1500", 7, RED, align="r")
    # 右下尺寸链：两个模数轴之间
    xa, xb = x0 + 16 * bw, x0 + 20 * bw
    d.dim_h(xa, xb, gy + 26, "7200", c=(0.72, 0.72, 0.72))
    # 图签放顶部，左下留给结论条
    d.text(x0, 30, "南立面  展开", 9, WHITE, bold=True)
    d.text(x0, 43, "1:200   单位 mm", 7, (0.62, 0.62, 0.62))
    d.text(x1, 30, "层高 3600｜基本模数 1800｜半模数 900", 7,
           (0.72, 0.72, 0.72), align="r")
    d.save("hero-elevation.png")


# --------------------------------------------------------------- 模数推导 ----

def derive():
    """层高 3600 与开间 3600 如何收敛到 1800 / 900 / 300。"""
    d = D(560, 460)
    x, y, w, h = 150.0, 60.0, 250.0, 250.0
    d.box(x, y, w, h, fill=None, c=INK, lw=1.0)
    # 楼板线与竖向分格（灰）
    d.line(x, y + h / 2, x + w, y + h / 2, c=INK, w=1.6)
    for i in (1, 3):
        d.dashed(x + w * i / 4, y, x + w * i / 4, y + h, c=GRAY, w=0.5)
    # 红色基本模数：开间两分
    d.line(x + w / 2, y, x + w / 2, y + h, c=RED, w=1.4)
    # 左侧尺寸：层高与竖向两分
    d.dim_v(y, y + h / 2, x - 26, "1800")
    d.dim_v(y + h / 2, y + h, x - 26, "1800")
    d.dim_v(y, y + h, x - 52, "3600")
    # 底部尺寸：开间与横向两分
    d.dim_h(x, x + w / 2, y + h + 26, "1800")
    d.dim_h(x + w / 2, x + w, y + h + 26, "1800")
    d.dim_h(x, x + w, y + h + 52, "开间 3600")
    # 标注
    d.text(x + w * 0.25, y + h * 0.25 + 3, "标准单元", 8, INK, bold=True, align="c")
    d.text(x + w * 0.25, y + h * 0.25 + 15, "1800 × 1800", 7, (0.4, 0.4, 0.4), align="c")
    d.text(x, y - 26, "基本模数 1800｜半模数 900｜基数 300", 8, RED)
    d.text(x, y - 12, "竖向由层高两分，横向由开间两分，转角处补 900", 7,
           (0.35, 0.35, 0.35))
    d.text(x, y + h + 78, "图 2   模数由层高与开间反推（设计取值）", 7,
           (0.45, 0.45, 0.45))
    d.save("module-derive.png", clip=(x - 56, y - 32, x + w, y + h + 56))


# ----------------------------------------------------------- 分缝与视线 ----

def _fragment(name, joint_ratio):
    """单层放大：黑线＝一道横向分缝，红色带＝1200~1500 视线带。"""
    d = D(660, 300)
    x, y, w, h = 56.0, 34.0, 420.0, 216.0
    d.box(x, y, w, h, fill=None, c=(0.72, 0.72, 0.72), lw=0.9)
    for i in range(1, 8):
        d.line(x + w * i / 8, y, x + w * i / 8, y + h, c=(0.78, 0.78, 0.78), w=0.4)
    # 上下楼板
    d.box(x, y, w, 5, fill=(0.86, 0.86, 0.86), c=None, lw=0)
    d.box(x, y + h - 5, w, 5, fill=(0.86, 0.86, 0.86), c=None, lw=0)
    d.line(x, y, x + w, y, c=INK, w=1.2)
    d.line(x, y + h, x + w, y + h, c=INK, w=1.2)
    # 视线带（自本层地面起 1200~1500）
    yb = y + h - 1500 / 3600 * h
    yt = y + h - 1200 / 3600 * h
    d.box(x, yb, w, yt - yb, fill=(0.97, 0.90, 0.90), c=None, lw=0)
    d.dashed(x, yb, x + w, yb, c=RED, w=0.8)
    d.dashed(x, yt, x + w, yt, c=RED, w=0.8)
    # 横向分缝
    jy = y + h - joint_ratio / 3600 * h
    d.line(x, jy, x + w, jy, c=INK, w=3.2)
    # 右侧标注：一处一条；两者靠得太近时把分缝标注下移，用折线引出
    mid = (yb + yt) / 2
    d.line(x + w, mid, x + w + 22, mid, c=RED, w=0.5)
    d.text(x + w + 26, mid + 4, "视线带 1200–1500", 11, RED)
    jly = jy if abs(jy - mid) > 26 else jy + 34
    if jly != jy:
        d.line(x + w, jy, x + w + 12, jly, c=INK, w=0.5)
        d.line(x + w + 12, jly, x + w + 22, jly, c=INK, w=0.5)
    else:
        d.line(x + w, jy, x + w + 22, jy, c=INK, w=0.5)
    d.text(x + w + 26, jly + 4, f"分缝 {joint_ratio}", 11, INK)
    # 层高
    d.dim_v(y, y + h, x - 22, "3600", size=10)
    d.save(name, clip=(x - 44, y - 8, x + w + 146, y + h + 8))


# --------------------------------------------------------------- 单元轴测 ----

def units():
    """三种单元的正交小块：前面 + 顶面 + 侧面，红色标出单元边界。"""
    dx, dy = 30.0, 22.0

    def block(d, x, y, w, h):
        top = [(x, y), (x + dx, y - dy), (x + w + dx, y - dy), (x + w, y)]
        side = [(x + w, y), (x + w + dx, y - dy), (x + w + dx, y + h - dy),
                (x + w, y + h)]
        d.page.draw_polyline([fitz.Point(*p) for p in top], color=INK,
                             fill=(0.90, 0.90, 0.90), width=0.8, closePath=True)
        d.page.draw_polyline([fitz.Point(*p) for p in side], color=INK,
                             fill=(0.82, 0.82, 0.82), width=0.8, closePath=True)
        d.page.draw_rect(fitz.Rect(x, y, x + w, y + h), color=INK,
                         fill=(0.96, 0.96, 0.96), width=1.0)

    for name, kind in [("unit-a.png", "std"), ("unit-b.png", "corner"),
                       ("unit-c.png", "edge")]:
        d = D(520, 360)
        x, y, w, h = 150.0, 110.0, 230.0, 150.0
        block(d, x, y, w, h)
        # 分格线
        for i in (1, 2, 3):
            d.line(x + w * i / 4, y, x + w * i / 4, y + h, c=(0.55, 0.55, 0.55), w=0.5)
        d.line(x, y + h / 2, x + w, y + h / 2, c=(0.55, 0.55, 0.55), w=0.5)
        # 三图必须同尺度：图内不写任何文字，画布尺寸固定，解释交给图注
        if kind == "std":
            for xx in (x, x + w):
                d.line(xx, y, xx, y + h, c=RED, w=2.2)
        elif kind == "corner":
            d.line(x + w, y, x + w, y + h, c=RED, w=2.6)
            d.line(x + w + dx, y - dy, x + w + dx, y + h - dy, c=RED, w=1.2)
        else:
            for yy in (y - 6, y + h):
                d.line(x, yy, x + w, yy, c=RED, w=3.0)
        d.save(name, clip=(x - 10, y - dy - 10, x + w + dx + 10, y + h + 10))


def fragments():
    _fragment("joint-eye.png", 1350)
    _fragment("joint-above.png", 1800)


if __name__ == "__main__":
    print("assets:")
    hero()
    derive()
    fragments()
    units()
