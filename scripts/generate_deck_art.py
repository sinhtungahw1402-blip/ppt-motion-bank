"""Tạo bộ tranh minh họa gốc (flat illustration) riêng cho từng bộ slide mẫu.

Chạy: python scripts/generate_deck_art.py
Kết quả: backend/assets/images/deck_<tên>.jpg (1600x1200).
Tranh vẽ hoàn toàn bằng hình học PIL, không dùng hình ảnh của bên thứ ba.
"""
from __future__ import annotations

import math
import random
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter

W, H = 1600, 1200
OUT = Path(__file__).resolve().parent.parent / "backend" / "assets" / "images"


def lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))


def gradient(top, bottom):
    img = Image.new("RGB", (W, H))
    d = ImageDraw.Draw(img)
    for y in range(H):
        d.line([(0, y), (W, y)], fill=lerp(top, bottom, y / H))
    return img


def glow(img, cx, cy, r, color):
    layer = Image.new("RGB", (W, H), (0, 0, 0))
    d = ImageDraw.Draw(layer)
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=color)
    layer = layer.filter(ImageFilter.GaussianBlur(140))
    return Image.blend(img, Image.blend(img, layer, 0.55), 0.5)


def stars(d, rng, n=90, color=(255, 255, 255)):
    for _ in range(n):
        x, y = rng.uniform(0, W), rng.uniform(0, H * 0.75)
        r = rng.uniform(1.5, 4.5)
        d.ellipse([x - r, y - r, x + r, y + r], fill=color)


def hills(d, colors, base=0.72, amp=90, seed=1):
    rng = random.Random(seed)
    for i, c in enumerate(colors):
        y0 = H * (base + i * 0.09)
        pts = [(0, H)]
        for x in range(0, W + 80, 80):
            pts.append((x, y0 + math.sin(x / 260 + i * 1.7 + seed) * amp * (1 - i * 0.2) + rng.uniform(-14, 14)))
        pts.append((W, H))
        d.polygon(pts, fill=c)


def sun(d, cx, cy, r, color):
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=color)


def columns(d, cx, base_y, w, h, color, accent):
    d.polygon([(cx - w * 0.62, base_y - h), (cx + w * 0.62, base_y - h), (cx, base_y - h - w * 0.34)], fill=accent)
    d.rectangle([cx - w * 0.58, base_y - h, cx + w * 0.58, base_y - h + 26], fill=color)
    for i in range(5):
        x = cx - w * 0.48 + i * w * 0.24
        d.rounded_rectangle([x - 26, base_y - h + 40, x + 26, base_y - 30], 18, fill=color)
    d.rectangle([cx - w * 0.6, base_y - 30, cx + w * 0.6, base_y], fill=accent)


def bars(d, cx, base_y, heights, colors, bw=110):
    x = cx - (len(heights) * (bw + 46)) / 2
    for i, h in enumerate(heights):
        d.rounded_rectangle([x, base_y - h, x + bw, base_y], 22, fill=colors[i % len(colors)])
        x += bw + 46
    pts = []
    x = cx - (len(heights) * (bw + 46)) / 2 + bw / 2
    for h in heights:
        pts.append((x, base_y - h - 70))
        x += bw + 46
    d.line(pts, fill=(255, 255, 255), width=14, joint="curve")
    for p in pts:
        d.ellipse([p[0] - 20, p[1] - 20, p[0] + 20, p[1] + 20], fill=(255, 255, 255))


def book(d, cx, cy, w, h, cover, page, accent):
    d.rounded_rectangle([cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2], 36, fill=cover)
    d.rounded_rectangle([cx - w / 2 + 34, cy - h / 2 + 34, cx - 8, cy + h / 2 - 34], 24, fill=page)
    d.rounded_rectangle([cx + 8, cy - h / 2 + 34, cx + w / 2 - 34, cy + h / 2 - 34], 24, fill=page)
    for i in range(5):
        y = cy - h / 2 + 110 + i * 74
        d.rounded_rectangle([cx - w / 2 + 80, y, cx - 70, y + 22], 11, fill=accent)
        d.rounded_rectangle([cx + 70, y, cx + w / 2 - 80, y + 22], 11, fill=accent)


def rocket(d, cx, cy, body, accent, flame):
    d.polygon([(cx - 70, cy + 190), (cx + 70, cy + 190), (cx, cy + 430)], fill=flame)
    d.polygon([(cx - 70, cy + 190), (cx + 70, cy + 190), (cx, cy + 330)], fill=(255, 214, 90))
    d.ellipse([cx - 130, cy - 360, cx + 130, cy + 230], fill=body)
    d.polygon([(cx - 125, cy + 40), (cx - 300, cy + 300), (cx - 110, cy + 210)], fill=accent)
    d.polygon([(cx + 125, cy + 40), (cx + 300, cy + 300), (cx + 110, cy + 210)], fill=accent)
    d.ellipse([cx - 72, cy - 190, cx + 72, cy - 46], fill=accent)
    d.ellipse([cx - 48, cy - 166, cx + 48, cy - 70], fill=(190, 235, 255))
    d.rectangle([cx - 130, cy + 120, cx + 130, cy + 165], fill=accent)


def lotus(d, cx, cy, colors):
    for ang, scale, c in [(-55, 0.8, colors[1]), (55, 0.8, colors[1]), (-28, 0.95, colors[0]), (28, 0.95, colors[0]), (0, 1.1, colors[2])]:
        rad = math.radians(ang)
        tip = (cx + math.sin(rad) * 430 * scale, cy - math.cos(rad) * 470 * scale)
        left = (cx + math.sin(rad - 0.42) * 300 * scale, cy - math.cos(rad - 0.42) * 240 * scale)
        right = (cx + math.sin(rad + 0.42) * 300 * scale, cy - math.cos(rad + 0.42) * 240 * scale)
        d.polygon([(cx, cy), left, tip, right], fill=c)
    d.ellipse([cx - 430, cy + 30, cx + 430, cy + 190], fill=colors[3])


def bell(d, cx, cy, gold, dark):
    d.rounded_rectangle([cx - 40, cy - 430, cx + 40, cy - 330], 30, fill=dark)
    d.pieslice([cx - 300, cy - 360, cx + 300, cy + 240], 180, 360, fill=gold)
    d.rectangle([cx - 300, cy - 60, cx + 300, cy + 190], fill=gold)
    d.rounded_rectangle([cx - 370, cy + 170, cx + 370, cy + 260], 42, fill=dark)
    d.ellipse([cx - 70, cy + 260, cx + 70, cy + 400], fill=dark)
    d.ellipse([cx - 190, cy - 250, cx - 60, cy - 40], fill=(255, 236, 170))


def phone(d, cx, cy, body, screen, accent):
    d.rounded_rectangle([cx - 230, cy - 460, cx + 230, cy + 460], 70, fill=body)
    d.rounded_rectangle([cx - 190, cy - 400, cx + 190, cy + 380], 46, fill=screen)
    d.ellipse([cx - 120, cy - 320, cx + 120, cy - 80], fill=accent)
    for i, w in enumerate([260, 200, 240]):
        y = cy + 30 + i * 105
        d.rounded_rectangle([cx - w / 2, y, cx + w / 2, y + 44], 22, fill=accent)
    d.ellipse([cx - 34, cy + 400, cx + 34, cy + 468], fill=accent)


def megaphone(d, cx, cy, c1, c2):
    d.polygon([(cx - 330, cy - 130), (cx + 330, cy - 360), (cx + 330, cy + 300), (cx - 330, cy + 130)], fill=c1)
    d.ellipse([cx + 240, cy - 360, cx + 420, cy + 300], fill=c2)
    d.rounded_rectangle([cx - 430, cy - 150, cx - 300, cy + 150], 50, fill=c2)
    d.polygon([(cx - 230, cy + 110), (cx - 90, cy + 110), (cx - 40, cy + 430), (cx - 200, cy + 430)], fill=c2)
    for i, r in enumerate([150, 240, 330]):
        d.arc([cx + 300 - r, cy - r, cx + 300 + r, cy + r], -55, 55, fill=c1, width=34)


def leaf_tree(d, cx, cy, greens, trunk):
    d.polygon([(cx - 45, cy + 430), (cx + 45, cy + 430), (cx + 18, cy), (cx - 18, cy)], fill=trunk)
    rng = random.Random(7)
    for i in range(46):
        ang = rng.uniform(0, math.tau)
        rr = rng.uniform(60, 360)
        x, y = cx + math.cos(ang) * rr, cy - 190 + math.sin(ang) * rr * 0.72
        r = rng.uniform(70, 150)
        d.ellipse([x - r, y - r * 0.8, x + r, y + r * 0.8], fill=greens[i % len(greens)])


def flag(d, cx, cy, red, gold):
    d.rectangle([cx - 330, cy - 470, cx - 290, cy + 480], fill=(90, 60, 40))
    pts = []
    for x in range(0, 760, 40):
        pts.append((cx - 290 + x, cy - 470 + math.sin(x / 150) * 46))
    for x in range(760, -1, -40):
        pts.append((cx - 290 + x, cy - 40 + math.sin(x / 150) * 46))
    d.polygon(pts, fill=red)
    sx, sy, R, r = cx + 90, cy - 255, 130, 52
    star = []
    for i in range(10):
        rad = -math.pi / 2 + i * math.pi / 5
        rr = R if i % 2 == 0 else r
        star.append((sx + math.cos(rad) * rr, sy + math.sin(rad) * rr))
    d.polygon(star, fill=gold)


def cap(d, cx, cy, dark, accent):
    d.polygon([(cx - 480, cy - 60), (cx, cy - 300), (cx + 480, cy - 60), (cx, cy + 180)], fill=dark)
    d.pieslice([cx - 300, cy - 40, cx + 300, cy + 430], 0, 180, fill=dark)
    d.line([(cx + 430, cy - 30), (cx + 430, cy + 330)], fill=accent, width=26)
    d.ellipse([cx + 385, cy + 310, cx + 475, cy + 440], fill=accent)
    d.ellipse([cx - 55, cy - 115, cx + 55, cy - 5], fill=accent)


def cubes(d, cx, cy, colors):
    def cube(x, y, s, c):
        top = [(x, y - s), (x + s * 0.87, y - s * 0.5), (x, y), (x - s * 0.87, y - s * 0.5)]
        left = [(x - s * 0.87, y - s * 0.5), (x, y), (x, y + s), (x - s * 0.87, y + s * 0.5)]
        right = [(x + s * 0.87, y - s * 0.5), (x, y), (x, y + s), (x + s * 0.87, y + s * 0.5)]
        d.polygon(top, fill=lerp(c, (255, 255, 255), 0.35))
        d.polygon(left, fill=lerp(c, (0, 0, 0), 0.18))
        d.polygon(right, fill=c)
    cube(cx, cy - 210, 210, colors[0])
    cube(cx - 330, cy + 90, 190, colors[1])
    cube(cx + 330, cy + 90, 190, colors[2])
    cube(cx, cy + 300, 170, colors[3])


def gate(d, cx, cy, roof, wall, accent):
    for i, (w, y) in enumerate([(900, 0), (720, -190), (540, -360)]):
        d.polygon([(cx - w / 2 - 70, cy + y), (cx + w / 2 + 70, cy + y), (cx + w / 2 - 60, cy + y - 120), (cx - w / 2 + 60, cy + y - 120)], fill=roof)
        d.rectangle([cx - w / 2, cy + y, cx + w / 2, cy + y + 90], fill=wall)
    d.rectangle([cx - 390, cy + 90, cx - 300, cy + 480], fill=wall)
    d.rectangle([cx + 300, cy + 90, cx + 390, cy + 480], fill=wall)
    d.rounded_rectangle([cx - 170, cy + 130, cx + 170, cy + 480], 80, fill=accent)


def wheel(d, cx, cy, colors):
    for i in range(8):
        a0 = i * 45 + 4
        d.pieslice([cx - 430, cy - 430, cx + 430, cy + 430], a0, a0 + 37, fill=colors[i % len(colors)])
    d.ellipse([cx - 190, cy - 190, cx + 190, cy + 190], fill=(255, 255, 255))
    d.ellipse([cx - 120, cy - 120, cx + 120, cy + 120], fill=colors[0])


def board(d, cx, cy, frame, board_c, chalk):
    d.rounded_rectangle([cx - 560, cy - 380, cx + 560, cy + 380], 40, fill=frame)
    d.rounded_rectangle([cx - 500, cy - 320, cx + 500, cy + 300], 26, fill=board_c)
    rng = random.Random(3)
    for row in range(4):
        y = cy - 220 + row * 120
        x = cx - 420
        while x < cx + 300:
            w = rng.uniform(90, 220)
            d.rounded_rectangle([x, y, min(x + w, cx + 420), y + 30], 15, fill=chalk)
            x += w + 50
    d.polygon([(cx + 250, cy + 170), (cx + 420, cy + 170), (cx + 335, cy + 40)], fill=chalk)


def drum(d, cx, cy, bronze, dark, accent):
    d.ellipse([cx - 470, cy - 470, cx + 470, cy + 470], fill=bronze)
    for r in [400, 320, 235]:
        d.ellipse([cx - r, cy - r, cx + r, cy + r], outline=dark, width=16)
    star = []
    for i in range(28):
        rad = i * math.pi / 14
        rr = 150 if i % 2 == 0 else 62
        star.append((cx + math.cos(rad) * rr, cy + math.sin(rad) * rr))
    d.polygon(star, fill=accent)
    rng = random.Random(11)
    for i in range(24):
        rad = i * math.tau / 24
        x, y = cx + math.cos(rad) * 360, cy + math.sin(rad) * 360
        d.ellipse([x - 20, y - 20, x + 20, y + 20], fill=dark)


def path_scene(d, colors, accent):
    pts = []
    for i in range(41):
        t = i / 40
        x = 120 + t * (W - 240)
        y = H * 0.86 - t * H * 0.52 + math.sin(t * 9) * 70
        pts.append((x, y))
    d.line(pts, fill=accent, width=46, joint="curve")
    for i, t in enumerate([0.05, 0.32, 0.58, 0.85]):
        x = 120 + t * (W - 240)
        y = H * 0.86 - t * H * 0.52 + math.sin(t * 9) * 70
        d.ellipse([x - 72, y - 72, x + 72, y + 72], fill=colors[i % len(colors)], outline=(255, 255, 255), width=14)


SCENES = {}


def scene(name):
    def deco(fn):
        SCENES[name] = fn
        return fn
    return deco


@scene("deck_ceremonial")
def _s1():
    img = gradient((88, 16, 24), (150, 28, 34)); d = ImageDraw.Draw(img)
    sun(d, 800, 430, 300, (245, 197, 66)); columns(d, 800, 1010, 780, 430, (255, 244, 214), (190, 40, 44))
    hills(d, [(110, 20, 28), (80, 12, 20)], 0.86, 40, 5); return img


@scene("deck_thesis")
def _s2():
    img = gradient((232, 240, 252), (198, 220, 246)); d = ImageDraw.Draw(img)
    sun(d, 1280, 250, 150, (250, 204, 21)); cap(d, 800, 560, (30, 58, 138), (245, 158, 11))
    hills(d, [(147, 197, 253), (96, 165, 250)], 0.82, 60, 2); return img


@scene("deck_corporate")
def _s3():
    img = gradient((8, 18, 40), (16, 42, 86)); img = glow(img, 800, 520, 430, (20, 90, 160)); d = ImageDraw.Draw(img)
    stars(d, random.Random(1), 60); bars(d, 800, 980, [300, 460, 620, 820], [(56, 189, 248), (129, 140, 248), (45, 212, 191), (250, 204, 21)])
    return img


@scene("deck_teacher")
def _s4():
    img = gradient((255, 243, 214), (255, 224, 178)); d = ImageDraw.Draw(img)
    sun(d, 240, 220, 120, (251, 191, 36)); board(d, 800, 580, (146, 64, 14), (22, 101, 80), (236, 253, 245))
    hills(d, [(253, 186, 116), (249, 115, 22)], 0.88, 36, 4); return img


@scene("deck_team_wheel")
def _s5():
    img = gradient((42, 20, 84), (76, 29, 149)); img = glow(img, 800, 600, 460, (120, 60, 200)); d = ImageDraw.Draw(img)
    stars(d, random.Random(5), 70); wheel(d, 800, 600, [(250, 204, 21), (192, 132, 252), (56, 189, 248), (244, 114, 182)])
    return img


@scene("deck_creative_story")
def _s6():
    img = gradient((224, 242, 254), (186, 230, 253)); d = ImageDraw.Draw(img)
    sun(d, 800, 330, 170, (251, 191, 36)); path_scene(d, [(249, 115, 22), (16, 185, 129), (59, 130, 246), (168, 85, 247)], (255, 255, 255))
    hills(d, [(110, 231, 183), (52, 211, 153), (16, 185, 129)], 0.78, 80, 8); return img


@scene("deck_measure_pro")
def _s7():
    img = gradient((240, 249, 255), (219, 234, 254)); d = ImageDraw.Draw(img)
    book(d, 800, 600, 980, 680, (37, 99, 235), (255, 255, 255), (147, 197, 253))
    sun(d, 1330, 230, 110, (250, 204, 21)); return img


@scene("deck_heritage")
def _s8():
    img = gradient((255, 237, 213), (254, 215, 170)); d = ImageDraw.Draw(img)
    sun(d, 800, 360, 210, (249, 115, 22)); gate(d, 800, 560, (154, 52, 18), (255, 247, 237), (124, 45, 18))
    hills(d, [(217, 119, 6), (180, 83, 9)], 0.9, 30, 6); return img


@scene("deck_philosophy")
def _s9():
    img = gradient((46, 16, 24), (88, 28, 40)); img = glow(img, 800, 500, 420, (150, 70, 40)); d = ImageDraw.Draw(img)
    stars(d, random.Random(9), 50, (254, 243, 199)); columns(d, 800, 1020, 860, 560, (254, 243, 199), (245, 158, 11))
    return img


@scene("deck_isometric")
def _s10():
    img = gradient((238, 242, 255), (224, 231, 255)); d = ImageDraw.Draw(img)
    cubes(d, 800, 560, [(56, 189, 248), (129, 140, 248), (45, 212, 191), (251, 191, 36)])
    return img


@scene("deck_startup")
def _s11():
    img = gradient((24, 16, 64), (76, 29, 149)); img = glow(img, 800, 560, 440, (200, 80, 40)); d = ImageDraw.Draw(img)
    stars(d, random.Random(12), 110); rocket(d, 800, 560, (248, 250, 252), (249, 115, 22), (239, 68, 68))
    return img


@scene("deck_bank")
def _s12():
    img = gradient((6, 32, 64), (10, 64, 110)); img = glow(img, 800, 520, 430, (16, 110, 140)); d = ImageDraw.Draw(img)
    columns(d, 800, 1000, 900, 520, (224, 242, 254), (250, 204, 21)); return img


@scene("deck_rung_chuong")
def _s13():
    img = gradient((255, 247, 237), (255, 237, 213)); d = ImageDraw.Draw(img)
    sun(d, 800, 560, 430, (254, 215, 170)); bell(d, 800, 600, (245, 158, 11), (146, 64, 14))
    return img


@scene("deck_literature")
def _s14():
    img = gradient((253, 246, 227), (247, 231, 199)); d = ImageDraw.Draw(img)
    sun(d, 1240, 260, 140, (234, 88, 12)); lotus(d, 800, 780, [(244, 114, 182), (251, 207, 232), (219, 39, 119), (22, 163, 74)])
    hills(d, [(187, 247, 208), (134, 239, 172)], 0.88, 34, 3); return img


@scene("deck_history")
def _s15():
    img = gradient((254, 243, 199), (253, 224, 171)); d = ImageDraw.Draw(img)
    drum(d, 800, 600, (217, 164, 65), (146, 64, 14), (254, 243, 199)); return img


@scene("deck_product")
def _s16():
    img = gradient((15, 23, 42), (30, 41, 82)); img = glow(img, 800, 600, 450, (40, 80, 200)); d = ImageDraw.Draw(img)
    stars(d, random.Random(16), 60); phone(d, 800, 600, (15, 23, 42), (224, 242, 254), (56, 189, 248))
    return img


@scene("deck_marketing")
def _s17():
    img = gradient((88, 28, 135), (168, 85, 247)); img = glow(img, 760, 580, 440, (220, 80, 160)); d = ImageDraw.Draw(img)
    stars(d, random.Random(17), 60); megaphone(d, 760, 580, (250, 204, 21), (255, 255, 255))
    return img


@scene("deck_environment")
def _s18():
    img = gradient((224, 242, 254), (220, 252, 231)); d = ImageDraw.Draw(img)
    sun(d, 270, 240, 130, (251, 191, 36)); leaf_tree(d, 800, 620, [(22, 163, 74), (74, 222, 128), (16, 185, 129), (134, 239, 172)], (120, 72, 40))
    hills(d, [(134, 239, 172), (74, 222, 128)], 0.86, 55, 9); return img


@scene("deck_youth_union")
def _s19():
    img = gradient((254, 226, 226), (255, 237, 213)); d = ImageDraw.Draw(img)
    sun(d, 1280, 240, 140, (251, 191, 36)); flag(d, 760, 600, (220, 38, 38), (250, 204, 21))
    hills(d, [(252, 165, 165), (248, 113, 113)], 0.9, 34, 10); return img


@scene("deck_portfolio")
def _s20():
    img = gradient((30, 17, 54), (67, 36, 120)); img = glow(img, 800, 600, 460, (150, 70, 220)); d = ImageDraw.Draw(img)
    rng = random.Random(20)
    for i in range(14):
        x, y = rng.uniform(120, W - 320), rng.uniform(100, H - 300)
        w, h = rng.uniform(180, 330), rng.uniform(140, 260)
        c = [(250, 204, 21), (192, 132, 252), (56, 189, 248), (244, 114, 182)][i % 4]
        d.rounded_rectangle([x, y, x + w, y + h], 34, fill=c)
    d.ellipse([590, 390, 1010, 810], fill=(255, 255, 255))
    d.ellipse([680, 480, 920, 720], fill=(250, 204, 21))
    return img



def _big_font(size):
    from PIL import ImageFont
    for path in ("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",):
        try:
            return ImageFont.truetype(path, size)
        except Exception:
            pass
    return ImageFont.load_default()


# ---- Tranh isometric trong suốt cho bộ Báo cáo Morph (vẽ gốc bằng hình học) ----

def _iso_diamond(d, cx, cy, rx, ry, fill, outline=None, width=1):
    d.polygon([(cx, cy - ry), (cx + rx, cy), (cx, cy + ry), (cx - rx, cy)],
              fill=fill, outline=outline, width=width)


def _iso_platform():
    """Sân isometric: bệ nhiều lớp, laptop biểu đồ, người, chip % và cột số liệu."""
    img = Image.new("RGBA", (1200, 900), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    # bệ 3 lớp
    for i, (dy, c) in enumerate([(70, (30, 27, 120, 255)), (46, (49, 46, 160, 255)), (22, (67, 56, 202, 255))]):
        _iso_diamond(d, 600, 640 + dy, 470, 235, c)
        d.polygon([(130, 640 + dy), (600, 875 + dy - 24), (1070, 640 + dy), (1070, 664 + dy),
                   (600, 899 + dy - 24), (130, 664 + dy)], fill=c)
    _iso_diamond(d, 600, 640, 470, 235, (99, 102, 241, 255))
    _iso_diamond(d, 600, 640, 400, 200, (129, 140, 248, 255))
    # laptop: đế + màn hình biểu đồ
    d.polygon([(430, 640), (700, 505), (880, 595), (610, 730)], fill=(226, 232, 255, 255))
    d.polygon([(430, 640), (610, 730), (610, 752), (430, 662)], fill=(148, 163, 255, 255))
    d.polygon([(610, 730), (880, 595), (880, 617), (610, 752)], fill=(99, 102, 241, 255))
    # màn hình dựng đứng (hình bình hành)
    d.polygon([(700, 505), (880, 595), (880, 300), (700, 210)], fill=(15, 23, 80, 255))
    d.polygon([(716, 492), (864, 566), (864, 314), (716, 240)], fill=(224, 242, 254, 255))
    # biểu đồ cột + đường trên màn hình
    bars = [(0.12, 0.45), (0.32, 0.70), (0.52, 0.55), (0.72, 0.88)]
    for fx, fh in bars:
        x0 = 716 + 148 * fx
        y_base = 492 + 74 * fx
        d.polygon([(x0, y_base), (x0 + 26, y_base + 13), (x0 + 26, y_base + 13 - 210 * fh),
                   (x0, y_base - 210 * fh)], fill=(14, 165, 233, 255))
    pts = [(716 + 148 * fx + 13, 492 + 74 * fx - 210 * fh - 26) for fx, fh in bars]
    d.line(pts, fill=(37, 99, 235, 255), width=9, joint="curve")
    for x, y in pts:
        d.ellipse([x - 11, y - 11, x + 11, y + 11], fill=(255, 255, 255, 255),
                  outline=(37, 99, 235, 255), width=6)
    # người đứng chỉ biểu đồ
    d.ellipse([520, 330, 584, 394], fill=(255, 205, 170, 255))
    d.pieslice([520, 322, 584, 386], 180, 360, fill=(30, 27, 75, 255))
    d.polygon([(532, 398), (574, 398), (582, 520), (526, 520)], fill=(37, 99, 235, 255))
    d.line([(566, 430), (660, 380)], fill=(37, 99, 235, 255), width=26)
    d.line([(540, 520), (532, 640)], fill=(30, 41, 82, 255), width=30)
    d.line([(566, 520), (588, 636)], fill=(30, 41, 82, 255), width=30)
    # chip % bay + thẻ số liệu
    d.rounded_rectangle([330, 250, 470, 350], 28, fill=(124, 58, 237, 255))
    d.text((368, 262), "%", fill=(255, 255, 255, 255), font=_big_font(64))
    d.rounded_rectangle([880, 180, 1040, 300], 24, fill=(8, 145, 178, 255))
    for i, bh in enumerate([46, 74, 58]):
        x = 908 + i * 42
        d.rectangle([x, 278 - bh, x + 26, 278], fill=(207, 250, 254, 255))
    # cột mũi tên tăng trưởng trái
    d.polygon([(300, 640), (348, 616), (348, 420), (300, 444)], fill=(56, 189, 248, 255))
    d.polygon([(300, 444), (348, 420), (372, 452), (324, 478)], fill=(14, 165, 233, 255))
    d.polygon([(276, 470), (324, 444), (300, 380)], fill=(125, 211, 252, 255))
    return img


def _iso_cylinder():
    """Trụ tròn isometric có màn hình và biểu đồ trên đỉnh."""
    img = Image.new("RGBA", (800, 1000), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rectangle([150, 330, 650, 920], fill=(37, 99, 235, 255))
    d.rectangle([150, 330, 330, 920], fill=(59, 130, 246, 255))
    d.rectangle([520, 330, 650, 920], fill=(29, 78, 216, 255))
    d.ellipse([150, 800, 650, 1040], fill=(29, 78, 216, 255))
    d.ellipse([150, 210, 650, 450], fill=(147, 197, 253, 255))
    d.ellipse([205, 245, 595, 415], fill=(219, 234, 254, 255))
    for y in (560, 700):
        d.arc([150, y - 120, 650, y + 120], 0, 180, fill=(147, 197, 253, 160), width=7)
    # màn hình + cột trên đỉnh
    d.polygon([(430, 330), (580, 260), (580, 90), (430, 160)], fill=(15, 23, 80, 255))
    d.polygon([(444, 316), (566, 258), (566, 110), (444, 168)], fill=(224, 242, 254, 255))
    d.line([(456, 270), (492, 220), (524, 240), (556, 180)], fill=(14, 165, 233, 255), width=10)
    for i, bh in enumerate([70, 110, 88]):
        x = 250 + i * 52
        d.rectangle([x, 330 - bh, x + 34, 330], fill=[(124, 58, 237, 255), (14, 165, 233, 255), (45, 212, 191, 255)][i])
    d.ellipse([330, 150, 382, 202], fill=(255, 205, 170, 255))
    d.polygon([(338, 206), (376, 206), (382, 300), (334, 300)], fill=(37, 99, 235, 255))
    return img


def _iso_tower():
    """Tháp khối isometric có bàn làm việc trên đỉnh."""
    img = Image.new("RGBA", (800, 1000), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    # thân tháp
    d.polygon([(220, 420), (400, 330), (400, 950), (220, 950)], fill=(37, 99, 235, 255))
    d.polygon([(400, 330), (580, 420), (580, 950), (400, 950)], fill=(29, 78, 216, 255))
    for i in range(6):
        y = 470 + i * 78
        d.line([(238, y), (382, y - 72)], fill=(147, 197, 253, 170), width=6)
        d.line([(418, y - 72), (562, y)], fill=(96, 165, 250, 170), width=6)
    _iso_diamond(d, 400, 420, 210, 105, (67, 56, 202, 255))
    _iso_diamond(d, 400, 404, 210, 105, (99, 102, 241, 255))
    # bàn + màn hình + người
    d.polygon([(330, 400), (470, 330), (540, 366), (400, 436)], fill=(226, 232, 255, 255))
    d.polygon([(470, 330), (540, 366), (540, 216), (470, 180)], fill=(15, 23, 80, 255))
    d.polygon([(482, 322), (528, 346), (528, 228), (482, 204)], fill=(165, 243, 252, 255))
    d.ellipse([352, 252, 404, 304], fill=(255, 205, 170, 255))
    d.polygon([(360, 308), (398, 308), (404, 396), (356, 396)], fill=(249, 115, 22, 255))
    d.rounded_rectangle([250, 190, 340, 268], 20, fill=(124, 58, 237, 255))
    d.text((272, 202), "#", fill=(255, 255, 255, 255), font=_big_font(52))
    d.rounded_rectangle([560, 150, 650, 228], 20, fill=(8, 145, 178, 255))
    return img


ISO_ART = {"iso_platform": _iso_platform, "iso_cylinder": _iso_cylinder, "iso_tower": _iso_tower}


def _festival_border():
    """Dải thổ cẩm gốc: hình thoi đỏ/vàng/xanh/tím trên nền đen."""
    img = Image.new("RGBA", (240, 1200), (24, 18, 16, 255))
    d = ImageDraw.Draw(img)
    colors = [(220, 38, 38, 255), (250, 204, 21, 255), (22, 163, 74, 255), (124, 58, 237, 255)]
    for row in range(10):
        cy = 60 + row * 120
        for col, cx in enumerate((60, 180)):
            c = colors[(row + col) % 4]
            d.polygon([(cx, cy - 52), (cx + 52, cy), (cx, cy + 52), (cx - 52, cy)], fill=c)
            d.polygon([(cx, cy - 30), (cx + 30, cy), (cx, cy + 30), (cx - 30, cy)],
                      fill=(24, 18, 16, 255))
            d.polygon([(cx, cy - 15), (cx + 15, cy), (cx, cy + 15), (cx - 15, cy)],
                      fill=colors[(row + col + 2) % 4])
    return img


def _festival_gongs():
    """Ba chiếc chiêng đồng gốc, nền trong suốt."""
    img = Image.new("RGBA", (900, 420), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    for cx, r in [(210, 185), (450, 200), (690, 185)]:
        d.ellipse([cx - r, 210 - r, cx + r, 210 + r], fill=(120, 100, 78, 255))
        d.ellipse([cx - r + 26, 210 - r + 26, cx + r - 26, 210 + r - 26], fill=(156, 134, 102, 255))
        d.ellipse([cx - r + 62, 210 - r + 62, cx + r - 62, 210 + r - 62], fill=(133, 112, 84, 255))
        d.ellipse([cx - 44, 166, cx + 44, 254], fill=(92, 74, 54, 255))
        d.ellipse([cx - 26, 184, cx + 10, 220], fill=(190, 168, 132, 255))
    return img


def _festival_drum():
    """Mặt trống đồng gốc: vòng tròn đồng tâm, ngôi sao giữa, chim bay vòng ngoài."""
    img = Image.new("RGBA", (900, 900), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    cx = cy = 450
    for r, col in [(430, (176, 141, 87, 255)), (390, (201, 168, 106, 255)),
                   (320, (176, 141, 87, 255)), (240, (201, 168, 106, 255)),
                   (150, (176, 141, 87, 255))]:
        d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=col)
    import math
    for i in range(14):  # tia sao giữa
        a = i * math.pi / 7
        d.line([(cx, cy), (cx + 140 * math.cos(a), cy + 140 * math.sin(a))],
               fill=(120, 90, 50, 255), width=14)
    for i in range(16):  # chim cách điệu vòng ngoài
        a = i * math.pi / 8
        x, y = cx + 355 * math.cos(a), cy + 355 * math.sin(a)
        d.polygon([(x - 26, y + 12), (x, y - 20), (x + 26, y + 12), (x, y + 2)],
                  fill=(120, 90, 50, 255))
    for i in range(24):
        a = i * math.pi / 12
        x, y = cx + 275 * math.cos(a), cy + 275 * math.sin(a)
        d.ellipse([x - 9, y - 9, x + 9, y + 9], fill=(120, 90, 50, 255))
    return img


def _festival_jar():
    """Ché rượu cần gốc nền trong suốt."""
    img = Image.new("RGBA", (520, 760), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.polygon([(190, 180), (330, 180), (300, 300), (220, 300)], fill=(146, 64, 14, 255))
    d.ellipse([110, 280, 410, 720], fill=(180, 83, 9, 255))
    d.ellipse([150, 330, 370, 680], fill=(217, 119, 6, 180))
    for x in (210, 260, 310):
        d.line([(x, 190), (x - 60, 20)], fill=(120, 90, 50, 255), width=10)
    d.arc([150, 380, 370, 560], 0, 180, fill=(120, 53, 15, 255), width=10)
    d.arc([170, 460, 350, 620], 0, 180, fill=(120, 53, 15, 255), width=8)
    return img


FESTIVAL_ART = {"festival_border": _festival_border, "festival_gongs": _festival_gongs,
                "festival_drum": _festival_drum, "festival_jar": _festival_jar}


def _xmas_tree():
    """Cây thông Giáng Sinh gốc, nền trong suốt."""
    img = Image.new("RGBA", (520, 760), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rectangle([235, 640, 285, 730], fill=(120, 72, 30, 255))
    for i, (y, half) in enumerate([(120, 110), (280, 160), (450, 215)]):
        d.polygon([(260, y - 130), (260 - half, y + 190), (260 + half, y + 190)],
                  fill=[(22, 101, 52, 255), (21, 128, 61, 255), (22, 101, 52, 255)][i])
    import math
    for i in range(18):
        a = i * 2.4
        x = 260 + (60 + i * 7) * math.sin(a)
        y = 90 + i * 32
        d.ellipse([x - 13, y - 13, x + 13, y + 13],
                  fill=[(250, 204, 21, 255), (248, 113, 113, 255), (255, 255, 255, 255)][i % 3])
    d.polygon([(260, 8), (278, 52), (324, 52), (288, 80), (300, 124), (260, 96),
               (220, 124), (232, 80), (196, 52), (242, 52)], fill=(250, 204, 21, 255))
    return img


def _xmas_gift():
    """Hộp quà gốc nền trong suốt."""
    img = Image.new("RGBA", (420, 420), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rectangle([70, 150, 350, 390], fill=(220, 38, 38, 255))
    d.rectangle([50, 110, 370, 165], fill=(185, 28, 28, 255))
    d.rectangle([190, 110, 230, 390], fill=(250, 204, 21, 255))
    d.ellipse([130, 40, 205, 115], outline=(250, 204, 21, 255), width=18)
    d.ellipse([215, 40, 290, 115], outline=(250, 204, 21, 255), width=18)
    return img


def _xmas_snowman():
    """Người tuyết gốc nền trong suốt."""
    img = Image.new("RGBA", (420, 560), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.ellipse([90, 300, 330, 540], fill=(255, 255, 255, 255))
    d.ellipse([130, 130, 290, 320], fill=(255, 255, 255, 255))
    d.rectangle([150, 60, 270, 140], fill=(220, 38, 38, 255))
    d.rectangle([125, 130, 295, 158], fill=(185, 28, 28, 255))
    d.ellipse([180, 205, 200, 225], fill=(30, 30, 30, 255))
    d.ellipse([225, 205, 245, 225], fill=(30, 30, 30, 255))
    d.polygon([(210, 230), (275, 245), (210, 255)], fill=(249, 115, 22, 255))
    d.rectangle([150, 300, 270, 335], fill=(22, 163, 74, 255))
    for y in (380, 430, 480):
        d.ellipse([198, y, 222, y + 24], fill=(30, 30, 30, 255))
    d.line([(120, 360), (30, 280)], fill=(120, 72, 30, 255), width=14)
    d.line([(300, 360), (390, 280)], fill=(120, 72, 30, 255), width=14)
    return img


def _xmas_santa():
    """Ông già Noel cách điệu gốc nền trong suốt."""
    img = Image.new("RGBA", (520, 640), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.ellipse([150, 330, 370, 600], fill=(220, 38, 38, 255))          # áo
    d.rectangle([240, 330, 280, 600], fill=(255, 255, 255, 255))
    d.rectangle([150, 470, 370, 515], fill=(40, 30, 25, 255))          # thắt lưng
    d.rectangle([238, 472, 282, 513], fill=(250, 204, 21, 255))
    d.ellipse([175, 150, 345, 360], fill=(255, 224, 196, 255))         # mặt
    d.pieslice([165, 190, 355, 430], 0, 180, fill=(255, 255, 255, 255))  # râu
    d.polygon([(165, 190), (355, 190), (300, 40), (210, 90)], fill=(220, 38, 38, 255))  # mũ
    d.rectangle([155, 175, 365, 215], fill=(255, 255, 255, 255))
    d.ellipse([285, 25, 335, 75], fill=(255, 255, 255, 255))
    d.ellipse([215, 235, 240, 260], fill=(30, 30, 30, 255))
    d.ellipse([285, 235, 310, 260], fill=(30, 30, 30, 255))
    d.ellipse([245, 265, 280, 295], fill=(248, 150, 130, 255))
    d.ellipse([90, 360, 175, 470], fill=(220, 38, 38, 255))            # tay
    d.ellipse([345, 360, 430, 470], fill=(220, 38, 38, 255))
    return img


XMAS_ART = {"xmas_tree": _xmas_tree, "xmas_gift": _xmas_gift,
            "xmas_snowman": _xmas_snowman, "xmas_santa": _xmas_santa}


def _school_items():
    """Sách, mũ tốt nghiệp, hộp bút, cặp sách gốc nền trong suốt."""
    img = Image.new("RGBA", (1100, 420), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    # chồng sách trái + mũ
    d.rounded_rectangle([40, 320, 300, 390], 14, fill=(244, 114, 182, 255))
    d.rounded_rectangle([60, 250, 320, 325], 14, fill=(168, 85, 247, 255))
    d.polygon([(70, 235), (210, 180), (350, 235), (210, 290)], fill=(55, 48, 60, 255))
    d.rectangle([150, 255, 270, 320], fill=(55, 48, 60, 255))
    d.line([(330, 245), (330, 320)], fill=(250, 204, 21, 255), width=10)
    d.ellipse([318, 312, 342, 345], fill=(250, 204, 21, 255))
    # hộp bút
    for i, col in enumerate([(239, 68, 68, 255), (59, 130, 246, 255), (34, 197, 94, 255), (250, 204, 21, 255)]):
        x = 400 + i * 34
        d.line([(x, 330), (x + (i - 1) * 14, 170)], fill=col, width=16)
    d.polygon([(385, 300), (545, 300), (520, 400), (410, 400)], fill=(226, 232, 240, 200))
    # sách xanh + cặp vàng phải
    d.rounded_rectangle([640, 330, 850, 390], 12, fill=(132, 204, 22, 255))
    d.rounded_rectangle([660, 300, 840, 345], 12, fill=(190, 242, 100, 255))
    d.rounded_rectangle([880, 170, 1070, 400], 55, fill=(253, 224, 71, 255))
    d.rounded_rectangle([920, 270, 1030, 380], 30, fill=(250, 204, 21, 255))
    d.arc([925, 120, 1025, 210], 180, 360, fill=(180, 120, 40, 255), width=16)
    return img


def _teacher_girl():
    """Cô giáo hoạt hình cách điệu gốc nền trong suốt."""
    img = Image.new("RGBA", (460, 700), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.ellipse([250, 90, 430, 330], fill=(90, 60, 45, 255))       # tóc đuôi ngựa
    d.ellipse([120, 60, 330, 300], fill=(110, 75, 55, 255))
    d.ellipse([150, 110, 300, 300], fill=(255, 224, 196, 255))    # mặt
    d.ellipse([175, 185, 215, 225], outline=(40, 40, 40, 255), width=7)  # kính
    d.ellipse([235, 185, 275, 225], outline=(40, 40, 40, 255), width=7)
    d.line([(215, 200), (235, 200)], fill=(40, 40, 40, 255), width=6)
    d.ellipse([188, 195, 202, 212], fill=(30, 30, 30, 255))
    d.ellipse([248, 195, 262, 212], fill=(30, 30, 30, 255))
    d.arc([195, 225, 260, 275], 10, 170, fill=(190, 60, 60, 255), width=8)
    d.polygon([(150, 310), (300, 310), (320, 470), (130, 470)], fill=(255, 255, 255, 255))  # áo
    d.polygon([(130, 470), (320, 470), (350, 580), (100, 580)], fill=(59, 90, 160, 255))    # váy
    d.line([(155, 350), (55, 250)], fill=(255, 224, 196, 255), width=30)   # tay chỉ
    d.line([(55, 250), (30, 175)], fill=(120, 72, 30, 255), width=10)      # que chỉ
    d.polygon([(250, 400), (370, 370), (385, 480), (265, 510)], fill=(226, 232, 240, 255))  # sổ
    d.rectangle([165, 580, 195, 665], fill=(255, 224, 196, 255))
    d.rectangle([255, 580, 285, 665], fill=(255, 224, 196, 255))
    d.ellipse([145, 650, 215, 685], fill=(40, 50, 90, 255))
    d.ellipse([240, 650, 310, 685], fill=(40, 50, 90, 255))
    return img


REPORT_ART = {"school_items": _school_items, "teacher_girl": _teacher_girl}


def _pink_books():
    """Con đường sách cong trên mây gốc nền trong suốt."""
    img = Image.new("RGBA", (900, 620), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.pieslice([-200, 180, 820, 760], 180, 360, fill=(255, 183, 140, 255))
    d.pieslice([-120, 240, 760, 760], 180, 360, fill=(255, 224, 196, 255))
    for i, (x, y, wdt, hgt) in enumerate([(120, 300, 150, 230), (330, 240, 130, 200),
                                          (520, 190, 115, 180), (680, 150, 100, 160)]):
        d.rounded_rectangle([x, y, x + wdt, y + hgt], 12, fill=(249, 140, 90, 255))
        d.rectangle([x + wdt - 18, y + 8, x + wdt, y + hgt - 8], fill=(255, 244, 230, 255))
        d.rounded_rectangle([x + 18, y + 34, x + wdt - 38, y + 92], 8, fill=(186, 230, 253, 255))
    for x, y, r in [(60, 500, 90), (220, 530, 110), (430, 545, 95), (640, 530, 115), (800, 500, 90)]:
        d.ellipse([x - r, y - r // 2, x + r, y + r // 2], fill=(255, 255, 255, 255))
    return img


def _boy_student():
    """Học sinh nam hoạt hình cách điệu gốc nền trong suốt."""
    img = Image.new("RGBA", (460, 640), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle([70, 300, 170, 470], 45, fill=(244, 114, 182, 255))   # cặp
    d.ellipse([140, 60, 330, 290], fill=(255, 224, 196, 255))                  # mặt
    d.pieslice([130, 30, 345, 250], 180, 360, fill=(90, 55, 35, 255))          # tóc
    d.ellipse([185, 165, 215, 205], fill=(30, 30, 30, 255))
    d.ellipse([260, 165, 290, 205], fill=(30, 30, 30, 255))
    d.arc([200, 205, 275, 265], 10, 170, fill=(190, 60, 60, 255), width=9)
    d.ellipse([160, 215, 195, 240], fill=(253, 186, 200, 255))
    d.ellipse([285, 215, 320, 240], fill=(253, 186, 200, 255))
    d.polygon([(165, 300), (315, 300), (330, 450), (150, 450)], fill=(250, 204, 21, 255))
    d.polygon([(225, 300), (255, 300), (240, 380)], fill=(239, 68, 68, 255))
    d.line([(175, 330), (70, 230)], fill=(255, 224, 196, 255), width=34)
    d.line([(310, 330), (415, 225)], fill=(255, 224, 196, 255), width=34)
    d.rectangle([165, 450, 235, 540], fill=(96, 165, 250, 255))
    d.rectangle([250, 450, 320, 540], fill=(59, 130, 246, 255))
    d.rectangle([180, 540, 215, 595], fill=(255, 224, 196, 255))
    d.rectangle([270, 540, 305, 595], fill=(255, 224, 196, 255))
    d.ellipse([160, 585, 240, 620], fill=(239, 68, 68, 255))
    d.ellipse([255, 585, 335, 620], fill=(239, 68, 68, 255))
    return img


def _bulb_book():
    """Sách mở và bóng đèn ý tưởng gốc nền trong suốt."""
    img = Image.new("RGBA", (640, 520), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.polygon([(320, 300), (80, 240), (80, 460), (320, 500)], fill=(255, 255, 255, 255))
    d.polygon([(320, 300), (560, 240), (560, 460), (320, 500)], fill=(254, 243, 199, 255))
    d.polygon([(320, 300), (60, 235), (60, 475), (320, 515)], outline=(249, 115, 22, 255), width=10)
    d.polygon([(320, 300), (580, 235), (580, 475), (320, 515)], outline=(249, 115, 22, 255), width=10)
    d.ellipse([235, 40, 405, 250], fill=(250, 204, 21, 255))
    d.rectangle([285, 240, 355, 300], fill=(100, 116, 139, 255))
    for x1, y1, x2, y2 in [(320, 10, 320, 45), (180, 60, 215, 90), (460, 60, 425, 90),
                           (150, 170, 195, 175), (490, 170, 445, 175)]:
        d.line([(x1, y1), (x2, y2)], fill=(245, 158, 11, 255), width=12)
    return img


def _alarm_clock():
    """Đồng hồ báo thức gốc nền trong suốt."""
    img = Image.new("RGBA", (480, 520), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.ellipse([60, 40, 190, 150], fill=(250, 204, 21, 255))
    d.ellipse([290, 40, 420, 150], fill=(250, 204, 21, 255))
    d.ellipse([70, 110, 410, 450], fill=(244, 114, 182, 255))
    d.ellipse([105, 145, 375, 415], fill=(255, 255, 255, 255))
    for x, y in [(240, 165), (240, 380), (125, 280), (340, 280)]:
        d.ellipse([x - 10, y - 10, x + 10, y + 10], fill=(244, 114, 182, 255))
    d.line([(240, 280), (240, 195)], fill=(30, 30, 30, 255), width=14)
    d.line([(240, 280), (310, 310)], fill=(30, 30, 30, 255), width=12)
    d.ellipse([228, 268, 252, 292], fill=(239, 68, 68, 255))
    d.line([(140, 440), (110, 500)], fill=(244, 114, 182, 255), width=20)
    d.line([(340, 440), (370, 500)], fill=(244, 114, 182, 255), width=20)
    return img


PINK_ART = {"pink_books": _pink_books, "boy_student": _boy_student,
            "bulb_book": _bulb_book, "alarm_clock": _alarm_clock}


def _robot_ai():
    """Robot AI trắng xanh gốc nền trong suốt."""
    img = Image.new("RGBA", (480, 560), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.line([(240, 60), (240, 110)], fill=(100, 160, 220, 255), width=10)
    d.ellipse([222, 32, 258, 68], fill=(56, 189, 248, 255))
    d.rounded_rectangle([110, 105, 370, 320], 80, fill=(240, 248, 255, 255))
    d.rounded_rectangle([140, 140, 340, 285], 60, fill=(15, 35, 70, 255))
    d.ellipse([185, 190, 225, 235], fill=(125, 211, 252, 255))
    d.ellipse([260, 190, 300, 235], fill=(125, 211, 252, 255))
    d.arc([205, 215, 280, 275], 15, 165, fill=(125, 211, 252, 255), width=9)
    d.ellipse([80, 190, 125, 265], fill=(147, 197, 253, 255))
    d.ellipse([355, 190, 400, 265], fill=(147, 197, 253, 255))
    d.rounded_rectangle([165, 330, 315, 480], 55, fill=(219, 234, 254, 255))
    d.ellipse([215, 375, 265, 425], fill=(56, 189, 248, 255))
    d.line([(170, 370), (80, 300)], fill=(147, 197, 253, 255), width=34)
    d.line([(310, 370), (405, 295)], fill=(147, 197, 253, 255), width=34)
    d.ellipse([55, 270, 105, 320], fill=(240, 248, 255, 255))
    d.ellipse([380, 265, 430, 315], fill=(240, 248, 255, 255))
    d.rectangle([195, 480, 230, 535], fill=(147, 197, 253, 255))
    d.rectangle([255, 480, 290, 535], fill=(147, 197, 253, 255))
    return img


def _robot_desk():
    """Robot ngồi bàn laptop gốc nền trong suốt."""
    img = Image.new("RGBA", (640, 520), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.polygon([(90, 190), (175, 190), (205, 430), (120, 430)], fill=(251, 191, 36, 255))
    d.line([(140, 430), (115, 500)], fill=(60, 50, 45, 255), width=10)
    d.line([(195, 430), (225, 500)], fill=(60, 50, 45, 255), width=10)
    d.rounded_rectangle([185, 70, 345, 250], 65, fill=(245, 250, 255, 255))
    d.rounded_rectangle([210, 100, 325, 220], 45, fill=(20, 40, 60, 255))
    d.ellipse([238, 140, 268, 180], fill=(74, 222, 128, 255))
    d.ellipse([285, 140, 315, 180], fill=(74, 222, 128, 255))
    d.polygon([(205, 260), (330, 260), (345, 400), (190, 400)], fill=(245, 250, 255, 255))
    for x, y in [(250, 300), (285, 335), (245, 365)]:
        d.ellipse([x, y, x + 22, y + 22], fill=(74, 222, 128, 255))
    d.polygon([(300, 330), (560, 330), (585, 370), (285, 370)], fill=(253, 224, 130, 255))
    d.line([(330, 370), (320, 500)], fill=(40, 40, 40, 255), width=10)
    d.line([(545, 370), (560, 500)], fill=(40, 40, 40, 255), width=10)
    d.polygon([(420, 330), (500, 255), (545, 255), (480, 330)], fill=(203, 213, 225, 255))
    d.polygon([(430, 325), (500, 262), (535, 262), (478, 325)], fill=(186, 230, 253, 255))
    d.line([(320, 320), (440, 330)], fill=(220, 235, 250, 255), width=28)
    return img


def _bulb_big():
    """Bóng đèn vàng lớn gốc nền trong suốt."""
    img = Image.new("RGBA", (460, 620), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.ellipse([55, 40, 405, 430], fill=(250, 204, 21, 255))
    d.ellipse([100, 85, 300, 260], fill=(254, 240, 138, 160))
    d.line([(190, 330), (215, 240), (245, 300), (270, 240)], fill=(217, 119, 6, 255), width=9)
    d.polygon([(165, 410), (295, 410), (275, 500), (185, 500)], fill=(100, 116, 139, 255))
    for y in (425, 455, 482):
        d.line([(178, y), (282, y)], fill=(71, 85, 105, 255), width=9)
    d.polygon([(200, 500), (260, 500), (230, 545)], fill=(71, 85, 105, 255))
    return img


def _desk_iso():
    """Bàn làm việc isometric gốc nền trong suốt."""
    img = Image.new("RGBA", (700, 500), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.polygon([(350, 330), (650, 190), (650, 260), (350, 420)], fill=(147, 197, 253, 255))
    d.polygon([(60, 200), (350, 330), (350, 420), (60, 285)], fill=(96, 165, 250, 255))
    d.polygon([(60, 200), (350, 70), (650, 190), (350, 330)], fill=(219, 234, 254, 255))
    d.rounded_rectangle([420, 95, 590, 230], 14, fill=(30, 64, 175, 255))
    d.rounded_rectangle([438, 112, 572, 205], 8, fill=(186, 230, 253, 255))
    for i, hgt in enumerate([35, 60, 45, 75]):
        x = 455 + i * 30
        d.rectangle([x, 200 - hgt, x + 18, 200], fill=(37, 99, 235, 255))
    d.rectangle([490, 230, 520, 262], fill=(100, 116, 139, 255))
    d.ellipse([215, 215, 330, 300], fill=(37, 99, 235, 255))
    d.polygon([(270, 300), (300, 300), (320, 400), (250, 400)], fill=(30, 64, 175, 255))
    d.ellipse([120, 120, 215, 215], fill=(56, 189, 248, 200))
    d.ellipse([140, 140, 195, 195], fill=(186, 230, 253, 255))
    return img


AI_ART = {"robot_ai": _robot_ai, "robot_desk": _robot_desk,
          "bulb_big": _bulb_big, "desk_iso": _desk_iso}


def _sage_statue():
    """Hiền triết đọc sách cách điệu gốc nền trong suốt."""
    img = Image.new("RGBA", (560, 640), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    stone = (203, 195, 182, 255); dark = (150, 140, 128, 255)
    d.ellipse([225, 55, 340, 200], fill=stone)
    d.polygon([(235, 160), (330, 160), (345, 320), (220, 320)], fill=(235, 228, 218, 255))
    d.polygon([(170, 260), (395, 260), (470, 560), (90, 560)], fill=stone)
    for x in (180, 240, 310, 375):
        d.line([(x, 300), (x - 25, 540)], fill=dark, width=9)
    d.polygon([(300, 330), (480, 290), (495, 420), (315, 460)], fill=(120, 85, 55, 255))
    d.polygon([(312, 342), (468, 308), (480, 408), (325, 442)], fill=(245, 238, 222, 255))
    d.line([(210, 330), (330, 410)], fill=stone, width=42)
    d.ellipse([90, 545, 475, 610], fill=(255, 255, 255, 210))
    return img


def _philosopher_bust():
    """Tượng bán thân triết gia cách điệu gốc nền trong suốt."""
    img = Image.new("RGBA", (440, 600), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    stone = (210, 205, 198, 255); dark = (145, 138, 130, 255)
    d.ellipse([140, 45, 300, 245], fill=stone)
    d.pieslice([130, 30, 315, 220], 180, 360, fill=dark)
    d.polygon([(175, 190), (270, 190), (255, 330), (220, 365), (190, 330)], fill=(235, 230, 222, 255))
    d.ellipse([180, 135, 205, 160], fill=(70, 65, 60, 255))
    d.ellipse([240, 135, 265, 160], fill=(70, 65, 60, 255))
    d.polygon([(105, 340), (335, 340), (390, 540), (50, 540)], fill=stone)
    d.polygon([(185, 340), (255, 340), (220, 470)], fill=(245, 242, 238, 255))
    d.rectangle([70, 535, 370, 580], fill=dark)
    return img


def _leader_red():
    """Nhân vật áo đỏ giơ tay cách điệu gốc nền trong suốt."""
    img = Image.new("RGBA", (520, 680), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.ellipse([215, 70, 345, 235], fill=(255, 214, 185, 255))
    d.polygon([(245, 185), (320, 185), (305, 285), (280, 310), (255, 285)], fill=(90, 60, 50, 255))
    d.ellipse([245, 135, 268, 158], fill=(40, 30, 28, 255))
    d.ellipse([295, 135, 318, 158], fill=(40, 30, 28, 255))
    d.polygon([(170, 300), (390, 300), (430, 650), (130, 650)], fill=(120, 20, 25, 255))
    d.polygon([(245, 300), (320, 300), (300, 650), (260, 650)], fill=(160, 35, 35, 255))
    for y in (380, 450, 520, 590):
        d.ellipse([272, y, 292, y + 20], fill=(40, 20, 20, 255))
    d.line([(190, 330), (105, 150)], fill=(120, 20, 25, 255), width=52)
    d.ellipse([78, 105, 132, 165], fill=(255, 214, 185, 255))
    d.line([(385, 340), (455, 520)], fill=(120, 20, 25, 255), width=48)
    return img


def _dove_white():
    """Chim bồ câu trắng gốc nền trong suốt."""
    img = Image.new("RGBA", (420, 300), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.polygon([(210, 170), (90, 40), (150, 180), (60, 150), (170, 230)], fill=(255, 255, 255, 255))
    d.ellipse([150, 150, 330, 245], fill=(255, 255, 255, 255))
    d.ellipse([300, 120, 365, 185], fill=(255, 255, 255, 255))
    d.polygon([(360, 145), (405, 158), (360, 172)], fill=(250, 204, 21, 255))
    d.ellipse([332, 142, 346, 156], fill=(30, 30, 30, 255))
    d.polygon([(165, 210), (60, 275), (185, 245)], fill=(226, 232, 240, 255))
    return img


PHILO_ART = {"sage_statue": _sage_statue, "philosopher_bust": _philosopher_bust,
             "leader_red": _leader_red, "dove_white": _dove_white}


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    for name, fn in SCENES.items():
        img = fn()
        path = OUT / f"{name}.jpg"
        img.save(path, quality=86)
        print(path.name, path.stat().st_size // 1024, "KB")
    for name, fn in {**ISO_ART, **FESTIVAL_ART, **XMAS_ART, **REPORT_ART, **PINK_ART, **AI_ART, **PHILO_ART}.items():
        img = fn()
        path = OUT / f"{name}.png"
        img.save(path)
        print(path.name, path.stat().st_size // 1024, "KB")


if __name__ == "__main__":
    main()
