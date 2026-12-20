"""Thư viện scene trình bày phong phú cho ngân hàng bộ slide mẫu.

Mỗi scene là một hình học trình bày khác hẳn nhau (biểu đồ cột, vòng tròn
tiến độ, phễu, kim tự tháp, bục podium, đường lộ trình, ma trận SWOT,
gallery ảnh, bảng dữ liệu, checklist, thẻ ảnh, tạp chí cột chữ, dải số liệu,
chu trình quỹ đạo, quạt thẻ, ruy băng mục lục...), học kỹ thuật bố cục từ
các mẫu slide trình chiếu ngắn (thẻ hai cột có ảnh, khung tranh oval,
mảnh ghép, ảnh tràn viền, chia chéo, hub, timeline, số liệu khổng lồ,
mosaic, thẻ quạt, trích dẫn lớn) và lập trình lại bằng shape PowerPoint.

Mọi scene nhận items dạng {metric, heading, body} (hoặc {num, title, desc}
cho mục lục) và trả về số hiệu ứng đã gắn qua _apply_plan_to_roles.
"""
from __future__ import annotations

import math
import re
from typing import Any, Callable, Dict, List, Optional

from backend.engine.ppt_connector import MSO_TRUE
from backend.engine.template_composer import (
    MSO_SHAPE_OVAL,
    MSO_SHAPE_RECTANGLE,
    MSO_SHAPE_ROUNDED_RECTANGLE,
    _add_box,
    _add_picture_frame,
    _add_textbox,
    _apply_plan_to_roles,
    _set_bg,
    _style_text,
)

PARALLELOGRAM = 2
TRAPEZOID = 3
TRIANGLE = 7
HEXAGON = 10
DONUT = 18
PIE = 21
RIGHT_ARROW = 33
CHEVRON = 52
PENTAGON = 51
SUN = 23
MOON = 24
HEART = 21 - 0  # placeholder tránh nhầm lẫn, không dùng
LIGHTNING = 22


class Scene:
    """Ngữ cảnh vẽ một slide scene."""

    def __init__(self, slide, w, h, theme, prof, hero, chrome: Callable):
        self.s = slide
        self.w = w
        self.h = h
        self.t = theme
        self.prof = prof
        self.hero = hero
        self.chrome = chrome
        self.cards: List[Any] = []
        self.bars: List[Any] = []
        self.hub: List[Any] = []
        self.title_shape = None
        self.divider_shape = None

    def begin(self, pill: str, heading: str, page: int, total: int, align: int = 1):
        _set_bg(self.s, self.t["bg"])
        self.chrome(self.s, self.w, self.h, self.t, pill, page, total)
        self.title_shape = _add_textbox(
            self.s, "SceneTitle", self.w * 0.05, self.h * 0.125, self.w * 0.9,
            self.h * 0.1, heading, 27, self.t["title"], bold=True, align=align,
        )
        self.divider_shape = _add_box(
            self.s, "SceneLine", self.w * 0.05 if align == 1 else self.w * 0.39,
            self.h * 0.235, self.w * 0.22, 4.5, self.t["accent"],
            shape_type=MSO_SHAPE_RECTANGLE,
        )

    def finish(self, preset_map, click_mode, items_per_click) -> int:
        plan = [
            {"role": "title", "preset_id": self.prof["title"], "delay": 0.0},
            {"role": "divider", "preset_id": self.prof["divider"], "delay": 0.12},
            {"role": "cards", "preset_id": self.prof["cards"], "delay": 0.2, "stagger_delay": 0.15},
            {"role": "hub", "preset_id": self.prof["hub"], "delay": 0.35},
            {"role": "highlight_card", "preset_id": self.prof["emphasis"], "delay": 0.15},
        ]
        return _apply_plan_to_roles(
            self.s,
            {
                "title": [self.title_shape] if self.title_shape else [],
                "divider": [self.divider_shape] if self.divider_shape else [],
                "cards": self.cards,
                "_paired_bars": self.bars,
                "hub": self.hub,
                "highlight_card": [self.cards[0]] if self.cards else [],
            },
            plan, preset_map, click_mode=click_mode, items_per_click=items_per_click,
        )

    def text(self, name, x, y, w, h, txt, size, color=None, bold=False, align=1, font=None):
        tb = _add_textbox(self.s, name, x, y, w, h, txt, size,
                          color if color is not None else self.t["title"], bold=bold, align=align)
        if font:
            try:
                tb.TextFrame.TextRange.Font.Name = font
            except Exception:
                pass
        return tb

    def box(self, name, x, y, w, h, fill, border=None, bw=1.5, shape=MSO_SHAPE_ROUNDED_RECTANGLE, roundness=None):
        kw = {}
        if roundness is not None:
            kw["roundness"] = roundness
        return _add_box(self.s, name, x, y, w, h, fill, border_rgb=border,
                        border_weight=bw, shape_type=shape, **kw)

    def accent(self, i: int) -> int:
        return self.t["accent"] if i % 2 == 0 else self.t["accent2"]

    def item_texts(self, prefix, x, y, w, item, align=1, metric_size=30, head_size=15.5, body_size=13):
        m = self.text(f"{prefix}Metric", x, y, w, self.h * 0.11, str(item.get("metric", "")),
                      metric_size, self.t["accent"], bold=True, align=align)
        hd = self.text(f"{prefix}Head", x, y + self.h * 0.11, w, self.h * 0.09,
                       str(item.get("heading", "")), head_size, self.t["title"], bold=True, align=align)
        bd = self.text(f"{prefix}Body", x, y + self.h * 0.20, w, self.h * 0.20,
                       str(item.get("body", "")), body_size, self.t["body"], align=align)
        return [m, hd, bd]


def _pct(metric: str, fallback: float) -> float:
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*%", str(metric))
    if m:
        return max(0.08, min(1.0, float(m.group(1).replace(",", ".")) / 100.0))
    return fallback


# ---------------------------------------------------------------- scenes KPI

def scene_bars_chart(c: Scene, items):
    """Biểu đồ cột mọc dần + đường xu hướng, nhãn dưới trục."""
    n = len(items)
    base = c.h * 0.84
    axis = c.box("BarsAxis", c.w * 0.07, base, c.w * 0.86, 4, c.t["border"], shape=MSO_SHAPE_RECTANGLE)
    c.hub.append(axis)
    slot = c.w * 0.86 / max(n, 1)
    for i, it in enumerate(items):
        frac = _pct(it.get("metric", ""), 0.45 + 0.16 * i)
        bh = c.h * 0.42 * frac + c.h * 0.08
        x = c.w * 0.07 + slot * i + slot * 0.22
        bar = c.box(f"Bar_{i+1}", x, base - bh, slot * 0.56, bh, c.accent(i), shape=MSO_SHAPE_RECTANGLE)
        val = c.text(f"BarVal_{i+1}", x - slot * 0.1, base - bh - c.h * 0.09, slot * 0.76,
                     c.h * 0.08, str(it.get("metric", "")), 24, c.accent(i), bold=True, align=2)
        lbl = c.text(f"BarLbl_{i+1}", c.w * 0.07 + slot * i, base + 10, slot, c.h * 0.12,
                     f"{it.get('heading','')}\n{it.get('body','')}", 12, c.t["body"], align=2)
        c.cards.append(bar)
        c.bars.append([val, lbl])


def scene_donut_rings(c: Scene, items):
    """Vòng tròn tiến độ donut, số liệu ở tâm vòng."""
    n = len(items)
    slot = c.w * 0.9 / max(n, 1)
    d = min(slot * 0.72, c.h * 0.40)
    for i, it in enumerate(items):
        cx = c.w * 0.05 + slot * (i + 0.5)
        ring = c.box(f"Donut_{i+1}", cx - d / 2, c.h * 0.30, d, d, c.accent(i),
                     border=c.t["bg"], bw=3.0, shape=DONUT)
        try:
            ring.Adjustments.Item(1, 0.32)
        except Exception:
            pass
        val = c.text(f"DonutVal_{i+1}", cx - slot * 0.42, c.h * 0.30 + d * 0.36, slot * 0.84,
                     c.h * 0.1, str(it.get("metric", "")), 26, c.t["title"], bold=True, align=2)
        lbl = c.text(f"DonutLbl_{i+1}", cx - slot * 0.46, c.h * 0.30 + d + 14, slot * 0.92,
                     c.h * 0.18, f"{it.get('heading','')}\n{it.get('body','')}", 12.5, c.t["body"], align=2)
        c.cards.append(ring)
        c.bars.append([val, lbl])


def scene_progress_rows(c: Scene, items):
    """Thanh tiến độ ngang dài theo % + nhãn trái."""
    n = len(items)
    row_h = c.h * 0.58 / max(n, 1)
    for i, it in enumerate(items):
        y = c.h * 0.30 + i * row_h
        frac = _pct(it.get("metric", ""), 0.55 + 0.13 * i)
        lbl = c.text(f"ProgLbl_{i+1}", c.w * 0.05, y, c.w * 0.30, row_h * 0.8,
                     f"{it.get('heading','')}\n{it.get('body','')}", 13, c.t["title"], bold=True)
        track = c.box(f"ProgTrack_{i+1}", c.w * 0.38, y + row_h * 0.18, c.w * 0.44, 26,
                      c.t["card_alt"], border=c.t["border"])
        bar = c.box(f"ProgBar_{i+1}", c.w * 0.38, y + row_h * 0.18, c.w * 0.44 * frac, 26, c.accent(i))
        val = c.text(f"ProgVal_{i+1}", c.w * 0.84, y, c.w * 0.12, row_h * 0.7,
                     str(it.get("metric", "")), 24, c.accent(i), bold=True)
        c.cards.append(bar)
        c.bars.append([lbl, track, val])


def scene_photo_cards(c: Scene, items):
    """Thẻ ảnh trên, chữ dưới — như thẻ hiện vật trong mẫu di sản."""
    n = len(items)
    gap = 20.0
    cw = (c.w * 0.9 - gap * (n - 1)) / max(n, 1)
    for i, it in enumerate(items):
        x = c.w * 0.05 + i * (cw + gap)
        y = c.h * (0.29 + (0.035 if i % 2 else 0))
        card = c.box(f"PhotoCard_{i+1}", x, y, cw, c.h * 0.58, c.t["card"],
                     border=c.accent(i), bw=2.0)
        parts = [card]
        if c.hero:
            parts.append(_add_picture_frame(c.s, f"PhotoImg_{i+1}", c.hero, x + 12, y + 12,
                                            cw - 24, c.h * 0.26, border_rgb=c.accent(i), border_weight=1.5))
        parts += c.item_texts(f"Photo_{i+1}", x + 16, y + c.h * 0.31, cw - 32, it, metric_size=24)
        c.cards.append(card)
        c.bars.append(parts[1:])


def scene_magazine(c: Scene, items):
    """Cột chữ tạp chí: số/chữ cái lớn mở đầu, đường kẻ dọc ngăn cột."""
    n = len(items)
    col = c.w * 0.9 / max(n, 1)
    for i, it in enumerate(items):
        x = c.w * 0.05 + col * i
        if i:
            rule = c.box(f"MagRule_{i}", x - 14, c.h * 0.30, 2.5, c.h * 0.56,
                         c.t["border"], shape=MSO_SHAPE_RECTANGLE)
            c.bars.append([rule])
        big = c.text(f"MagBig_{i+1}", x, c.h * 0.29, col - 28, c.h * 0.16,
                     str(it.get("metric", "")), 44, c.accent(i), bold=True, font="Georgia")
        hd = c.text(f"MagHead_{i+1}", x, c.h * 0.47, col - 28, c.h * 0.12,
                    str(it.get("heading", "")), 16, c.t["title"], bold=True, font="Georgia")
        bd = c.text(f"MagBody_{i+1}", x, c.h * 0.60, col - 28, c.h * 0.26,
                    str(it.get("body", "")), 13.5, c.t["body"], font="Georgia")
        c.cards.append(big)
        c.bars.append([hd, bd])


def scene_checklist(c: Scene, items):
    """Danh sách kiểm tra: vòng tròn dấu tích + hàng chữ, ảnh phải."""
    if c.hero:
        c.hub.append(_add_picture_frame(c.s, "!!check_img", c.hero, c.w * 0.72, c.h * 0.28,
                                        c.w * 0.23, c.h * 0.58, border_rgb=c.t["accent"],
                                        border_weight=2.5, shape_type=MSO_SHAPE_OVAL))
    n = len(items)
    row_h = c.h * 0.58 / max(n, 1)
    for i, it in enumerate(items):
        y = c.h * 0.30 + i * row_h
        circ = c.box(f"Check_{i+1}", c.w * 0.06, y + 4, 46, 46, c.accent(i), shape=MSO_SHAPE_OVAL)
        _style_text(circ, "✓", 20, c.t["on_accent"], bold=True, align=2, margin_lr=2, margin_tb=4)
        txt = c.text(f"CheckTxt_{i+1}", c.w * 0.13, y, c.w * 0.55, row_h * 0.9,
                     f"{it.get('metric','')} · {it.get('heading','')}\n{it.get('body','')}",
                     14, c.t["title"], bold=True)
        c.cards.append(circ)
        c.bars.append([txt])


def scene_funnel(c: Scene, items):
    """Phễu chuyển đổi: hình thang hẹp dần, nhãn hai bên."""
    n = len(items)
    layer_h = c.h * 0.56 / max(n, 1)
    for i, it in enumerate(items):
        wdt = c.w * (0.62 - i * 0.11)
        x = c.w * 0.30 - wdt / 2 + c.w * 0.10
        y = c.h * 0.30 + i * layer_h
        layer = c.box(f"Funnel_{i+1}", x, y, wdt, layer_h - 10, c.accent(i), shape=TRAPEZOID)
        _style_text(layer, str(it.get("metric", "")), 20, c.t["on_accent"], bold=True, align=2)
        lbl = c.text(f"FunnelLbl_{i+1}", c.w * 0.68, y, c.w * 0.28, layer_h,
                     f"{it.get('heading','')}\n{it.get('body','')}", 13, c.t["title"], bold=True)
        c.cards.append(layer)
        c.bars.append([lbl])


def scene_pyramid(c: Scene, items):
    """Kim tự tháp tầng: đáy rộng, đỉnh hẹp, chú thích phải."""
    n = len(items)
    layer_h = c.h * 0.56 / max(n, 1)
    for i, it in enumerate(items):
        # i=0 là đỉnh
        wdt = c.w * (0.24 + i * 0.15)
        x = c.w * 0.34 - wdt / 2
        y = c.h * 0.29 + i * layer_h
        layer = c.box(f"Pyr_{i+1}", x, y, wdt, layer_h - 9, c.accent(i), shape=TRAPEZOID)
        _style_text(layer, str(it.get("metric", "")), 18, c.t["on_accent"], bold=True, align=2)
        lbl = c.text(f"PyrLbl_{i+1}", c.w * 0.66, y, c.w * 0.30, layer_h,
                     f"{it.get('heading','')}\n{it.get('body','')}", 13, c.t["title"], bold=True)
        c.cards.append(layer)
        c.bars.append([lbl])


def scene_podium(c: Scene, items):
    """Bục vinh danh 3 bậc, hạng nhất ở giữa cao nhất."""
    order = [1, 0, 2] if len(items) >= 3 else list(range(len(items)))
    heights = [0.34, 0.48, 0.26]
    slot = c.w * 0.9 / 3
    for pos, idx in enumerate(order[:3]):
        if idx >= len(items):
            continue
        it = items[idx]
        x = c.w * 0.05 + slot * pos + slot * 0.14
        base = c.h * 0.88
        ph = c.h * heights[pos]
        block = c.box(f"Podium_{pos+1}", x, base - ph, slot * 0.72, ph,
                      c.accent(idx), shape=MSO_SHAPE_RECTANGLE)
        _style_text(block, str(it.get("metric", "")), 30, c.t["on_accent"], bold=True, align=2)
        lbl = c.text(f"PodiumLbl_{pos+1}", c.w * 0.05 + slot * pos, base - ph - c.h * 0.17,
                     slot, c.h * 0.15, f"{it.get('heading','')}\n{it.get('body','')}",
                     13, c.t["title"], bold=True, align=2)
        c.cards.append(block)
        c.bars.append([lbl])


def scene_stat_bands(c: Scene, items):
    """Dải số liệu toàn chiều ngang, số khổng lồ bên trái."""
    n = len(items)
    band_h = c.h * 0.58 / max(n, 1)
    for i, it in enumerate(items):
        y = c.h * 0.29 + i * band_h
        band = c.box(f"Band_{i+1}", c.w * 0.05, y, c.w * 0.9, band_h - 14,
                     c.t["card"] if i % 2 == 0 else c.t["card_alt"],
                     border=c.accent(i), bw=1.5, shape=PARALLELOGRAM)
        val = c.text(f"BandVal_{i+1}", c.w * 0.09, y + band_h * 0.12, c.w * 0.26, band_h * 0.7,
                     str(it.get("metric", "")), 36, c.accent(i), bold=True)
        txt = c.text(f"BandTxt_{i+1}", c.w * 0.38, y + band_h * 0.14, c.w * 0.52, band_h * 0.75,
                     f"{it.get('heading','')}\n{it.get('body','')}", 14, c.t["title"], bold=True)
        c.cards.append(band)
        c.bars.append([val, txt])


def scene_gallery(c: Scene, items):
    """Ảnh lớn bên trái, danh sách ý bên phải có số thứ tự tròn."""
    if c.hero:
        c.hub.append(_add_picture_frame(c.s, "!!gallery_img", c.hero, c.w * 0.05, c.h * 0.28,
                                        c.w * 0.42, c.h * 0.60, border_rgb=c.t["accent"], border_weight=3.0))
    n = len(items)
    row_h = c.h * 0.60 / max(n, 1)
    for i, it in enumerate(items):
        y = c.h * 0.29 + i * row_h
        node = c.box(f"GalNode_{i+1}", c.w * 0.52, y + 6, 52, 52, c.accent(i), shape=HEXAGON)
        _style_text(node, str(it.get("metric", i + 1))[:4], 13, c.t["on_accent"], bold=True,
                    align=2, margin_lr=2, margin_tb=8)
        txt = c.text(f"GalTxt_{i+1}", c.w * 0.60, y, c.w * 0.36, row_h * 0.92,
                     f"{it.get('heading','')}\n{it.get('body','')}", 13.5, c.t["title"], bold=True)
        c.cards.append(node)
        c.bars.append([txt])


def scene_quote(c: Scene, items):
    """Trích dẫn lớn căn giữa, các ý nhỏ xếp hàng dưới."""
    mark = c.text("QuoteMark", c.w * 0.42, c.h * 0.24, c.w * 0.16, c.h * 0.18,
                  "“", 90, c.t["accent"], bold=True, align=2, font="Georgia")
    c.hub.append(mark)
    first = items[0] if items else {}
    main = c.text("QuoteMain", c.w * 0.14, c.h * 0.42, c.w * 0.72, c.h * 0.18,
                  f"{first.get('heading','')}\n{first.get('body','')}", 20,
                  c.t["title"], bold=True, align=2, font="Georgia")
    c.cards.append(main)
    rest = items[1:] or items
    slot = c.w * 0.9 / max(len(rest), 1)
    for i, it in enumerate(rest):
        x = c.w * 0.05 + slot * i
        chip = c.box(f"QuoteChip_{i+1}", x + 10, c.h * 0.68, slot - 20, c.h * 0.20,
                     c.t["card"], border=c.accent(i), bw=1.5)
        txt = c.text(f"QuoteTxt_{i+1}", x + 24, c.h * 0.71, slot - 48, c.h * 0.15,
                     f"{it.get('metric','')} · {it.get('heading','')}\n{it.get('body','')}",
                     12.5, c.t["body"], align=2)
        c.cards.append(chip)
        c.bars.append([txt])


def scene_table(c: Scene, items):
    """Bảng dữ liệu: hàng tiêu đề + hàng xen kẽ màu."""
    cols = [(0.05, 0.20), (0.26, 0.30), (0.57, 0.38)]
    head = c.box("TableHead", c.w * 0.05, c.h * 0.29, c.w * 0.9, c.h * 0.09,
                 c.t["accent"], shape=MSO_SHAPE_RECTANGLE)
    _style_text(head, "   CHỈ SỐ                    HẠNG MỤC                              MÔ TẢ",
                13, c.t["on_accent"], bold=True, align=1)
    c.hub.append(head)
    n = len(items)
    row_h = c.h * 0.47 / max(n, 1)
    for i, it in enumerate(items):
        y = c.h * 0.39 + i * row_h
        row = c.box(f"TableRow_{i+1}", c.w * 0.05, y, c.w * 0.9, row_h - 8,
                    c.t["card"] if i % 2 == 0 else c.t["card_alt"],
                    border=c.t["border"], bw=1.0, shape=MSO_SHAPE_RECTANGLE)
        cells = [str(it.get("metric", "")), str(it.get("heading", "")), str(it.get("body", ""))]
        parts = []
        for j, (cx, cw) in enumerate(cols):
            parts.append(c.text(f"TableCell_{i+1}_{j+1}", c.w * cx + 12, y + row_h * 0.16,
                                c.w * cw - 20, row_h * 0.7, cells[j],
                                20 if j == 0 else 13.5,
                                c.accent(i) if j == 0 else c.t["title"], bold=(j < 2)))
        c.cards.append(row)
        c.bars.append(parts)


# ---------------------------------------------------------------- scenes lưới 4

def scene_cycle(c: Scene, items):
    """Chu trình quỹ đạo: 4 nút quanh vòng tròn trung tâm."""
    cx, cy, r = c.w * 0.5, c.h * 0.58, c.h * 0.27
    ring = c.box("!!cycle_ring", cx - r, cy - r, r * 2, r * 2, None,
                 border=c.t["accent"], bw=4.0, shape=MSO_SHAPE_OVAL)
    c.hub.append(ring)
    if c.hero:
        c.hub.append(_add_picture_frame(c.s, "!!cycle_img", c.hero, cx - r * 0.52, cy - r * 0.52,
                                        r * 1.04, r * 1.04, border_rgb=c.t["accent"],
                                        border_weight=2.5, shape_type=MSO_SHAPE_OVAL))
    for i, it in enumerate(items[:4]):
        ang = math.radians(-90 + i * 90)
        nx, ny = cx + math.cos(ang) * r, cy + math.sin(ang) * r
        node = c.box(f"CycleNode_{i+1}", nx - 38, ny - 38, 76, 76, c.accent(i),
                     border=c.t["bg"], bw=3.0, shape=MSO_SHAPE_OVAL)
        _style_text(node, str(it.get("metric", i + 1))[:4], 15, c.t["on_accent"], bold=True,
                    align=2, margin_lr=2, margin_tb=12)
        lx = nx + (60 if math.cos(ang) > 0.3 else -c.w * 0.30 - 60 if math.cos(ang) < -0.3 else -c.w * 0.15)
        ly = ny + (44 if math.sin(ang) > 0.3 else -c.h * 0.16 if math.sin(ang) < -0.3 else -c.h * 0.06)
        lbl = c.text(f"CycleLbl_{i+1}", lx, ly, c.w * 0.30, c.h * 0.15,
                     f"{it.get('heading','')}\n{it.get('body','')}", 12.5, c.t["title"], bold=True,
                     align=2 if abs(math.cos(ang)) <= 0.3 else 1)
        c.cards.append(node)
        c.bars.append([lbl])


def scene_swot(c: Scene, items):
    """Ma trận 4 ô chạm nhau, nhãn trung tâm."""
    rects = [(0.05, 0.28), (0.505, 0.28), (0.05, 0.585), (0.505, 0.585)]
    for i, it in enumerate(items[:4]):
        x, y = rects[i]
        cell = c.box(f"Swot_{i+1}", c.w * x, c.h * y, c.w * 0.445, c.h * 0.295,
                     c.t["card"] if i % 2 == 0 else c.t["card_alt"],
                     border=c.accent(i), bw=2.0, shape=MSO_SHAPE_RECTANGLE)
        parts = c.item_texts(f"SwotTxt_{i+1}", c.w * x + 22, c.h * y + 14, c.w * 0.40, it,
                             metric_size=22, head_size=15, body_size=12.5)
        c.cards.append(cell)
        c.bars.append(parts)
    d = 104.0
    center = c.box("!!swot_center", c.w / 2 - d / 2, c.h * 0.575 - d / 2, d, d,
                   c.t["accent"], border=c.t["bg"], bw=4.0, shape=MSO_SHAPE_OVAL)
    _style_text(center, "★", 34, c.t["on_accent"], bold=True, align=2, margin_lr=2, margin_tb=16)
    c.hub.append(center)


def scene_roadmap(c: Scene, items):
    """Đường lộ trình chéo đi lên, mốc và thẻ so le hai phía đường."""
    pts = [(0.08, 0.82), (0.34, 0.66), (0.60, 0.50), (0.86, 0.34)]
    for i in range(len(pts) - 1):
        x1, y1 = pts[i]
        x2, y2 = pts[i + 1]
        seg = c.box(f"RoadSeg_{i+1}", c.w * x1, c.h * y2, c.w * (x2 - x1), c.h * (y1 - y2),
                    None, border=c.t["accent"], bw=5.0, shape=TRIANGLE)
        try:
            seg.Rotation = 180
        except Exception:
            pass
        c.bars.append([seg])
    for i, it in enumerate(items[:4]):
        x, y = pts[i]
        node = c.box(f"RoadNode_{i+1}", c.w * x - 34, c.h * y - 34, 68, 68, c.accent(i),
                     border=c.t["bg"], bw=3.0, shape=PENTAGON)
        _style_text(node, str(it.get("metric", i + 1))[:4], 14, c.t["on_accent"], bold=True,
                    align=2, margin_lr=2, margin_tb=10)
        above = i % 2 == 0
        card = c.box(f"RoadCard_{i+1}", c.w * x - c.w * 0.105,
                     c.h * y - c.h * 0.24 if above else c.h * y + c.h * 0.07,
                     c.w * 0.21, c.h * 0.16, c.t["card"], border=c.accent(i), bw=1.75)
        txt = c.text(f"RoadTxt_{i+1}", c.w * x - c.w * 0.095,
                     (c.h * y - c.h * 0.225) if above else (c.h * y + c.h * 0.085),
                     c.w * 0.19, c.h * 0.14,
                     f"{it.get('heading','')}\n{it.get('body','')}", 11.5, c.t["title"], bold=True, align=2)
        c.cards.append(node)
        c.bars.append([card, txt])


def scene_answer_rows(c: Scene, items):
    """Đáp án trắc nghiệm dạng hàng ngang lớn A–D, sẵn sàng bấm hiện."""
    n = len(items)
    row_h = c.h * 0.58 / max(n, 1)
    for i, it in enumerate(items):
        y = c.h * 0.29 + i * row_h
        row = c.box(f"Answer_{i+1}", c.w * 0.08, y, c.w * 0.84, row_h - 16,
                    c.t["card"], border=c.accent(i), bw=2.0, shape=PENTAGON)
        badge = c.box(f"AnswerBadge_{i+1}", c.w * 0.11, y + row_h * 0.16, 58, 58,
                      c.accent(i), shape=MSO_SHAPE_OVAL)
        _style_text(badge, str(it.get("metric", chr(65 + i)))[:2], 20, c.t["on_accent"],
                    bold=True, align=2, margin_lr=2, margin_tb=8)
        txt = c.text(f"AnswerTxt_{i+1}", c.w * 0.20, y + row_h * 0.14, c.w * 0.68, row_h * 0.72,
                     f"{it.get('heading','')}\n{it.get('body','')}", 15, c.t["title"], bold=True)
        c.cards.append(row)
        c.bars.append([badge, txt])


def scene_icon_columns(c: Scene, items):
    """Cột biểu tượng: vòng tròn lớn trên, chữ căn giữa dưới, không thẻ hộp."""
    n = len(items)
    slot = c.w * 0.9 / max(n, 1)
    shapes = [MSO_SHAPE_OVAL, HEXAGON, SUN, PENTAGON]
    for i, it in enumerate(items):
        cx = c.w * 0.05 + slot * (i + 0.5)
        d = min(slot * 0.52, c.h * 0.30)
        icon = c.box(f"Icon_{i+1}", cx - d / 2, c.h * 0.30, d, d, c.accent(i),
                     shape=shapes[i % len(shapes)])
        _style_text(icon, str(it.get("metric", ""))[:5], 20, c.t["on_accent"], bold=True,
                    align=2, margin_lr=4, margin_tb=14)
        txt = c.text(f"IconTxt_{i+1}", cx - slot * 0.46, c.h * 0.30 + d + 16, slot * 0.92,
                     c.h * 0.22, f"{it.get('heading','')}\n{it.get('body','')}",
                     13, c.t["title"], bold=True, align=2)
        c.cards.append(icon)
        c.bars.append([txt])


def scene_mosaic(c: Scene, items):
    """Mosaic bất đối xứng: ô ảnh lớn + ô chữ kích thước khác nhau."""
    rects = [(0.05, 0.28, 0.40, 0.60), (0.47, 0.28, 0.48, 0.28),
             (0.47, 0.59, 0.23, 0.29), (0.72, 0.59, 0.23, 0.29)]
    for i, it in enumerate(items[:4]):
        x, y, w, h = rects[i]
        if i == 0 and c.hero:
            pic = _add_picture_frame(c.s, "!!mosaic_img", c.hero, c.w * x, c.h * y, c.w * w, c.h * h,
                                     border_rgb=c.t["accent"], border_weight=3.0)
            cap = c.box("MosaicCap", c.w * x, c.h * (y + h - 0.13), c.w * w, c.h * 0.13,
                        c.t["accent"], shape=MSO_SHAPE_RECTANGLE)
            _style_text(cap, f"{it.get('metric','')} · {it.get('heading','')}", 15,
                        c.t["on_accent"], bold=True, align=2)
            c.cards.append(pic)
            c.bars.append([cap])
        else:
            cell = c.box(f"Mosaic_{i+1}", c.w * x, c.h * y, c.w * w, c.h * h,
                         c.t["card"] if i % 2 else c.t["card_alt"], border=c.accent(i), bw=2.0)
            parts = c.item_texts(f"MosaicTxt_{i+1}", c.w * x + 18, c.h * y + 12, c.w * w - 36, it,
                                 metric_size=24, head_size=14.5, body_size=12)
            c.cards.append(cell)
            c.bars.append(parts)


# ---------------------------------------------------------------- scenes mục lục

def _agenda_items(sections):
    return [{"metric": s.get("num", ""), "heading": s.get("title", ""), "body": s.get("desc", "")}
            for s in sections]


def scene_agenda_fan(c: Scene, sections):
    """Mục lục quạt thẻ: thẻ xoay tỏa như quạt bài."""
    items = _agenda_items(sections)
    n = len(items)
    cw, ch = c.w * 0.24, c.h * 0.52
    for i, it in enumerate(items):
        x = c.w * 0.08 + i * c.w * 0.21
        y = c.h * (0.34 - abs(i - (n - 1) / 2) * 0.035)
        card = c.box(f"FanCard_{i+1}", x, y, cw, ch, c.t["card"], border=c.accent(i), bw=2.25)
        try:
            card.Rotation = (i - (n - 1) / 2) * 5.0
        except Exception:
            pass
        parts = c.item_texts(f"FanTxt_{i+1}", x + 18, y + 22, cw - 36, it,
                             metric_size=30, head_size=15, body_size=12.5)
        c.cards.append(card)
        c.bars.append(parts)


def scene_agenda_ribbon(c: Scene, sections):
    """Mục lục ruy băng chevron xếp dọc lệch dần."""
    items = _agenda_items(sections)
    n = len(items)
    row_h = c.h * 0.58 / max(n, 1)
    for i, it in enumerate(items):
        y = c.h * 0.29 + i * row_h
        x = c.w * (0.06 + i * 0.045)
        rib = c.box(f"Ribbon_{i+1}", x, y, c.w * 0.82, row_h - 18, c.accent(i), shape=CHEVRON)
        txt = c.text(f"RibbonTxt_{i+1}", x + c.w * 0.06, y + row_h * 0.12, c.w * 0.70, row_h * 0.72,
                     f"{it['metric']}  ·  {it['heading']} — {it['body']}",
                     15, c.t["on_accent"], bold=True)
        c.cards.append(rib)
        c.bars.append([txt])


def scene_agenda_big_numbers(c: Scene, sections):
    """Mục lục số khổng lồ mờ nền + hàng chữ biên tập."""
    items = _agenda_items(sections)
    n = len(items)
    row_h = c.h * 0.58 / max(n, 1)
    for i, it in enumerate(items):
        y = c.h * 0.28 + i * row_h
        ghost = c.text(f"AgendaGhost_{i+1}", c.w * 0.04, y - row_h * 0.18, c.w * 0.22, row_h,
                       str(it["metric"]), 54, c.t["card_alt"], bold=True, font="Georgia")
        txt = c.text(f"AgendaTxt_{i+1}", c.w * 0.24, y + row_h * 0.10, c.w * 0.68, row_h * 0.8,
                     f"{it['heading']}\n{it['body']}", 16, c.t["title"], bold=True)
        rule = c.box(f"AgendaRule_{i+1}", c.w * 0.24, y + row_h * 0.86, c.w * 0.68, 2.5,
                     c.accent(i), shape=MSO_SHAPE_RECTANGLE)
        c.cards.append(ghost)
        c.bars.append([txt, rule])


def scene_agenda_split(c: Scene, sections):
    """Mục lục chia đôi: ảnh dọc trái, danh sách phải."""
    if c.hero:
        c.hub.append(_add_picture_frame(c.s, "!!agenda_img", c.hero, 0, c.h * 0.24,
                                        c.w * 0.34, c.h * 0.76, border_rgb=c.t["accent"],
                                        border_weight=0, shape_type=PARALLELOGRAM))
    items = _agenda_items(sections)
    n = len(items)
    row_h = c.h * 0.58 / max(n, 1)
    for i, it in enumerate(items):
        y = c.h * 0.30 + i * row_h
        node = c.box(f"SplitNode_{i+1}", c.w * 0.40, y + 4, 56, 56, c.accent(i), shape=HEXAGON)
        _style_text(node, str(it["metric"])[:4], 14, c.t["on_accent"], bold=True,
                    align=2, margin_lr=2, margin_tb=10)
        txt = c.text(f"SplitTxt_{i+1}", c.w * 0.49, y, c.w * 0.46, row_h * 0.9,
                     f"{it['heading']}\n{it['body']}", 14.5, c.t["title"], bold=True)
        c.cards.append(node)
        c.bars.append([txt])


def scene_agenda_stairs(c: Scene, sections):
    """Mục lục bậc thang đi lên kèm mũi tên đích."""
    items = _agenda_items(sections)
    n = len(items)
    slot = c.w * 0.88 / max(n, 1)
    for i, it in enumerate(items):
        x = c.w * 0.05 + slot * i
        top = c.h * (0.62 - i * 0.11)
        step = c.box(f"Stair_{i+1}", x, top, slot - 14, c.h * 0.88 - top,
                     c.accent(i), shape=MSO_SHAPE_RECTANGLE)
        _style_text(step, str(it["metric"]), 26, c.t["on_accent"], bold=True, align=2)
        txt = c.text(f"StairTxt_{i+1}", x, top - c.h * 0.17, slot - 14, c.h * 0.15,
                     f"{it['heading']}\n{it['body']}", 12.5, c.t["title"], bold=True, align=2)
        c.cards.append(step)
        c.bars.append([txt])


# ---------------------------------------------------------------- so sánh

def scene_compare_table(c: Scene, left, right):
    items = [left, right]
    scene_table(c, items)


def scene_compare_balance(c: Scene, left, right):
    """Cán cân hai phía: cột giữa, đòn ngang, hai đĩa treo."""
    pole = c.box("BalancePole", c.w * 0.495, c.h * 0.34, c.w * 0.01, c.h * 0.46,
                 c.t["accent"], shape=MSO_SHAPE_RECTANGLE)
    beam = c.box("BalanceBeam", c.w * 0.14, c.h * 0.33, c.w * 0.72, 7,
                 c.t["accent"], shape=MSO_SHAPE_RECTANGLE)
    try:
        beam.Rotation = -3.0
    except Exception:
        pass
    c.hub += [pole, beam]
    for i, it in enumerate([left, right]):
        cx = c.w * (0.24 if i == 0 else 0.76)
        y = c.h * (0.52 if i == 0 else 0.44)
        pan = c.box(f"BalancePan_{i+1}", cx - c.w * 0.17, y + c.h * 0.20, c.w * 0.34, c.h * 0.07,
                    c.accent(i), shape=TRAPEZOID)
        card = c.box(f"BalanceCard_{i+1}", cx - c.w * 0.16, y - c.h * 0.10, c.w * 0.32, c.h * 0.30,
                     c.t["card"], border=c.accent(i), bw=2.0)
        parts = c.item_texts(f"BalanceTxt_{i+1}", cx - c.w * 0.14, y - c.h * 0.07, c.w * 0.28, it,
                             metric_size=17, head_size=15, body_size=12.5)
        c.cards.append(card)
        c.bars.append([pan] + parts)


def scene_compare_slider(c: Scene, left, right):
    """Trước/sau: ảnh giữa, hai cột chữ hai phía, thanh trượt Morph."""
    if c.hero:
        c.hub.append(_add_picture_frame(c.s, "!!slider_img", c.hero, c.w * 0.38, c.h * 0.28,
                                        c.w * 0.24, c.h * 0.60, border_rgb=c.t["accent"], border_weight=3.0))
    slider = c.box("!!compare_slider", c.w * 0.495, c.h * 0.26, 7, c.h * 0.64,
                   c.t["accent"], shape=MSO_SHAPE_RECTANGLE)
    knob = c.box("!!slider_knob", c.w * 0.5 - 30, c.h * 0.55, 60, 60, c.t["accent"],
                 border=c.t["bg"], bw=3.0, shape=MSO_SHAPE_OVAL)
    _style_text(knob, "◂▸", 16, c.t["on_accent"], bold=True, align=2, margin_lr=2, margin_tb=10)
    c.hub += [slider, knob]
    for i, it in enumerate([left, right]):
        x = c.w * (0.05 if i == 0 else 0.66)
        parts = c.item_texts(f"SliderTxt_{i+1}", x, c.h * 0.32, c.w * 0.29, it,
                             metric_size=19, head_size=16, body_size=13.5)
        c.cards.append(parts[0])
        c.bars.append(parts[1:])


KPI_SCENES = {
    "bars_chart": scene_bars_chart,
    "donut_rings": scene_donut_rings,
    "progress_rows": scene_progress_rows,
    "photo_cards": scene_photo_cards,
    "magazine": scene_magazine,
    "checklist": scene_checklist,
    "funnel": scene_funnel,
    "pyramid": scene_pyramid,
    "podium": scene_podium,
    "stat_bands": scene_stat_bands,
    "gallery": scene_gallery,
    "quote": scene_quote,
    "table": scene_table,
}

GRID_SCENES = {
    "cycle": scene_cycle,
    "swot": scene_swot,
    "roadmap": scene_roadmap,
    "answer_rows": scene_answer_rows,
    "icon_columns": scene_icon_columns,
    "mosaic": scene_mosaic,
    "photo_cards": scene_photo_cards,
    "checklist": scene_checklist,
    "gallery": scene_gallery,
    "magazine": scene_magazine,
}

AGENDA_SCENES = {
    "fan": scene_agenda_fan,
    "ribbon": scene_agenda_ribbon,
    "big_numbers": scene_agenda_big_numbers,
    "split": scene_agenda_split,
    "stairs": scene_agenda_stairs,
}

COMPARE_SCENES = {
    "table": scene_compare_table,
    "balance": scene_compare_balance,
    "slider": scene_compare_slider,
}

# Tổ hợp scene riêng cho từng họ bố cục: (mục lục, số liệu, lưới 4, so sánh)
# "timeline"/"stepped"/"rows" mục lục và "versus" so sánh do deck_composer dựng.
FAMILY_SCENES: Dict[str, Dict[str, str]] = {
    "stage_symmetry": {"agenda": "ribbon", "kpi": "podium", "grid": "swot", "compare": "balance"},
    "editorial_column": {"agenda": "big_numbers", "kpi": "magazine", "grid": "cycle", "compare": "slider"},
    "dashboard_bars": {"agenda": "split", "kpi": "bars_chart", "grid": "icon_columns", "compare": "table"},
    "playful_scatter": {"agenda": "fan", "kpi": "photo_cards", "grid": "answer_rows", "compare": "versus"},
    "wheel_orbit": {"agenda": "fan", "kpi": "donut_rings", "grid": "cycle", "compare": "balance"},
    "focus_zoom": {"agenda": "timeline", "kpi": "gallery", "grid": "mosaic", "compare": "slider"},
    "step_journey": {"agenda": "timeline", "kpi": "checklist", "grid": "roadmap", "compare": "table"},
    "scroll_column": {"agenda": "split", "kpi": "photo_cards", "grid": "gallery", "compare": "slider"},
    "museum_frames": {"agenda": "big_numbers", "kpi": "quote", "grid": "magazine", "compare": "balance"},
    "isometric_cubes": {"agenda": "stairs", "kpi": "stat_bands", "grid": "icon_columns", "compare": "table"},
    "diagonal_rocket": {"agenda": "stairs", "kpi": "funnel", "grid": "roadmap", "compare": "versus"},
    "finance_columns": {"agenda": "split", "kpi": "table", "grid": "swot", "compare": "table"},
    "bell_stage": {"agenda": "fan", "kpi": "podium", "grid": "answer_rows", "compare": "versus"},
    "quote_lotus": {"agenda": "big_numbers", "kpi": "quote", "grid": "photo_cards", "compare": "slider"},
    "timeline_drum": {"agenda": "timeline", "kpi": "gallery", "grid": "roadmap", "compare": "balance"},
    "product_showcase": {"agenda": "split", "kpi": "progress_rows", "grid": "mosaic", "compare": "slider"},
    "mosaic_megaphone": {"agenda": "ribbon", "kpi": "funnel", "grid": "mosaic", "compare": "versus"},
    "fullbleed_nature": {"agenda": "split", "kpi": "donut_rings", "grid": "icon_columns", "compare": "slider"},
    "ribbon_flag": {"agenda": "ribbon", "kpi": "stat_bands", "grid": "checklist", "compare": "balance"},
    "mosaic_portfolio": {"agenda": "fan", "kpi": "progress_rows", "grid": "mosaic", "compare": "versus"},
}
