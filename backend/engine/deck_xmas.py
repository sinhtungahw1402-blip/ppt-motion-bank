"""Bộ game Quiz Giáng Sinh Morph xuyên suốt học từ video thầy gửi.

Luồng trong video: bìa QUIZ GAME Giáng Sinh (Noel + cây thông hai bên) ->
bảng gỗ Thể lệ trò chơi (luật hiện từng dòng) -> kệ quà 10 hộp trên nền tuyết
xanh (chọn hộp) -> câu hỏi nền đỏ, đáp án hiện so le, chọn sai đỏ ✕, chọn
đúng xanh ✓ + Noel ăn mừng -> quay lại kệ quà (hộp đã chọn biến mất) -> câu
tiếp theo -> Merry Christmas khép vòng về bìa. Đối tượng dùng chung !! Morph
giữa từng slide liên tiếp như bộ isometric. Họa tiết vẽ gốc.
"""
from __future__ import annotations

from typing import Any, Callable, Dict, List

from backend.engine.template_composer import (
    MSO_SHAPE_OVAL,
    MSO_SHAPE_RECTANGLE,
    MSO_SHAPE_ROUNDED_RECTANGLE,
    _add_box,
    _add_textbox,
    _apply_plan_to_roles,
    _rgb,
    _set_bg,
    _style_text,
    get_asset_image_path,
)

RED = _rgb(220, 38, 38)
RED_DEEP = _rgb(185, 28, 28)
ORANGE_BG = _rgb(249, 115, 22)
SAND = _rgb(254, 215, 170)
WHITE = _rgb(255, 255, 255)
INK = _rgb(69, 26, 3)
GREEN = _rgb(22, 163, 74)
SKY = _rgb(186, 230, 253)
WOOD = _rgb(217, 180, 140)
YELLOW = _rgb(250, 204, 21)


class Xmas:
    def __init__(self, slide, w, h, prof):
        self.s, self.w, self.h, self.prof = slide, w, h, prof
        self.cards: List[Any] = []
        self.bars: List[List[Any]] = []
        self.hub: List[Any] = []
        self.title = None
        self.divider = None

    def box(self, name, x, y, w, h, fill, border=None, bw=1.5,
            shape=MSO_SHAPE_ROUNDED_RECTANGLE, transparency=None, rotation=None):
        shp = _add_box(self.s, name, x, y, w, h, fill, border_rgb=border,
                       border_weight=bw, shape_type=shape)
        if transparency is not None:
            try:
                shp.Fill.Transparency = transparency
            except Exception:
                pass
        if rotation is not None:
            try:
                shp.Rotation = rotation
            except Exception:
                pass
        return shp

    def text(self, name, x, y, w, h, txt, size, color=INK, bold=True, align=1):
        return _add_textbox(self.s, name, x, y, w, h, txt, size, color, bold=bold, align=align)

    def pic(self, name, filename, x, y, w, h):
        path = get_asset_image_path(filename)
        if not path:
            return self.box(name, x, y, w, h, SAND, border=RED)
        try:
            pic = self.s.Shapes.AddPicture(path, False, True, x, y, w, h)
            pic.Name = name
            return pic
        except Exception:
            return self.box(name, x, y, w, h, SAND, border=RED)

    def red_bg(self):
        _set_bg(self.s, RED)
        self.box("!!bg_panel", 0, 0, self.w, self.h, RED, shape=MSO_SHAPE_RECTANGLE)
        self.box("!!sand", -self.w * 0.05, self.h * 0.84, self.w * 1.1, self.h * 0.24,
                 SAND, shape=MSO_SHAPE_OVAL)
        for i, (x, y) in enumerate([(0.06, 0.08), (0.82, 0.06), (0.45, 0.04)]):
            self.box(f"Cloud_{i+1}", self.w * x, self.h * y, self.w * 0.16, self.h * 0.07,
                     WHITE, shape=43, transparency=0.25)

    def snow_bg(self):
        _set_bg(self.s, SKY)
        self.box("!!bg_panel", 0, 0, self.w, self.h, SKY, shape=MSO_SHAPE_RECTANGLE)
        self.box("!!sand", -self.w * 0.05, self.h * 0.86, self.w * 1.1, self.h * 0.22,
                 WHITE, shape=MSO_SHAPE_OVAL)
        for i in range(8):
            self.text(f"Snow_{i+1}", self.w * (0.08 + i * 0.12), self.h * (0.06 + (i % 3) * 0.09),
                      30, 30, "❄", 16, WHITE, align=2)

    def finish(self, preset_map, click_mode, items_per_click) -> int:
        plan = [
            {"role": "title", "preset_id": self.prof["title"], "delay": 0.0},
            {"role": "divider", "preset_id": self.prof["divider"], "delay": 0.1},
            {"role": "cards", "preset_id": self.prof["cards"], "delay": 0.15, "stagger_delay": 0.18},
            {"role": "hub", "preset_id": self.prof["hub"], "delay": 0.3},
        ]
        return _apply_plan_to_roles(
            self.s,
            {"title": [self.title] if self.title else [],
             "divider": [self.divider] if self.divider else [],
             "cards": self.cards, "_paired_bars": self.bars, "hub": self.hub},
            plan, preset_map, click_mode=click_mode, items_per_click=items_per_click)

    def shelf(self, opened: int):
        """Kệ quà 10 hộp; hộp đã mở biến mất như trong video."""
        self.snow_bg()
        self.pic("!!tree_left", "xmas_tree.png", self.w * 0.01, self.h * 0.30,
                 self.w * 0.11, self.h * 0.52)
        self.pic("!!tree_right", "xmas_tree.png", self.w * 0.88, self.h * 0.30,
                 self.w * 0.11, self.h * 0.52)
        self.title = self.text("!!title_main", self.w * 0.25, self.h * 0.05, self.w * 0.50,
                               self.h * 0.10, "Chọn một hộp quà!", 30, RED_DEEP, align=2)
        colors = [RED, ORANGE_BG, YELLOW, GREEN, _rgb(132, 204, 22),
                  SKY, _rgb(96, 165, 250), _rgb(244, 114, 182), _rgb(168, 85, 247), WHITE]
        idx = 0
        for row in range(2):
            shelf_y = self.h * (0.48 if row == 0 else 0.80)
            bar = self.box(f"!!shelf_{row+1}", self.w * 0.06, shelf_y, self.w * 0.88,
                           self.h * 0.045, _rgb(180, 110, 60), shape=MSO_SHAPE_RECTANGLE)
            self.hub.append(bar)
            for col in range(5):
                idx += 1
                if idx <= opened:
                    continue
                x = self.w * 0.12 + col * self.w * 0.16
                gift = self.box(f"Gift_{idx}", x, shelf_y - self.h * 0.20,
                                self.w * 0.10, self.h * 0.20, colors[idx - 1],
                                border=WHITE, bw=2.0, shape=MSO_SHAPE_RECTANGLE)
                ribbon = self.box(f"GiftRibbon_{idx}", x + self.w * 0.04, shelf_y - self.h * 0.20,
                                  self.w * 0.02, self.h * 0.20, WHITE, shape=MSO_SHAPE_RECTANGLE)
                num = self.text(f"GiftNum_{idx}", x, shelf_y - self.h * 0.14, self.w * 0.10,
                                self.h * 0.08, str(idx), 22, WHITE, align=2)
                self.cards.append(gift)
                self.bars.append([ribbon, num])
        self.divider = self.box("!!glass_panel", self.w * 0.42, self.h * 0.17,
                                self.w * 0.16, 5, RED, shape=MSO_SHAPE_RECTANGLE)

    def question(self, q: str, options: List[str], correct: int = -1, wrong: int = -1):
        self.red_bg()
        self.pic("!!tree_left", "xmas_tree.png", self.w * 0.01, self.h * 0.38,
                 self.w * 0.12, self.h * 0.56)
        self.pic("!!santa", "xmas_santa.png", self.w * 0.86, self.h * 0.46,
                 self.w * 0.12, self.h * 0.48)
        qbox = self.box("!!glass_panel", self.w * 0.16, self.h * 0.08, self.w * 0.68,
                        self.h * 0.20, RED_DEEP, border=WHITE, bw=2.5)
        self.hub.append(qbox)
        self.title = self.text("!!section_title", self.w * 0.19, self.h * 0.11,
                               self.w * 0.62, self.h * 0.15, q, 24, YELLOW, align=2)
        for i, opt in enumerate(options):
            y = self.h * (0.34 + i * 0.145)
            fill = GREEN if i == correct else RED_DEEP if i == wrong else WHITE
            row = self.box(f"Option_{i+1}", self.w * 0.24, y, self.w * 0.52, self.h * 0.115,
                           fill, border=RED_DEEP, bw=1.75)
            self.pic(f"Snowman_{i+1}", "xmas_snowman.png", self.w * 0.26, y + 4,
                     self.w * 0.045, self.h * 0.10)
            txt = self.text(f"OptionTxt_{i+1}", self.w * 0.32, y + self.h * 0.025,
                            self.w * 0.40, self.h * 0.07, opt,
                            16, WHITE if i in (correct, wrong) else INK, align=2)
            mark = ""
            if i == correct:
                mark = "✓"
            elif i == wrong:
                mark = "✕"
            parts = [txt]
            if mark:
                parts.append(self.text(f"OptionMark_{i+1}", self.w * 0.70, y + self.h * 0.02,
                                       self.w * 0.05, self.h * 0.08, mark, 22, WHITE, align=2))
            self.cards.append(row)
            self.bars.append(parts)
        self.divider = self.box("!!title_main", self.w * 0.42, self.h * 0.30,
                                self.w * 0.16, 5, YELLOW, shape=MSO_SHAPE_RECTANGLE)


QUESTIONS = [
    ("TRONG CÂU CHUYỆN, ÔNG GIÀ NOEL CHUI VÀO ĐÂU ĐỂ VÀO NHÀ?",
     ["A. CỬA SỔ", "B. ĐƯỜNG HẦM", "C. ỐNG KHÓI", "D. CỬA NHÀ"], 2, 0),
    ("ÔNG GIÀ NOEL DI CHUYỂN BẰNG XE MÁY?",
     ["A. SAI", "B. ĐÚNG"], 0, 1),
    ("MÀU SẮC TRUYỀN THỐNG CỦA LỄ GIÁNG SINH LÀ GÌ?",
     ["A. VÀNG VÀ ĐEN", "B. XANH DƯƠNG VÀ ĐỎ", "C. TRẮNG VÀ ĐEN", "D. ĐỎ VÀ XANH LÁ CÂY"], 3, -1),
]


def build_xmas_deck(new_slide: Callable, w: float, h: float,
                    meta: Dict[str, str], prof: Dict[str, Any],
                    preset_map, click_mode, items_per_click) -> int:
    total = 0

    def slide() -> Xmas:
        return Xmas(new_slide(), w, h, prof)

    # 1 Bìa QUIZ GAME Giáng Sinh
    c = slide(); c.red_bg()
    c.pic("!!tree_left", "xmas_tree.png", w * 0.03, h * 0.30, w * 0.15, h * 0.62)
    c.pic("!!tree_right", "xmas_tree.png", w * 0.82, h * 0.30, w * 0.15, h * 0.62)
    c.pic("!!santa", "xmas_santa.png", w * 0.16, h * 0.52, w * 0.14, h * 0.44)
    c.pic("!!gift", "xmas_gift.png", w * 0.68, h * 0.62, w * 0.13, h * 0.30)
    c.title = c.text("!!title_main", w * 0.24, h * 0.26, w * 0.52, h * 0.26,
                     "QUIZ GAME\nGiáng Sinh", 48, WHITE, align=2)
    pill = c.box("!!pill_sub", w * 0.36, h * 0.58, w * 0.28, h * 0.09, YELLOW)
    _style_text(pill, meta.get("subtitle", "Bấm để bắt đầu"), 15, RED_DEEP, bold=True, align=2)
    c.cards = [pill]
    c.divider = c.box("!!glass_panel", w * 0.42, h * 0.54, w * 0.16, 5, YELLOW,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 2 Thể lệ trò chơi trên bảng gỗ
    c = slide(); c.red_bg()
    c.pic("!!tree_left", "xmas_tree.png", w * 0.01, h * 0.42, w * 0.11, h * 0.52)
    c.pic("!!santa", "xmas_santa.png", w * 0.87, h * 0.50, w * 0.11, h * 0.44)
    board = c.box("!!glass_panel", w * 0.18, h * 0.16, w * 0.64, h * 0.66, WOOD,
                  border=_rgb(146, 100, 60), bw=3.0, shape=MSO_SHAPE_RECTANGLE)
    c.hub.append(board)
    c.title = c.text("!!title_main", w * 0.24, h * 0.20, w * 0.52, h * 0.12,
                     "Thể lệ trò chơi", 32, RED_DEEP, align=2)
    rules = ["🎀 Đưa ra câu trả lời trong 10s.",
             "🎀 Mỗi câu trả lời đúng sẽ được +1 điểm.",
             "🎀 Mỗi câu trả lời sai sẽ bị -1 điểm.",
             "🎀 Chúc các bạn chơi game vui vẻ."]
    for i, rule in enumerate(rules):
        txt = c.text(f"Rule_{i+1}", w * 0.26, h * (0.36 + i * 0.11), w * 0.50, h * 0.08,
                     rule, 17, INK)
        c.cards.append(txt)
    c.divider = c.box("!!section_title", w * 0.42, h * 0.33, w * 0.16, 5, RED,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # Kệ quà -> câu hỏi -> đáp án, lặp 3 câu như video
    for qi, (q, options, correct, wrong) in enumerate(QUESTIONS):
        c = slide(); c.shelf(opened=qi)
        total += c.finish(preset_map, click_mode, items_per_click)
        c = slide(); c.question(q, options)
        total += c.finish(preset_map, click_mode, items_per_click)
        c = slide(); c.question(q, options, correct=correct, wrong=wrong)
        total += c.finish(preset_map, click_mode, items_per_click)

    # Kệ quà cuối + Merry Christmas khép vòng
    c = slide(); c.shelf(opened=3)
    total += c.finish(preset_map, click_mode, items_per_click)

    c = slide(); c.red_bg()
    c.pic("!!tree_left", "xmas_tree.png", w * 0.03, h * 0.30, w * 0.15, h * 0.62)
    c.pic("!!tree_right", "xmas_tree.png", w * 0.82, h * 0.30, w * 0.15, h * 0.62)
    c.pic("!!santa", "xmas_santa.png", w * 0.16, h * 0.52, w * 0.14, h * 0.44)
    c.pic("!!gift", "xmas_gift.png", w * 0.68, h * 0.62, w * 0.13, h * 0.30)
    c.title = c.text("!!title_main", w * 0.24, h * 0.30, w * 0.52, h * 0.26,
                     "Merry\nCHRISTMAS", 52, WHITE, align=2)
    pill = c.box("!!pill_sub", w * 0.36, h * 0.62, w * 0.28, h * 0.09, YELLOW)
    _style_text(pill, "Cảm ơn các bạn đã chơi!", 14, RED_DEEP, bold=True, align=2)
    c.cards = [pill]
    c.divider = c.box("!!glass_panel", w * 0.42, h * 0.58, w * 0.16, 5, YELLOW,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)
    return total
