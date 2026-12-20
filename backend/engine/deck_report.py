"""Bộ Báo Cáo Biện Pháp vàng Morph xuyên suốt học từ video thầy gửi.

Ngôn ngữ video: bìa vàng đám mây trắng, sách/mũ/cặp dưới đáy; mục lục 5 pill
số xanh/cam xen kẽ + cô giáo phải, chấm số bay lên góc phải thành thanh tiến
trình; mỗi phần pill tiêu đề trái + chấm số còn lại phải; cảnh ruột: hai thẻ,
cán cân 6 nội dung, cây khó khăn 5 nhánh, thẻ biện pháp 1-4 trượt ngang,
chi tiết biện pháp nền vàng, ghim lộ trình, khung viền hai hàng, thẻ ruy băng
4 cột, mũi tên đi lên, cột ảnh, bia mục tiêu; cảm ơn khép vòng về bìa.
Đối tượng !! Morph liên tục như bộ isometric. Họa tiết vẽ gốc.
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

YELLOW = _rgb(251, 191, 36)
YELLOW_DEEP = _rgb(245, 158, 11)
WHITE = _rgb(255, 255, 255)
CREAM = _rgb(255, 251, 235)
INK = _rgb(41, 37, 36)
BODY = _rgb(87, 83, 78)
BLUE = _rgb(37, 99, 235)
ORANGE = _rgb(249, 115, 22)
GREEN = _rgb(22, 163, 74)
PURPLE = _rgb(168, 85, 247)
RED = _rgb(239, 68, 68)
TEAL = _rgb(20, 184, 166)
DOT_COLORS = [BLUE, ORANGE, BLUE, ORANGE, BLUE]
SECTIONS = ["LÝ DO CHỌN ĐỀ TÀI", "MÔ TẢ BIỆN PHÁP", "CÁCH THỨC ÁP DỤNG",
            "TÍNH MỚI VÀ HIỆU QUẢ ÁP DỤNG", "KHẢ NĂNG ÁP DỤNG, KHUYẾN NGHỊ"]


class Report:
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
            return self.box(name, x, y, w, h, CREAM, border=YELLOW_DEEP)
        try:
            pic = self.s.Shapes.AddPicture(path, False, True, x, y, w, h)
            pic.Name = name
            return pic
        except Exception:
            return self.box(name, x, y, w, h, CREAM, border=YELLOW_DEEP)

    def yellow_bg(self):
        _set_bg(self.s, YELLOW)
        self.box("!!bg_panel", 0, 0, self.w, self.h, YELLOW, shape=MSO_SHAPE_RECTANGLE)
        self.box("!!cloud", self.w * 0.04, self.h * 0.06, self.w * 0.92, self.h * 0.88,
                 WHITE, shape=43)
        self.box("LeafL", -self.w * 0.03, self.h * 0.55, self.w * 0.10, self.h * 0.45,
                 GREEN, shape=MSO_SHAPE_OVAL, transparency=0.35, rotation=25)
        self.box("LeafR", self.w * 0.93, self.h * 0.55, self.w * 0.10, self.h * 0.45,
                 GREEN, shape=MSO_SHAPE_OVAL, transparency=0.35, rotation=-25)

    def white_bg(self, frame_color=YELLOW):
        _set_bg(self.s, WHITE)
        self.box("!!bg_panel", 0, 0, self.w, self.h, WHITE, shape=MSO_SHAPE_RECTANGLE)
        self.box("!!cloud", self.w * 0.015, self.h * 0.03, self.w * 0.97, self.h * 0.94,
                 WHITE, border=frame_color, bw=6.0)

    def dots(self, active: int):
        """Chấm số 01-05: chấm đang học nằm trong pill tiêu đề, còn lại góc phải."""
        rest = [i for i in range(5) if i != active]
        for j, i in enumerate(rest):
            x = self.w * 0.72 + j * self.w * 0.065
            dot = self.box(f"!!num0{i+1}", x, self.h * 0.055, 46, 46, DOT_COLORS[i],
                           shape=MSO_SHAPE_OVAL)
            self.text(f"DotNum_{i+1}", x, self.h * 0.055 + 9, 46, 30, f"0{i+1}", 14, WHITE, align=2)

    def header(self, active: int, frame_color=YELLOW):
        self.white_bg(frame_color)
        pill = self.box("!!header_bar", self.w * 0.04, self.h * 0.045, self.w * 0.52,
                        self.h * 0.10, WHITE, border=_rgb(226, 232, 240), bw=1.5)
        self.hub.append(pill)
        dot = self.box(f"!!num0{active+1}", self.w * 0.055, self.h * 0.055, 46, 46,
                       DOT_COLORS[active], shape=MSO_SHAPE_OVAL)
        self.text("ActiveNum", self.w * 0.055, self.h * 0.055 + 9, 46, 30,
                  f"0{active+1}", 14, WHITE, align=2)
        self.title = self.text("!!section_title", self.w * 0.12, self.h * 0.07,
                               self.w * 0.42, self.h * 0.07, SECTIONS[active], 19, INK)
        self.dots(active)
        self.divider = self.box("!!glass_panel", self.w * 0.08, self.h * 0.17,
                                self.w * 0.18, 5, YELLOW_DEEP, shape=MSO_SHAPE_RECTANGLE)

    def card(self, prefix, x, y, w, h, heading, body, head_color=BLUE):
        card = self.box(f"{prefix}Card", x, y, w, h, WHITE, border=_rgb(226, 232, 240), bw=1.5)
        head = self.box(f"{prefix}Head", x + w * 0.22, y + 12, w * 0.56, self.h * 0.07, head_color)
        _style_text(head, heading, 13, WHITE, bold=True, align=2)
        txt = self.text(f"{prefix}Body", x + 16, y + self.h * 0.11, w - 32, h - self.h * 0.14,
                        body, 12, BODY, bold=False, align=2)
        self.cards.append(card)
        self.bars.append([head, txt])
        return card

    def finish(self, preset_map, click_mode, items_per_click) -> int:
        plan = [
            {"role": "title", "preset_id": self.prof["title"], "delay": 0.0},
            {"role": "divider", "preset_id": self.prof["divider"], "delay": 0.1},
            {"role": "cards", "preset_id": self.prof["cards"], "delay": 0.15, "stagger_delay": 0.16},
            {"role": "hub", "preset_id": self.prof["hub"], "delay": 0.3},
        ]
        return _apply_plan_to_roles(
            self.s,
            {"title": [self.title] if self.title else [],
             "divider": [self.divider] if self.divider else [],
             "cards": self.cards, "_paired_bars": self.bars, "hub": self.hub},
            plan, preset_map, click_mode=click_mode, items_per_click=items_per_click)


def build_report_deck(new_slide: Callable, w: float, h: float,
                      meta: Dict[str, str], prof: Dict[str, Any],
                      preset_map, click_mode, items_per_click) -> int:
    total = 0

    def slide() -> Report:
        return Report(new_slide(), w, h, prof)

    # 1 Bìa vàng đám mây trắng
    c = slide(); c.yellow_bg()
    c.text("CoverOrg", w * 0.30, h * 0.13, w * 0.40, h * 0.10,
           "ỦY BAN NHÂN DÂN XÃ ...\nTRƯỜNG ...", 13, ORANGE, align=2)
    pill = c.box("!!pill_sub", w * 0.34, h * 0.26, w * 0.32, h * 0.09, ORANGE)
    _style_text(pill, "BÁO CÁO BIỆN PHÁP", 17, WHITE, bold=True, align=2)
    c.title = c.text("!!title_main", w * 0.16, h * 0.38, w * 0.68, h * 0.20,
                     meta.get("deck_title", "BIỆN PHÁP SỬ DỤNG MỘT SỐ PHƯƠNG PHÁP DẠY HỌC "
                              "THEO ĐỊNH HƯỚNG PHÁT TRIỂN NĂNG LỰC"), 26, _rgb(147, 51, 234), align=2)
    author = c.box("CoverAuthor", w * 0.24, h * 0.62, w * 0.52, h * 0.08, ORANGE)
    _style_text(author, meta.get("author", "GIÁO VIÊN: ...    ·    ĐƠN VỊ: ..."),
                13, WHITE, bold=True, align=2)
    c.pic("!!school_items", "school_items.png", w * 0.06, h * 0.72, w * 0.88, h * 0.26)
    c.cards = [pill, author]
    c.divider = c.box("!!glass_panel", w * 0.42, h * 0.60, w * 0.16, 5, YELLOW_DEEP,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 2 Mục lục 5 pill + cô giáo
    c = slide(); c.white_bg()
    c.box("AgendaSun", w * 0.74, -h * 0.28, w * 0.42, h * 0.62, YELLOW, shape=MSO_SHAPE_OVAL)
    ribbon = c.box("AgendaRibbon", w * 0.72, h * 0.10, w * 0.30, h * 0.06, INK,
                   shape=MSO_SHAPE_RECTANGLE, rotation=18)
    _style_text(ribbon, ">>> BÁO CÁO BIỆN PHÁP >>>", 11, WHITE, bold=True, align=2)
    c.pic("!!teacher", "teacher_girl.png", w * 0.76, h * 0.30, w * 0.18, h * 0.62)
    c.title = c.text("!!title_main", w * 0.08, h * 0.06, w * 0.40, h * 0.08,
                     "NỘI DUNG BÁO CÁO", 22, ORANGE)
    for i, sec in enumerate(SECTIONS):
        y = h * (0.20 + i * 0.145)
        pill = c.box(f"AgendaPill_{i+1}", w * 0.06, y, w * 0.60, h * 0.115, WHITE,
                     border=_rgb(226, 232, 240), bw=1.5)
        dot = c.box(f"!!num0{i+1}", w * 0.08, y + h * 0.02, 46, 46, DOT_COLORS[i],
                    shape=MSO_SHAPE_OVAL)
        num = c.text(f"AgendaNum_{i+1}", w * 0.08, y + h * 0.02 + 9, 46, 30,
                     f"0{i+1}", 14, WHITE, align=2)
        txt = c.text(f"AgendaTxt_{i+1}", w * 0.15, y + h * 0.035, w * 0.48, h * 0.07, sec, 16, INK)
        c.cards.append(pill)
        c.bars.append([dot, num, txt])
    c.divider = c.box("!!glass_panel", w * 0.08, h * 0.15, w * 0.18, 5, YELLOW_DEEP,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 3 Phần 01 hai thẻ
    c = slide(); c.header(0)
    c.card("Reason1", w * 0.08, h * 0.30, w * 0.38, h * 0.52, "NHẬP NỘI DUNG",
           "Nhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung.", BLUE)
    c.card("Reason2", w * 0.54, h * 0.30, w * 0.38, h * 0.52, "NHẬP NỘI DUNG",
           "Nhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung.", ORANGE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 4 Thuận lợi cán cân 6 nội dung
    c = slide(); c.header(0, frame_color=ORANGE)
    beam = c.box("ScaleBeam", w * 0.34, h * 0.62, w * 0.32, 8, RED,
                 shape=MSO_SHAPE_RECTANGLE, rotation=-4)
    c.hub.append(beam)
    pencil = c.box("ScalePencil", w * 0.485, h * 0.26, 16, h * 0.34, YELLOW_DEEP,
                   shape=MSO_SHAPE_RECTANGLE)
    c.bars.append([pencil])
    tag = c.box("ScaleTag", w * 0.40, h * 0.72, w * 0.20, h * 0.09, ORANGE)
    _style_text(tag, "THUẬN LỢI", 16, WHITE, bold=True, align=2)
    c.cards.append(tag)
    colors = [RED, BLUE, GREEN, ORANGE, RED, BLUE]
    for i in range(6):
        left = i < 3
        x = w * 0.08 if left else w * 0.72
        y = h * (0.30 + (i % 3) * 0.20)
        num = c.text(f"AdvNum_{i+1}", x, y, w * 0.05, h * 0.09, str(i + 1), 30, colors[i], align=2)
        txt = c.text(f"AdvTxt_{i+1}", x + w * 0.055, y + 4, w * 0.16, h * 0.14,
                     f"NỘI DUNG {i+1}\nNhập nội dung, nhập nội dung.", 12, BODY, bold=False)
        c.cards.append(num)
        c.bars.append([txt])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 5 Khó khăn cây 5 nhánh
    c = slide(); c.header(0, frame_color=ORANGE)
    banner = c.box("DiffBanner", w * 0.28, h * 0.22, w * 0.44, h * 0.10, YELLOW)
    _style_text(banner, "KHÓ KHĂN", 19, WHITE, bold=True, align=2)
    c.hub.append(banner)
    trunk = c.box("DiffTrunk", w * 0.08, h * 0.44, w * 0.84, 4, _rgb(203, 213, 225),
                  shape=MSO_SHAPE_RECTANGLE)
    c.bars.append([trunk])
    for i in range(5):
        x = w * 0.07 + i * w * 0.18
        icon = c.box(f"DiffIcon_{i+1}", x + w * 0.05, h * 0.50, 44, 44,
                     [BLUE, ORANGE, BLUE, ORANGE, SKY := _rgb(56, 189, 248)][i])
        _style_text(icon, "▦", 16, WHITE, bold=True, align=2, margin_lr=2, margin_tb=8)
        txt = c.text(f"DiffTxt_{i+1}", x, h * 0.60, w * 0.15, h * 0.24,
                     "NỘI DUNG\nNhập nội dung, nhập nội dung, nhập nội dung.", 12,
                     BODY, bold=False, align=2)
        c.cards.append(icon)
        c.bars.append([txt])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 6 Mô tả biện pháp 4 thẻ trượt
    c = slide(); c.header(1)
    c.pic("!!teacher", "teacher_girl.png", w * 0.88, h * 0.62, w * 0.10, h * 0.34)
    head_colors = [ORANGE, BLUE, GREEN, PURPLE]
    for i in range(4):
        x = w * 0.06 + i * w * 0.22
        card = c.box(f"MeasureCard_{i+1}", x, h * 0.30, w * 0.19, h * 0.52, CREAM,
                     border=_rgb(226, 232, 240), bw=1.5, shape=MSO_SHAPE_RECTANGLE)
        head = c.box(f"MeasureHead_{i+1}", x, h * 0.30, w * 0.13, h * 0.08, head_colors[i],
                     shape=MSO_SHAPE_RECTANGLE)
        _style_text(head, f"Biện pháp {i+1}", 13, WHITE, bold=True, align=2)
        txt = c.text(f"MeasureTxt_{i+1}", x + 12, h * 0.43, w * 0.19 - 24, h * 0.24,
                     "Nhập nội dung, nhập nội dung, nhập nội dung.", 12, BODY, bold=False)
        foot = c.box(f"MeasureFoot_{i+1}", x, h * 0.79, w * 0.19, 6, head_colors[i],
                     shape=MSO_SHAPE_RECTANGLE)
        c.cards.append(card)
        c.bars.append([head, txt, foot])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 7 Chi tiết biện pháp nền vàng
    c = slide(); c.yellow_bg()
    pill = c.box("!!header_bar", w * 0.04, h * 0.045, w * 0.44, h * 0.10, WHITE)
    c.hub.append(pill)
    dot = c.box("!!num02", w * 0.055, h * 0.055, 46, 46, ORANGE, shape=MSO_SHAPE_OVAL)
    c.text("ActiveNum", w * 0.055, h * 0.055 + 9, 46, 30, "02", 14, WHITE, align=2)
    c.title = c.text("!!section_title", w * 0.12, h * 0.07, w * 0.34, h * 0.07,
                     SECTIONS[1], 19, INK)
    c.dots(1)
    panel = c.box("!!glass_panel", w * 0.18, h * 0.30, w * 0.64, h * 0.48, WHITE,
                  border=TEAL, bw=2.0)
    txt = c.text("MeasureDetail", w * 0.24, h * 0.40, w * 0.52, h * 0.30,
                 "Nhập nội dung chi tiết của biện pháp, nhập nội dung, nhập nội dung, "
                 "nhập nội dung, nhập nội dung.", 16, BODY, bold=False, align=2)
    c.cards = [panel]
    c.bars = [[txt]]
    c.divider = c.box("DetailLine", w * 0.42, h * 0.22, w * 0.16, 5, ORANGE,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 8 Cách thức ghim lộ trình
    c = slide(); c.header(2)
    pin_colors = [ORANGE, YELLOW_DEEP, GREEN, BLUE]
    for i in range(4):
        x = w * 0.07 + i * w * 0.23
        base = c.box(f"PinBase_{i+1}", x, h * 0.58, w * 0.20, h * 0.09, pin_colors[i],
                     shape=52)
        pin = c.box(f"Pin_{i+1}", x + w * 0.055, h * 0.30, 84, 84, pin_colors[i],
                    shape=MSO_SHAPE_OVAL)
        _style_text(pin, str(i + 1), 26, WHITE, bold=True, align=2, margin_lr=2, margin_tb=22)
        txt = c.text(f"PinTxt_{i+1}", x, h * 0.71, w * 0.20, h * 0.18,
                     f"NỘI DUNG {i+1}\nNhập nội dung, nhập nội dung.", 12, BODY,
                     bold=False, align=2)
        c.cards.append(pin)
        c.bars.append([base, txt])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 9 Cách thức khung viền hai hàng
    c = slide(); c.header(2, frame_color=ORANGE)
    for i in range(2):
        y = h * (0.30 + i * 0.28)
        row = c.box(f"ApplyRow_{i+1}", w * 0.10, y, w * 0.80, h * 0.22, WHITE,
                    border=_rgb(217, 180, 140), bw=1.75, shape=MSO_SHAPE_RECTANGLE)
        icon = c.box(f"ApplyIcon_{i+1}", w * 0.14, y + h * 0.04, 76, 76, YELLOW_DEEP,
                     shape=MSO_SHAPE_OVAL)
        _style_text(icon, "◷" if i else "AI", 18, WHITE, bold=True, align=2,
                    margin_lr=2, margin_tb=20)
        txt = c.text(f"ApplyTxt_{i+1}", w * 0.26, y + h * 0.035, w * 0.58, h * 0.16,
                     "Nhập nội dung\nNhập nội dung, nhập nội dung, nhập nội dung, "
                     "nhập nội dung, nhập nội dung.", 13, BODY, bold=False)
        c.cards.append(row)
        c.bars.append([icon, txt])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 10 Tính mới thẻ ruy băng 4 cột
    c = slide(); c.header(3)
    ribbon_colors = [PURPLE, TEAL, RED, _rgb(56, 189, 248)]
    for i in range(4):
        x = w * 0.07 + i * w * 0.225
        card = c.box(f"NewCard_{i+1}", x, h * 0.30, w * 0.19, h * 0.54, WHITE,
                     border=_rgb(226, 232, 240), bw=1.5, shape=MSO_SHAPE_RECTANGLE)
        ribbon = c.box(f"NewRibbon_{i+1}", x - 6, h * 0.30, w * 0.15, h * 0.09, ribbon_colors[i])
        _style_text(ribbon, f"0{i+1}", 17, WHITE, bold=True, align=2)
        txt = c.text(f"NewTxt_{i+1}", x + 12, h * 0.48, w * 0.19 - 24, h * 0.26,
                     f"NỘI DUNG {i+1}\nNhập nội dung, nhập nội dung.", 12, BODY,
                     bold=False, align=2)
        corner = c.box(f"NewCorner_{i+1}", x + w * 0.13, h * 0.76, w * 0.06, h * 0.08,
                       ribbon_colors[i], shape=7, rotation=180)
        c.cards.append(card)
        c.bars.append([ribbon, txt, corner])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 11 Hiệu quả mũi tên đi lên
    c = slide(); c.header(3)
    for i in range(3):
        x = w * 0.12 + i * w * 0.27
        y = h * (0.38 - (0.06 if i == 1 else 0))
        card = c.box(f"EffCard_{i+1}", x, y, w * 0.22, h * 0.34, WHITE,
                     border=_rgb(226, 232, 240), bw=1.5)
        icon = c.box(f"EffIcon_{i+1}", x + w * 0.075, y + 14, 62, 62, ORANGE, shape=MSO_SHAPE_OVAL)
        _style_text(icon, "★", 20, WHITE, bold=True, align=2, margin_lr=2, margin_tb=14)
        txt = c.text(f"EffTxt_{i+1}", x + 12, y + h * 0.15, w * 0.22 - 24, h * 0.16,
                     "NỘI DUNG\nNhập nội dung, nhập nội dung.", 12, BODY, bold=False, align=2)
        arrow = c.box(f"EffArrow_{i+1}", x + w * 0.06, y + h * 0.36, w * 0.10, h * 0.16,
                      _rgb(125, 211, 252), shape=36, transparency=0.25)
        c.cards.append(card)
        c.bars.append([icon, txt, arrow])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 12 Khả năng áp dụng cột ảnh
    c = slide(); c.header(4, frame_color=YELLOW_DEEP)
    for i in range(3):
        x = w * 0.07 + i * w * 0.30
        txt = c.text(f"ApplyColTxt_{i+1}", x, h * 0.28, w * 0.26, h * 0.22,
                     f"Nội dung {i+1}\nNhập nội dung, nhập nội dung, nhập nội dung.",
                     13, BODY, bold=False, align=2)
        frame = c.box(f"ApplyColFrame_{i+1}", x - 4, h * 0.54, w * 0.26 + 8, h * 0.30,
                      WHITE, border=TEAL, bw=2.5)
        pic = c.pic(f"ApplyColPhoto_{i+1}", "deck_teacher.jpg", x, h * 0.545, w * 0.26, h * 0.29)
        c.cards.append(frame)
        c.bars.append([txt, pic])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 13 Khuyến nghị bia mục tiêu
    c = slide(); c.header(4, frame_color=YELLOW_DEEP)
    for r, col in [(150, ORANGE), (112, WHITE), (76, YELLOW_DEEP), (40, RED)]:
        ring = c.box(f"Target_{r}", w * 0.5 - r, h * 0.55 - r, r * 2, r * 2, col,
                     shape=MSO_SHAPE_OVAL)
        c.hub.append(ring)
    for i in range(6):
        left = i % 2 == 0
        x = w * 0.07 if left else w * 0.72
        y = h * (0.30 + (i // 2) * 0.20)
        txt = c.text(f"RecTxt_{i+1}", x, y, w * 0.20, h * 0.14,
                     "NỘI DUNG\nNhập nội dung, nhập nội dung.", 12, BODY, bold=False,
                     align=3 if left else 1)
        c.cards.append(txt)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 14 Cảm ơn khép vòng về bìa
    c = slide(); c.yellow_bg()
    c.text("CoverOrg", w * 0.30, h * 0.13, w * 0.40, h * 0.10,
           "ỦY BAN NHÂN DÂN XÃ ...\nTRƯỜNG ...", 13, ORANGE, align=2)
    c.title = c.text("!!title_main", w * 0.16, h * 0.34, w * 0.68, h * 0.20,
                     "XIN TRÂN THÀNH CẢM ƠN\nQUÝ BAN GIÁM KHẢO", 38, ORANGE, align=2)
    author = c.box("CoverAuthor", w * 0.24, h * 0.60, w * 0.52, h * 0.08, ORANGE)
    _style_text(author, meta.get("author", "GIÁO VIÊN: ...    ·    ĐƠN VỊ: ..."),
                13, WHITE, bold=True, align=2)
    c.pic("!!school_items", "school_items.png", w * 0.06, h * 0.72, w * 0.88, h * 0.26)
    c.cards = [author]
    c.divider = c.box("!!glass_panel", w * 0.42, h * 0.56, w * 0.16, 5, YELLOW_DEEP,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)
    return total
