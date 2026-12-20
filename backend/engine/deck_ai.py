"""Bộ Báo cáo AI khung công nghệ Morph xuyên suốt học từ video thầy gửi.

Video: bìa khung xanh công nghệ, robot góc phải -> Nội dung chính nền xanh
đậm lưới số, đường sóng trắng, 4 khiên Phần 1-4 so le -> slide trắng thanh
bên trái 4 khiên (phần đang học to xanh, còn lại nhỏ) Morph từ mục lục ->
robot trên sách 4 hộp, mục tiêu/ý nghĩa, thuận lợi vòng donut, khó khăn
robot trong ống, bảng lớp 4 thẻ 01-04 + bàn học, nhập nội dung 2 hàng,
robot ngồi bàn laptop, hình ảnh thực tế, đường cong AI 3 nội dung, kết quả
3 thẻ, bóng đèn 4 pill, kết luận quạt 5, cảm ơn vòng trống đồng xanh.
Đối tượng !! Morph liên tục. Họa tiết vẽ gốc.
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

NAVY = _rgb(10, 25, 80)
BLUE = _rgb(2, 132, 199)
BLUE_DEEP = _rgb(3, 105, 161)
CYAN = _rgb(34, 211, 238)
SKY = _rgb(224, 242, 254)
WHITE = _rgb(255, 255, 255)
INK = _rgb(30, 41, 59)
BODY = _rgb(71, 85, 105)
YELLOW = _rgb(250, 204, 21)
ORANGE = _rgb(249, 115, 22)
GREEN = _rgb(22, 163, 74)
PINK = _rgb(219, 39, 119)
PURPLE = _rgb(168, 85, 247)
TEAL = _rgb(20, 184, 166)
RED = _rgb(239, 68, 68)
PARTS = ["LÝ DO CHỌN\nĐỀ TÀI", "NỘI DUNG\nBIỆN PHÁP", "KẾT QUẢ\nBIỆN PHÁP", "KẾT LUẬN\nBIỆN PHÁP"]


class AI:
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
            return self.box(name, x, y, w, h, SKY, border=BLUE)
        try:
            pic = self.s.Shapes.AddPicture(path, False, True, x, y, w, h)
            pic.Name = name
            return pic
        except Exception:
            return self.box(name, x, y, w, h, SKY, border=BLUE)

    def shield(self, i, x, y, w, h, active=False):
        fill = BLUE if active else WHITE
        shp = self.box(f"!!shield{i+1}", x, y, w, h, fill,
                       border=CYAN if active else _rgb(186, 230, 253), bw=2.0, shape=51)
        _style_text(shp, f"PHẦN {i+1}\n{PARTS[i]}", 13 if active else 9,
                    WHITE if active else BLUE_DEEP, bold=True, align=2,
                    margin_lr=8, margin_tb=14)
        return shp

    def sidebar(self, active: int):
        _set_bg(self.s, WHITE)
        self.box("!!bg_panel", 0, 0, self.w, self.h, WHITE, shape=MSO_SHAPE_RECTANGLE)
        self.box("!!side_bar", 0, 0, self.w * 0.115, self.h, WHITE,
                 border=_rgb(186, 230, 253), bw=1.5, shape=MSO_SHAPE_RECTANGLE)
        self.box("!!frame", self.w * 0.125, self.h * 0.03, self.w * 0.865, self.h * 0.94,
                 WHITE, border=BLUE, bw=3.0, shape=MSO_SHAPE_RECTANGLE)
        self.box("WaveBottom", self.w * 0.125, self.h * 0.92, self.w * 0.865, self.h * 0.10,
                 BLUE, shape=43)
        y = self.h * 0.06
        for i in range(4):
            if i == active:
                self.shield(i, self.w * 0.012, y, self.w * 0.09, self.h * 0.26, active=True)
                y += self.h * 0.29
            else:
                self.shield(i, self.w * 0.025, y, self.w * 0.065, self.h * 0.15)
                y += self.h * 0.175
        self.text("PlaneIcon", self.w * 0.03, self.h * 0.90, 60, 40, "✈", 20, BODY, align=2)

    def header_pill(self, title: str, color=BLUE):
        pill = self.box("!!header_bar", self.w * 0.36, self.h * 0.06, self.w * 0.40,
                        self.h * 0.09, color)
        _style_text(pill, title, 17, YELLOW, bold=True, align=2)
        self.hub.append(pill)
        self.title = pill
        self.divider = self.box("!!glass_panel", self.w * 0.50, self.h * 0.17,
                                self.w * 0.12, 5, CYAN, shape=MSO_SHAPE_RECTANGLE)
        return pill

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


def build_ai_deck(new_slide: Callable, w: float, h: float,
                  meta: Dict[str, str], prof: Dict[str, Any],
                  preset_map, click_mode, items_per_click) -> int:
    total = 0

    def slide() -> AI:
        return AI(new_slide(), w, h, prof)

    # 1 Bìa khung công nghệ
    c = slide()
    _set_bg(c.s, NAVY)
    c.box("!!bg_panel", 0, 0, w, h, NAVY, shape=MSO_SHAPE_RECTANGLE)
    for i in range(10):
        c.box(f"Dot_{i+1}", w * (0.05 + i * 0.10), h * 0.04, 7, 7, CYAN,
              shape=MSO_SHAPE_OVAL, transparency=0.4)
    frame = c.box("!!frame", w * 0.05, h * 0.08, w * 0.90, h * 0.84, WHITE,
                  border=CYAN, bw=4.0, shape=MSO_SHAPE_RECTANGLE)
    c.hub.append(frame)
    c.text("CoverOrg", w * 0.25, h * 0.13, w * 0.50, h * 0.12,
           "SỞ GIÁO DỤC VÀ ĐÀO TẠO ...\nHỘI THI GIÁO VIÊN DẠY GIỎI CẤP TỈNH", 13, INK, align=2)
    pill = c.box("!!pill_sub", w * 0.34, h * 0.27, w * 0.32, h * 0.09, BLUE)
    _style_text(pill, "BÁO CÁO BIỆN PHÁP", 17, WHITE, bold=True, align=2)
    c.title = c.text("!!title_main", w * 0.14, h * 0.40, w * 0.72, h * 0.30,
                     meta.get("deck_title", "ỨNG DỤNG TRÍ TUỆ NHÂN TẠO TRONG THIẾT KẾ "
                              "TRÒ CHƠI VÀ HÌNH ẢNH SÁNG TẠO TRONG DẠY HỌC "
                              "GIÚP HỌC SINH HỨNG THÚ HƠN"), 30, BLUE_DEEP, align=2)
    author = c.box("CoverAuthor", w * 0.22, h * 0.76, w * 0.56, h * 0.085, _rgb(15, 23, 42))
    _style_text(author, meta.get("author", "GIÁO VIÊN: ...      ĐƠN VỊ: ..."),
                13, WHITE, bold=True, align=2)
    c.pic("!!teacher", "teacher_girl.png", w * 0.055, h * 0.62, w * 0.09, h * 0.32)
    c.pic("!!robot", "robot_ai.png", w * 0.86, h * 0.60, w * 0.10, h * 0.34)
    c.cards = [pill, author]
    c.divider = c.box("!!glass_panel", w * 0.42, h * 0.72, w * 0.16, 5, CYAN,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 2 Nội dung chính sóng khiên
    c = slide()
    _set_bg(c.s, NAVY)
    c.box("!!bg_panel", 0, 0, w, h, NAVY, shape=MSO_SHAPE_RECTANGLE)
    for i in range(7):
        c.box(f"Grid_{i+1}", 0, h * (0.55 + i * 0.07), w, 1.5, CYAN,
              shape=MSO_SHAPE_RECTANGLE, transparency=0.55)
    for i in range(24):
        c.box(f"Star_{i+1}", w * ((i * 37 % 95) / 100), h * ((i * 23 % 45) / 100),
              5, 5, CYAN, shape=MSO_SHAPE_OVAL, transparency=0.3)
    wave = c.box("!!wave", -w * 0.05, h * 0.52, w * 1.10, h * 0.10, WHITE,
                 shape=43, transparency=0.1, rotation=-4)
    c.hub.append(wave)
    c.title = c.text("!!title_main", w * 0.05, h * 0.07, w * 0.45, h * 0.12,
                     "NỘI DUNG CHÍNH", 34, WHITE)
    positions = [(0.10, 0.58), (0.32, 0.34), (0.58, 0.56), (0.76, 0.30)]
    for i, (x, y) in enumerate(positions):
        shp = c.shield(i, w * x, h * y, w * 0.15, h * 0.30, active=False)
        c.cards.append(shp)
    c.pic("!!robot", "robot_ai.png", w * 0.045, h * 0.36, w * 0.09, h * 0.24)
    c.pic("!!desk", "desk_iso.png", w * 0.82, h * 0.60, w * 0.16, h * 0.30)
    c.divider = c.box("!!glass_panel", w * 0.05, h * 0.21, w * 0.16, 5, CYAN,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 3 Phần 1 robot trên sách 4 hộp
    c = slide(); c.sidebar(0); c.header_pill("PHẦN 1: LÝ DO CHỌN ĐỀ TÀI")
    c.pic("!!robot", "robot_ai.png", w * 0.52, h * 0.38, w * 0.13, h * 0.40)
    book = c.box("OpenBook", w * 0.44, h * 0.80, w * 0.30, h * 0.07, ORANGE, shape=43)
    c.hub.append(book)
    spots = [(0.20, 0.30), (0.72, 0.30), (0.20, 0.62), (0.72, 0.62)]
    icons = ["◎", "▦", "★", "◷"]
    colors = [RED, ORANGE, PINK, GREEN]
    for i, (x, y) in enumerate(spots):
        box_ = c.box(f"ReasonBox_{i+1}", w * x, h * y, w * 0.22, h * 0.20, WHITE,
                     border=CYAN, bw=2.0)
        txt = c.text(f"ReasonTxt_{i+1}", w * x + 12, h * y + 10, w * 0.22 - 24, h * 0.16,
                     "Nhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung.", 12,
                     BODY, bold=False)
        dot = c.box(f"ReasonDot_{i+1}", w * (x + 0.19), h * (y + 0.16), 40, 40,
                    colors[i], shape=MSO_SHAPE_OVAL)
        _style_text(dot, icons[i], 15, WHITE, bold=True, align=2, margin_lr=2, margin_tb=8)
        c.cards.append(box_)
        c.bars.append([txt, dot])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 4 Mục tiêu và ý nghĩa
    c = slide(); c.sidebar(0); c.header_pill("MỤC TIÊU VÀ Ý NGHĨA")
    c.pic("!!robot", "robot_ai.png", w * 0.50, h * 0.30, w * 0.14, h * 0.48)
    disc = c.box("Disc", w * 0.42, h * 0.82, w * 0.30, h * 0.07, SKY, shape=MSO_SHAPE_OVAL)
    c.hub.append(disc)
    left = c.box("GoalCard", w * 0.20, h * 0.34, w * 0.24, h * 0.48, SKY, transparency=0.35)
    lt = c.text("GoalTxt", w * 0.22, h * 0.40, w * 0.20, h * 0.38,
                "MỤC TIÊU\n\nMục tiêu: Ứng dụng CNTT để đổi mới công tác chủ nhiệm, "
                "gắn kết giáo viên – học sinh – phụ huynh.", 14, BODY, bold=False)
    right = c.box("MeanCard", w * 0.70, h * 0.34, w * 0.24, h * 0.48, WHITE,
                  border=_rgb(186, 230, 253), bw=1.5)
    rt = c.text("MeanTxt", w * 0.72, h * 0.40, w * 0.20, h * 0.38,
                "Ý NGHĨA\n\nÝ nghĩa: Góp phần xây dựng lớp học hiện đại, nâng cao hiệu quả "
                "quản lý và giáo dục học sinh.", 14, BODY, bold=False)
    c.cards = [left, right]
    c.bars = [[lt], [rt]]
    total += c.finish(preset_map, click_mode, items_per_click)

    # 5 Thuận lợi vòng donut
    c = slide(); c.sidebar(0); c.header_pill("THUẬN LỢI")
    ring = c.box("DonutRing", w * 0.47, h * 0.38, w * 0.20, h * 0.40, BLUE, shape=18)
    c.hub.append(ring)
    c.pic("!!robot", "robot_ai.png", w * 0.525, h * 0.47, w * 0.09, h * 0.24)
    spots = [(0.19, 0.30), (0.70, 0.30), (0.19, 0.64), (0.70, 0.64)]
    for i, (x, y) in enumerate(spots):
        card = c.box(f"AdvCard_{i+1}", w * x, h * y, w * 0.26, h * 0.28, WHITE,
                     border=_rgb(226, 232, 240), bw=1.5, shape=MSO_SHAPE_RECTANGLE)
        txt = c.text(f"AdvTxt_{i+1}", w * x + 14, h * y + 10, w * 0.26 - 28, h * 0.24,
                     f"Nội dung\nThuận lợi {i+1}: Bối cảnh giáo dục chuyển đổi số mạnh mẽ, "
                     "yêu cầu giáo viên ứng dụng công nghệ trong công tác chủ nhiệm.",
                     12, BODY, bold=False)
        c.cards.append(card)
        c.bars.append([txt])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 6 Khó khăn robot trong ống
    c = slide(); c.sidebar(0); c.header_pill("KHÓ KHĂN")
    tube_top = c.box("TubeTop", w * 0.48, h * 0.30, w * 0.18, h * 0.07, BLUE,
                     shape=MSO_SHAPE_OVAL)
    tube_bot = c.box("TubeBot", w * 0.48, h * 0.78, w * 0.18, h * 0.07, BLUE,
                     shape=MSO_SHAPE_OVAL)
    c.hub.extend([tube_top, tube_bot])
    c.pic("!!robot", "robot_ai.png", w * 0.505, h * 0.40, w * 0.13, h * 0.38)
    for i, x in enumerate([0.20, 0.70]):
        card = c.box(f"DiffCard_{i+1}", w * x, h * 0.30, w * 0.24, h * 0.56, WHITE,
                     border=_rgb(226, 232, 240), bw=1.5)
        txt = c.text(f"DiffTxt_{i+1}", w * x + 14, h * 0.38, w * 0.24 - 28, h * 0.44,
                     f"KHÓ KHĂN {i+1}\n\nNhập nội dung, nhập nội dung, nhập nội dung, "
                     "nhập nội dung, nhập nội dung, nhập nội dung.", 13, BODY, bold=False)
        c.cards.append(card)
        c.bars.append([txt])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 7 Nội dung biện pháp bảng lớp
    c = slide(); c.sidebar(1)
    pill = c.box("!!header_bar", w * 0.38, h * 0.055, w * 0.36, h * 0.09, WHITE,
                 border=_rgb(226, 232, 240), bw=1.5)
    _style_text(pill, "🧩  NỘI DUNG BIỆN PHÁP", 17, BLUE_DEEP, bold=True, align=2)
    c.hub.append(pill); c.title = pill
    board = c.box("!!glass_panel", w * 0.20, h * 0.22, w * 0.72, h * 0.58, NAVY,
                  border=_rgb(217, 180, 140), bw=6.0, shape=MSO_SHAPE_RECTANGLE)
    c.bars.append([board])
    colors = [PURPLE, TEAL, RED, ORANGE]
    for i in range(4):
        x = w * 0.235 + i * w * 0.17
        card = c.box(f"BoardCard_{i+1}", x, h * 0.30, w * 0.14, h * 0.42, WHITE,
                     shape=MSO_SHAPE_RECTANGLE)
        head = c.box(f"BoardHead_{i+1}", x, h * 0.30, w * 0.14, h * 0.08, colors[i])
        _style_text(head, f"0{i+1}", 16, WHITE, bold=True, align=2)
        txt = c.text(f"BoardTxt_{i+1}", x + 10, h * 0.43, w * 0.14 - 20, h * 0.26,
                     f"NỘI DUNG {i+1}\nNhập nội dung, nhập nội dung, nhập nội dung.",
                     12, BODY, bold=False, align=2)
        c.cards.append(card)
        c.bars.append([head, txt])
    for i in range(3):
        desk = c.box(f"Desk_{i+1}", w * (0.26 + i * 0.24), h * 0.84, w * 0.16, h * 0.07,
                     _rgb(254, 215, 170), border=_rgb(217, 180, 140), bw=1.5,
                     shape=MSO_SHAPE_RECTANGLE)
        c.hub.append(desk)
    c.divider = c.box("BoardLine", w * 0.50, h * 0.165, w * 0.12, 5, CYAN,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 8 Nhập nội dung 2 hàng
    c = slide(); c.sidebar(1)
    pill = c.box("!!header_bar", w * 0.40, h * 0.07, w * 0.32, h * 0.09, WHITE,
                 border=BLUE, bw=2.5)
    _style_text(pill, "NHẬP NỘI DUNG", 17, BLUE_DEEP, bold=True, align=2)
    c.hub.append(pill); c.title = pill
    for i, icon in enumerate(["AI", "◷"]):
        y = h * (0.28 + i * 0.32)
        row = c.box(f"RowCard_{i+1}", w * 0.20, y, w * 0.72, h * 0.26, WHITE,
                    border=_rgb(203, 213, 225), bw=1.5, shape=MSO_SHAPE_RECTANGLE)
        dot = c.box(f"RowDot_{i+1}", w * 0.23, y + h * 0.05, 84, 84, BLUE, shape=MSO_SHAPE_OVAL)
        _style_text(dot, icon, 20, WHITE, bold=True, align=2, margin_lr=2, margin_tb=24)
        txt = c.text(f"RowTxt_{i+1}", w * 0.34, y + h * 0.045, w * 0.54, h * 0.18,
                     "Nhập nội dung\nNhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung.",
                     14, BODY, bold=False)
        c.cards.append(row)
        c.bars.append([dot, txt])
    c.divider = c.box("!!glass_panel", w * 0.50, h * 0.19, w * 0.12, 5, CYAN,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 9 Robot ngồi bàn
    c = slide(); c.sidebar(1)
    pill = c.box("!!header_bar", w * 0.40, h * 0.07, w * 0.32, h * 0.09, WHITE,
                 border=_rgb(203, 213, 225), bw=1.5, shape=MSO_SHAPE_RECTANGLE)
    _style_text(pill, "NHẬP NỘI DUNG VÀO ĐÂY", 15, INK, bold=True, align=2)
    c.hub.append(pill); c.title = pill
    c.pic("!!robot_desk", "robot_desk.png", w * 0.20, h * 0.34, w * 0.30, h * 0.52)
    txt = c.text("DeskTxt", w * 0.55, h * 0.32, w * 0.38, h * 0.52,
                 "• Nội dung: Nhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung.\n\n"
                 "• Nội dung: Nhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung.",
                 15, BODY, bold=False)
    c.cards = [txt]
    c.divider = c.box("!!glass_panel", w * 0.50, h * 0.19, w * 0.12, 5, CYAN,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 10 Hình ảnh thực tế panel xanh
    c = slide(); c.sidebar(1)
    pill = c.box("!!header_bar", w * 0.40, h * 0.07, w * 0.32, h * 0.09, SKY, transparency=0.3)
    _style_text(pill, "HÌNH ẢNH THỰC TẾ", 17, BLUE_DEEP, bold=True, align=2)
    c.hub.append(pill); c.title = pill
    panel = c.box("!!glass_panel", w * 0.20, h * 0.28, w * 0.72, h * 0.58, BLUE, transparency=0.15)
    txt = c.text("PhotoTxt", w * 0.24, h * 0.36, w * 0.34, h * 0.42,
                 "Nhập nội dung\n\nNhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung.",
                 15, WHITE, bold=False)
    pic1 = c.pic("Photo1", "deck_teacher.jpg", w * 0.64, h * 0.34, w * 0.25, h * 0.24)
    pic2 = c.pic("Photo2", "deck_teacher.jpg", w * 0.60, h * 0.62, w * 0.25, h * 0.24)
    c.cards = [panel]
    c.bars = [[txt, pic1, pic2]]
    c.divider = c.box("PhotoLine", w * 0.50, h * 0.19, w * 0.12, 5, CYAN,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 11 Hình ảnh thực tế 3 cột
    c = slide(); c.sidebar(1)
    pill = c.box("!!header_bar", w * 0.40, h * 0.07, w * 0.32, h * 0.09, SKY, transparency=0.3)
    _style_text(pill, "HÌNH ẢNH THỰC TẾ", 17, BLUE_DEEP, bold=True, align=2)
    c.hub.append(pill); c.title = pill
    for i in range(3):
        x = w * 0.20 + i * w * 0.25
        txt = c.text(f"ColTxt_{i+1}", x, h * 0.28, w * 0.21, h * 0.26,
                     f"Nội dung {i+1}\nNhập nội dung, nhập nội dung, nhập nội dung.",
                     14, BODY, bold=False)
        frame = c.box(f"ColFrame_{i+1}", x - 4, h * 0.60, w * 0.21 + 8, h * 0.28, WHITE,
                      border=PURPLE, bw=2.0)
        pic = c.pic(f"ColPhoto_{i+1}", "deck_teacher.jpg", x, h * 0.605, w * 0.21, h * 0.27)
        c.cards.append(frame)
        c.bars.append([txt, pic])
    c.divider = c.box("!!glass_panel", w * 0.50, h * 0.19, w * 0.12, 5, CYAN,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 12 Đường cong AI 3 nội dung
    c = slide(); c.sidebar(1)
    path = c.box("!!wave", w * 0.13, h * 0.52, w * 0.84, h * 0.16, BLUE, shape=43,
                 transparency=0.15, rotation=-3)
    c.hub.append(path)
    c.title = c.text("!!section_title", w * 0.36, h * 0.08, w * 0.40, h * 0.09,
                     "ỨNG DỤNG AI TRONG QUẢN LÝ LỚP", 18, BLUE_DEEP, align=2)
    nodes = [(0.52, 0.62, "▦"), (0.60, 0.44, "🤝"), (0.70, 0.46, "◎")]
    for i, (x, y, icon) in enumerate(nodes):
        node = c.box(f"Node_{i+1}", w * x, h * y, 76, 76, WHITE, border=BLUE, bw=3.0,
                     shape=MSO_SHAPE_OVAL)
        _style_text(node, icon, 20, BLUE_DEEP, bold=True, align=2, margin_lr=2, margin_tb=20)
        c.cards.append(node)
    texts = [
        (0.20, 0.34, "Nội dung 1\nSử dụng AI khảo sát và phân tích dữ liệu cá nhân học sinh "
                     "(thông qua Google Form, ứng dụng AI như ChatGPT, Gemini, hay Copilot)."),
        (0.72, 0.64, "Nội dung 2\nDùng AI xử lý và tổng hợp dữ liệu, tạo bảng xếp hạng hoặc "
                     "phân nhóm học sinh theo các tiêu chí."),
        (0.72, 0.24, "Nội dung 3\nAI gợi ý vị trí phù hợp cho từng học sinh "
                     "(lớp trưởng, lớp phó, tổ trưởng...)."),
    ]
    for i, (x, y, body) in enumerate(texts):
        txt = c.text(f"CurveTxt_{i+1}", w * x, h * y, w * 0.24, h * 0.24, body, 13,
                     BODY, bold=False)
        c.bars.append([txt])
    c.divider = c.box("!!glass_panel", w * 0.50, h * 0.19, w * 0.12, 5, CYAN,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 13 Kết quả 3 thẻ
    c = slide(); c.sidebar(2)
    for i in range(14):
        c.box(f"Check_{i+1}", w * (0.13 + i * 0.062), h * 0.035, w * 0.03, h * 0.035,
              BLUE if i % 2 == 0 else WHITE, shape=MSO_SHAPE_RECTANGLE)
    pill = c.box("!!header_bar", w * 0.40, h * 0.09, w * 0.32, h * 0.085, WHITE,
                 border=_rgb(203, 213, 225), bw=1.5, shape=MSO_SHAPE_RECTANGLE)
    _style_text(pill, "NHẬP NỘI DUNG VÀO ĐÂY", 15, INK, bold=True, align=2)
    c.hub.append(pill); c.title = pill
    results = [
        ("KẾT QUẢ 1", GREEN, "Giáo viên chủ nhiệm quản lý lớp học khoa học và chính xác hơn, "
                              "dễ dàng theo dõi tình hình học tập, nề nếp và hoạt động của từng học sinh."),
        ("KẾT QUẢ 2", PINK, "Giảm đáng kể khối lượng công việc hành chính, giúp giáo viên có thêm "
                            "thời gian chăm lo, định hướng và hỗ trợ học sinh yếu – kém."),
        ("KẾT QUẢ 3", BLUE, "Học sinh chủ động, tự giác và có ý thức rèn luyện hơn, nhờ theo dõi "
                            "tiến độ, kết quả học tập của bản thân qua công cụ AI."),
    ]
    for i, (head, color, body) in enumerate(results):
        x = w * 0.20 + i * w * 0.25
        card = c.box(f"ResultCard_{i+1}", x, h * 0.30, w * 0.22, h * 0.56, WHITE,
                     border=color, bw=2.0)
        head_box = c.box(f"ResultHead_{i+1}", x, h * 0.30, w * 0.22, h * 0.10, color)
        _style_text(head_box, f"{head}  💡", 15, WHITE, bold=True, align=2)
        txt = c.text(f"ResultTxt_{i+1}", x + 14, h * 0.46, w * 0.22 - 28, h * 0.36,
                     body, 13, BODY, bold=False)
        c.cards.append(card)
        c.bars.append([head_box, txt])
    c.divider = c.box("!!glass_panel", w * 0.50, h * 0.20, w * 0.12, 5, CYAN,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 14 Bóng đèn 4 pill
    c = slide(); c.sidebar(2)
    for i in range(14):
        c.box(f"Check_{i+1}", w * (0.13 + i * 0.062), h * 0.035, w * 0.03, h * 0.035,
              BLUE if i % 2 == 0 else WHITE, shape=MSO_SHAPE_RECTANGLE)
    pill = c.box("!!header_bar", w * 0.40, h * 0.09, w * 0.32, h * 0.085, WHITE,
                 border=_rgb(203, 213, 225), bw=1.5, shape=MSO_SHAPE_RECTANGLE)
    _style_text(pill, "NHẬP NỘI DUNG VÀO ĐÂY", 15, INK, bold=True, align=2)
    c.hub.append(pill); c.title = pill
    panel = c.box("!!glass_panel", w * 0.20, h * 0.26, w * 0.72, h * 0.62, BLUE)
    c.bars.append([panel])
    glow = c.box("BulbGlow", w * 0.26, h * 0.34, w * 0.20, h * 0.44, WHITE,
                 shape=MSO_SHAPE_OVAL, transparency=0.35)
    c.hub.append(glow)
    c.pic("!!bulb", "bulb_big.png", w * 0.285, h * 0.32, w * 0.15, h * 0.48)
    colors = [YELLOW, ORANGE, RED, NAVY]
    for i in range(4):
        y = h * (0.32 + i * 0.145)
        row = c.box(f"BulbRow_{i+1}", w * 0.52, y, w * 0.36, h * 0.115, colors[i])
        _style_text(row, f"0{i+1}   NỘI DUNG — Nhập nội dung, nhập nội dung.", 12,
                    WHITE if i > 0 else INK, bold=True, align=1, margin_lr=16, margin_tb=8)
        c.cards.append(row)
    c.divider = c.box("BulbLine", w * 0.50, h * 0.20, w * 0.12, 5, CYAN,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 15 Kết luận quạt 5
    c = slide(); c.sidebar(3)
    for i in range(14):
        c.box(f"Check_{i+1}", w * (0.13 + i * 0.062), h * 0.035, w * 0.03, h * 0.035,
              BLUE if i % 2 == 0 else WHITE, shape=MSO_SHAPE_RECTANGLE)
    pill = c.box("!!header_bar", w * 0.42, h * 0.09, w * 0.28, h * 0.085, WHITE, border=BLUE, bw=2.5)
    _style_text(pill, "NHẬP NỘI DUNG", 16, BLUE_DEEP, bold=True, align=2)
    c.hub.append(pill); c.title = pill
    center = c.box("!!glass_panel", w * 0.50, h * 0.30, 110, 110, BLUE, shape=MSO_SHAPE_OVAL)
    _style_text(center, "▤", 34, WHITE, bold=True, align=2, margin_lr=2, margin_tb=30)
    c.bars.append([center])
    spots = [(0.28, 0.36), (0.72, 0.36), (0.32, 0.66), (0.68, 0.66), (0.50, 0.72)]
    icons = ["◎", "▶", "AI", "◷", "★"]
    for i, (x, y) in enumerate(spots):
        petal = c.box(f"Petal_{i+1}", w * x, h * y, w * 0.13, h * 0.20, WHITE,
                      border=_rgb(186, 230, 253), bw=2.0, shape=51)
        _style_text(petal, icons[i], 20, BLUE_DEEP, bold=True, align=2,
                    margin_lr=6, margin_tb=16)
        txt = c.text(f"PetalTxt_{i+1}", w * (x - 0.02), h * (y + 0.21), w * 0.17, h * 0.09,
                     "Nhập nội dung", 12, BODY, bold=False, align=2)
        c.cards.append(petal)
        c.bars.append([txt])
    c.divider = c.box("FanLine", w * 0.50, h * 0.20, w * 0.12, 5, CYAN,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 16 Cảm ơn vòng trống đồng xanh
    c = slide()
    _set_bg(c.s, BLUE_DEEP)
    c.box("!!bg_panel", 0, 0, w, h, BLUE_DEEP, shape=MSO_SHAPE_RECTANGLE)
    ring = c.box("!!drum_ring", w * 0.5 - h * 0.52, -h * 0.04, h * 1.04, h * 1.08, BLUE,
                 border=YELLOW, bw=5.0, shape=MSO_SHAPE_OVAL, transparency=0.25)
    ring2 = c.box("DrumRing2", w * 0.5 - h * 0.44, h * 0.04, h * 0.88, h * 0.92, BLUE_DEEP,
                  border=YELLOW, bw=2.5, shape=MSO_SHAPE_OVAL, transparency=0.15)
    c.hub.extend([ring, ring2])
    for i in range(20):
        c.box(f"Star_{i+1}", w * ((i * 41 % 92) / 100 + 0.04), h * ((i * 29 % 85) / 100 + 0.05),
              5, 5, WHITE, shape=MSO_SHAPE_OVAL, transparency=0.25)
    logo = c.box("!!pill_sub", w * 0.465, h * 0.22, 92, 92, CYAN, shape=MSO_SHAPE_OVAL)
    _style_text(logo, "AI", 26, WHITE, bold=True, align=2, margin_lr=2, margin_tb=26)
    c.title = c.text("!!title_main", w * 0.20, h * 0.42, w * 0.60, h * 0.16,
                     "XIN CHÂN THÀNH CẢM ƠN", 42, YELLOW, align=2)
    sub = c.text("ThanksSub", w * 0.25, h * 0.60, w * 0.50, h * 0.10,
                 "Quý ban giám khảo đã lắng nghe", 20, WHITE, bold=False, align=2)
    c.cards = [logo, sub]
    c.divider = c.box("!!glass_panel", w * 0.42, h * 0.58, w * 0.16, 5, YELLOW,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)
    return total
