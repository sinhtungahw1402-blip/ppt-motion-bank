"""Bộ Triết học Cái chung – Cái riêng Morph xuyên suốt học từ video thầy gửi.

Video: bìa đỏ nhân vật giơ tay trước vòng trăng vàng, bồ câu -> Nội dung
parchment hiền triết đọc sách, dấu sáp đỏ I-IV -> khái niệm parchment:
cái riêng ảnh polaroid + thẻ ví dụ nâu, cái chung/cái đơn nhất khung oval
vàng -> phòng bảo tàng gỗ tượng hai bên (II) -> thẻ duy vật biện chứng ->
nền nâu sẫm Thứ 3/Thứ 4 ảnh ruộng -> vòm cung tượng Ý nghĩa phương pháp
luận -> trích dẫn Lê-nin tượng + dải phim -> bài học nhận thức ảnh polaroid
gia đình/nhà trường -> cảm ơn đỏ khép vòng về bìa. Đối tượng !! Morph liên
tục. Họa tiết vẽ gốc.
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

RED = _rgb(190, 18, 28)
RED_DEEP = _rgb(153, 27, 27)
WINE = _rgb(127, 29, 29)
CREAM = _rgb(254, 243, 226)
PARCH = _rgb(247, 231, 205)
GOLD = _rgb(202, 158, 74)
GOLD_LIGHT = _rgb(253, 224, 171)
BROWN = _rgb(120, 72, 30)
DARK = _rgb(62, 32, 24)
WHITE = _rgb(255, 255, 255)
INK = _rgb(68, 40, 32)
BODY = _rgb(101, 70, 55)
TAN = _rgb(217, 180, 140)


class Philo:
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
            return self.box(name, x, y, w, h, PARCH, border=GOLD)
        try:
            pic = self.s.Shapes.AddPicture(path, False, True, x, y, w, h)
            pic.Name = name
            return pic
        except Exception:
            return self.box(name, x, y, w, h, PARCH, border=GOLD)

    def red_bg(self):
        _set_bg(self.s, RED)
        self.box("!!bg_panel", 0, 0, self.w, self.h, RED, shape=MSO_SHAPE_RECTANGLE)
        self.box("RedWave", -self.w * 0.05, self.h * 0.86, self.w * 1.1, self.h * 0.22,
                 RED_DEEP, shape=43, transparency=0.25)
        for i in range(14):
            self.box(f"Spark_{i+1}", self.w * ((i * 53 % 92) / 100 + 0.04),
                     self.h * ((i * 37 % 80) / 100 + 0.06), 5, 5, GOLD_LIGHT,
                     shape=MSO_SHAPE_OVAL, transparency=0.35)

    def parchment_bg(self):
        _set_bg(self.s, PARCH)
        self.box("!!bg_panel", 0, 0, self.w, self.h, PARCH, shape=MSO_SHAPE_RECTANGLE)
        arch = self.box("!!arch", self.w * 0.06, self.h * 0.10, self.w * 0.88, self.h * 1.05,
                        CREAM, border=TAN, bw=2.0, shape=MSO_SHAPE_OVAL, transparency=0.45)
        self.hub.append(arch)

    def header(self, title: str):
        self.parchment_bg()
        self.title = self.text("!!section_title", self.w * 0.12, self.h * 0.05,
                               self.w * 0.76, self.h * 0.09, title, 24, WINE, align=2)
        self.divider = self.box("!!glass_panel", self.w * 0.40, self.h * 0.155,
                                self.w * 0.20, 3, GOLD, shape=MSO_SHAPE_RECTANGLE)
        self.text("HeadDot", self.w * 0.49, self.h * 0.14, 30, 24, "◆", 12, GOLD, align=2)

    def oval_frame(self, name, x, y, w, h, icon):
        frame = self.box(name, x, y, w, h, _rgb(14, 116, 144), border=GOLD, bw=7.0,
                         shape=MSO_SHAPE_OVAL)
        self.text(f"{name}Icon", x, y + h * 0.32, w, h * 0.36, icon, 40, WHITE, align=2)
        return frame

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


def build_philo_deck(new_slide: Callable, w: float, h: float,
                     meta: Dict[str, str], prof: Dict[str, Any],
                     preset_map, click_mode, items_per_click) -> int:
    total = 0

    def slide() -> Philo:
        return Philo(new_slide(), w, h, prof)

    # 1 Bìa đỏ
    c = slide(); c.red_bg()
    moon = c.box("!!moon", w * 0.68, h * 0.14, h * 0.62, h * 0.62, GOLD_LIGHT,
                 border=GOLD, bw=3.0, shape=MSO_SHAPE_OVAL)
    c.hub.append(moon)
    c.pic("!!leader", "leader_red.png", w * 0.70, h * 0.24, w * 0.20, h * 0.74)
    c.pic("!!dove", "dove_white.png", w * 0.90, h * 0.10, w * 0.08, h * 0.10)
    c.title = c.text("!!title_main", w * 0.06, h * 0.26, w * 0.56, h * 0.16,
                     meta.get("deck_title", "TRIẾT HỌC"), 54, GOLD_LIGHT, align=2)
    sub = c.text("!!pill_sub", w * 0.06, h * 0.48, w * 0.56, h * 0.20,
                 "CẶP PHẠM TRÙ CÁI CHUNG\nVÀ CÁI RIÊNG", 30, WHITE, align=2)
    c.cards = [sub]
    c.divider = c.box("!!glass_panel", w * 0.08, h * 0.44, w * 0.52, 3, GOLD_LIGHT,
                      shape=MSO_SHAPE_RECTANGLE)
    c.box("CoverLine2", w * 0.08, h * 0.70, w * 0.52, 3, GOLD_LIGHT,
          shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 2 Nội dung dấu sáp
    c = slide(); c.parchment_bg()
    c.pic("!!sage", "sage_statue.png", w * 0.76, h * 0.36, w * 0.22, h * 0.62)
    c.pic("!!bust", "philosopher_bust.png", -w * 0.04, h * 0.52, w * 0.13, h * 0.46)
    emblem = c.box("Emblem", w * 0.84, h * 0.06, 84, 84, GOLD_LIGHT, border=GOLD, bw=2.5,
                   shape=MSO_SHAPE_OVAL)
    _style_text(emblem, "⚒", 28, GOLD, bold=True, align=2, margin_lr=2, margin_tb=22)
    c.hub.append(emblem)
    c.title = c.text("!!title_main", w * 0.28, h * 0.08, w * 0.44, h * 0.14,
                     "Nội dung", 44, GOLD, align=2)
    items = ["Khái Niệm Về Cái Chung, Cái Riêng", "Mối Quan Hệ Biện Chứng",
             "Ý Nghĩa Phương Pháp Luận", "Liên Hệ Bản Thân"]
    romans = ["I", "II", "III", "IV"]
    for i, item in enumerate(items):
        y = h * (0.32 + i * 0.155)
        seal = c.box(f"!!seal{i+1}", w * 0.20, y, 54, 54, RED_DEEP, shape=10)
        _style_text(seal, romans[i], 16, WHITE, bold=True, align=2, margin_lr=2, margin_tb=14)
        txt = c.text(f"AgendaTxt_{i+1}", w * 0.27, y + 8, w * 0.44, h * 0.08, item, 17, WINE)
        line = c.box(f"AgendaLine_{i+1}", w * 0.27, y + h * 0.085, w * 0.44, 1.5, TAN,
                     shape=MSO_SHAPE_RECTANGLE)
        c.cards.append(seal)
        c.bars.append([txt, line])
    c.divider = c.box("!!glass_panel", w * 0.40, h * 0.24, w * 0.20, 3, GOLD,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 3 Cái riêng
    c = slide(); c.header("I. KHÁI NIỆM VỀ CÁI CHUNG, CÁI RIÊNG")
    head = c.text("SubHead", w * 0.07, h * 0.22, w * 0.40, h * 0.08, "1. Cái riêng", 24, WINE)
    body = c.text("BodyTxt", w * 0.09, h * 0.32, w * 0.44, h * 0.14,
                  "Là phạm trù được dùng để chỉ một sự vật, hiện tượng, một quá trình riêng lẻ nhất định.",
                  15, BODY, bold=False)
    tag = c.box("ExampleTag", w * 0.05, h * 0.50, w * 0.16, h * 0.08, TAN)
    _style_text(tag, "VÍ DỤ", 15, WHITE, bold=True, align=2)
    c.cards = [head, body, tag]
    for i, label in enumerate(["Điện thoại", "Con người"]):
        y = h * (0.60 + i * 0.17)
        bar = c.box(f"ExampleBar_{i+1}", w * 0.10, y, w * 0.40, h * 0.13, TAN)
        _style_text(bar, label, 17, WHITE, bold=False, align=2)
        c.cards.append(bar)
    for i, (x, y, rot) in enumerate([(0.62, 0.34, -6), (0.78, 0.24, 7), (0.80, 0.52, -4)]):
        frame = c.box(f"Polaroid_{i+1}", w * x, h * y, w * 0.15, h * 0.34, WHITE,
                      border=TAN, bw=1.5, shape=MSO_SHAPE_RECTANGLE, rotation=rot)
        pic = c.pic(f"PolaroidPhoto_{i+1}", "deck_philosophy.jpg", w * x + 8, h * y + 8,
                    w * 0.15 - 16, h * 0.26)
        c.hub.append(frame)
        c.bars.append([pic])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 4 Cái chung khung oval vàng
    c = slide(); c.header("I. KHÁI NIỆM VỀ CÁI CHUNG, CÁI RIÊNG")
    head = c.text("SubHead", w * 0.07, h * 0.22, w * 0.40, h * 0.08, "2. Cái chung", 24, WINE)
    body = c.text("BodyTxt", w * 0.09, h * 0.32, w * 0.44, h * 0.14,
                  "Là phạm trù triết học dùng để chỉ những mặt, những thuộc tính lặp lại "
                  "trong nhiều sự vật, hiện tượng.", 15, BODY, bold=False)
    pill = c.box("ExampleTag", w * 0.16, h * 0.48, w * 0.24, h * 0.075, WHITE,
                 border=TAN, bw=1.5)
    _style_text(pill, "VÍ DỤ", 14, WINE, bold=True, align=2)
    examples = c.text("ExampleTxt", w * 0.07, h * 0.58, w * 0.48, h * 0.36,
                      "Ngôn ngữ:\n• Tiếng Việt, tiếng Anh, tiếng Pháp... → đều thuộc cái chung là ngôn ngữ.\n"
                      "• Tính chất chung: công cụ giao tiếp, truyền đạt tư tưởng.\n"
                      "Sinh vật dưới nước:\n• Cá, tôm, cua, mực... → đều thuộc cái chung là sinh vật sống dưới nước.",
                      13, BODY, bold=False)
    c.cards = [head, body, pill, examples]
    big = c.oval_frame("!!oval_big", w * 0.66, h * 0.24, w * 0.20, h * 0.44, "🪸")
    small1 = c.oval_frame("OvalSmall1", w * 0.90, h * 0.30, w * 0.07, h * 0.16, "🧠")
    small2 = c.oval_frame("OvalSmall2", w * 0.82, h * 0.62, w * 0.15, h * 0.32, "💭")
    small3 = c.oval_frame("OvalSmall3", w * 0.64, h * 0.74, w * 0.06, h * 0.14, "✦")
    c.hub.extend([big, small1, small2, small3])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 5 Cái đơn nhất
    c = slide(); c.header("I. KHÁI NIỆM VỀ CÁI CHUNG, CÁI RIÊNG")
    head = c.text("SubHead", w * 0.07, h * 0.22, w * 0.42, h * 0.08, "3. Cái đơn nhất:", 24, WINE)
    body = c.text("BodyTxt", w * 0.09, h * 0.32, w * 0.46, h * 0.16,
                  "Chính là phạm trù triết học dùng để chỉ các mặt, các đặc tính chỉ có ở một sự vật, "
                  "hiện tượng (một cái riêng) nào đó mà không lặp lại ở sự vật, hiện tượng khác.",
                  14, BODY, bold=False)
    pill = c.box("ExampleTag", w * 0.16, h * 0.50, w * 0.24, h * 0.075, WHITE,
                 border=TAN, bw=1.5)
    _style_text(pill, "VÍ DỤ", 14, WINE, bold=True, align=2)
    examples = c.text("ExampleTxt", w * 0.07, h * 0.60, w * 0.50, h * 0.34,
                      "• Âm giọng của một người → mỗi cá nhân có chất giọng riêng biệt.\n"
                      "• DNA của một sinh vật → cấu trúc gen duy nhất, không trùng lặp.\n"
                      "• Tranh “Mona Lisa” của Leonardo da Vinci → một tác phẩm nghệ thuật đơn nhất.\n"
                      "• Ngày sinh của mỗi người → chỉ xảy ra một lần, không lặp lại.",
                      13, BODY, bold=False)
    c.cards = [head, body, pill, examples]
    big = c.oval_frame("!!oval_big", w * 0.66, h * 0.24, w * 0.20, h * 0.44, "🗣")
    small1 = c.oval_frame("OvalSmall1", w * 0.90, h * 0.30, w * 0.07, h * 0.16, "🧬")
    small2 = c.oval_frame("OvalSmall2", w * 0.82, h * 0.62, w * 0.15, h * 0.32, "🖼")
    small3 = c.oval_frame("OvalSmall3", w * 0.64, h * 0.74, w * 0.06, h * 0.14, "8")
    c.hub.extend([big, small1, small2, small3])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 6 Phòng bảo tàng II
    c = slide()
    _set_bg(c.s, DARK)
    c.box("!!bg_panel", 0, 0, w, h, _rgb(92, 52, 38), shape=MSO_SHAPE_RECTANGLE)
    for i in range(5):
        c.box(f"Panel_{i+1}", w * (0.08 + i * 0.18), h * 0.10, w * 0.14, h * 0.62, DARK,
              border=TAN, bw=1.5, shape=MSO_SHAPE_RECTANGLE)
    for i, (x, y) in enumerate([(0.28, 0.18), (0.47, 0.30), (0.66, 0.18)]):
        frame = c.box(f"MuseumFrame_{i+1}", w * x, h * y, w * 0.10, h * 0.24, CREAM,
                      border=GOLD, bw=4.0, shape=MSO_SHAPE_OVAL if i != 1 else MSO_SHAPE_RECTANGLE)
        c.hub.append(frame)
    c.pic("!!sage_left", "sage_statue.png", w * 0.01, h * 0.34, w * 0.17, h * 0.62)
    c.pic("!!sage", "sage_statue.png", w * 0.82, h * 0.34, w * 0.17, h * 0.62)
    c.title = c.text("!!title_main", w * 0.20, h * 0.76, w * 0.60, h * 0.18,
                     "II. Mối Quan Hệ Biện Chứng\nGiữa Cái Chung Và Cái Riêng",
                     28, _rgb(250, 204, 21), align=2)
    c.divider = c.box("!!glass_panel", w * 0.40, h * 0.72, w * 0.20, 3, GOLD,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 7 Duy vật biện chứng
    c = slide(); c.header("II. MỐI QUAN HỆ BIỆN CHỨNG\nGIỮA CÁI CHUNG VÀ CÁI RIÊNG")
    card = c.box("!!card_panel", w * 0.10, h * 0.30, w * 0.80, h * 0.58, WHITE,
                 border=TAN, bw=2.0)
    c.hub.append(card)
    crest = c.oval_frame("!!oval_big", w * 0.15, h * 0.40, w * 0.17, h * 0.36, "👁")
    c.bars.append([crest])
    head = c.text("CardHead", w * 0.40, h * 0.36, w * 0.44, h * 0.08,
                  "Chủ nghĩa duy vật biện chứng", 18, WINE)
    body = c.text("CardTxt", w * 0.40, h * 0.46, w * 0.46, h * 0.38,
                  "• Cái riêng, cái chung và cái đơn nhất đều tồn tại khách quan, giữa chúng có "
                  "mối liên hệ hữu cơ với nhau điều đó thể hiện ở chỗ:\n"
                  "Thứ nhất: Cái chung chỉ tồn tại trong cái riêng, thông qua cái riêng mà biểu "
                  "hiện sự tồn tại của mình.\n"
                  "Thứ hai: Cái riêng chỉ tồn tại trong mối liên hệ đưa đến với cái chung.",
                  14, BODY, bold=False)
    c.cards = [head, body]
    total += c.finish(preset_map, click_mode, items_per_click)

    # 8 Thứ 3 / Thứ 4 nền nâu sẫm
    c = slide()
    _set_bg(c.s, DARK)
    c.box("!!bg_panel", 0, 0, w, h, DARK, shape=MSO_SHAPE_RECTANGLE)
    c.box("HeadBand", 0, 0, w, h * 0.20, CREAM, shape=MSO_SHAPE_RECTANGLE)
    c.title = c.text("!!section_title", w * 0.15, h * 0.03, w * 0.70, h * 0.14,
                     "II. Mối Quan Hệ Biện Chứng\nGiữa Cái Chung Và Cái Riêng",
                     24, WINE, align=2)
    c.pic("!!bust", "philosopher_bust.png", w * 0.88, h * 0.18, w * 0.16, h * 0.80)
    halves = [
        ("Thứ 3", "Cái riêng là cái toàn bộ, cái chung là cái bộ phận, cái riêng phong phú hơn "
                  "cái chung, nhưng cái chung sâu sắc hơn cái riêng.", "🌾"),
        ("Thứ 4", "Cái đơn nhất và cái chung có thể chuyển hóa cho nhau trong quá trình "
                  "phát triển của sự vật.", "🌱"),
    ]
    for i, (label, body, icon) in enumerate(halves):
        x = w * (0.06 + i * 0.40)
        photo = c.box(f"FieldPhoto_{i+1}", x, h * 0.30, w * 0.24, h * 0.28,
                      _rgb(250, 204, 21) if i == 0 else _rgb(74, 222, 128),
                      border=WHITE, bw=2.0, shape=MSO_SHAPE_RECTANGLE)
        _style_text(photo, icon, 44, WHITE, bold=True, align=2, margin_lr=2, margin_tb=40)
        head = c.text(f"HalfHead_{i+1}", x + w * 0.08, h * 0.60, w * 0.18, h * 0.09,
                      label, 26, GOLD_LIGHT, align=2)
        txt = c.text(f"HalfTxt_{i+1}", x, h * 0.72, w * 0.34, h * 0.22, body, 14,
                     GOLD_LIGHT, bold=False)
        c.cards.append(photo)
        c.bars.append([head, txt])
    c.divider = c.box("!!glass_panel", w * 0.40, h * 0.21, w * 0.20, 3, GOLD,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 9 Ý nghĩa phương pháp luận vòm cung
    c = slide()
    _set_bg(c.s, _rgb(41, 32, 28))
    c.box("!!bg_panel", 0, 0, w, h, _rgb(41, 32, 28), shape=MSO_SHAPE_RECTANGLE)
    arch = c.box("!!arch", w * 0.05, h * 0.06, w * 0.90, h * 1.15, _rgb(74, 55, 42),
                 border=GOLD, bw=5.0, shape=MSO_SHAPE_OVAL)
    c.hub.append(arch)
    for i in range(3):
        c.box(f"ArchRing_{i+1}", w * (0.16 + i * 0.09), h * (0.16 + i * 0.07),
              w * (0.68 - i * 0.18), h * (0.95 - i * 0.14), _rgb(58, 44, 36),
              border=TAN, bw=2.0, shape=MSO_SHAPE_OVAL, transparency=0.25)
    c.pic("!!bust", "philosopher_bust.png", w * 0.03, h * 0.34, w * 0.12, h * 0.52)
    c.pic("!!sage", "sage_statue.png", w * 0.85, h * 0.40, w * 0.14, h * 0.54)
    c.pic("!!dove", "dove_white.png", w * 0.47, h * 0.72, w * 0.09, h * 0.14)
    c.title = c.text("!!section_title", w * 0.22, h * 0.20, w * 0.56, h * 0.09,
                     "III. Ý Nghĩa Phương Pháp Luận", 26, CREAM, align=2)
    body = c.text("ArchTxt", w * 0.24, h * 0.34, w * 0.52, h * 0.38,
                  "1. Chỉ có thể tìm cái chung trong cái riêng, áp dụng cái chung phải tùy theo "
                  "cái riêng cụ thể.\n\n"
                  "2. Sử dụng kinh nghiệm trong điều kiện hoàn cảnh khác chỉ nên rút ra những "
                  "mặt chung, thích hợp với điều kiện đó.\n\n"
                  "3. Tạo điều kiện thuận lợi để “cái đơn nhất” có lợi cho con người trở thành "
                  "cái chung và ngược lại.", 15, CREAM, bold=False)
    c.cards = [body]
    c.divider = c.box("!!glass_panel", w * 0.40, h * 0.30, w * 0.20, 3, GOLD,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 10 Trích dẫn Lê-nin dải phim
    c = slide(); c.parchment_bg()
    c.pic("!!bust", "philosopher_bust.png", w * 0.02, h * 0.24, w * 0.17, h * 0.62)
    c.pic("!!leader", "leader_red.png", w * 0.86, h * 0.34, w * 0.13, h * 0.52)
    c.title = c.text("!!section_title", w * 0.22, h * 0.16, w * 0.56, h * 0.09,
                     "Trong bút ký triết học LÊ-NIN viết:", 24, WINE, align=2)
    quote = c.text("QuoteTxt", w * 0.24, h * 0.30, w * 0.52, h * 0.38,
                   "“Người nào bắt tay vào những vấn đề riêng trước khi giải quyết vấn đề chung, "
                   "thì kẻ đó, trên mỗi bước đi, sẽ không sao tránh khỏi những vấp váp những vấn "
                   "đề chung một cách không tự giác. Mà mù quáng vấp phải những vấn đề đó trong "
                   "từng trường hợp riêng sẽ có ý nghĩa là đưa ra những chính sách của mình riêng "
                   "tới chỗ có những sự dao động tồi tệ và mất đi hẳn tính nguyên tắc.”",
                   14, BODY, bold=False)
    c.cards = [quote]
    film = c.box("FilmStrip", w * 0.16, h * 0.78, w * 0.68, h * 0.16, _rgb(41, 32, 28),
                 shape=MSO_SHAPE_RECTANGLE)
    c.hub.append(film)
    for i in range(6):
        cell = c.box(f"FilmCell_{i+1}", w * (0.18 + i * 0.11), h * 0.80, w * 0.09, h * 0.12,
                     [CREAM, TAN, GOLD_LIGHT, RED, CREAM, TAN][i], shape=MSO_SHAPE_RECTANGLE)
        c.bars.append([cell])
    c.divider = c.box("!!glass_panel", w * 0.40, h * 0.26, w * 0.20, 3, GOLD,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 11-12 Bài học nhận thức
    lessons = [
        ("1. Bản thân đối với gia đình:",
         "Ta cần gắn kết, có trách nhiệm hơn đối với gia đình mà không làm mất đi cái riêng của bản thân."),
        ("2. Bản thân đối với nhà trường:",
         "Về phía học sinh bọn em, những chủ nhân tương lai của đất nước, phải không ngừng học tập, "
         "nâng cao trình độ, kiến thức của mình, hoàn thiện bản thân. Mỗi sinh viên cần năng động, "
         "sáng tạo, không ngừng tìm tòi những điều hay, mới mẻ có ích cho bản thân, gia đình, "
         "nhà trường và xã hội."),
    ]
    for li, (head, body) in enumerate(lessons):
        c = slide(); c.header("IV. BÀI HỌC NHẬN THỨC")
        head_txt = c.text("LessonHead", w * 0.07, h * 0.24, w * 0.48, h * 0.09, head, 22, WINE)
        body_txt = c.text("LessonTxt", w * 0.09, h * 0.35, w * 0.46, h * 0.34, body, 15,
                          BODY, bold=False)
        c.cards = [head_txt, body_txt]
        spots = [(0.62, 0.34, -6), (0.78, 0.24, 7), (0.80, 0.54, -4)] if li == 0 else \
                [(0.05, 0.62, -8), (0.22, 0.70, 6), (0.72, 0.58, -6), (0.86, 0.68, 8)]
        for i, (x, y, rot) in enumerate(spots):
            frame = c.box(f"Polaroid_{i+1}", w * x, h * y, w * 0.14, h * 0.30, WHITE,
                          border=TAN, bw=1.5, shape=MSO_SHAPE_RECTANGLE, rotation=rot)
            pic = c.pic(f"PolaroidPhoto_{i+1}", "deck_philosophy.jpg", w * x + 8, h * y + 8,
                        w * 0.14 - 16, h * 0.22)
            c.hub.append(frame)
            c.bars.append([pic])
        total += c.finish(preset_map, click_mode, items_per_click)

    # 13 Cảm ơn đỏ khép vòng
    c = slide(); c.red_bg()
    moon = c.box("!!moon", w * 0.68, h * 0.14, h * 0.62, h * 0.62, GOLD_LIGHT,
                 border=GOLD, bw=3.0, shape=MSO_SHAPE_OVAL)
    c.hub.append(moon)
    c.pic("!!leader", "leader_red.png", w * 0.70, h * 0.24, w * 0.20, h * 0.74)
    c.pic("!!dove", "dove_white.png", w * 0.90, h * 0.10, w * 0.08, h * 0.10)
    c.title = c.text("!!title_main", w * 0.06, h * 0.30, w * 0.56, h * 0.16,
                     "CẢM ƠN", 54, GOLD_LIGHT, align=2)
    sub = c.text("!!pill_sub", w * 0.06, h * 0.50, w * 0.56, h * 0.12,
                 "MỌI NGƯỜI ĐÃ LẮNG NGHE", 28, WHITE, align=2)
    c.cards = [sub]
    c.divider = c.box("!!glass_panel", w * 0.08, h * 0.46, w * 0.52, 3, GOLD_LIGHT,
                      shape=MSO_SHAPE_RECTANGLE)
    c.box("CoverLine2", w * 0.08, h * 0.64, w * 0.52, 3, GOLD_LIGHT,
          shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)
    return total
