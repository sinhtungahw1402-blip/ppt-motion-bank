"""Bộ Báo cáo hồng Toán 8 Morph xuyên suốt học từ video thầy gửi.

Video: bìa hồng con đường sách trên mây -> Nội dung chính 4 thẻ I-IV ->
chia phần I Mở đầu (học sinh + thẻ trắng) -> nội dung trắng đầu trang hồng
mũ tốt nghiệp (tính cấp thiết, mục tiêu ghim 4 màu, đối tượng pill cam +
ảnh lớp) -> II Nội dung biện pháp (sách + bóng đèn) -> cơ sở lý luận,
mũ tốt nghiệp trên sách, thực trạng, biện pháp 1-3 pill cam, thực nghiệm
-> III Kết luận -> ưu/hạn chế, phương hướng, triển khai -> IV Tài liệu
tham khảo -> cảm ơn khép vòng về bìa hồng. Đối tượng !! Morph liên tục.
Họa tiết vẽ gốc.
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

PINK = _rgb(251, 113, 133)
PINK_DEEP = _rgb(244, 63, 94)
PINK_SOFT = _rgb(255, 228, 230)
PEACH = _rgb(255, 237, 213)
WHITE = _rgb(255, 255, 255)
INK = _rgb(68, 64, 60)
BODY = _rgb(87, 83, 78)
ORANGE = _rgb(249, 115, 22)
BLUE = _rgb(59, 130, 246)
GREEN = _rgb(34, 197, 94)
YELLOW = _rgb(234, 179, 8)
SKY = _rgb(186, 230, 253)


class Pink:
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
            return self.box(name, x, y, w, h, PINK_SOFT, border=PINK)
        try:
            pic = self.s.Shapes.AddPicture(path, False, True, x, y, w, h)
            pic.Name = name
            return pic
        except Exception:
            return self.box(name, x, y, w, h, PINK_SOFT, border=PINK)

    def clouds(self):
        for i, (x, y, cw) in enumerate([(0.02, 0.86, 0.30), (0.30, 0.90, 0.34),
                                        (0.62, 0.87, 0.32), (0.85, 0.90, 0.28)]):
            self.box(f"Cloud_{i+1}", self.w * x, self.h * y, self.w * cw, self.h * 0.16,
                     WHITE, shape=43, transparency=0.15)

    def pink_bg(self):
        _set_bg(self.s, PINK)
        self.box("!!bg_panel", 0, 0, self.w, self.h, PINK, shape=MSO_SHAPE_RECTANGLE)
        self.clouds()

    def peach_bg(self):
        _set_bg(self.s, PEACH)
        self.box("!!bg_panel", 0, 0, self.w, self.h, PEACH, shape=MSO_SHAPE_RECTANGLE)
        for i, (x, cw, col) in enumerate([(0.0, 0.34, SKY), (0.30, 0.36, _rgb(254, 215, 170)),
                                          (0.62, 0.38, SKY)]):
            self.box(f"Cloud_{i+1}", self.w * x, self.h * 0.88, self.w * cw, self.h * 0.18,
                     col, shape=43, transparency=0.2)
        self.text("StarA", self.w * 0.03, self.h * 0.10, 40, 40, "★", 22, YELLOW, align=2)
        self.text("StarB", self.w * 0.93, self.h * 0.14, 40, 40, "★", 20, PINK, align=2)

    def white_bg(self):
        _set_bg(self.s, WHITE)
        self.box("!!bg_panel", 0, 0, self.w, self.h, WHITE, shape=MSO_SHAPE_RECTANGLE)
        self.box("!!header_bar", 0, 0, self.w, 6, PINK, shape=MSO_SHAPE_RECTANGLE)

    def header(self, title: str):
        self.white_bg()
        self.text("CapIcon", self.w * 0.035, self.h * 0.05, 44, 44, "🎓", 24, INK, align=2)
        self.title = self.text("!!section_title", self.w * 0.09, self.h * 0.055,
                               self.w * 0.82, self.h * 0.09, title, 25, PINK_DEEP)
        self.divider = self.box("!!glass_panel", self.w * 0.09, self.h * 0.155,
                                self.w * 0.16, 5, ORANGE, shape=MSO_SHAPE_RECTANGLE)

    def pill(self, name, x, y, w, txt, color=ORANGE, size=14):
        pill = self.box(name, x, y, w, self.h * 0.085, color)
        _style_text(pill, txt, size, WHITE, bold=True, align=2)
        return pill

    def divider_slide(self, label: str, art: str, art_name: str, left_art=True):
        self.peach_bg()
        if left_art:
            self.pic(art_name, art, self.w * 0.04, self.h * 0.22, self.w * 0.24, self.h * 0.66)
            card_x = self.w * 0.32
        else:
            self.pic(art_name, art, self.w * 0.68, self.h * 0.24, self.w * 0.28, self.h * 0.62)
            card_x = self.w * 0.06
        card = self.box("!!glass_panel", card_x, self.h * 0.32, self.w * 0.58, self.h * 0.34, WHITE)
        self.hub.append(card)
        self.title = self.text("!!title_main", card_x + 20, self.h * 0.40, self.w * 0.58 - 40,
                               self.h * 0.20, label, 40, PINK, align=2)
        self.divider = self.box("DividerLine", card_x + self.w * 0.20, self.h * 0.60,
                                self.w * 0.18, 5, ORANGE, shape=MSO_SHAPE_RECTANGLE)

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


def build_pink_deck(new_slide: Callable, w: float, h: float,
                    meta: Dict[str, str], prof: Dict[str, Any],
                    preset_map, click_mode, items_per_click) -> int:
    total = 0

    def slide() -> Pink:
        return Pink(new_slide(), w, h, prof)

    # 1 Bìa hồng đường sách
    c = slide(); c.pink_bg()
    c.pic("!!pink_books", "pink_books.png", w * 0.58, h * 0.18, w * 0.40, h * 0.70)
    c.text("CoverTop", w * 0.06, h * 0.12, w * 0.52, h * 0.16,
           "BÁO CÁO\nBIỆN PHÁP NÂNG CAO CHẤT LƯỢNG\nGIÁO DỤC MÔN TOÁN 8", 15, WHITE, align=2)
    c.title = c.text("!!title_main", w * 0.06, h * 0.34, w * 0.54, h * 0.34,
                     meta.get("deck_title", "NĂNG LỰC TƯ DUY HÌNH HỌC QUA DẠY HỌC "
                              "CHỦ ĐỀ “ĐƯỜNG TRÒN”"), 32, WHITE)
    pill = c.box("!!pill_sub", w * 0.06, h * 0.72, w * 0.34, h * 0.08, WHITE)
    _style_text(pill, meta.get("author", "Giáo viên: ..."), 13, PINK_DEEP, bold=True, align=2)
    c.cards = [pill]
    c.divider = c.box("!!glass_panel", w * 0.06, h * 0.68, w * 0.16, 5, WHITE,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 2 Nội dung chính 4 thẻ I-IV
    c = slide(); c.peach_bg()
    c.title = c.text("!!title_main", w * 0.25, h * 0.05, w * 0.50, h * 0.16,
                     "NỘI DUNG\nChính", 34, PINK_DEEP, align=2)
    sections = [
        ("I", "MỞ ĐẦU", "1. Tính cấp thiết của đề tài\n2. Mục tiêu nghiên cứu\n"
                        "3. Đối tượng và phương pháp thực hiện"),
        ("II", "NỘI DUNG", "1. Cơ sở lý luận\n2. Thực trạng\n3. Các biện pháp thực hiện\n"
                           "4. Thực nghiệm sư phạm"),
        ("III", "KẾT LUẬN VÀ KIẾN NGHỊ", "1. Ưu điểm và hạn chế\n2. Phương hướng khắc phục\n"
                                         "3. Khả năng triển khai rộng rãi"),
        ("IV", "TÀI LIỆU THAM KHẢO", ""),
    ]
    for i, (roman, name, body) in enumerate(sections):
        x = w * 0.05 + i * w * 0.235
        card = c.box(f"AgendaCard_{i+1}", x, h * 0.34, w * 0.20, h * 0.50, WHITE,
                     shape=MSO_SHAPE_RECTANGLE)
        ring = c.box(f"!!num0{i+1}", x + w * 0.065, h * 0.26, 68, 68, PINK, shape=MSO_SHAPE_OVAL)
        _style_text(ring, roman, 18, WHITE, bold=True, align=2, margin_lr=2, margin_tb=18)
        head = c.text(f"AgendaHead_{i+1}", x + 8, h * 0.42, w * 0.20 - 16, h * 0.12,
                      name, 15, PINK_DEEP, align=2)
        txt = c.text(f"AgendaTxt_{i+1}", x + 14, h * 0.55, w * 0.20 - 28, h * 0.26,
                     body, 11, BODY, bold=False)
        c.cards.append(card)
        c.bars.append([ring, head, txt])
    c.divider = c.box("!!glass_panel", w * 0.42, h * 0.235, w * 0.16, 5, ORANGE,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 3 Chia phần I
    c = slide(); c.divider_slide("I. MỞ ĐẦU", "boy_student.png", "!!boy")
    total += c.finish(preset_map, click_mode, items_per_click)

    # 4 Tính cấp thiết
    c = slide(); c.header("1. TÍNH CẤP THIẾT CỦA ĐỀ TÀI")
    left = c.text("NeedLeft", w * 0.07, h * 0.24, w * 0.42, h * 0.24,
                  "Chủ đề “Đường tròn” là nội dung quan trọng, có tính trừu tượng và liên kết "
                  "chặt chẽ, đòi hỏi học sinh phải linh hoạt trong tư duy để phân tích, chứng minh.",
                  15, BODY, bold=False)
    right = c.text("NeedRight", w * 0.52, h * 0.44, w * 0.42, h * 0.26,
                   "Thực tế hiện nay, nhiều học sinh còn thiếu hứng thú với kiến thức trừu tượng, "
                   "kỹ năng tổng hợp và vận dụng chưa tốt, việc đánh giá – theo dõi tiến trình "
                   "học tập vẫn còn thủ công.", 15, BODY, bold=False)
    c.pic("!!bulb", "bulb_book.png", w * 0.08, h * 0.54, w * 0.30, h * 0.40)
    c.cards = [left, right]
    total += c.finish(preset_map, click_mode, items_per_click)

    # 5 Mục tiêu ghim 4 màu
    c = slide(); c.header("2. MỤC TIÊU NGHIÊN CỨU")
    colors = [ORANGE, BLUE, GREEN, YELLOW]
    icons = ["◎", "▦", "◷", "★"]
    for i in range(4):
        x = w * 0.06 + i * w * 0.23
        base = c.box(f"PinBase_{i+1}", x, h * 0.58, w * 0.20, h * 0.10, colors[i], shape=52)
        pin = c.box(f"Pin_{i+1}", x + w * 0.05, h * 0.30, 96, 96, colors[i], shape=MSO_SHAPE_OVAL)
        _style_text(pin, icons[i], 30, WHITE, bold=True, align=2, margin_lr=2, margin_tb=26)
        txt = c.text(f"PinTxt_{i+1}", x, h * 0.72, w * 0.20, h * 0.08,
                     f"Mục tiêu {i+1}", 14, INK, align=2)
        c.cards.append(pin)
        c.bars.append([base, txt])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 6 Đối tượng và phương pháp
    c = slide(); c.header("3. ĐỐI TƯỢNG VÀ PHƯƠNG PHÁP THỰC HIỆN")
    p1 = c.pill("ObjPill", w * 0.07, h * 0.24, w * 0.24, "3.1. Đối tượng")
    t1 = c.text("ObjTxt", w * 0.07, h * 0.35, w * 0.40, h * 0.10,
                "Học sinh khối 8 tại trường THCS", 15, BODY, bold=False)
    p2 = c.pill("MethodPill", w * 0.07, h * 0.50, w * 0.34, "3.2. Phương pháp thực hiện:")
    t2 = c.text("MethodTxt", w * 0.07, h * 0.61, w * 0.42, h * 0.16,
                "Thống kê – xử lý dữ liệu, phân tích và đánh giá hiệu quả.", 15, BODY, bold=False)
    frame = c.box("ClassFrame", w * 0.56, h * 0.24, w * 0.37, h * 0.58, WHITE,
                  border=PINK, bw=2.5)
    pic = c.pic("ClassPhoto", "deck_teacher.jpg", w * 0.565, h * 0.25, w * 0.36, h * 0.56)
    c.cards = [p1, p2, frame]
    c.bars = [[t1], [t2], [pic]]
    total += c.finish(preset_map, click_mode, items_per_click)

    # 7 Chia phần II
    c = slide(); c.divider_slide("II. NỘI DUNG\nBIỆN PHÁP", "bulb_book.png", "!!bulb",
                                 left_art=False)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 8 Cơ sở lý luận ảnh + chữ
    c = slide(); c.header("1. CƠ SỞ LÝ LUẬN")
    frame = c.box("TheoryFrame", w * 0.07, h * 0.26, w * 0.34, h * 0.56, WHITE,
                  border=PINK, bw=2.5)
    pic = c.pic("TheoryPhoto", "deck_teacher.jpg", w * 0.075, h * 0.27, w * 0.33, h * 0.54)
    txt = c.text("TheoryTxt", w * 0.48, h * 0.28, w * 0.44, h * 0.52,
                 "\n".join(["Điền nội dung vào đây."] * 7), 15, BODY, bold=False)
    c.cards = [frame, txt]
    c.bars = [[pic], []]
    total += c.finish(preset_map, click_mode, items_per_click)

    # 9 Cơ sở lý luận mũ tốt nghiệp trên sách
    c = slide(); c.header("1. CƠ SỞ LÝ LUẬN")
    cap = c.box("GradCap", w * 0.32, h * 0.30, w * 0.36, h * 0.16, _rgb(41, 37, 36), shape=4)
    c.hub.append(cap)
    book_colors = [GREEN, YELLOW, RED := _rgb(239, 68, 68), ORANGE, GREEN, YELLOW, RED]
    for i, col in enumerate(book_colors):
        book = c.box(f"BookSpine_{i+1}", w * (0.38 + i * 0.035), h * 0.48, w * 0.028,
                     h * 0.26, col, shape=MSO_SHAPE_RECTANGLE)
        c.bars.append([book])
    labels = [(0.08, 0.34, "Nội dung 1", 3), (0.08, 0.62, "Nội dung 2", 3),
              (0.78, 0.34, "Nội dung 3", 1), (0.78, 0.62, "Nội dung 4", 1)]
    for i, (x, y, label, align) in enumerate(labels):
        txt = c.text(f"TheoryLabel_{i+1}", w * x, h * y, w * 0.15, h * 0.08, label, 14,
                     BODY, bold=False, align=align)
        c.cards.append(txt)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 10 Thực trạng
    c = slide(); c.header("2. THỰC TRẠNG")
    pill = c.pill("SurveyPill", w * 0.07, h * 0.22, w * 0.58,
                  "KHẢO SÁT 2 ĐỐI TƯỢNG: GIÁO VIÊN VÀ HỌC SINH")
    txt = c.text("SurveyTxt", w * 0.07, h * 0.36, w * 0.86, h * 0.34,
                 "• Kết quả khảo sát ban đầu (bài kiểm tra chẩn đoán 10 câu): điểm TB = 4,8/10, "
                 "% đạt ≥5 = 26%.\n"
                 "• Năng lực chứng minh hình học: chỉ có 3–5 em có thể lập luận logic tương đối "
                 "tốt; phần lớn học sinh gặp khó khi chuyển từ hình vẽ sang kí hiệu và ngôn ngữ toán học.",
                 16, BODY, bold=False)
    c.pic("!!bulb", "bulb_book.png", w * 0.40, h * 0.72, w * 0.20, h * 0.24)
    c.cards = [pill, txt]
    total += c.finish(preset_map, click_mode, items_per_click)

    # 11-13 Ba biện pháp
    measures = [
        ("BIỆN PHÁP 1 – DẠY HỌC KHÁM PHÁ CÓ HƯỚNG DẪN KẾT HỢP GEOGEBRA VÀ MÔ HÌNH TRỰC QUAN",
         "1. Khởi động (5–7 phút):\nCho học sinh quan sát hình ảnh thực tế (ví dụ: bánh xe, đồng hồ) "
         "và đặt câu hỏi kích thích: “Tại sao kim đồng hồ tạo ra cung như vậy? Có gì đặc biệt giữa "
         "góc ở tâm và góc nội tiếp?”", "alarm_clock.png", "!!clock"),
        ("BIỆN PHÁP 2 – RÈN KĨ NĂNG CHỨNG MINH HÌNH HỌC THEO TIẾN TRÌNH "
         "“ĐẶT VẤN ĐỀ – GIẢ THIẾT – PHÂN TÍCH – CHỨNG MINH”",
         "1. Dạy mẫu (10 phút):\nNêu 1 ví dụ chứng minh.\n\n"
         "2. Hoạt động rèn luyện có cấu trúc (30 phút):\nCho học sinh phân biệt được cấu trúc.\n\n"
         "3. Phản hồi và củng cố (5–10 phút):\nThu một số mẫu và sửa lỗi.", None, None),
        ("BIỆN PHÁP 3 – DẠY HỌC THEO DỰ ÁN NHỎ “ỨNG DỤNG ĐƯỜNG TRÒN TRONG ĐỜI SỐNG "
         "VÀ NGHỆ THUẬT” + ĐÁNH GIÁ ĐA DẠNG",
         "1. Phát động dự án (tiết 1):\nĐiền nội dung vào đây.\n\n"
         "2. Thực hiện (2–3 tiết + giờ ngoại khóa):\nĐiền nội dung vào đây.\n\n"
         "3. Trưng bày & đánh giá:\nĐiền nội dung vào đây.", "boy_student.png", "!!boy"),
    ]
    for title, body, art, art_name in measures:
        c = slide(); c.header("3. CÁC BIỆN PHÁP THỰC HIỆN")
        pill = c.pill("MeasurePill", w * 0.07, h * 0.20, w * 0.86, title, size=13)
        txt = c.text("MeasureTxt", w * 0.07, h * 0.34, w * (0.62 if art else 0.86), h * 0.56,
                     body, 15, BODY, bold=False)
        c.cards = [pill, txt]
        if art:
            c.pic(art_name, art, w * 0.76, h * 0.40, w * 0.18, h * 0.48)
        total += c.finish(preset_map, click_mode, items_per_click)

    # 14 Thực nghiệm sư phạm
    c = slide(); c.header("4. THỰC NGHIỆM SƯ PHẠM")
    txt = c.text("ExpTxt", w * 0.30, h * 0.30, w * 0.40, h * 0.10,
                 "Điền nội dung vào đây.", 16, BODY, bold=False, align=2)
    c.pic("!!bulb", "bulb_book.png", w * 0.08, h * 0.52, w * 0.26, h * 0.40)
    c.pic("!!boy", "boy_student.png", w * 0.74, h * 0.46, w * 0.18, h * 0.48)
    c.cards = [txt]
    total += c.finish(preset_map, click_mode, items_per_click)

    # 15 Chia phần III
    c = slide(); c.divider_slide("III. KẾT LUẬN\nVÀ KIẾN NGHỊ", "pink_books.png",
                                 "!!pink_books")
    total += c.finish(preset_map, click_mode, items_per_click)

    # 16 Ưu điểm và hạn chế
    c = slide(); c.header("1. ƯU ĐIỂM VÀ HẠN CHẾ")
    p1 = c.pill("ProsPill", w * 0.42, h * 0.24, w * 0.26, "1.1. ƯU ĐIỂM:")
    t1 = c.text("ProsTxt", w * 0.42, h * 0.35, w * 0.50, h * 0.12,
                "Điền nội dung vào đây.", 15, BODY, bold=False)
    p2 = c.pill("ConsPill", w * 0.07, h * 0.56, w * 0.26, "1.2. HẠN CHẾ:")
    t2 = c.text("ConsTxt", w * 0.07, h * 0.67, w * 0.40, h * 0.12,
                "Điền nội dung vào đây.", 15, BODY, bold=False)
    c.pic("!!bulb", "bulb_book.png", w * 0.08, h * 0.26, w * 0.26, h * 0.24)
    c.pic("!!clock", "alarm_clock.png", w * 0.68, h * 0.58, w * 0.18, h * 0.36)
    c.cards = [p1, p2]
    c.bars = [[t1], [t2]]
    total += c.finish(preset_map, click_mode, items_per_click)

    # 17 Phương hướng khắc phục
    c = slide(); c.header("2. PHƯƠNG HƯỚNG KHẮC PHỤC")
    txt = c.text("FixTxt", w * 0.20, h * 0.30, w * 0.50, h * 0.44,
                 "• Phương hướng 1:\n\n• Phương hướng 2\n\n• Phương hướng 3",
                 16, BODY, bold=False)
    c.pic("!!boy", "boy_student.png", w * 0.04, h * 0.42, w * 0.15, h * 0.48)
    c.pic("!!bulb", "bulb_book.png", w * 0.78, h * 0.56, w * 0.18, h * 0.36)
    c.cards = [txt]
    total += c.finish(preset_map, click_mode, items_per_click)

    # 18 Khả năng triển khai
    c = slide(); c.header("3. KHẢ NĂNG TRIỂN KHAI RỘNG RÃI")
    panel = c.box("!!glass_panel", w * 0.07, h * 0.30, w * 0.46, h * 0.52, WHITE,
                  border=_rgb(217, 180, 140), bw=2.0)
    txt = c.text("DeployTxt", w * 0.11, h * 0.38, w * 0.38, h * 0.40,
                 "Giải pháp có thể triển khai ở tất cả các trường THCS vì:\n\n"
                 "• Công cụ miễn phí, dễ tiếp cận.\n\n"
                 "• Phù hợp với chương trình GDPT 2018.", 15, BODY, bold=False)
    frame = c.box("SchoolFrame", w * 0.59, h * 0.30, w * 0.35, h * 0.52, WHITE,
                  border=PINK, bw=2.5)
    pic = c.pic("SchoolPhoto", "deck_teacher.jpg", w * 0.595, h * 0.31, w * 0.34, h * 0.50)
    c.cards = [panel, frame]
    c.bars = [[txt], [pic]]
    total += c.finish(preset_map, click_mode, items_per_click)

    # 19 Tài liệu tham khảo
    c = slide(); c.divider_slide("IV. TÀI LIỆU\nTHAM KHẢO", "bulb_book.png", "!!bulb",
                                 left_art=False)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 20 Cảm ơn khép vòng về bìa
    c = slide(); c.pink_bg()
    c.pic("!!pink_books", "pink_books.png", w * 0.58, h * 0.18, w * 0.40, h * 0.70)
    c.title = c.text("!!title_main", w * 0.06, h * 0.30, w * 0.50, h * 0.36,
                     "CẢM ƠN BAN\nGIÁM KHẢO\nĐÃ NGHE VÀ\nTHEO DÕI", 38, WHITE)
    pill = c.box("!!pill_sub", w * 0.06, h * 0.72, w * 0.34, h * 0.08, WHITE)
    _style_text(pill, meta.get("author", "Giáo viên: ..."), 13, PINK_DEEP, bold=True, align=2)
    c.cards = [pill]
    c.divider = c.box("!!glass_panel", w * 0.06, h * 0.68, w * 0.16, 5, WHITE,
                      shape=MSO_SHAPE_RECTANGLE)
    total += c.finish(preset_map, click_mode, items_per_click)
    return total
