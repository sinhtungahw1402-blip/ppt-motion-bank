"""Bộ slide Morph xuyên suốt 'Lễ hội cúng bến nước' học từ video thầy gửi.

Ngôn ngữ hình ảnh trong video: nền kem họa tiết thổ cẩm mờ, dải thổ cẩm màu
rực chạy dọc mép (đổi bên qua từng phần), thanh tiêu đề cam, chiêng đồng bay
từ phải sang trái, mặt trống đồng mờ góc, thẻ nội dung trắng viền cam xuất
hiện so le, ảnh khung vàng. Mọi đối tượng dùng chung mang tên !! và biến đổi
qua từng slide liên tiếp dưới chuyển cảnh Morph như bộ isometric.
Nội dung tóm lược từ chính video; họa tiết vẽ gốc.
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

CREAM = _rgb(250, 243, 227)
PANEL = _rgb(255, 253, 248)
ORANGE = _rgb(234, 88, 12)
ORANGE_SOFT = _rgb(255, 237, 213)
INK = _rgb(69, 26, 3)
BODY = _rgb(87, 83, 78)
WHITE = _rgb(255, 255, 255)
GOLD = _rgb(180, 83, 9)


class Fest:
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
        tb = _add_textbox(self.s, name, x, y, w, h, txt, size, color, bold=bold, align=align)
        try:
            tb.TextFrame.TextRange.Font.Name = "Georgia"
        except Exception:
            pass
        return tb

    def pic(self, name, filename, x, y, w, h):
        path = get_asset_image_path(filename)
        if not path:
            return self.box(name, x, y, w, h, ORANGE_SOFT, border=ORANGE)
        try:
            pic = self.s.Shapes.AddPicture(path, False, True, x, y, w, h)
            pic.Name = name
            return pic
        except Exception:
            return self.box(name, x, y, w, h, ORANGE_SOFT, border=ORANGE)

    def backdrop(self, border_side="left", gong_x=0.78, drum=False):
        """Nền kem + dải thổ cẩm + chiêng dùng chung Morph."""
        _set_bg(self.s, CREAM)
        self.box("!!bg_panel", 0, 0, self.w, self.h, CREAM, shape=MSO_SHAPE_RECTANGLE)
        # họa tiết thoi mờ giữa nền
        for i in range(6):
            self.box(f"Pattern_{i+1}", self.w * (0.10 + i * 0.15), self.h * 0.44,
                     54, 54, ORANGE_SOFT, shape=4, transparency=0.55, rotation=45)
        bx = 0 if border_side == "left" else self.w * 0.955
        self.pic("!!tho_cam", "festival_border.png", bx, 0, self.w * 0.045, self.h)
        self.pic("!!gongs", "festival_gongs.png", self.w * gong_x, self.h * 0.03,
                 self.w * 0.19, self.h * 0.11)
        if drum:
            self.pic("!!drum", "festival_drum.png", -self.w * 0.06, -self.h * 0.10,
                     self.w * 0.30, self.w * 0.30)
        else:
            self.pic("!!drum", "festival_drum.png", self.w * 0.84, self.h * 0.72,
                     self.w * 0.20, self.w * 0.20)

    def header(self, title: str, subtitle: str = "", border_side="left", gong_x=0.78):
        self.backdrop(border_side=border_side, gong_x=gong_x)
        bar = self.box("!!header_bar", self.w * 0.10, self.h * 0.06, self.w * 0.62,
                       self.h * 0.10, ORANGE, shape=MSO_SHAPE_RECTANGLE)
        self.hub.append(bar)
        self.title = self.text("!!section_title", self.w * 0.12, self.h * 0.082,
                               self.w * 0.58, self.h * 0.07, title, 21, WHITE)
        if subtitle:
            sub = self.text("SectionSub", self.w * 0.12, self.h * 0.17, self.w * 0.58,
                            self.h * 0.06, subtitle, 14, ORANGE)
            self.bars.append([sub])
        self.divider = self.box("!!glass_panel", self.w * 0.10, self.h * 0.235,
                                self.w * 0.20, 4, ORANGE, shape=MSO_SHAPE_RECTANGLE)

    def card(self, prefix, x, y, w, h, heading, body):
        card = self.box(f"{prefix}Card", x, y, w, h, PANEL, border=ORANGE, bw=1.5)
        head = self.box(f"{prefix}Head", x + 10, y + 10, w - 20, self.h * 0.07, ORANGE)
        _style_text(head, heading, 13.5, WHITE, bold=True, align=2)
        txt = self.text(f"{prefix}Body", x + 14, y + self.h * 0.10, w - 28, h - self.h * 0.12,
                        body, 12, BODY, bold=False)
        self.cards.append(card)
        self.bars.append([head, txt])
        return card

    def photo(self, prefix, x, y, w, h, caption):
        frame = self.box(f"{prefix}Frame", x - 5, y - 5, w + 10, h + 10, PANEL,
                         border=GOLD, bw=2.5, shape=MSO_SHAPE_RECTANGLE)
        pic = self.pic(f"{prefix}Photo", "deck_heritage.jpg", x, y, w, h)
        cap = self.text(f"{prefix}Cap", x, y + h + 10, w, self.h * 0.06, caption,
                        11, BODY, bold=False, align=2)
        self.cards.append(frame)
        self.bars.append([pic, cap])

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


def build_festival_deck(new_slide: Callable, w: float, h: float,
                        meta: Dict[str, str], prof: Dict[str, Any],
                        preset_map, click_mode, items_per_click) -> int:
    total = 0

    def slide() -> Fest:
        return Fest(new_slide(), w, h, prof)

    # 1 Bìa: tiêu đề thư pháp + ché rượu cần + dải thổ cẩm đáy
    c = slide(); c.backdrop(border_side="left", gong_x=0.78)
    c.pic("!!jar", "festival_jar.png", w * 0.06, h * 0.34, w * 0.16, h * 0.56)
    c.title = c.text("!!title_main", w * 0.24, h * 0.30, w * 0.68, h * 0.22,
                     meta.get("deck_title", "Lễ hội cúng bến nước"), 44, ORANGE, align=2)
    pill = c.box("!!pill_sub", w * 0.36, h * 0.55, w * 0.44, h * 0.09, ORANGE)
    _style_text(pill, meta.get("subtitle", "Văn hóa Tây Nguyên"), 15, WHITE, bold=True, align=2)
    author = c.text("CoverAuthor", w * 0.30, h * 0.68, w * 0.56, h * 0.07,
                    meta.get("author", ""), 13, BODY, bold=False, align=2)
    c.cards = [pill]; c.bars = [[author]]
    total += c.finish(preset_map, click_mode, items_per_click)

    # 2 Thời gian & địa điểm (thổ cẩm trái, chiêng phải, ảnh khung vàng)
    c = slide(); c.header("1. THỜI GIAN & ĐỊA ĐIỂM", border_side="left", gong_x=0.78)
    c.card("Time", w * 0.10, h * 0.30, w * 0.46, h * 0.30, "Thời gian tổ chức",
           "- Lễ cúng bến nước của người Ê-đê thường được tổ chức hàng năm.\n"
           "- Thường diễn ra vào đầu mùa khô (tháng 3 – tháng 4) hoặc sau mùa gieo trồng.")
    c.card("Place", w * 0.10, h * 0.64, w * 0.46, h * 0.28, "Địa điểm",
           "- Tổ chức tại bến nước – nơi lấy nước sinh hoạt của buôn.\n"
           "- Phổ biến ở các dân tộc Ê-đê, Ba Na, Gia Rai, Xơ Đăng… tại Tây Nguyên.")
    c.photo("Fest", w * 0.62, h * 0.32, w * 0.32, h * 0.40, "Buôn làng bên bến nước")
    total += c.finish(preset_map, click_mode, items_per_click)

    # 3 Nguồn gốc (thổ cẩm phải, chiêng trái — Morph bay qua)
    c = slide(); c.header("2. NGUỒN GỐC & Ý NGHĨA", "Nguồn gốc của lễ hội",
                          border_side="right", gong_x=0.04)
    c.card("Origin1", w * 0.06, h * 0.32, w * 0.27, h * 0.56, "Tín ngưỡng thờ thần Nước",
           "Người dân tin rằng mỗi bến nước đều có một vị thần cai quản, quyết định "
           "nguồn nước có trong lành và dồi dào hay không.")
    c.card("Origin2", w * 0.36, h * 0.32, w * 0.27, h * 0.56, "Câu chuyện của tổ tiên",
           "Khi lập buôn sạch để duy trì cuộc sống, tổ tiên phải đi tìm nguồn nước "
           "sạch để duy trì cuộc sống, từ đó lễ cúng bến nước trở thành phong tục "
           "truyền từ đời này sang đời khác.")
    c.card("Origin3", w * 0.66, h * 0.32, w * 0.27, h * 0.56, "Đời sống nông nghiệp",
           "Nước quyết định mùa màng, sinh hoạt và chăn nuôi. Vì vậy mỗi năm buôn "
           "làng tổ chức một lễ cúng để cầu cho mùa mưa thuận gió hòa.")
    total += c.finish(preset_map, click_mode, items_per_click)

    # 4 Ý nghĩa tâm linh & văn hóa (dải thổ cẩm đáy)
    c = slide(); c.header("2. NGUỒN GỐC & Ý NGHĨA", "Ý nghĩa tâm linh & văn hóa",
                          border_side="right", gong_x=0.78)
    panel = c.box("!!glass_panel", w * 0.08, h * 0.30, w * 0.84, h * 0.58, ORANGE_SOFT,
                  transparency=0.25)
    c.hub.append(panel)
    c.card("Spirit", w * 0.12, h * 0.36, w * 0.34, h * 0.46, "Tâm linh",
           "- Tạ ơn thần Nước đã mang lại nguồn sống cho buôn làng.\n"
           "- Cầu mưa thuận gió hòa, mùa màng bội thu.\n"
           "- Xin thần phù hộ sức khỏe, hạnh phúc, bình an.")
    c.card("Culture", w * 0.50, h * 0.36, w * 0.38, h * 0.46, "Văn hóa",
           "- Gìn giữ truyền thống tổ tiên, thể hiện lòng biết ơn.\n"
           "- Gắn kết cộng đồng qua múa xoang, uống rượu cần.\n"
           "- Bảo tồn bản sắc văn hóa đặc trưng Tây Nguyên.")
    total += c.finish(preset_map, click_mode, items_per_click)

    # 5 Nghi thức & nghi lễ chính (3 cột)
    c = slide(); c.header("A. NGHI THỨC & NGHI LỄ CHÍNH", border_side="left", gong_x=0.04)
    c.card("Rite1", w * 0.06, h * 0.32, w * 0.27, h * 0.56, "1. Lễ cúng bến nước",
           "- Già làng hoặc thầy cúng chủ trì buổi lễ.\n- Dâng lễ vật: gà luộc, thịt lợn, "
           "cơm lam, rượu cần, hoa trái.\n- Đọc lời khấn mời thần Nước về chứng giám.")
    c.card("Rite2", w * 0.36, h * 0.32, w * 0.27, h * 0.56, "2. Lễ rước nước mới",
           "- Thanh niên dùng ché hoặc ghè mang ra bến nước lấy dòng nước đầu tiên.\n"
           "- Nước mới được mang về nhà rông hoặc nhà dài để mọi người cùng chia sẻ.")
    c.card("Rite3", w * 0.66, h * 0.32, w * 0.27, h * 0.56, "3. Lễ đánh dấu & trang trí",
           "- Người dân dọn dẹp, làm sạch bến.\n- Dựng cột lễ, buộc vải đỏ, treo hoa lá "
           "để tỏ lòng kính trọng thần linh.")
    total += c.finish(preset_map, click_mode, items_per_click)

    # 6 Trò chơi dân gian (trục tròn ảnh nối nhau)
    c = slide(); c.header("C. TRÒ CHƠI DÂN GIAN TIÊU BIỂU", border_side="left", gong_x=0.78)
    axis = c.box("!!glass_panel", w * 0.14, h * 0.74, w * 0.72, 5, ORANGE,
                 shape=MSO_SHAPE_RECTANGLE)
    c.hub.append(axis)
    games = [("1. Múa xoang", "Phụ nữ và thanh niên nhảy xoang vòng quanh bếp lửa, "
              "đi kèm nhịp cồng chiêng vang đặc trưng Tây Nguyên."),
             ("2. Hát dân ca – kể sử thi", "Các nghệ nhân hát dân ca, kể chuyện sử thi "
              "và truyền thuyết về buôn làng."),
             ("3. Uống rượu cần", "Mọi người quây quần bên ché rượu cần, ăn cơm lam, "
              "gà nướng, thể hiện tinh thần đoàn kết.")]
    for i, (head, body) in enumerate(games):
        x = w * 0.08 + i * w * 0.30
        c.card(f"Game{i+1}", x, h * 0.32, w * 0.27, h * 0.34, head, body)
        node = c.box(f"GameNode_{i+1}", x + w * 0.09, h * 0.68, 76, 76, ORANGE,
                     shape=MSO_SHAPE_OVAL)
        _style_text(node, str(i + 1), 22, WHITE, bold=True, align=2, margin_lr=2, margin_tb=18)
        c.cards.append(node)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 7 Trò chơi tiếp (dải ảnh thổ cẩm đáy)
    c = slide(); c.header("C. TRÒ CHƠI DÂN GIAN TIÊU BIỂU", border_side="left", gong_x=0.04)
    items = [("Kéo co", "Thể hiện sức mạnh và tinh thần đồng đội."),
             ("Ném còn", "Cầu may mắn, tài lộc."),
             ("Đi cà kheo, đẩy gậy, thi giã gạo", "Không khí hội hè rộn ràng, gắn kết các nhóm tuổi."),
             ("Đánh cồng chiêng, thi múa xoang", "Một số nơi có thi đánh cồng chiêng, thi múa xoang giữa các buôn.")]
    for i, (head, body) in enumerate(items):
        x = w * 0.08 + (i % 2) * w * 0.44
        y = h * (0.32 + (i // 2) * 0.24)
        c.card(f"Play{i+1}", x, y, w * 0.40, h * 0.20, head, body)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 8 Trang phục truyền thống (trống đồng mờ trái, thổ cẩm phải)
    c = slide(); c.backdrop(border_side="right", gong_x=0.78, drum=True)
    bar = c.box("!!header_bar", w * 0.24, h * 0.06, w * 0.56, h * 0.10, ORANGE,
                shape=MSO_SHAPE_RECTANGLE)
    c.hub.append(bar)
    c.title = c.text("!!section_title", w * 0.26, h * 0.082, w * 0.52, h * 0.07,
                     "4. TRANG PHỤC & ẨM THỰC", 21, WHITE, align=2)
    sub = c.text("SectionSub", w * 0.26, h * 0.17, w * 0.52, h * 0.06,
                 "A. Trang phục truyền thống", 14, ORANGE, align=2)
    c.bars.append([sub])
    c.divider = c.box("!!glass_panel", w * 0.42, h * 0.235, w * 0.20, 4, ORANGE,
                      shape=MSO_SHAPE_RECTANGLE)
    c.card("Male", w * 0.08, h * 0.32, w * 0.36, h * 0.52, "1. Trang phục nam giới",
           "- Thường mặc khố và áo choàng làm từ vải thổ cẩm.\n"
           "- Hoa văn chủ đạo: đường kẻ đỏ – đen – trắng, thể hiện sự mạnh mẽ.\n"
           "- Một số dân tộc còn quấn khăn và đeo đồ trang sức bằng đồng, bạc.")
    c.card("Female", w * 0.48, h * 0.32, w * 0.36, h * 0.52, "2. Trang phục nữ giới",
           "- Phụ nữ mặc váy thổ cẩm quấn dài và áo chui đầu màu đen hoặc xanh đậm.\n"
           "- Hoa văn hình tam giác, sóng nước, mặt trời tượng trưng cho sự sinh sôi, may mắn.")
    total += c.finish(preset_map, click_mode, items_per_click)

    # 9 Ẩm thực (chiêng hai bên)
    c = slide(); c.header("4. TRANG PHỤC & ẨM THỰC", "B. Ẩm thực đặc trưng trong lễ hội",
                          border_side="right", gong_x=0.04)
    c.card("Food1", w * 0.06, h * 0.34, w * 0.27, h * 0.52, "1. Cơm lam",
           "- Gạo nếp được cho vào ống tre, nướng trên bếp than.\n"
           "- Hương thơm của tre hòa với gạo tạo vị đặc trưng núi rừng Tây Nguyên.")
    c.photo("Food", w * 0.38, h * 0.34, w * 0.24, h * 0.36, "Mâm lễ vật")
    c.card("Food2", w * 0.67, h * 0.34, w * 0.27, h * 0.52, "2. Gà nướng – heo nướng",
           "- Được tẩm ướp bằng muối, ớt rừng, lá é, sả.\n"
           "- Nướng trên than hồng, hương vị đặc trưng của người Tây Nguyên.")
    total += c.finish(preset_map, click_mode, items_per_click)

    # 10 Ẩm thực tiếp + ché Morph bay về
    c = slide(); c.header("4. TRANG PHỤC & ẨM THỰC", "B. Ẩm thực đặc trưng trong lễ hội",
                          border_side="left", gong_x=0.78)
    c.pic("!!jar", "festival_jar.png", w * 0.42, h * 0.34, w * 0.14, h * 0.50)
    c.card("Food3", w * 0.06, h * 0.34, w * 0.32, h * 0.52, "3. Rượu cần",
           "- Thức uống quan trọng nhất trong lễ hội, được ủ từ nếp, men lá rừng và vỏ cây.\n"
           "- Mọi người quây quần uống chung, thể hiện tinh thần đoàn kết của buôn làng.")
    c.card("Food4", w * 0.62, h * 0.34, w * 0.32, h * 0.52, "4. Các món từ nông sản địa phương",
           "- Khoai lang, bắp nướng, rau rừng luộc, cá suối nướng.\n"
           "- Nguyên liệu đơn giản nhưng gắn liền với đời sống các dân tộc Tây Nguyên.")
    total += c.finish(preset_map, click_mode, items_per_click)

    # 11 Ý nghĩa văn hóa (dải ảnh trên, hai thẻ dưới)
    c = slide(); c.header("Ý NGHĨA VĂN HÓA CỦA TRANG PHỤC & ẨM THỰC",
                          border_side="left", gong_x=0.04)
    c.photo("Mean", w * 0.38, h * 0.30, w * 0.24, h * 0.30, "Cùng chia sẻ")
    c.card("Mean1", w * 0.06, h * 0.34, w * 0.28, h * 0.44, "Trang phục",
           "Thể hiện bản sắc của từng dân tộc, sự khéo léo của phụ nữ và tinh thần "
           "tôn kính thần linh.")
    c.card("Mean2", w * 0.66, h * 0.34, w * 0.28, h * 0.44, "Ẩm thực",
           "Cho thấy sự gắn bó với núi rừng, với nông nghiệp và tinh thần cộng đồng "
           "qua việc cùng ăn – cùng uống – cùng chia sẻ.")
    total += c.finish(preset_map, click_mode, items_per_click)

    # 12 Kết luận
    c = slide(); c.header("5. KẾT LUẬN (CẢM NHẬN & BẢO TỒN VĂN HÓA)",
                          border_side="right", gong_x=0.78)
    panel = c.box("!!glass_panel", w * 0.08, h * 0.30, w * 0.84, h * 0.58, ORANGE_SOFT,
                  transparency=0.25)
    c.hub.append(panel)
    c.card("Concl1", w * 0.12, h * 0.36, w * 0.38, h * 0.46, "Lễ hội giúp chúng em hiểu hơn về",
           "- Lòng biết ơn thiên nhiên và sự phụ thuộc của con người vào nguồn nước.\n"
           "- Đoàn kết cộng đồng – mọi người cùng chung tay chuẩn bị và tham gia.\n"
           "- Nét đẹp văn hóa Tây Nguyên qua cồng chiêng, trang phục, ẩm thực.")
    c.card("Concl2", w * 0.54, h * 0.36, w * 0.34, h * 0.46, "Tầm quan trọng của việc bảo tồn",
           "- Giữ gìn bản sắc văn hóa dân tộc.\n"
           "- Giúp thế hệ trẻ hiểu và tự hào về truyền thống.\n"
           "- Góp phần phát triển du lịch, giới thiệu văn hóa Việt Nam với bạn bè quốc tế.")
    total += c.finish(preset_map, click_mode, items_per_click)

    # 13 Cảm ơn Morph khép vòng về bìa
    c = slide(); c.backdrop(border_side="left", gong_x=0.78)
    c.pic("!!jar", "festival_jar.png", w * 0.06, h * 0.34, w * 0.16, h * 0.56)
    c.title = c.text("!!title_main", w * 0.24, h * 0.32, w * 0.68, h * 0.20,
                     "Cảm ơn đã theo dõi!", 44, ORANGE, align=2)
    pill = c.box("!!pill_sub", w * 0.36, h * 0.56, w * 0.44, h * 0.09, ORANGE)
    _style_text(pill, meta.get("subtitle", "Văn hóa Tây Nguyên"), 15, WHITE, bold=True, align=2)
    c.cards = [pill]
    total += c.finish(preset_map, click_mode, items_per_click)
    return total
