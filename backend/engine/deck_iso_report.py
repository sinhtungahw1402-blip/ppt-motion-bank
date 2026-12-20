"""Bộ mẫu Báo cáo tổng kết cuối năm — isometric xanh, Morph xuyên suốt.

Học kỹ thuật từ video mẫu thầy gửi (24,5 giây, ~18 slide): nền xanh dương
gradient, vệt sáng chéo, sân isometric, tấm kính mờ, số 01–04 khổ lớn,
thanh tiêu đề trên cùng cho slide nội dung nền trắng. Điểm cốt lõi tạo cảm
giác mượt là Morph thật: cùng một đối tượng (tên bắt đầu bằng !!) xuất hiện
ở slide liên tiếp với vị trí/kích thước khác nhau nên PowerPoint tự nội suy
chuyển động — sân isometric bay từ bìa xuống dải đáy rồi sang slide chia
phần, số mục lục phóng to thành số chia phần, thanh tiêu đề trượt vào và
giữ nguyên qua các slide nội dung, tấm kính biến hình thành thẻ/bảng/biểu đồ.

Nội dung, tranh và chữ đều là bản gốc tự vẽ/tự viết, chỉ học kỹ thuật bố cục
và chuyển động.
"""
from __future__ import annotations

from typing import Any, Callable, Dict, List

from backend.engine.ppt_connector import MSO_TRUE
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

# Bảng màu xanh isometric của mẫu
BLUE_DEEP = _rgb(0, 62, 214)
BLUE = _rgb(0, 110, 240)
BLUE_LIGHT = _rgb(56, 189, 248)
CYAN = _rgb(45, 224, 214)
GLASS = _rgb(20, 160, 230)
GLASS_LIGHT = _rgb(125, 230, 240)
WHITE = _rgb(255, 255, 255)
INK = _rgb(15, 42, 110)
BODY = _rgb(71, 85, 120)
VIOLET = _rgb(124, 58, 237)

PARALLELOGRAM = 2
CHEVRON = 52
HEXAGON = 10
DONUT = 18
PIE = 21
RIGHT_ARROW = 33


class Iso:
    def __init__(self, slide, w, h, prof):
        self.s, self.w, self.h, self.prof = slide, w, h, prof
        self.cards: List[Any] = []
        self.bars: List[List[Any]] = []
        self.hub: List[Any] = []
        self.title = None
        self.divider = None

    # -- primitive ---------------------------------------------------------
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

    def text(self, name, x, y, w, h, txt, size, color=WHITE, bold=True, align=1):
        return _add_textbox(self.s, name, x, y, w, h, txt, size, color,
                            bold=bold, align=align)

    def pic(self, name, filename, x, y, w, h):
        path = get_asset_image_path(filename)
        if not path:
            return self.box(name, x, y, w, h, GLASS, shape=MSO_SHAPE_OVAL)
        shp = self.s.Shapes.AddPicture(path, 0, -1, x, y, w, h)
        shp.Name = name
        return shp

    def gradient_bg(self):
        """Nền xanh gradient + vệt sáng chéo dùng chung cho Morph."""
        _set_bg(self.s, BLUE_DEEP)
        base = self.box("!!bg_panel", 0, 0, self.w, self.h, BLUE, shape=MSO_SHAPE_RECTANGLE)
        try:
            base.Fill.TwoColorGradient(1, 1)
            stops = base.Fill.GradientStops
            stops.Item(1).Color.RGB = BLUE_DEEP
            stops.Item(2).Color.RGB = BLUE_LIGHT
        except Exception:
            pass
        # vệt sáng chéo mờ (đối tượng Morph trượt nhẹ giữa các slide)
        self.box("!!streak_a", self.w * 0.55, -self.h * 0.10, self.w * 0.55, self.h * 0.16,
                 GLASS_LIGHT, shape=PARALLELOGRAM, transparency=0.55, rotation=-18)
        self.box("!!streak_b", self.w * 0.62, self.h * 0.78, self.w * 0.50, self.h * 0.14,
                 GLASS_LIGHT, shape=PARALLELOGRAM, transparency=0.65, rotation=-18)
        self.box("!!streak_c", -self.w * 0.08, self.h * 0.82, self.w * 0.34, self.h * 0.12,
                 CYAN, shape=PARALLELOGRAM, transparency=0.70, rotation=-18)
        # dải mỏng trên cùng: Morph nở thành thanh tiêu đề ở slide nội dung trắng
        self.box("!!header_bar", 0, 0, self.w, 6, BLUE_LIGHT, shape=MSO_SHAPE_RECTANGLE)

    def header_bar(self, title: str):
        """Thanh tiêu đề trên cùng cho slide nội dung nền trắng (Morph giữ nguyên)."""
        _set_bg(self.s, WHITE)
        bar = self.box("!!header_bar", 0, 0, self.w, self.h * 0.115, BLUE,
                       shape=MSO_SHAPE_RECTANGLE)
        try:
            bar.Fill.TwoColorGradient(1, 1)
            bar.Fill.GradientStops.Item(1).Color.RGB = BLUE_DEEP
            bar.Fill.GradientStops.Item(2).Color.RGB = BLUE_LIGHT
        except Exception:
            pass
        self.box("!!streak_a", self.w * 0.80, -self.h * 0.04, self.w * 0.30, self.h * 0.10,
                 GLASS_LIGHT, shape=PARALLELOGRAM, transparency=0.45, rotation=-18)
        self.title = self.text("!!header_title", self.w * 0.05, self.h * 0.022,
                               self.w * 0.7, self.h * 0.08, f"//  {title}", 21, WHITE)
        self.divider = self.box("!!glass_panel", 0, self.h * 0.115, self.w, 4,
                                CYAN, shape=MSO_SHAPE_RECTANGLE)

    def dots(self, active: int, total: int = 4):
        for i in range(total):
            d = self.box(f"Dot_{i+1}", self.w * 0.05 + i * 26, self.h * 0.93, 13, 13,
                         WHITE if i == active else GLASS_LIGHT, shape=MSO_SHAPE_OVAL,
                         transparency=0.0 if i == active else 0.55)
            self.hub.append(d)

    def finish(self, preset_map, click_mode, items_per_click) -> int:
        plan = [
            {"role": "title", "preset_id": self.prof["title"], "delay": 0.0},
            {"role": "divider", "preset_id": self.prof["divider"], "delay": 0.1},
            {"role": "cards", "preset_id": self.prof["cards"], "delay": 0.15, "stagger_delay": 0.14},
            {"role": "hub", "preset_id": self.prof["hub"], "delay": 0.3},
            {"role": "highlight_card", "preset_id": self.prof["emphasis"], "delay": 0.15},
        ]
        return _apply_plan_to_roles(
            self.s,
            {"title": [self.title] if self.title else [],
             "divider": [self.divider] if self.divider else [],
             "cards": self.cards, "_paired_bars": self.bars, "hub": self.hub,
             "highlight_card": [self.cards[0]] if self.cards else []},
            plan, preset_map, click_mode=click_mode, items_per_click=items_per_click)

    def glass(self, name, x, y, w, h, transparency=0.18):
        return self.box(name, x, y, w, h, GLASS, border=GLASS_LIGHT, bw=1.25,
                        transparency=transparency)


SECTIONS = [
    ("01", "REVIEW", "ĐÁNH GIÁ", "Nhìn lại toàn cảnh kết quả năm"),
    ("02", "SITUATION", "HOÀN THÀNH", "Những chỉ tiêu đã về đích"),
    ("03", "INSUFFICIENT", "THIẾU SÓT", "Tồn tại cần khắc phục"),
    ("04", "PLAN", "KẾ HOẠCH", "Định hướng và giải pháp năm tới"),
]


def _divider(ctx: Iso, idx: int):
    num, en, vi, desc = SECTIONS[idx]
    ctx.gradient_bg()
    ctx.pic("!!iso_platform", "iso_platform.png", ctx.w * 0.02, ctx.h * 0.30,
            ctx.w * 0.34, ctx.h * 0.51)
    panel = ctx.glass("!!glass_panel", ctx.w * 0.40, ctx.h * 0.30, ctx.w * 0.55, ctx.h * 0.42)
    big = ctx.text(f"!!num{num}", ctx.w * 0.72, ctx.h * 0.16, ctx.w * 0.24, ctx.h * 0.24,
                   num, 92, GLASS_LIGHT, align=2)
    en_t = ctx.text(f"DividerEn_{num}", ctx.w * 0.44, ctx.h * 0.40, ctx.w * 0.47, ctx.h * 0.08,
                    en, 17, GLASS_LIGHT, align=2)
    vi_t = ctx.text(f"!!section_title", ctx.w * 0.44, ctx.h * 0.48, ctx.w * 0.47, ctx.h * 0.14,
                    vi, 42, WHITE, align=2)
    desc_t = ctx.text(f"DividerDesc_{num}", ctx.w * 0.44, ctx.h * 0.63, ctx.w * 0.47, ctx.h * 0.08,
                      desc, 14, WHITE, bold=False, align=2)
    ctx.title = vi_t
    ctx.cards = [panel, big]
    ctx.bars = [[en_t, desc_t]]
    ctx.dots(idx)


def build_iso_report(new_slide: Callable, w: float, h: float, meta: Dict[str, str],
                     prof: Dict[str, Any], preset_map, click_mode, items_per_click) -> int:
    total = 0

    def slide() -> Iso:
        return Iso(new_slide(), w, h, prof)

    # 1 — Bìa: tiêu đề trái, sân isometric phải, vệt sáng chéo
    c = slide(); c.gradient_bg()
    c.title = c.text("!!title_main", w * 0.05, h * 0.30, w * 0.46, h * 0.16,
                     meta.get("deck_title", "MẪU BÁO CÁO").upper(), 44, WHITE)
    pill = c.box("!!pill_sub", w * 0.05, h * 0.47, w * 0.34, h * 0.085, CYAN)
    _style_text(pill, meta.get("subtitle", "TỔNG KẾT CUỐI NĂM").upper(), 16, INK, bold=True, align=2)
    author = c.text("CoverAuthor", w * 0.05, h * 0.58, w * 0.42, h * 0.08,
                    meta.get("author", ""), 14, GLASS_LIGHT, bold=False)
    c.pic("!!iso_platform", "iso_platform.png", w * 0.50, h * 0.14, w * 0.47, h * 0.70)
    c.cards = [pill]; c.bars = [[author]]; c.dots(0)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 2 — Lời nói đầu: tấm kính trung tâm, sân thu nhỏ xuống dải đáy
    c = slide(); c.gradient_bg()
    c.title = c.text("!!section_title", w * 0.30, h * 0.06, w * 0.40, h * 0.11,
                     "≋  LỜI NÓI ĐẦU  ≋", 30, WHITE, align=2)
    panel = c.glass("!!glass_panel", w * 0.14, h * 0.22, w * 0.72, h * 0.42)
    body = c.text("IntroBody", w * 0.19, h * 0.28, w * 0.62, h * 0.32,
                  "Năm qua, tập thể đơn vị đã nỗ lực vượt qua nhiều khó khăn, hoàn thành "
                  "các chỉ tiêu trọng tâm và đạt nhiều kết quả đáng ghi nhận. Báo cáo này "
                  "tổng kết toàn diện kết quả thực hiện, chỉ rõ ưu điểm, hạn chế và đề ra "
                  "phương hướng, nhiệm vụ cho năm tới.", 15, WHITE, bold=False, align=2)
    c.pic("!!iso_platform", "iso_platform.png", w * 0.06, h * 0.66, w * 0.30, h * 0.30)
    c.pic("!!iso_cylinder", "iso_cylinder.png", w * 0.42, h * 0.68, w * 0.16, h * 0.30)
    c.pic("!!iso_tower", "iso_tower.png", w * 0.66, h * 0.68, w * 0.16, h * 0.30)
    c.cards = [panel]; c.bars = [[body]]
    total += c.finish(preset_map, click_mode, items_per_click)

    # 3 — Nội dung: 4 thẻ kính 01–04, số sẽ phóng to ở slide chia phần
    c = slide(); c.gradient_bg()
    c.title = c.text("!!section_title", w * 0.32, h * 0.05, w * 0.36, h * 0.11,
                     "≋  NỘI DUNG  ≋", 30, WHITE, align=2)
    arts = ["iso_platform.png", "iso_cylinder.png", "iso_tower.png", "iso_platform.png"]
    for i, (num, en, vi, desc) in enumerate(SECTIONS):
        x = w * 0.06 + i * w * 0.23
        card = c.glass(f"AgendaCard_{num}", x, h * 0.30, w * 0.20, h * 0.56)
        big = c.text(f"!!num{num}", x, h * 0.20, w * 0.20, h * 0.16, num, 54,
                     GLASS_LIGHT, align=2)
        en_t = c.text(f"AgendaEn_{num}", x, h * 0.38, w * 0.20, h * 0.06, en, 12,
                      GLASS_LIGHT, align=2)
        vi_t = c.text(f"AgendaVi_{num}", x, h * 0.45, w * 0.20, h * 0.09, vi, 20, WHITE, align=2)
        pic = c.pic(f"AgendaArt_{num}", arts[i], x + w * 0.03, h * 0.56, w * 0.14, h * 0.26)
        c.cards.append(card); c.bars.append([big, en_t, vi_t, pic])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 4 — Chia phần 01 (số 01 từ mục lục phóng to, sân bay sang trái)
    c = slide(); _divider(c, 0)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 5 — Nội dung trắng: trụ isometric giữa, 6 khối chữ hai bên
    c = slide(); c.header_bar("THÊM TIÊU ĐỀ")
    c.pic("!!iso_cylinder", "iso_cylinder.png", w * 0.40, h * 0.20, w * 0.20, h * 0.74)
    blocks = ["Tổng quan tình hình", "Kết quả nổi bật", "Số liệu minh chứng",
              "Đánh giá chung", "Bài học kinh nghiệm", "Kiến nghị"]
    for i, b in enumerate(blocks):
        left = i < 3
        x = w * 0.06 if left else w * 0.68
        y = h * (0.24 + (i % 3) * 0.24)
        hd = c.text(f"SideHead_{i+1}", x, y, w * 0.26, h * 0.07, b.upper(), 15, INK,
                    align=3 if left else 1)
        bd = c.text(f"SideBody_{i+1}", x, y + h * 0.07, w * 0.26, h * 0.12,
                    "Nhập nội dung, nhập nội dung, nhập nội dung.", 12.5, BODY,
                    bold=False, align=3 if left else 1)
        dot = c.box(f"SideDot_{i+1}", w * 0.345 if left else w * 0.64, y + h * 0.03,
                    12, 12, CYAN, shape=MSO_SHAPE_OVAL)
        c.cards.append(hd); c.bars.append([bd, dot])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 6 — Banner kính + 3 chip biểu tượng, trụ thu về góc trái
    c = slide(); c.header_bar("THÊM TIÊU ĐỀ")
    banner = c.box("!!glass_panel", w * 0.20, h * 0.20, w * 0.75, h * 0.34, BLUE)
    bt = c.text("BannerText", w * 0.25, h * 0.25, w * 0.65, h * 0.25,
                "Thêm nội dung\nNhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung, "
                "nhập nội dung, nhập nội dung.", 15, WHITE, bold=False)
    c.pic("!!iso_cylinder", "iso_cylinder.png", w * 0.03, h * 0.30, w * 0.16, h * 0.52)
    for i, icon in enumerate(["⚙", "★", "◷"]):
        x = w * 0.30 + i * w * 0.24
        chip = c.box(f"IconChip_{i+1}", x, h * 0.62, w * 0.16, h * 0.20, WHITE,
                     border=GLASS_LIGHT, bw=1.5)
        _style_text(chip, icon, 40, BLUE, bold=True, align=2)
        bar = c.box(f"IconBar_{i+1}", x + w * 0.02, h * 0.85, w * 0.12, h * 0.045, CYAN)
        c.cards.append(chip); c.bars.append([bar])
    c.hub.append(banner); c.bars.append([bt])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 7 — Trụ trái lớn, danh sách đánh số phải
    c = slide(); c.header_bar("THÊM TIÊU ĐỀ")
    c.pic("!!iso_cylinder", "iso_cylinder.png", w * 0.05, h * 0.18, w * 0.24, h * 0.78)
    for i, b in enumerate(["Nhiệm vụ trọng tâm thứ nhất", "Nhiệm vụ trọng tâm thứ hai",
                           "Nhiệm vụ trọng tâm thứ ba"]):
        y = h * (0.26 + i * 0.23)
        badge = c.box(f"NumBadge_{i+1}", w * 0.38, y, 58, 58, VIOLET, shape=HEXAGON)
        _style_text(badge, f"0{i+1}", 17, WHITE, bold=True, align=2, margin_lr=2, margin_tb=10)
        hd = c.text(f"NumHead_{i+1}", w * 0.47, y - 4, w * 0.48, h * 0.08, b.upper(), 16, INK)
        bd = c.text(f"NumBody_{i+1}", w * 0.47, y + h * 0.07, w * 0.48, h * 0.12,
                    "Nhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung.", 13,
                    BODY, bold=False)
        c.cards.append(badge); c.bars.append([hd, bd])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 8 — Ba cột gradient, ảnh tròn trên đầu cột
    c = slide(); c.header_bar("THÊM TIÊU ĐỀ")
    panel = c.box("!!glass_panel", w * 0.05, h * 0.34, w * 0.90, h * 0.56, BLUE)
    try:
        panel.Fill.TwoColorGradient(1, 2)
        panel.Fill.GradientStops.Item(1).Color.RGB = BLUE_LIGHT
        panel.Fill.GradientStops.Item(2).Color.RGB = VIOLET
    except Exception:
        pass
    c.hub.append(panel)
    for i in range(3):
        x = w * 0.08 + i * w * 0.30
        circ = c.pic(f"ColArt_{i+1}", ["iso_platform.png", "iso_cylinder.png", "iso_tower.png"][i],
                     x + w * 0.07, h * 0.20, w * 0.13, h * 0.24)
        hd = c.text(f"ColHead_{i+1}", x, h * 0.50, w * 0.27, h * 0.08, "NỘI DUNG", 17, WHITE, align=2)
        bd = c.text(f"ColBody_{i+1}", x + w * 0.02, h * 0.60, w * 0.23, h * 0.24,
                    "Nhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung.", 13,
                    WHITE, bold=False, align=2)
        c.cards.append(circ); c.bars.append([hd, bd])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 9 — Cung tròn phải + sân trên cung, lý do bên trái
    c = slide(); c.header_bar("THÊM TIÊU ĐỀ")
    arc = c.box("!!arc_panel", w * 0.62, h * 0.16, w * 0.52, h * 0.95, BLUE, shape=MSO_SHAPE_OVAL)
    try:
        arc.Fill.TwoColorGradient(1, 1)
        arc.Fill.GradientStops.Item(1).Color.RGB = CYAN
        arc.Fill.GradientStops.Item(2).Color.RGB = BLUE_DEEP
    except Exception:
        pass
    c.hub.append(arc)
    c.pic("!!iso_platform", "iso_platform.png", w * 0.68, h * 0.42, w * 0.28, h * 0.42)
    for i in range(3):
        y = h * (0.26 + i * 0.22)
        hd = c.text(f"ReasonHead_{i+1}", w * 0.06, y, w * 0.42, h * 0.08, "NỘI DUNG", 16, INK, align=3)
        bd = c.text(f"ReasonBody_{i+1}", w * 0.06, y + h * 0.08, w * 0.42, h * 0.11,
                    "Nhập nội dung, nhập nội dung, nhập nội dung.", 12.5, BODY, bold=False, align=3)
        tag = c.box(f"ReasonTag_{i+1}", w * 0.50, y + h * 0.02, w * 0.11, h * 0.055, CYAN)
        _style_text(tag, f"LÝ DO {i+1}", 11, INK, bold=True, align=2, margin_lr=2, margin_tb=2)
        c.cards.append(hd); c.bars.append([bd, tag])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 10 — Bốn ô biểu tượng giữa, chữ hai bên
    c = slide(); c.header_bar("THÊM TIÊU ĐỀ")
    icons = ["▤", "▦", "☁", "⛨"]
    for i in range(4):
        col, row = i % 2, i // 2
        x = w * (0.40 + col * 0.13)
        y = h * (0.24 + row * 0.34)
        tile = c.box(f"Tile_{i+1}", x, y, w * 0.11, h * 0.28, BLUE, shape=MSO_SHAPE_RECTANGLE)
        _style_text(tile, icons[i], 44, WHITE, bold=True, align=2)
        left = col == 0
        tx = w * 0.06 if left else w * 0.70
        hd = c.text(f"TileHead_{i+1}", tx, y + h * 0.03, w * 0.24, h * 0.08, "NỘI DUNG", 15, INK,
                    align=3 if left else 1)
        bd = c.text(f"TileBody_{i+1}", tx, y + h * 0.11, w * 0.24, h * 0.14,
                    "Nhập nội dung, nhập nội dung, nhập nội dung.", 12.5, BODY, bold=False,
                    align=3 if left else 1)
        c.cards.append(tile); c.bars.append([hd, bd])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 11 — Chia phần 02
    c = slide(); _divider(c, 1)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 12 — Ba thẻ dọc gradient 01–03
    c = slide(); c.header_bar("THÊM TIÊU ĐỀ")
    for i in range(3):
        x = w * 0.10 + i * w * 0.29
        card = c.box(f"VertCard_{i+1}", x, h * 0.22, w * 0.23, h * 0.68, BLUE,
                     shape=MSO_SHAPE_RECTANGLE)
        try:
            card.Fill.TwoColorGradient(1, 2)
            card.Fill.GradientStops.Item(1).Color.RGB = BLUE
            card.Fill.GradientStops.Item(2).Color.RGB = BLUE_LIGHT
        except Exception:
            pass
        tape = c.box(f"VertTape_{i+1}", x - 8, h * 0.20, w * 0.07, h * 0.05, CYAN,
                     shape=PARALLELOGRAM, rotation=-24)
        num = c.text(f"VertNum_{i+1}", x, h * 0.28, w * 0.23, h * 0.12, f"0{i+1}", 36,
                     GLASS_LIGHT, align=2)
        hd = c.text(f"VertHead_{i+1}", x, h * 0.42, w * 0.23, h * 0.08, "NỘI DUNG", 16, WHITE, align=2)
        bd = c.text(f"VertBody_{i+1}", x + w * 0.02, h * 0.52, w * 0.19, h * 0.32,
                    "Nhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung.",
                    12.5, WHITE, bold=False, align=2)
        c.cards.append(card); c.bars.append([tape, num, hd, bd])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 13 — Bảng số liệu trên tấm kính
    c = slide(); c.header_bar("THÊM TIÊU ĐỀ")
    panel = c.box("!!glass_panel", w * 0.10, h * 0.20, w * 0.80, h * 0.68, BLUE)
    c.hub.append(panel)
    cap = c.text("TableCap", w * 0.14, h * 0.23, w * 0.4, h * 0.07, "Thông tin về bảng", 15, WHITE)
    c.bars.append([cap])
    cols = ["Nội dung", "Số liệu 1", "Số liệu 2", "Số liệu 3", "Số liệu 4", "Số liệu 5"]
    cw = w * 0.72 / len(cols)
    for j, name in enumerate(cols):
        cell = c.box(f"TH_{j}", w * 0.14 + j * cw, h * 0.32, cw - 3, h * 0.07, CYAN,
                     shape=MSO_SHAPE_RECTANGLE)
        _style_text(cell, name, 12, INK, bold=True, align=2, margin_lr=2, margin_tb=2)
        c.cards.append(cell)
    for r in range(5):
        for j in range(len(cols)):
            cell = c.box(f"TC_{r}_{j}", w * 0.14 + j * cw, h * (0.40 + r * 0.088), cw - 3,
                         h * 0.082, WHITE, border=GLASS_LIGHT, bw=0.75, shape=MSO_SHAPE_RECTANGLE)
            if j == 0:
                _style_text(cell, str(r + 1), 12, INK, bold=True, align=2, margin_lr=2, margin_tb=2)
            c.bars.append([cell])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 14 — Ảnh trái + tấm kính phải
    c = slide(); c.header_bar("NỘI DUNG")
    pic = c.pic("!!iso_platform", "iso_platform.png", w * 0.05, h * 0.26, w * 0.34, h * 0.52)
    panel = c.box("!!glass_panel", w * 0.42, h * 0.24, w * 0.53, h * 0.56, BLUE)
    hd = c.text("PhotoHead", w * 0.47, h * 0.32, w * 0.43, h * 0.10, "NỘI DUNG", 20, WHITE)
    bd = c.text("PhotoBody", w * 0.47, h * 0.45, w * 0.43, h * 0.24,
                "Nhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung, nhập nội dung.",
                14, WHITE, bold=False)
    c.hub.append(panel); c.cards = [pic]; c.bars = [[hd, bd]]
    for i, icon in enumerate(["◎", "★", "⬢"]):
        chip = c.box(f"PhotoChip_{i+1}", w * 0.80 + i * w * 0.05, h * 0.84, 40, 40, BLUE,
                     shape=MSO_SHAPE_OVAL)
        _style_text(chip, icon, 16, WHITE, bold=True, align=2, margin_lr=2, margin_tb=6)
        c.bars.append([chip])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 15 — Biểu đồ cột trên tấm kính (sân thu nhỏ góc trái)
    c = slide(); c.header_bar("BẢNG SỐ LIỆU")
    panel = c.box("!!glass_panel", w * 0.16, h * 0.20, w * 0.78, h * 0.68, BLUE)
    c.hub.append(panel)
    cap = c.text("ChartCap", w * 0.20, h * 0.24, w * 0.3, h * 0.08, "QUÝ III", 18, WHITE)
    pill = c.box("ChartPill", w * 0.52, h * 0.24, w * 0.24, h * 0.055, CYAN)
    _style_text(pill, "NỘI DUNG", 12, INK, bold=True, align=2, margin_lr=2, margin_tb=2)
    c.bars.append([cap, pill])
    base = h * 0.80
    vals = [(4.3, 2.4), (2.0, 4.4), (2.5, 3.5), (1.8, 3.0), (4.5, 5.0)]
    for i, (a, b) in enumerate(vals):
        gx = w * 0.24 + i * w * 0.13
        for j, v in enumerate((a, b)):
            bh = h * 0.075 * v
            bar = c.box(f"ChartBar_{i}_{j}", gx + j * w * 0.035, base - bh, w * 0.03, bh,
                        VIOLET if j == 0 else CYAN, shape=MSO_SHAPE_RECTANGLE)
            val = c.text(f"ChartVal_{i}_{j}", gx + j * w * 0.035 - 8, base - bh - h * 0.055,
                         w * 0.05, h * 0.05, str(v).replace(".", ","), 11, WHITE, align=2)
            c.cards.append(bar); c.bars.append([val])
        lbl = c.text(f"ChartLbl_{i}", gx - w * 0.01, base + 6, w * 0.09, h * 0.05,
                     f"ND {i+1}", 11, WHITE, align=2)
        c.bars.append([lbl])
    c.pic("!!iso_platform", "iso_platform.png", w * 0.01, h * 0.62, w * 0.17, h * 0.26)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 16 — Chia phần 03
    c = slide(); _divider(c, 2)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 17 — Bốn tấm kính + vòng tròn trung tâm
    c = slide(); c.header_bar("THÊM TIÊU ĐỀ")
    rects = [(0.05, 0.22), (0.53, 0.22), (0.05, 0.58), (0.53, 0.58)]
    for i, (x, y) in enumerate(rects):
        card = c.box(f"QuadCard_{i+1}", w * x, h * y, w * 0.42, h * 0.30, BLUE)
        tape = c.box(f"QuadTape_{i+1}", w * x - 6, h * y - 6, w * 0.06, h * 0.045, CYAN,
                     shape=PARALLELOGRAM, rotation=-24)
        hd = c.text(f"QuadHead_{i+1}", w * x + 20, h * y + 14, w * 0.38, h * 0.07,
                    "NỘI DUNG", 15, WHITE, align=2)
        bd = c.text(f"QuadBody_{i+1}", w * x + 20, h * y + h * 0.10, w * 0.38, h * 0.16,
                    "Nhập nội dung, nhập nội dung, nhập nội dung.", 12.5, WHITE,
                    bold=False, align=2)
        c.cards.append(card); c.bars.append([tape, hd, bd])
    center = c.box("!!quad_center", w * 0.5 - 52, h * 0.55 - 52, 104, 104, CYAN,
                   border=WHITE, bw=4.0, shape=MSO_SHAPE_OVAL)
    _style_text(center, "⬢", 36, WHITE, bold=True, align=2, margin_lr=2, margin_tb=16)
    c.hub.append(center)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 18 — Chia phần 04
    c = slide(); _divider(c, 3)
    total += c.finish(preset_map, click_mode, items_per_click)

    # 19 — Tháp giữa, bốn khối chữ + biểu tượng hai bên
    c = slide(); c.header_bar("THÊM TIÊU ĐỀ")
    c.pic("!!iso_tower", "iso_tower.png", w * 0.41, h * 0.18, w * 0.18, h * 0.76)
    for i in range(4):
        left = i < 2
        x = w * 0.06 if left else w * 0.68
        y = h * (0.28 + (i % 2) * 0.32)
        hd = c.text(f"TowerHead_{i+1}", x, y, w * 0.24, h * 0.08, "NỘI DUNG", 15, INK,
                    align=3 if left else 1)
        bd = c.text(f"TowerBody_{i+1}", x, y + h * 0.08, w * 0.24, h * 0.13,
                    "Nhập nội dung, nhập nội dung, nhập nội dung.", 12.5, BODY, bold=False,
                    align=3 if left else 1)
        badge = c.box(f"TowerBadge_{i+1}", w * 0.325 if left else w * 0.63, y + 4, 44, 44,
                      BLUE, shape=MSO_SHAPE_OVAL)
        _style_text(badge, ["★", "⬢", "◎", "👍"][i], 16, WHITE, bold=True, align=2,
                    margin_lr=2, margin_tb=6)
        c.cards.append(hd); c.bars.append([bd, badge])
    total += c.finish(preset_map, click_mode, items_per_click)

    # 20 — Cảm ơn: quay về bố cục bìa (Morph khép vòng)
    c = slide(); c.gradient_bg()
    c.title = c.text("!!title_main", w * 0.05, h * 0.38, w * 0.42, h * 0.14,
                     "THANK YOU", 42, WHITE)
    pill = c.box("!!pill_sub", w * 0.05, h * 0.54, w * 0.30, h * 0.07, CYAN)
    _style_text(pill, "TRÂN TRỌNG CẢM ƠN", 14, INK, bold=True, align=2)
    c.pic("!!iso_tower", "iso_tower.png", w * 0.56, h * 0.10, w * 0.30, h * 0.76)
    c.cards = [pill]; c.dots(3)
    total += c.finish(preset_map, click_mode, items_per_click)

    return total
