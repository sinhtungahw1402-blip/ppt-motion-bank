"""Các bộ slide Morph xuyên suốt học từ 9 video mẫu thầy gửi.

Mỗi video mẫu có một ngôn ngữ hình ảnh riêng (di sản kem/cam, triết học
parchment/đỏ rượu, biện pháp AI xanh công nghệ, văn hóa ứng xử đỏ/be, biện
pháp Toán hồng mây, chủ nhiệm giỏi xanh nhạt, biện pháp Lịch sử vàng, làng
nghề parchment, giới thiệu thành viên mảnh ghép tam giác) nhưng cùng một cơ
chế chuyển động mượt: đối tượng dùng chung (nền, họa tiết, tranh chủ đạo,
tiêu đề, số mục, tấm panel, thanh đầu trang) mang tên !! và biến đổi vị trí/
kích thước qua từng slide liên tiếp dưới chuyển cảnh Morph.

Engine này tham số hóa theo cấu hình phong cách để mọi bộ đều có Morph thật,
thay cho các bộ cũ chuyển động rời rạc. Nội dung và tranh đều là bản gốc.
"""
from __future__ import annotations

from typing import Any, Callable, Dict, List

from backend.engine.template_composer import (
    MSO_SHAPE_OVAL,
    MSO_SHAPE_RECTANGLE,
    MSO_SHAPE_ROUNDED_RECTANGLE,
    _add_box,
    _add_picture_frame,
    _add_textbox,
    _apply_plan_to_roles,
    _rgb,
    _set_bg,
    _style_text,
)

PARALLELOGRAM = 2
TRIANGLE = 7
HEXAGON = 10
DONUT = 18
CHEVRON = 52
PENTAGON = 51
WAVE = 48
SUN = 23
CLOUD = 43


def _c(hexstr: str) -> int:
    h = hexstr.lstrip("#")
    return _rgb(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


# Cấu hình phong cách học từ từng video mẫu
MORPH_THEMES: Dict[str, Dict[str, Any]] = {
    "heritage": {  # R_WDr8yMD7k Di sản văn hóa Mỹ Sơn / Trống đồng
        "bg": "#FAF3E3", "panel": "#FFFFFF", "ink": "#7C2D12", "body": "#57534E",
        "accent": "#EA580C", "accent2": "#B45309", "light": "#FDE68A",
        "motif": "ribbon", "hero": "deck_heritage.jpg", "font": "Georgia",
        "sections": ["Địa điểm & lịch sử", "Câu chuyện di sản", "Ý nghĩa & bảo tồn"],
        "variant": "scroll", "transition_code": 3855, "profile": "scroll_heritage",
        "scenes": ['divider', 'photo_text', 'rings', 'divider', 'timeline', 'quote', 'divider', 'compare', 'summary'],
    },
    "philosophy": {  # HpWX_f3Iuq0 Triết học Mác–Lênin
        "bg": "#F5EEDD", "panel": "#FFFDF5", "ink": "#7F1D1D", "body": "#44403C",
        "accent": "#991B1B", "accent2": "#B45309", "light": "#FDE68A",
        "motif": "museum", "hero": "deck_philosophy.jpg", "font": "Georgia",
        "sections": ["Khái niệm cơ bản", "Quan hệ biện chứng", "Ý nghĩa phương pháp luận"],
        "variant": "museum", "transition_code": 3849, "profile": "silk_editorial",
        "scenes": ['divider', 'frames', 'quote', 'divider', 'balance', 'photo_text', 'divider', 'compare', 'summary'],
    },
    "ai_measure": {  # S4Vf3Ags2lc Báo cáo biện pháp ứng dụng AI
        "bg": "#EFF6FF", "panel": "#FFFFFF", "ink": "#0C2D5A", "body": "#475569",
        "accent": "#0284C7", "accent2": "#06B6D4", "light": "#BAE6FD",
        "motif": "tech", "hero": "deck_isometric.jpg", "font": "Segoe UI",
        "sections": ["Lý do chọn biện pháp", "Nội dung biện pháp", "Kết quả & kết luận"],
        "variant": "tech", "transition_code": 3914, "profile": "rocket_startup",
        "scenes": ['divider', 'stats', 'funnel', 'divider', 'checklist', 'cards', 'divider', 'compare', 'summary'],
    },
    "culture": {  # qasDX0ozUGk Văn hóa ứng xử giao tiếp truyền thống
        "bg": "#FDF6E3", "panel": "#FFFFFF", "ink": "#7F1D1D", "body": "#57534E",
        "accent": "#B91C1C", "accent2": "#0F766E", "light": "#FDE68A",
        "motif": "waves", "hero": "deck_literature.jpg", "font": "Georgia",
        "sections": ["Đặc trưng cơ bản", "Ảnh hưởng hiện nay", "Bài học ứng xử"],
        "variant": "waves", "transition_code": 3936, "profile": "ceremonial_grand",
        "scenes": ['divider', 'mosaic', 'photo_text', 'divider', 'compare', 'quote', 'divider', 'timeline', 'summary'],
    },
    "pink_math": {  # _-fsaLzdIXE Biện pháp nâng cao chất lượng Toán
        "bg": "#FFF5F7", "panel": "#FFFFFF", "ink": "#9D174D", "body": "#6B7280",
        "accent": "#EC4899", "accent2": "#F59E0B", "light": "#FBCFE8",
        "motif": "clouds", "hero": "deck_teacher.jpg", "font": "Segoe UI",
        "sections": ["Mở đầu", "Nội dung biện pháp", "Kết luận & kiến nghị"],
        "variant": "clouds", "transition_code": 3345, "profile": "kinetic_bounce",
        "scenes": ['divider', 'podium', 'cards', 'divider', 'checklist', 'stats', 'divider', 'compare', 'summary'],
    },
    "homeroom": {  # zf2vUlDU_5k Giáo viên chủ nhiệm giỏi
        "bg": "#F0F9FF", "panel": "#FFFFFF", "ink": "#075985", "body": "#475569",
        "accent": "#0284C7", "accent2": "#38BDF8", "light": "#E0F2FE",
        "motif": "frame", "hero": "deck_measure_pro.jpg", "font": "Segoe UI",
        "sections": ["Lý do chọn biện pháp", "Cơ sở thực tiễn", "Các biện pháp thực hiện"],
        "variant": "frame", "transition_code": 3930, "profile": "cinema_pan_academic",
        "scenes": ['divider', 'table', 'progress', 'divider', 'photo_text', 'timeline', 'divider', 'compare', 'summary'],
    },
    "yellow_history": {  # 04jWZJDjOQU Biện pháp Lịch sử vàng
        "bg": "#FFFBEB", "panel": "#FFFFFF", "ink": "#92400E", "body": "#78716C",
        "accent": "#F59E0B", "accent2": "#2563EB", "light": "#FDE68A",
        "motif": "blob", "hero": "deck_history.jpg", "font": "Segoe UI",
        "sections": ["Lý do chọn đề tài", "Mô tả biện pháp", "Hiệu quả áp dụng"],
        "variant": "blob", "transition_code": 3880, "profile": "3d_flip_gallery",
        "scenes": ['divider', 'roadmap', 'rings', 'divider', 'cards', 'timeline', 'divider', 'compare', 'summary'],
    },
    "craft_village": {  # cGoFxju0iXA Làng nghề truyền thống
        "bg": "#F7ECD2", "panel": "#FFFBEB", "ink": "#7C2D12", "body": "#57534E",
        "accent": "#C2410C", "accent2": "#0369A1", "light": "#FDE68A",
        "motif": "parchment", "hero": "deck_heritage.jpg", "font": "Georgia",
        "sections": ["Lịch sử hình thành", "Hiện trạng làng nghề", "Giải pháp phát triển"],
        "variant": "parchment", "transition_code": 2819, "profile": "scroll_heritage",
        "scenes": ['divider', 'bands', 'mosaic', 'divider', 'stats', 'photo_text', 'divider', 'compare', 'summary'],
    },
    "member_intro": {  # MoPyUghh4G8 Giới thiệu thành viên mảnh ghép tam giác
        "bg": "#F8FAFC", "panel": "#FFFFFF", "ink": "#1E3A8A", "body": "#475569",
        "accent": "#2563EB", "accent2": "#EC4899", "light": "#DBEAFE",
        "motif": "triangles", "hero": "deck_team_wheel.jpg", "font": "Segoe UI",
        "sections": ["Thành viên 01", "Thành viên 02", "Thành viên 03"],
        "variant": "triangles", "transition_code": 3954, "profile": "3d_flip_gallery",
        "scenes": ['divider', 'spotlight', 'cards', 'divider', 'spotlight', 'compare', 'divider', 'timeline', 'summary'],
    },
}


class MorphDeck:
    def __init__(self, slide, w, h, cfg, prof):
        self.s, self.w, self.h, self.cfg, self.prof = slide, w, h, cfg, prof
        self.cards: List[Any] = []
        self.bars: List[List[Any]] = []
        self.hub: List[Any] = []
        self.title = None
        self.divider = None
        self.bg = _c(cfg["bg"]); self.panel = _c(cfg["panel"])
        self.ink = _c(cfg["ink"]); self.body = _c(cfg["body"])
        self.accent = _c(cfg["accent"]); self.accent2 = _c(cfg["accent2"])
        self.light = _c(cfg["light"]); self.font = cfg["font"]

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

    def text(self, name, x, y, w, h, txt, size, color=None, bold=True, align=1):
        tb = _add_textbox(self.s, name, x, y, w, h, txt, size,
                          color if color is not None else self.ink, bold=bold, align=align)
        try:
            tb.TextFrame.TextRange.Font.Name = self.font
        except Exception:
            pass
        return tb

    def hero_pic(self, x, y, w, h, shape=MSO_SHAPE_ROUNDED_RECTANGLE):
        from backend.engine.template_composer import get_asset_image_path
        frame = self.box("HeroFrame", x - 6, y - 6, w + 12, h + 12, self.panel,
                         border=self.accent, bw=2.5, shape=shape)
        path = get_asset_image_path(self.cfg["hero"])
        if path:
            try:
                pic = self.s.Shapes.AddPicture(path, False, True, x, y, w, h)
                pic.Name = "!!hero_art"
                return pic
            except Exception:
                pass
        return frame

    def backdrop(self, dark=False):
        """Nền + họa tiết dùng chung Morph (vị trí thay đổi nhẹ từng slide)."""
        _set_bg(self.s, self.accent if dark else self.bg)
        self.box("!!bg_panel", 0, 0, self.w, self.h,
                 self.accent if dark else self.bg, shape=MSO_SHAPE_RECTANGLE)
        motif = self.cfg["motif"]
        if motif == "parchment":
            self.box("!!motif_a", self.w * 0.84, self.h * 0.78, self.w * 0.20, self.w * 0.20,
                     self.accent2, shape=DONUT, transparency=0.45)
            self.box("!!motif_b", -self.w * 0.06, -self.h * 0.10, self.w * 0.22, self.w * 0.22,
                     self.accent, shape=SUN, transparency=0.55)
        elif motif in ("waves", "clouds"):
            shape = WAVE if motif == "waves" else CLOUD
            self.box("!!motif_a", -self.w * 0.05, self.h * 0.86, self.w * 1.1, self.h * 0.20,
                     self.accent2, shape=shape, transparency=0.25)
            self.box("!!motif_b", -self.w * 0.05, self.h * 0.92, self.w * 1.1, self.h * 0.16,
                     self.accent, shape=shape, transparency=0.35)
        elif motif == "museum":
            self.box("!!motif_a", self.w * 0.86, 0, self.w * 0.14, self.h,
                     self.accent2, shape=MSO_SHAPE_RECTANGLE, transparency=0.55)
            self.box("!!motif_b", 0, 0, self.w * 0.05, self.h,
                     self.accent, shape=MSO_SHAPE_RECTANGLE, transparency=0.65)
        elif motif == "tech":
            self.box("!!motif_a", 0, 0, self.w * 0.075, self.h, self.accent,
                     shape=MSO_SHAPE_RECTANGLE)
            self.box("!!motif_b", self.w * 0.55, -self.h * 0.08, self.w * 0.55, self.h * 0.14,
                     self.accent2, shape=PARALLELOGRAM, transparency=0.6, rotation=-16)
        elif motif == "frame":
            self.box("!!motif_a", self.w * 0.02, self.h * 0.03, self.w * 0.96, self.h * 0.94,
                     None, border=self.accent2, bw=3.0, shape=MSO_SHAPE_RECTANGLE)
            self.box("!!motif_b", self.w * 0.035, self.h * 0.05, self.w * 0.93, self.h * 0.90,
                     None, border=self.light, bw=1.5, shape=MSO_SHAPE_RECTANGLE)
        elif motif == "blob":
            self.box("!!motif_a", self.w * 0.62, -self.h * 0.22, self.w * 0.5, self.h * 0.55,
                     self.accent, shape=MSO_SHAPE_OVAL, transparency=0.25)
            self.box("!!motif_b", -self.w * 0.12, self.h * 0.72, self.w * 0.42, self.h * 0.45,
                     self.light, shape=MSO_SHAPE_OVAL, transparency=0.3)
        elif motif == "triangles":
            for i, (x, y, s) in enumerate([(0.80, 0.06, 0.16), (0.88, 0.62, 0.20), (0.03, 0.78, 0.14)]):
                self.box(f"!!motif_{'abc'[i]}", self.w * x, self.h * y, self.w * s, self.w * s,
                         self.accent if i % 2 == 0 else self.accent2,
                         shape=TRIANGLE, transparency=0.35, rotation=i * 40)
        else:  # ribbon
            self.box("!!motif_a", 0, 0, self.w, self.h * 0.09, self.accent,
                     shape=MSO_SHAPE_RECTANGLE)
            self.box("!!motif_b", 0, self.h * 0.95, self.w, self.h * 0.05, self.accent2,
                     shape=MSO_SHAPE_RECTANGLE)

    def header(self, title: str):
        self.backdrop()
        variant = self.cfg.get("variant", "")
        if variant == "tech":  # tab dọc trái, tiêu đề dọc theo tab
            bar = self.box("!!header_bar", 0, 0, self.w * 0.16, self.h, self.accent,
                           shape=MSO_SHAPE_RECTANGLE)
            self.title = self.text("!!section_title", self.w * 0.02, self.h * 0.30,
                                   self.w * 0.12, self.h * 0.40, title, 17, _c("#FFFFFF"), align=2)
            self.divider = self.box("!!glass_panel", self.w * 0.16, 0, 5, self.h,
                                    self.accent2, shape=MSO_SHAPE_RECTANGLE)
        elif variant == "museum":  # tiêu đề serif giữa, kẻ vàng hai bên
            bar = self.box("!!header_bar", self.w * 0.30, self.h * 0.04, self.w * 0.40, 3,
                           self.accent2, shape=MSO_SHAPE_RECTANGLE)
            self.title = self.text("!!section_title", self.w * 0.20, self.h * 0.06,
                                   self.w * 0.60, self.h * 0.09, title, 24, self.ink, align=2)
            self.divider = self.box("!!glass_panel", self.w * 0.42, self.h * 0.16,
                                    self.w * 0.16, 3, self.accent, shape=MSO_SHAPE_RECTANGLE)
        elif variant == "clouds":  # pill mây góc trái
            bar = self.box("!!header_bar", self.w * 0.05, self.h * 0.04, self.w * 0.52,
                           self.h * 0.13, self.accent, shape=CLOUD)
            self.title = self.text("!!section_title", self.w * 0.10, self.h * 0.075,
                                   self.w * 0.42, self.h * 0.07, title, 18, _c("#FFFFFF"))
            self.divider = self.box("!!glass_panel", self.w * 0.60, self.h * 0.09,
                                    self.w * 0.30, 5, self.accent2, shape=MSO_SHAPE_RECTANGLE)
        elif variant == "blob":  # chấm tiến trình + tiêu đề trái
            bar = self.box("!!header_bar", self.w * 0.06, self.h * 0.05, self.w * 0.60,
                           self.h * 0.11, self.panel, border=self.accent, bw=2.5, shape=MSO_SHAPE_OVAL)
            self.title = self.text("!!section_title", self.w * 0.10, self.h * 0.075,
                                   self.w * 0.52, self.h * 0.07, title, 19, self.ink)
            self.divider = self.box("!!glass_panel", self.w * 0.72, self.h * 0.07,
                                    34, 34, self.accent2, shape=MSO_SHAPE_OVAL)
        elif variant == "triangles":
            bar = self.box("!!header_bar", self.w * 0.05, self.h * 0.04, self.w * 0.10,
                           self.w * 0.10, self.accent, shape=TRIANGLE)
            self.title = self.text("!!section_title", self.w * 0.17, self.h * 0.06,
                                   self.w * 0.70, self.h * 0.09, title, 22, self.ink)
            self.divider = self.box("!!glass_panel", self.w * 0.17, self.h * 0.16,
                                    self.w * 0.50, 5, self.accent2, shape=MSO_SHAPE_RECTANGLE)
        elif variant in ("scroll", "parchment"):  # ruy băng tiêu đề tràn ngang
            bar = self.box("!!header_bar", 0, self.h * 0.05, self.w, self.h * 0.11,
                           self.accent, shape=MSO_SHAPE_RECTANGLE)
            self.title = self.text("!!section_title", self.w * 0.08, self.h * 0.075,
                                   self.w * 0.84, self.h * 0.07, title, 21, _c("#FFFFFF"), align=2)
            self.divider = self.box("!!glass_panel", self.w * 0.42, self.h * 0.18,
                                    self.w * 0.16, 4, self.accent2, shape=MSO_SHAPE_RECTANGLE)
        elif variant == "waves":
            bar = self.box("!!header_bar", 0, 0, self.w, self.h * 0.14, self.accent, shape=WAVE)
            self.title = self.text("!!section_title", self.w * 0.08, self.h * 0.04,
                                   self.w * 0.84, self.h * 0.08, title, 21, _c("#FFFFFF"), align=2)
            self.divider = self.box("!!glass_panel", self.w * 0.42, self.h * 0.17,
                                    self.w * 0.16, 4, self.accent2, shape=MSO_SHAPE_RECTANGLE)
        else:  # frame chứng nhận
            bar = self.box("!!header_bar", self.w * 0.25, self.h * 0.045, self.w * 0.50,
                           self.h * 0.10, self.panel, border=self.accent, bw=2.0)
            self.title = self.text("!!section_title", self.w * 0.28, self.h * 0.07,
                                   self.w * 0.44, self.h * 0.07, title, 19, self.ink, align=2)
            self.divider = self.box("!!glass_panel", self.w * 0.42, self.h * 0.17,
                                    self.w * 0.16, 4, self.accent2, shape=MSO_SHAPE_RECTANGLE)
        self.hub.append(bar)

    def finish(self, preset_map, click_mode, items_per_click) -> int:
        plan = [
            {"role": "title", "preset_id": self.prof["title"], "delay": 0.0},
            {"role": "divider", "preset_id": self.prof["divider"], "delay": 0.1},
            {"role": "cards", "preset_id": self.prof["cards"], "delay": 0.15, "stagger_delay": 0.14},
            {"role": "hub", "preset_id": self.prof["hub"], "delay": 0.3},
        ]
        return _apply_plan_to_roles(
            self.s,
            {"title": [self.title] if self.title else [],
             "divider": [self.divider] if self.divider else [],
             "cards": self.cards, "_paired_bars": self.bars, "hub": self.hub},
            plan, preset_map, click_mode=click_mode, items_per_click=items_per_click)

    def item(self, prefix, x, y, w, metric, heading, body, align=1):
        m = self.text(f"{prefix}Metric", x, y, w, self.h * 0.10, metric, 26, self.accent, align=align)
        hd = self.text(f"{prefix}Head", x, y + self.h * 0.10, w, self.h * 0.09, heading, 15, self.ink, align=align)
        bd = self.text(f"{prefix}Body", x, y + self.h * 0.19, w, self.h * 0.20, body, 12.5,
                       self.body, bold=False, align=align)
        return [m, hd, bd]


def build_morph_theme_deck(theme_key: str, new_slide: Callable, w: float, h: float,
                           meta: Dict[str, str], prof: Dict[str, Any],
                           preset_map, click_mode, items_per_click) -> int:
    cfg = MORPH_THEMES[theme_key]
    sections = cfg["sections"]
    total = 0

    def slide() -> MorphDeck:
        return MorphDeck(new_slide(), w, h, cfg, prof)

    # 1 Bìa — mỗi bộ một bố cục bìa riêng hoàn toàn
    c = slide(); variant = cfg.get("variant", "")
    if variant == "museum":  # bìa đỏ bảo tàng, tranh oval giữa, tiêu đề dưới
        c.backdrop(dark=True)
        c.hero_pic(w * 0.34, h * 0.08, w * 0.32, h * 0.46, shape=MSO_SHAPE_OVAL)
        c.title = c.text("!!title_main", w * 0.15, h * 0.58, w * 0.70, h * 0.16,
                         meta.get("deck_title", ""), 38, _c("#FFFFFF"), align=2)
        pill = c.box("!!pill_sub", w * 0.32, h * 0.76, w * 0.36, h * 0.08, c.light)
        _style_text(pill, meta.get("subtitle", ""), 13, c.ink, bold=True, align=2)
        author = c.text("CoverAuthor", w * 0.25, h * 0.87, w * 0.50, h * 0.07,
                        meta.get("author", ""), 12.5, _c("#FFFFFF"), bold=False, align=2)
        c.cards = [pill]; c.bars = [[author]]
    elif variant == "tech":  # chia chéo công nghệ, tiêu đề trên nền xanh đậm trái
        c.backdrop(dark=True)
        c.box("CoverDiag", w * 0.42, 0, w * 0.62, h, c.bg, shape=PARALLELOGRAM)
        c.hero_pic(w * 0.56, h * 0.20, w * 0.38, h * 0.58)
        c.title = c.text("!!title_main", w * 0.05, h * 0.24, w * 0.40, h * 0.26,
                         meta.get("deck_title", ""), 34, _c("#FFFFFF"))
        pill = c.box("!!pill_sub", w * 0.05, h * 0.54, w * 0.34, h * 0.09, c.accent2, shape=CHEVRON)
        _style_text(pill, meta.get("subtitle", ""), 12.5, _c("#FFFFFF"), bold=True, align=2)
        author = c.text("CoverAuthor", w * 0.05, h * 0.68, w * 0.38, h * 0.08,
                        meta.get("author", ""), 12.5, c.light, bold=False)
        c.cards = [pill]; c.bars = [[author]]
    elif variant == "clouds":  # bong bóng mây tiêu đề, tranh mây phải
        c.backdrop()
        bubble = c.box("CoverBubble", w * 0.05, h * 0.16, w * 0.50, h * 0.44, c.panel,
                       border=c.accent, bw=2.5, shape=CLOUD)
        c.title = c.text("!!title_main", w * 0.11, h * 0.26, w * 0.38, h * 0.24,
                         meta.get("deck_title", ""), 30, c.ink, align=2)
        c.hero_pic(w * 0.58, h * 0.22, w * 0.38, h * 0.56, shape=CLOUD)
        pill = c.box("!!pill_sub", w * 0.14, h * 0.66, w * 0.34, h * 0.09, c.accent)
        _style_text(pill, meta.get("subtitle", ""), 12.5, _c("#FFFFFF"), bold=True, align=2)
        author = c.text("CoverAuthor", w * 0.10, h * 0.80, w * 0.42, h * 0.07,
                        meta.get("author", ""), 12.5, c.body, bold=False, align=2)
        c.cards = [bubble, pill]; c.bars = [[author]]
    elif variant == "triangles":  # mosaic tam giác tràn bìa
        c.backdrop()
        for i, (x, y, sz) in enumerate([(0.55, 0.05, 0.30), (0.72, 0.42, 0.34), (0.48, 0.58, 0.26)]):
            c.box(f"CoverTri_{i+1}", w * x, h * y, w * sz, w * sz,
                  c.accent if i % 2 == 0 else c.accent2, shape=TRIANGLE,
                  transparency=0.25, rotation=i * 60)
        c.hero_pic(w * 0.60, h * 0.24, w * 0.32, h * 0.50, shape=TRIANGLE)
        c.title = c.text("!!title_main", w * 0.06, h * 0.28, w * 0.42, h * 0.22,
                         meta.get("deck_title", ""), 34, c.ink)
        pill = c.box("!!pill_sub", w * 0.06, h * 0.54, w * 0.34, h * 0.09, c.accent2, shape=PENTAGON)
        _style_text(pill, meta.get("subtitle", ""), 12.5, _c("#FFFFFF"), bold=True, align=2)
        author = c.text("CoverAuthor", w * 0.06, h * 0.68, w * 0.40, h * 0.08,
                        meta.get("author", ""), 12.5, c.body, bold=False)
        c.cards = [pill]; c.bars = [[author]]
    elif variant == "blob":  # khối vàng khổng lồ phải, tiêu đề trái dưới
        c.backdrop()
        c.box("CoverBlob", w * 0.52, -h * 0.18, w * 0.58, h * 1.05, c.accent,
              shape=MSO_SHAPE_OVAL, transparency=0.15)
        c.hero_pic(w * 0.62, h * 0.24, w * 0.32, h * 0.50, shape=MSO_SHAPE_OVAL)
        c.title = c.text("!!title_main", w * 0.06, h * 0.40, w * 0.44, h * 0.24,
                         meta.get("deck_title", ""), 34, c.ink)
        pill = c.box("!!pill_sub", w * 0.06, h * 0.68, w * 0.34, h * 0.09, c.accent2)
        _style_text(pill, meta.get("subtitle", ""), 12.5, _c("#FFFFFF"), bold=True, align=2)
        author = c.text("CoverAuthor", w * 0.06, h * 0.16, w * 0.40, h * 0.08,
                        meta.get("author", ""), 13, c.body, bold=False)
        c.cards = [pill]; c.bars = [[author]]
    elif variant == "waves":  # ảnh tràn trên, sóng đỏ đáy chứa tiêu đề
        c.backdrop()
        c.hero_pic(w * 0.08, h * 0.06, w * 0.84, h * 0.52)
        c.box("CoverWave", -w * 0.05, h * 0.58, w * 1.1, h * 0.48, c.accent, shape=WAVE)
        c.title = c.text("!!title_main", w * 0.12, h * 0.72, w * 0.76, h * 0.14,
                         meta.get("deck_title", ""), 34, _c("#FFFFFF"), align=2)
        pill = c.box("!!pill_sub", w * 0.32, h * 0.88, w * 0.36, h * 0.075, c.light)
        _style_text(pill, meta.get("subtitle", ""), 12.5, c.ink, bold=True, align=2)
        author = c.text("CoverAuthor", w * 0.30, h * 0.60, w * 0.40, h * 0.06,
                        meta.get("author", ""), 12, c.body, bold=False, align=2)
        c.cards = [pill]; c.bars = [[author]]
    elif variant == "frame":  # bìa chứng nhận đóng khung, mọi thứ căn giữa
        c.backdrop()
        c.hero_pic(w * 0.38, h * 0.10, w * 0.24, h * 0.34, shape=MSO_SHAPE_OVAL)
        c.title = c.text("!!title_main", w * 0.15, h * 0.48, w * 0.70, h * 0.16,
                         meta.get("deck_title", ""), 34, c.ink, align=2)
        pill = c.box("!!pill_sub", w * 0.30, h * 0.66, w * 0.40, h * 0.085, c.accent)
        _style_text(pill, meta.get("subtitle", ""), 12.5, _c("#FFFFFF"), bold=True, align=2)
        author = c.text("CoverAuthor", w * 0.25, h * 0.78, w * 0.50, h * 0.07,
                        meta.get("author", ""), 12.5, c.body, bold=False, align=2)
        c.cards = [pill]; c.bars = [[author]]
    elif variant == "scroll":  # cuộn thư pháp: tiêu đề giữa trên, tranh tròn trống đồng giữa
        c.backdrop()
        c.title = c.text("!!title_main", w * 0.12, h * 0.10, w * 0.76, h * 0.16,
                         meta.get("deck_title", ""), 38, c.ink, align=2)
        c.hero_pic(w * 0.35, h * 0.30, w * 0.30, h * 0.44, shape=MSO_SHAPE_OVAL)
        pill = c.box("!!pill_sub", w * 0.30, h * 0.78, w * 0.40, h * 0.085, c.accent, shape=CHEVRON)
        _style_text(pill, meta.get("subtitle", ""), 13, _c("#FFFFFF"), bold=True, align=2)
        author = c.text("CoverAuthor", w * 0.25, h * 0.89, w * 0.50, h * 0.06,
                        meta.get("author", ""), 12, c.body, bold=False, align=2)
        c.cards = [pill]; c.bars = [[author]]
    else:  # parchment làng nghề: tranh trái tràn mép, thư pháp phải
        c.backdrop()
        c.hero_pic(0, 0, w * 0.46, h)
        c.title = c.text("!!title_main", w * 0.52, h * 0.26, w * 0.42, h * 0.24,
                         meta.get("deck_title", ""), 34, c.ink)
        pill = c.box("!!pill_sub", w * 0.52, h * 0.54, w * 0.36, h * 0.09, c.accent)
        _style_text(pill, meta.get("subtitle", ""), 12.5, _c("#FFFFFF"), bold=True, align=2)
        author = c.text("CoverAuthor", w * 0.52, h * 0.68, w * 0.42, h * 0.08,
                        meta.get("author", ""), 12.5, c.body, bold=False)
        c.cards = [pill]; c.bars = [[author]]
    total += c.finish(preset_map, click_mode, items_per_click)

    # 2 Mục lục — mỗi bộ một kiểu mục lục riêng
    c = slide(); c.header("NỘI DUNG CHÍNH")
    if variant == "museum":  # ba cột khung tranh số La Mã
        for i, sec in enumerate(sections):
            x = w * 0.10 + i * w * 0.28
            frame = c.box(f"AgendaFrame_{i+1}", x, h * 0.30, w * 0.22, h * 0.48,
                          c.panel, border=c.accent2, bw=3.0, shape=MSO_SHAPE_OVAL)
            num = c.text(f"!!num0{i+1}", x, h * 0.38, w * 0.22, h * 0.12,
                         ["I", "II", "III"][i], 36, c.accent, align=2)
            txt = c.text(f"AgendaTxt_{i+1}", x + 10, h * 0.54, w * 0.22 - 20, h * 0.16,
                         sec, 14, c.ink, align=2)
            c.cards.append(frame); c.bars.append([num, txt])
    elif variant == "tech":  # lục giác sóng đi lên
        for i, sec in enumerate(sections):
            x = w * 0.22 + i * w * 0.24
            y = h * (0.58 - i * 0.16)
            node = c.box(f"AgendaHex_{i+1}", x, y, 92, 92, c.accent, shape=HEXAGON)
            num = c.text(f"!!num0{i+1}", x, y + 24, 92, 44, f"0{i+1}", 24, _c("#FFFFFF"), align=2)
            txt = c.text(f"AgendaTxt_{i+1}", x - w * 0.04, y + 100, w * 0.20, h * 0.12,
                         sec, 13.5, c.ink, align=2)
            c.cards.append(node); c.bars.append([num, txt])
    elif variant == "clouds":  # quạt thẻ mây xoay
        for i, sec in enumerate(sections):
            x = w * 0.12 + i * w * 0.27
            card = c.box(f"AgendaFan_{i+1}", x, h * 0.34, w * 0.23, h * 0.42,
                         c.panel, border=c.accent, bw=2.0, shape=CLOUD,
                         rotation=[-7, 0, 7][i])
            num = c.text(f"!!num0{i+1}", x, h * 0.42, w * 0.23, h * 0.12,
                         f"0{i+1}", 34, c.accent, align=2)
            txt = c.text(f"AgendaTxt_{i+1}", x + 12, h * 0.56, w * 0.23 - 24, h * 0.14,
                         sec, 13.5, c.ink, align=2)
            c.cards.append(card); c.bars.append([num, txt])
    elif variant == "blob":  # pill chéo đi xuống
        for i, sec in enumerate(sections):
            x = w * 0.14 + i * w * 0.10
            y = h * (0.28 + i * 0.20)
            pill_row = c.box(f"AgendaPill_{i+1}", x, y, w * 0.58, h * 0.14,
                             c.panel, border=c.accent, bw=2.0, shape=MSO_SHAPE_OVAL)
            num = c.text(f"!!num0{i+1}", x + 18, y + h * 0.03, w * 0.10, h * 0.08,
                         f"0{i+1}", 24, c.accent2)
            txt = c.text(f"AgendaTxt_{i+1}", x + w * 0.13, y + h * 0.04, w * 0.42, h * 0.08,
                         sec, 15, c.ink)
            c.cards.append(pill_row); c.bars.append([num, txt])
    elif variant == "triangles":  # thẻ tam giác thành viên
        for i, sec in enumerate(sections):
            x = w * 0.12 + i * w * 0.27
            tri = c.box(f"AgendaTri_{i+1}", x, h * 0.30, w * 0.22, w * 0.22,
                        c.accent if i % 2 == 0 else c.accent2, shape=TRIANGLE, transparency=0.2)
            num = c.text(f"!!num0{i+1}", x, h * 0.52, w * 0.22, h * 0.10,
                         f"0{i+1}", 28, c.ink, align=2)
            txt = c.text(f"AgendaTxt_{i+1}", x - 8, h * 0.64, w * 0.22 + 16, h * 0.10,
                         sec, 14, c.ink, align=2)
            c.cards.append(tri); c.bars.append([num, txt])
    elif variant == "waves":  # vòng sen ngang
        for i, sec in enumerate(sections):
            x = w * 0.14 + i * w * 0.26
            ring = c.box(f"AgendaRing_{i+1}", x, h * 0.34, w * 0.18, w * 0.18,
                         c.accent if i % 2 == 0 else c.accent2, shape=DONUT)
            num = c.text(f"!!num0{i+1}", x, h * 0.34 + w * 0.055, w * 0.18, h * 0.09,
                         f"0{i+1}", 28, c.ink, align=2)
            txt = c.text(f"AgendaTxt_{i+1}", x - w * 0.03, h * 0.34 + w * 0.20,
                         w * 0.24, h * 0.12, sec, 14, c.ink, align=2)
            c.cards.append(ring); c.bars.append([num, txt])
    elif variant == "scroll":  # trục dọc trái, thẻ so le
        axis = c.box("AgendaAxis", w * 0.18, h * 0.26, 5, h * 0.62, c.accent,
                     shape=MSO_SHAPE_RECTANGLE)
        c.hub.append(axis)
        for i, sec in enumerate(sections):
            y = h * (0.28 + i * 0.21)
            node = c.box(f"AgendaNode_{i+1}", w * 0.155, y, 54, 54, c.accent, shape=MSO_SHAPE_OVAL)
            num = c.text(f"!!num0{i+1}", w * 0.155, y + 10, 54, 34, str(i + 1), 20,
                         _c("#FFFFFF"), align=2)
            txt = c.text(f"AgendaTxt_{i+1}", w * 0.26, y + 6, w * 0.60, h * 0.10, sec, 17, c.ink)
            c.cards.append(node); c.bars.append([num, txt])
    elif variant == "frame":  # danh sách gáy sách
        for i, sec in enumerate(sections):
            y = h * (0.30 + i * 0.19)
            spine = c.box(f"AgendaSpine_{i+1}", w * 0.22, y, w * 0.56, h * 0.13,
                          c.accent if i % 2 == 0 else c.accent2, shape=MSO_SHAPE_RECTANGLE)
            num = c.text(f"!!num0{i+1}", w * 0.25, y + h * 0.03, w * 0.10, h * 0.08,
                         f"0{i+1}", 20, _c("#FFFFFF"))
            txt = c.text(f"AgendaTxt_{i+1}", w * 0.36, y + h * 0.035, w * 0.40, h * 0.08,
                         sec, 15, _c("#FFFFFF"))
            c.cards.append(spine); c.bars.append([num, txt])
    else:  # parchment cuộn ngang
        for i, sec in enumerate(sections):
            x = w * 0.08 + i * w * 0.29
            scroll = c.box(f"AgendaScroll_{i+1}", x, h * 0.36, w * 0.25, h * 0.34,
                           c.panel, border=c.accent, bw=2.0, shape=CHEVRON)
            num = c.text(f"!!num0{i+1}", x + 16, h * 0.42, w * 0.20, h * 0.10,
                         f"0{i+1}", 30, c.accent, align=2)
            txt = c.text(f"AgendaTxt_{i+1}", x + 22, h * 0.54, w * 0.25 - 40, h * 0.12,
                         sec, 13.5, c.ink, align=2)
            c.cards.append(scroll); c.bars.append([num, txt])
    total += c.finish(preset_map, click_mode, items_per_click)

    contents = [
        ("photo_text", "Điểm nhấn chính", "Trình bày nội dung trọng tâm kèm hình ảnh minh họa."),
        ("cards", "Ba nội dung cốt lõi", "Mỗi nội dung một thẻ, xuất hiện so le theo nhịp bấm."),
        ("stats", "Số liệu minh chứng", "Số liệu lớn, rõ, có biểu đồ cột mọc dần."),
        ("timeline", "Tiến trình thực hiện", "Các mốc nối tiếp nhau trên một trục duy nhất."),
        ("compare", "So sánh hai mặt", "Đối chiếu ưu điểm và hạn chế một cách trực quan."),
        ("summary", "Tổng kết", "Đúc kết ý chính và định hướng tiếp theo."),
    ]
    scene_kinds = cfg.get("scenes") or ["divider", "photo_text", "cards",
                                        "divider", "stats", "timeline",
                                        "divider", "compare", "summary"]
    plan = [(kind, min(2, i // 3)) for i, kind in enumerate(scene_kinds)]

    for kind, sec_idx in plan:
        c = slide()
        if kind == "divider":
            c.backdrop(dark=True)
            c.hero_pic(w * 0.04, h * 0.24, w * 0.32, h * 0.54)
            _vx = {"museum": 0.08, "tech": 0.62, "clouds": 0.38, "blob": 0.66,
                   "triangles": 0.40, "waves": 0.08, "scroll": 0.62,
                   "frame": 0.38, "parchment": 0.08}.get(variant, 0.42)
            panel = c.box("!!glass_panel", w * _vx, h * 0.30, w * 0.52, h * 0.42,
                          c.panel, transparency=0.08,
                          shape=CLOUD if variant == "clouds" else
                          MSO_SHAPE_OVAL if variant in ("blob", "museum") else
                          TRIANGLE if variant == "triangles" else
                          MSO_SHAPE_ROUNDED_RECTANGLE)
            big = c.text(f"!!num0{sec_idx+1}", w * (_vx + 0.28), h * 0.12, w * 0.22, h * 0.22,
                         f"0{sec_idx+1}", 84, c.light, align=2)
            c.title = c.text("!!section_title", w * (_vx + 0.04), h * 0.42, w * 0.44, h * 0.16,
                             sections[sec_idx], 30, c.ink, align=2)
            c.cards = [panel, big]
        elif kind == "photo_text":
            c.header(sections[sec_idx])
            c.hero_pic(w * 0.06, h * 0.26, w * 0.40, h * 0.58)
            parts = c.item("Photo", w * 0.52, h * 0.30, w * 0.42, "01",
                           contents[0][1], contents[0][2] + " Nhập nội dung chi tiết tại đây, "
                           "mỗi ý một đoạn ngắn, rõ ràng, dễ theo dõi khi trình chiếu.")
            c.cards = [parts[0]]; c.bars = [parts[1:]]
        elif kind == "cards":
            c.header(sections[sec_idx])
            c.hero_pic(w * 0.80, h * 0.72, w * 0.15, h * 0.20, shape=MSO_SHAPE_OVAL)
            for i in range(3):
                x = w * 0.06 + i * w * 0.30
                card = c.box(f"Card_{i+1}", x, h * (0.28 + (0.04 if i == 1 else 0)),
                             w * 0.27, h * 0.52, c.panel, border=c.accent, bw=1.75)
                parts = c.item(f"CardTxt_{i+1}", x + 16, h * (0.34 + (0.04 if i == 1 else 0)),
                               w * 0.27 - 32, f"0{i+1}", f"Nội dung {i+1}",
                               "Nhập nội dung, nhập nội dung, nhập nội dung.")
                c.cards.append(card); c.bars.append(parts)
        elif kind == "stats":
            c.header(sections[sec_idx])
            c.hero_pic(w * 0.04, h * 0.60, w * 0.18, h * 0.28, shape=MSO_SHAPE_OVAL)
            vals = [("92%", "Hoàn thành", 0.92), ("78%", "Hài lòng", 0.78), ("64%", "Tăng trưởng", 0.64)]
            base = h * 0.84
            for i, (metric, label, frac) in enumerate(vals):
                x = w * 0.34 + i * w * 0.20
                bh = h * 0.44 * frac
                bar = c.box(f"StatBar_{i+1}", x, base - bh, w * 0.11, bh,
                            c.accent if i % 2 == 0 else c.accent2, shape=MSO_SHAPE_RECTANGLE)
                val = c.text(f"StatVal_{i+1}", x - w * 0.02, base - bh - h * 0.09,
                             w * 0.15, h * 0.08, metric, 26, c.accent, align=2)
                lbl = c.text(f"StatLbl_{i+1}", x - w * 0.02, base + 8, w * 0.15, h * 0.06,
                             label, 13, c.ink, align=2)
                c.cards.append(bar); c.bars.append([val, lbl])
        elif kind == "timeline":
            c.header(sections[sec_idx])
            c.hero_pic(w * 0.82, h * 0.24, w * 0.14, h * 0.20, shape=MSO_SHAPE_OVAL)
            axis = c.box("!!glass_panel", w * 0.08, h * 0.56, w * 0.84, 5, c.accent,
                         shape=MSO_SHAPE_RECTANGLE)
            c.hub.append(axis)
            for i in range(4):
                x = w * 0.12 + i * w * 0.21
                node = c.box(f"TimeNode_{i+1}", x, h * 0.52, 54, 54,
                             c.accent if i % 2 == 0 else c.accent2, shape=MSO_SHAPE_OVAL)
                _style_text(node, str(i + 1), 18, _c("#FFFFFF"), bold=True, align=2,
                            margin_lr=2, margin_tb=8)
                above = i % 2 == 0
                txt = c.text(f"TimeTxt_{i+1}", x - w * 0.05,
                             h * 0.34 if above else h * 0.66, w * 0.17, h * 0.14,
                             f"Mốc {i+1}\nNhập nội dung mốc này.", 12.5, c.ink, align=2)
                c.cards.append(node); c.bars.append([txt])
        elif kind == "compare":
            c.header(sections[sec_idx])
            c.hero_pic(w * 0.43, h * 0.34, w * 0.14, h * 0.30, shape=MSO_SHAPE_OVAL)
            for i, (metric, heading) in enumerate([("ƯU ĐIỂM", "Mặt tích cực"),
                                                    ("HẠN CHẾ", "Cần khắc phục")]):
                x = w * 0.06 if i == 0 else w * 0.62
                card = c.box(f"CmpCard_{i+1}", x, h * 0.28, w * 0.32, h * 0.54,
                             c.panel, border=c.accent if i == 0 else c.accent2, bw=2.0)
                parts = c.item(f"CmpTxt_{i+1}", x + 18, h * 0.34, w * 0.32 - 36,
                               metric, heading, "• Ý thứ nhất\n• Ý thứ hai\n• Ý thứ ba")
                c.cards.append(card); c.bars.append(parts)
        elif kind in ("rings", "balance", "funnel", "mosaic", "podium",
                      "table", "progress", "roadmap", "bands", "frames",
                      "quote", "checklist", "spotlight"):
            c.header(sections[sec_idx])
            if kind == "rings":
                for i, val in enumerate(["92%", "78%", "64%"]):
                    x = w * 0.14 + i * w * 0.26
                    ring = c.box(f"Ring_{i+1}", x, h * 0.32, w * 0.18, w * 0.18,
                                 c.accent if i % 2 == 0 else c.accent2, shape=DONUT)
                    txt = c.text(f"RingTxt_{i+1}", x, h * 0.32 + w * 0.055, w * 0.18, h * 0.08,
                                 val, 26, c.ink, align=2)
                    lbl = c.text(f"RingLbl_{i+1}", x, h * 0.32 + w * 0.20, w * 0.18, h * 0.07,
                                 f"Chỉ tiêu {i+1}", 13, c.body, bold=False, align=2)
                    c.cards.append(ring); c.bars.append([txt, lbl])
            elif kind == "balance":
                beam = c.box("BalanceBeam", w * 0.16, h * 0.34, w * 0.68, 8, c.accent,
                             shape=MSO_SHAPE_RECTANGLE, rotation=-4)
                c.hub.append(beam)
                for i, label in enumerate(["Cái chung", "Cái riêng"]):
                    x = w * 0.14 if i == 0 else w * 0.66
                    pan = c.box(f"BalancePan_{i+1}", x, h * (0.52 if i == 0 else 0.44),
                                w * 0.22, h * 0.10, c.light, shape=MSO_SHAPE_OVAL)
                    txt = c.text(f"BalanceTxt_{i+1}", x, h * (0.64 if i == 0 else 0.56),
                                 w * 0.22, h * 0.08, label, 16, c.ink, align=2)
                    c.cards.append(pan); c.bars.append([txt])
            elif kind == "funnel":
                widths = [0.62, 0.48, 0.34]
                for i, fw in enumerate(widths):
                    x = w * (0.5 - fw / 2)
                    seg = c.box(f"Funnel_{i+1}", x, h * (0.28 + i * 0.19), w * fw, h * 0.16,
                                c.accent if i % 2 == 0 else c.accent2, shape=3)
                    _style_text(seg, f"Giai đoạn {i+1}", 15, _c("#FFFFFF"), bold=True, align=2)
                    c.cards.append(seg)
            elif kind == "mosaic":
                c.hero_pic(w * 0.06, h * 0.26, w * 0.44, h * 0.62)
                for i in range(3):
                    card = c.box(f"Mosaic_{i+1}", w * 0.54, h * (0.26 + i * 0.22),
                                 w * 0.40, h * 0.18, c.panel, border=c.accent, bw=1.5)
                    txt = c.text(f"MosaicTxt_{i+1}", w * 0.57, h * (0.30 + i * 0.22),
                                 w * 0.35, h * 0.12, f"Điểm nhấn {i+1}: nhập nội dung.", 13.5, c.ink)
                    c.cards.append(card); c.bars.append([txt])
            elif kind == "podium":
                heights = [0.30, 0.46, 0.22]
                for i, ph in enumerate(heights):
                    x = w * 0.18 + i * w * 0.24
                    step = c.box(f"Podium_{i+1}", x, h * 0.86 - h * ph, w * 0.20, h * ph,
                                 c.accent if i == 1 else c.light, shape=MSO_SHAPE_RECTANGLE)
                    txt = c.text(f"PodiumTxt_{i+1}", x, h * 0.86 - h * ph - h * 0.12,
                                 w * 0.20, h * 0.10, ["Hạng 2", "Hạng 1", "Hạng 3"][i],
                                 18, c.ink, align=2)
                    c.cards.append(step); c.bars.append([txt])
            elif kind == "table":
                for i in range(4):
                    y = h * (0.28 + i * 0.15)
                    row = c.box(f"TableRow_{i+1}", w * 0.10, y, w * 0.80, h * 0.12,
                                c.light if i % 2 == 0 else c.panel, shape=MSO_SHAPE_RECTANGLE)
                    txt = c.text(f"TableTxt_{i+1}", w * 0.14, y + h * 0.03, w * 0.72, h * 0.08,
                                 f"Hạng mục {i+1}    ·    Kết quả    ·    Ghi chú", 14, c.ink)
                    c.cards.append(row); c.bars.append([txt])
            elif kind == "progress":
                for i, frac in enumerate([0.92, 0.78, 0.64]):
                    y = h * (0.32 + i * 0.20)
                    track = c.box(f"ProgTrack_{i+1}", w * 0.24, y, w * 0.62, h * 0.07,
                                  c.light, shape=MSO_SHAPE_ROUNDED_RECTANGLE)
                    fill = c.box(f"ProgFill_{i+1}", w * 0.24, y, w * 0.62 * frac, h * 0.07,
                                 c.accent, shape=MSO_SHAPE_ROUNDED_RECTANGLE)
                    lbl = c.text(f"ProgLbl_{i+1}", w * 0.06, y, w * 0.16, h * 0.07,
                                 f"Mục {i+1}", 14, c.ink)
                    c.cards.append(fill); c.bars.append([track, lbl])
            elif kind == "roadmap":
                for i in range(4):
                    x = w * 0.08 + i * w * 0.22
                    y = h * (0.68 - i * 0.13)
                    node = c.box(f"RoadNode_{i+1}", x, y, w * 0.18, h * 0.16,
                                 c.panel, border=c.accent, bw=2.0, shape=CHEVRON)
                    txt = c.text(f"RoadTxt_{i+1}", x + 14, y + h * 0.04, w * 0.15, h * 0.09,
                                 f"Bước {i+1}", 14, c.ink, align=2)
                    c.cards.append(node); c.bars.append([txt])
            elif kind == "bands":
                for i, val in enumerate(["12+", "08", "100%"]):
                    y = h * (0.30 + i * 0.20)
                    band = c.box(f"Band_{i+1}", w * 0.12, y, w * 0.76, h * 0.15,
                                 c.accent if i % 2 == 0 else c.accent2, shape=PARALLELOGRAM)
                    txt = c.text(f"BandTxt_{i+1}", w * 0.20, y + h * 0.035, w * 0.60, h * 0.09,
                                 f"{val}   Chỉ số {i+1}", 20, _c("#FFFFFF"))
                    c.cards.append(band); c.bars.append([txt])
            elif kind == "frames":
                for i in range(3):
                    x = w * 0.10 + i * w * 0.28
                    frame = c.box(f"Frame_{i+1}", x, h * 0.28, w * 0.22, h * 0.50,
                                  c.panel, border=c.accent2, bw=3.0, shape=MSO_SHAPE_OVAL)
                    txt = c.text(f"FrameTxt_{i+1}", x + 12, h * 0.46, w * 0.22 - 24, h * 0.16,
                                 f"Khái niệm {i+1}", 15, c.ink, align=2)
                    c.cards.append(frame); c.bars.append([txt])
            elif kind == "quote":
                mark = c.text("QuoteMark", w * 0.10, h * 0.26, w * 0.14, h * 0.18,
                              "“", 72, c.accent, align=2)
                txt = c.text("QuoteTxt", w * 0.24, h * 0.36, w * 0.62, h * 0.30,
                             "Trích dẫn hoặc ý đúc kết quan trọng nhất của phần này.",
                             26, c.ink, align=2)
                c.cards = [mark]; c.bars = [[txt]]
            elif kind == "checklist":
                c.hero_pic(w * 0.72, h * 0.28, w * 0.22, h * 0.54, shape=MSO_SHAPE_OVAL)
                for i in range(4):
                    y = h * (0.28 + i * 0.16)
                    tick = c.box(f"Tick_{i+1}", w * 0.10, y, 44, 44, c.accent, shape=MSO_SHAPE_OVAL)
                    _style_text(tick, "✓", 18, _c("#FFFFFF"), bold=True, align=2, margin_lr=2, margin_tb=6)
                    txt = c.text(f"TickTxt_{i+1}", w * 0.17, y + 4, w * 0.50, h * 0.09,
                                 f"Nội dung đã thực hiện {i+1}", 15, c.ink)
                    c.cards.append(tick); c.bars.append([txt])
            else:  # spotlight thành viên
                c.hero_pic(w * 0.38, h * 0.26, w * 0.24, h * 0.44, shape=TRIANGLE)
                name = c.text("SpotName", w * 0.30, h * 0.74, w * 0.40, h * 0.09,
                              sections[sec_idx], 22, c.ink, align=2)
                role = c.text("SpotRole", w * 0.30, h * 0.83, w * 0.40, h * 0.07,
                              "Vai trò · Nhiệm vụ chính", 13.5, c.body, bold=False, align=2)
                c.cards = [name]; c.bars = [[role]]
        else:  # summary
            c.header("TỔNG KẾT")
            c.hero_pic(w * 0.06, h * 0.28, w * 0.28, h * 0.52, shape=MSO_SHAPE_OVAL)
            for i in range(3):
                y = h * (0.28 + i * 0.19)
                row = c.box(f"SumRow_{i+1}", w * 0.40, y, w * 0.54, h * 0.15,
                            c.panel, border=c.accent, bw=1.5)
                txt = c.text(f"SumTxt_{i+1}", w * 0.44, y + h * 0.03, w * 0.47, h * 0.10,
                             f"{sections[i]} — ý đúc kết chính.", 14, c.ink)
                c.cards.append(row); c.bars.append([txt])
        total += c.finish(preset_map, click_mode, items_per_click)

    # Cảm ơn: Morph khép vòng về bố cục bìa
    c = slide(); c.backdrop()
    c.hero_pic(w * 0.52, h * 0.14, w * 0.42, h * 0.68)
    c.title = c.text("!!title_main", w * 0.06, h * 0.34, w * 0.44, h * 0.18,
                     "XIN CẢM ƠN", 40, c.ink)
    pill = c.box("!!pill_sub", w * 0.06, h * 0.54, w * 0.36, h * 0.085, c.accent)
    _style_text(pill, "Mọi người đã lắng nghe", 14, _c("#FFFFFF"), bold=True, align=2)
    c.cards = [pill]
    total += c.finish(preset_map, click_mode, items_per_click)
    return total
