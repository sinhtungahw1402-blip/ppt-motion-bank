from __future__ import annotations

import math
from typing import Any, Dict, List, Optional

import pywintypes

from backend.engine.morph_engine import MORPH_MODE_CODES
from backend.engine.ppt_connector import (
    MSO_TRUE,
    PowerPointError,
    com_session,
    get_active_powerpoint,
)
from backend.engine.template_composer import (
    MSO_SHAPE_OVAL,
    MSO_SHAPE_RECTANGLE,
    MSO_SHAPE_ROUNDED_RECTANGLE,
    PP_LAYOUT_BLANK,
    THEMES,
    _add_box,
    _add_picture_frame,
    _add_textbox,
    _apply_plan_to_roles,
    _fill_shape_with_image,
    _rgb,
    _set_bg,
    _style_text,
)
from backend.engine.transition_engine import TRANSITION_EFFECT_CODES

# 6 Hệ thống Bài thuyết trình nhiều Slide hoàn chỉnh (học từ @Bi_kip_slide & @9Slide)
DECK_TEMPLATES: List[Dict[str, Any]] = [
    {
        "id": "deck_ceremonial_report",
        "name": "Báo Cáo Tổng Kết / Hội Nghị / Đại Hội (7 Slide)",
        "category": "report",
        "slide_count": 7,
        "theme": "ceremonial_red",
        "inspiration": "Bí Kíp Slide — Báo Cáo Tổng Kết / Tham Luận / Đại Hội",
        "description": "Hệ thống 7 slide trang trọng đầy đủ từ Trang bìa → Mục lục 4 phần → Tổng quan KPI → Tiến độ → So sánh Ưu/Nhược → Giải pháp 2×2 → Cảm ơn, gắn sẵn thanh header 'PHẦN 01..04 ▶' và Morph chuyển cảnh.",
        "slides_outline": [
            "1. Trang Bìa Hội Nghị / Báo Cáo",
            "2. Mục Lục 4 Phần (Agenda)",
            "3. Phần 01: Tổng Quan & Thành Tích (3 KPI)",
            "4. Phần 02: Lộ Trình & Kết Quả 4 Giai Đoạn",
            "5. Phần 03: Đánh Giá (Ưu điểm vs Hạn chế)",
            "6. Phần 04: Kiến Nghị & Giải Pháp (2×2)",
            "7. Trang Kết & Trân Trọng Cảm Ơn",
        ],
        "default_meta": {
            "deck_title": "BÁO CÁO TỔNG KẾT CÔNG TÁC NĂM 2026",
            "subtitle": "Và Phương hướng, Nhiệm vụ Trọng tâm Năm 2027",
            "author": "Đơn vị thực hiện: Phòng Kế hoạch & Tổng hợp",
        },
    },
    {
        "id": "deck_thesis_defense",
        "name": "Khóa Luận Tốt Nghiệp / Đồ Án Chuẩn (7 Slide)",
        "category": "academic",
        "slide_count": 7,
        "theme": "clean_light",
        "inspiration": "Bí Kíp Slide — Mẫu Khóa Luận Tốt Nghiệp / Đồ Án",
        "description": "Trọn bộ 7 slide bảo vệ khóa luận: Bìa đề tài → Kết cấu 4 chương bậc thang → Mục tiêu & Khung ảnh → Mô hình Hub 4 nhánh → Số liệu thực nghiệm → Đề xuất 4 bước → Cảm ơn Hội đồng & Q&A.",
        "slides_outline": [
            "1. Trang Bìa Khóa Luận / Đồ Án",
            "2. Kết Cấu Đề Án (4 Chương Bậc Thang)",
            "3. Chương 1: Lý Do & Mục Tiêu Nghiên Cứu",
            "4. Chương 2: Mô Hình & Cơ Sở Lý Thuyết (Hub)",
            "5. Chương 3: Kết Quả Thực Nghiệm (Big Number)",
            "6. Chương 4: Đề Xuất & Giải Pháp (4 Bước)",
            "7. Cảm Ơn Hội Đồng & Hỏi Đáp (Q&A)",
        ],
        "default_meta": {
            "deck_title": "KHÓA LUẬN TỐT NGHIỆP ĐẠI HỌC",
            "subtitle": "Nghiên cứu & Ứng dụng Giải pháp Chuyển đổi Số trong Quản trị",
            "author": "SVTH: Nguyễn Văn A  |  GVHD: TS. Trần Thị B",
        },
    },
    {
        "id": "deck_corporate_kpi",
        "name": "Báo Cáo Kết Quả Kinh Doanh Doanh Nghiệp (6 Slide)",
        "category": "business",
        "slide_count": 6,
        "theme": "modern_dark",
        "inspiration": "Bí Kíp Slide — MBBank / Techcombank / BIDV Report",
        "description": "Bộ 6 slide báo cáo kinh doanh hiện đại có thanh thương hiệu & số trang neo cố định (Anchored Morph), từ Bìa → Nội dung → 3 KPI → Điểm nhấn Thị phần → Kế hoạch vs Thực tế → Chiến lược.",
        "slides_outline": [
            "1. Trang Bìa Báo Cáo Kinh Doanh",
            "2. Nội Dung Báo Cáo (4 Hạng Mục)",
            "3. Chỉ Số Kinh Doanh Nổi Bật (3 KPI)",
            "4. Con Số Điểm Nhấn & Thị Phần",
            "5. So Sánh Kế Hoạch vs Thực Tế",
            "6. Định Hướng Chiến Lược & Cảm Ơn",
        ],
        "default_meta": {
            "deck_title": "BÁO CÁO KẾT QUẢ KINH DOANH QUÝ 4",
            "subtitle": "Tăng trưởng Bứt phá & Mở rộng Hệ sinh thái Khách hàng",
            "author": "Khối Chiến lược & Tài chính Doanh nghiệp",
        },
    },
    {
        "id": "deck_teacher_lesson",
        "name": "Bài Giảng Giáo Viên Giỏi / Văn – Sử Tương Tác (6 Slide)",
        "category": "education",
        "slide_count": 6,
        "theme": "editorial_warm",
        "inspiration": "Bí Kíp Slide — Giáo Viên Giỏi / Văn Học / Rung Chuông Vàng",
        "description": "Hệ thống 6 slide bài giảng sinh động: Bìa bài học → 3 Mục tiêu → Dòng thời gian 4 mốc → Trích dẫn trọng tâm → Câu hỏi trắc nghiệm 4 đáp án A/B/C/D → Tổng kết sơ đồ.",
        "slides_outline": [
            "1. Trang Bìa Bài Giảng Sáng Tạo",
            "2. Mục Tiêu Bài Học (Kiến thức – Kỹ năng – Thái độ)",
            "3. Bối Cảnh & Dòng Thời Gian 4 Mốc",
            "4. Phân Tích Trọng Tâm & Trích Dẫn",
            "5. Câu Hỏi Trắc Nghiệm Tương Tác (A–D)",
            "6. Tổng Kết Bài Học & Dặn Dò",
        ],
        "default_meta": {
            "deck_title": "BÀI GIẢNG CHUYÊN ĐỀ SÁNG TẠO",
            "subtitle": "Môn học: Ngữ Văn / Lịch Sử — Tiết học Tích cực & Trực quan",
            "author": "Giáo viên thực hiện: Thầy / Cô ...",
        },
    },
    {
        "id": "deck_team_wheel_morph",
        "name": "Giới Thiệu Nhóm & Bánh Xe Xoay Morph (5 Slide)",
        "category": "creative",
        "slide_count": 5,
        "theme": "purple_mbti",
        "inspiration": "Bí Kíp Slide — Rolling-Wheel Morph Thành Viên Nhóm",
        "description": "Độc đáo với hiệu ứng Bánh Xe Đồng Tâm bên trái (`!!wheel_hub`) tự động xoay 60° mượt mà bằng Morph qua từng slide thành viên, kết hợp thanh kỹ năng chạy ngang bên phải!",
        "slides_outline": [
            "1. Trang Bìa Giới Thiệu Nhóm / Dự Án",
            "2. Thành Viên 01 (Bánh Xe Xoay 0° → 60°)",
            "3. Thành Viên 02 (Bánh Xe Xoay 60° → 120°)",
            "4. Thành Viên 03 (Bánh Xe Xoay 120° → 180°)",
            "5. Tổng Kết Đội Ngũ & Lời Cảm Ơn",
        ],
        "default_meta": {
            "deck_title": "GIỚI THIỆU ĐỘI NGŨ THỰC HIỆN",
            "subtitle": "Kết nối Đam mê — Sáng tạo Không giới hạn",
            "author": "Nhóm Dự Án Sáng Tạo · 2026",
        },
    },
    {
        "id": "deck_creative_story_5",
        "name": "Kể Chuyện 5 Slide & Vòng Tròn Focus Morph (5 Slide)",
        "category": "creative",
        "slide_count": 5,
        "theme": "eco_green",
        "inspiration": "Bí Kíp Slide — 5 Slide Thu Hút & Zoom Ring Morph",
        "description": "Chuỗi 5 slide kể chuyện hiện đại: Vòng tròn Focus (`!!focus_ring`) phóng mở chuyển cảnh Morph, bố cục 3 khung ảnh dọc Pill-Capsule (3-Slice), Trích dẫn Kinetic và Trang kết đồng bộ.",
        "slides_outline": [
            "1. Trang Bìa Vòng Tròn Focus Morph",
            "2. Mở Rộng Ý Tưởng (Zoom Focus Morph)",
            "3. Bộ 3 Khung Ảnh Dọc Pill-Capsule",
            "4. Thông Điệp Cốt Lõi (Kinetic Quote)",
            "5. Trang Kết Thu Vòng Tròn & Cảm Ơn",
        ],
        "default_meta": {
            "deck_title": "HÀNH TRÌNH KIẾN TẠO GIÁ TRỊ",
            "subtitle": "Câu chuyện thương hiệu & Trải nghiệm thị giác hiện đại",
            "author": "Trình bày bởi: Studio Sáng Tạo",
        },
    },
    {
        "id": "deck_teacher_measure_pro",
        "name": "Báo Cáo Biện Pháp Giáo Viên Giỏi Pro (6 Slide · Có Ảnh 3D)",
        "category": "education",
        "slide_count": 6,
        "theme": "clean_light",
        "inspiration": "Bí Kíp Slide — 4 Video Báo Cáo Biện Pháp GV Giỏi (Morph Bước Trượt)",
        "description": "Tích hợp ảnh minh họa Giáo dục 3D, Mục lục 4 thẻ dọc số La Mã (I–IV), thanh bước số 01–04 trượt ngang bằng Morph và sơ đồ 4 thẻ quanh ảnh trung tâm.",
        "slides_outline": [
            "1. Bìa Báo Cáo Biện Pháp + Ảnh Giáo dục 3D",
            "2. Mục Lục 4 Phần Số La Mã (I, II, III, IV)",
            "3. Bước 01: Lý Do Chọn Đề Tài (Thanh bước Morph)",
            "4. Bước 02: 4 Biện Pháp Quanh Ảnh 3D Trung Tâm",
            "5. Bước 03: Kết Quả Đạt Được (Trước vs Sau)",
            "6. Cảm Ơn Ban Giám Khảo & Đồng Nghiệp",
        ],
        "default_meta": {
            "deck_title": "BÁO CÁO BIỆN PHÁP GIÁO VIÊN GIỎI",
            "subtitle": "Nâng cao Chất lượng Dạy học Tích cực & Phát huy Năng lực Học sinh",
            "author": "Giáo viên thực hiện: Thầy / Cô ...  |  Năm học 2026–2027",
        },
    },
    {
        "id": "deck_vietnam_heritage",
        "name": "Di Sản Văn Hóa & Làng Nghề Việt Nam (5 Slide · Có Ảnh Di Sản)",
        "category": "culture",
        "slide_count": 5,
        "theme": "editorial_warm",
        "inspiration": "Bí Kíp Slide — Thánh Địa Mỹ Sơn / Văn Hóa Ứng Xử / Chuyên Mỹ",
        "description": "Phong cách giấy cổ & sen vàng kèm ảnh Di sản Việt Nam, khung viền vàng kim, chuyển cảnh Cuộn Đẩy Lên mượt (Push Up) kết hợp Morph.",
        "slides_outline": [
            "1. Bìa Di Sản Văn Hóa + Tranh Sen & Mây Cổ",
            "2. Giá Trị Lịch Sử & Khung Ảnh Di Sản",
            "3. 3 Nét Đặc Sắc Kiến Trúc & Nghệ Thuật",
            "4. Bảo Tồn & Phát Huy Trong Thời Đại Mới",
            "5. Tổng Kết & Lời Cảm Ơn",
        ],
        "default_meta": {
            "deck_title": "DI SẢN VĂN HÓA TRUYỀN THỐNG VIỆT NAM",
            "subtitle": "Hành trình Lưu giữ Tinh hoa Nghìn năm Văn hiến",
            "author": "Trình bày: Nhóm Nghiên cứu Văn hóa",
        },
    },
    {
        "id": "deck_philosophy_academic",
        "name": "Triết Học & Học Thuật Cổ Điển + Filmstrip (5 Slide · Có Ảnh)",
        "category": "academic",
        "slide_count": 5,
        "theme": "crimson_drama",
        "inspiration": "Bí Kíp Slide — Triết Học Mác–Lênin (Khung Tròn Vàng & Filmstrip)",
        "description": "Tông nâu cổ điển & vàng kim kèm ảnh Triết học, khung ảnh tròn nối nhãn pill, dải Filmstrip ảnh dưới đáy và chuyển cảnh Lướt Máy Quay (Pan).",
        "slides_outline": [
            "1. Bìa Chuyên Đề Triết Học & Học Thuật",
            "2. Khái Niệm & Mối Quan Hệ Biện Chứng",
            "3. Ví Dụ Minh Họa (Khung Tròn Viền Vàng)",
            "4. Trích Dẫn Kinh Điển & Dải Ảnh Filmstrip",
            "5. Kết Luận & Ý Nghĩa Phương Pháp Luận",
        ],
        "default_meta": {
            "deck_title": "CẶP PHẠM TRÙ CÁI CHUNG VÀ CÁI RIÊNG",
            "subtitle": "Phân tích Triết học & Vận dụng Phương pháp luận vào Thực tiễn",
            "author": "Học phần: Triết học Mác – Lênin",
        },
    },
    {
        "id": "deck_isometric_yearend",
        "name": "Tổng Kết Cuối Năm Isometric 3D Tech (5 Slide · Morph Tháp 3D)",
        "category": "business",
        "slide_count": 5,
        "theme": "clean_light",
        "inspiration": "Bí Kíp Slide — Báo Cáo Tổng Kết Cuối Năm Isometric 3D",
        "description": "Thanh tiêu đề xanh cobalt cố định + ảnh Tháp Dữ Liệu 3D Isometric tự động Morph trượt từ trung tâm (4 nhánh 2×2) sang bên phải để mở khung phân tích chi tiết!",
        "slides_outline": [
            "1. Bìa Tổng Kết Cuối Năm + Đồ Họa Isometric 3D",
            "2. Toàn Cảnh 4 Mũi Nhọn (Tháp 3D Ở Giữa)",
            "3. Phân Tích Chuyên Sâu (Morph Tháp 3D Sang Phải)",
            "4. 3 Chỉ Số Thành Tựu Nổi Bật (KPI)",
            "5. Định Hướng Năm Mới & Cảm Ơn",
        ],
        "default_meta": {
            "deck_title": "BÁO CÁO TỔNG KẾT CUỐI NĂM 2026",
            "subtitle": "Chuyển đổi Số Toàn diện — Tăng tốc Hiệu suất Vận hành",
            "author": "Ban Điều hành & Chuyển đổi Số",
        },
    },
]


def list_deck_templates() -> List[Dict[str, Any]]:
    return DECK_TEMPLATES


def _add_anchored_chrome(
    slide: Any,
    slide_w: float,
    slide_h: float,
    theme: Dict[str, int],
    section_pill: Optional[str],
    page_num: int,
    total_pages: int,
    brand_label: str = "PPT MOTION BANK",
) -> None:
    """Gắn thanh header định vị góc trên trái (!!section_pill) và bộ đếm trang góc dưới phải chuẩn Bí Kíp Slide."""
    if section_pill:
        pill = _add_box(
            slide,
            "!!section_pill",
            slide_w * 0.05,
            slide_h * 0.045,
            slide_w * 0.34,
            slide_h * 0.055,
            theme["accent"],
        )
        _style_text(pill, f"{section_pill}  ▶", 10.5, theme["on_accent"], bold=True, align=1, margin_lr=12, margin_tb=3)

    brand = _add_textbox(
        slide,
        "!!brand_tag",
        slide_w * 0.72,
        slide_h * 0.048,
        slide_w * 0.23,
        slide_h * 0.045,
        brand_label,
        9.5,
        theme["body"],
        bold=True,
        align=3,
    )
    _ = brand

    footer = _add_textbox(
        slide,
        "!!page_counter",
        slide_w * 0.84,
        slide_h * 0.93,
        slide_w * 0.11,
        slide_h * 0.05,
        f"{page_num:02d} / {total_pages:02d}",
        10,
        theme["body"],
        bold=True,
        align=3,
    )
    _ = footer


def _enable_morph(slide: Any, duration: float = 0.9, effect_code: int = 3954) -> None:
    try:
        slide.SlideShowTransition.EntryEffect = effect_code
        slide.SlideShowTransition.Duration = duration
    except pywintypes.com_error:
        pass


def _add_step_bar_morph(
    slide: Any,
    slide_w: float,
    slide_h: float,
    theme: Dict[str, int],
    active_step: int,
    step_label: str,
) -> None:
    """Thanh bước số 01..04 trượt ngang bằng Morph chuẩn video 04jWZJDjOQU của Bí Kíp Slide."""
    pill = _add_box(
        slide, "!!active_step_pill",
        slide_w * 0.05, slide_h * 0.045, slide_w * 0.42, slide_h * 0.06,
        theme["accent"]
    )
    _style_text(pill, f"0{active_step}  ·  {step_label}", 11.5, theme["on_accent"], bold=True, align=1, margin_lr=14, margin_tb=3)

    # 4 vòng tròn bước 01..04 tự dịch chuyển vị trí khi đổi bước qua Morph
    d = 30.0
    base_right = slide_w * 0.95
    for num in range(1, 5):
        offset_from_right = (4 - num) * 38.0
        x = base_right - d - offset_from_right
        is_act = num == active_step
        circle = _add_box(
            slide, f"!!step_dot_0{num}",
            x, slide_h * 0.048, d, d,
            theme["accent"] if is_act else theme["card_alt"],
            border_rgb=theme["accent"] if is_act else theme["border"],
            border_weight=1.5,
            shape_type=MSO_SHAPE_OVAL,
        )
        _style_text(
            circle, f"0{num}", 9.5,
            theme["on_accent"] if is_act else theme["body"],
            bold=True, align=2, margin_lr=1, margin_tb=1
        )


def _build_cover_slide(
    slide: Any,
    slide_w: float,
    slide_h: float,
    theme: Dict[str, int],
    meta: Dict[str, str],
    preset_map: Dict[str, Dict[str, Any]],
    click_mode: str,
    items_per_click: int,
    with_focus_ring: bool = False,
) -> int:
    _set_bg(slide, theme["bg"])
    # Khung viền trang trọng
    frame = _add_box(
        slide, "CoverFrame", slide_w * 0.05, slide_h * 0.08, slide_w * 0.90, slide_h * 0.84,
        None, border_rgb=theme["accent"], border_weight=2.0
    )
    top_bar = _add_box(
        slide, "!!top_accent_bar", slide_w * 0.05, slide_h * 0.08, slide_w * 0.22, 6.0,
        theme["accent"], shape_type=MSO_SHAPE_RECTANGLE
    )

    ring_shapes = []
    if with_focus_ring:
        d = 180.0
        ring = _add_box(
            slide, "!!focus_ring", slide_w * 0.72, slide_h * 0.24, d, d,
            None, border_rgb=theme["accent"], border_weight=6.0, shape_type=MSO_SHAPE_OVAL
        )
        ring_shapes.append(ring)

    badge = _add_box(
        slide, "CoverBadge", slide_w * 0.10, slide_h * 0.22, slide_w * 0.24, slide_h * 0.058, theme["accent"]
    )
    _style_text(badge, "BÀI THUYẾT TRÌNH", 11, theme["on_accent"], bold=True, align=2)

    title_w = slide_w * 0.58 if with_focus_ring else slide_w * 0.80
    title = _add_textbox(
        slide, "CoverTitle", slide_w * 0.10, slide_h * 0.31, title_w, slide_h * 0.24,
        meta["deck_title"], 36, theme["title"], bold=True, align=1
    )
    divider = _add_box(
        slide, "CoverLine", slide_w * 0.10, slide_h * 0.57, slide_w * 0.28, 4.5,
        theme["accent"], shape_type=MSO_SHAPE_RECTANGLE
    )
    sub = _add_textbox(
        slide, "CoverSub", slide_w * 0.10, slide_h * 0.61, title_w, slide_h * 0.11,
        meta["subtitle"], 16, theme["body"], align=1
    )
    author = _add_textbox(
        slide, "CoverAuthor", slide_w * 0.10, slide_h * 0.78, slide_w * 0.78, slide_h * 0.08,
        meta["author"], 12.5, theme["accent2"], bold=True, align=1
    )

    plan = [
        {"role": "badge", "preset_id": "ent_drop_from_top", "delay": 0.0},
        {"role": "title", "preset_id": "ent_editorial_slide_fade", "delay": 0.15},
        {"role": "divider", "preset_id": "ent_progress_bar_wipe", "delay": 0.3},
        {"role": "cards", "preset_id": "ent_slide_left_fade", "delay": 0.4, "stagger_delay": 0.12},
    ]
    return _apply_plan_to_roles(
        slide,
        {
            "badge": [top_bar, badge] + ring_shapes,
            "title": [frame, title],
            "divider": [divider],
            "cards": [sub, author],
        },
        plan,
        preset_map,
        click_mode="auto_all" if click_mode == "auto_all" else "by_section",
        items_per_click=items_per_click,
    )


def _build_agenda_or_stepped_slide(
    slide: Any,
    slide_w: float,
    slide_h: float,
    theme: Dict[str, int],
    heading: str,
    sections: List[Dict[str, str]],
    stepped: bool,
    page_num: int,
    total_pages: int,
    preset_map: Dict[str, Dict[str, Any]],
    click_mode: str,
    items_per_click: int,
) -> int:
    _set_bg(slide, theme["bg"])
    _add_anchored_chrome(slide, slide_w, slide_h, theme, "NỘI DUNG CHÍNH", page_num, total_pages)

    title = _add_textbox(
        slide, "AgendaTitle", slide_w * 0.05, slide_h * 0.13, slide_w * 0.88, slide_h * 0.10,
        heading, 28, theme["title"], bold=True
    )

    cards, bars = [], []
    n = len(sections)
    if stepped:
        # Bố cục 4 Chương bậc thang tăng dần chuẩn Khóa Luận Bí Kíp Slide!
        gap = 16.0
        col_w = (slide_w * 0.90 - gap * (n - 1)) / n
        for idx, sec in enumerate(sections):
            x = slide_w * 0.05 + idx * (col_w + gap)
            y = slide_h * (0.46 - idx * 0.065)
            h = slide_h * (0.40 + idx * 0.065)
            card = _add_box(
                slide, f"StepChap_{idx+1}", x, y, col_w, h,
                theme["card"], border_rgb=theme["accent"] if idx % 2 == 0 else theme["accent2"], border_weight=1.75
            )
            bar = _add_box(
                slide, f"ChapBar_{idx+1}", x + 10, y + 6, col_w - 20, 5.0,
                theme["accent"] if idx % 2 == 0 else theme["accent2"], shape_type=MSO_SHAPE_RECTANGLE
            )
            _style_text(card, f"\n{sec['num']}\n{sec['title']}\n\n{sec['desc']}", 13, theme["title"], align=1)
            try:
                p2 = card.TextFrame.TextRange.Paragraphs(2)
                p2.Font.Size = 24
                p2.Font.Bold = MSO_TRUE
                p2.Font.Color.RGB = theme["accent"] if idx % 2 == 0 else theme["accent2"]
                p3 = card.TextFrame.TextRange.Paragraphs(3)
                p3.Font.Size = 15
                p3.Font.Bold = MSO_TRUE
            except pywintypes.com_error:
                pass
            cards.append(card)
            bars.append([bar])
    else:
        # 4 thẻ ngang thanh lịch
        row_h = slide_h * 0.135
        gap = slide_h * 0.03
        start_y = slide_h * 0.27
        for idx, sec in enumerate(sections):
            y = start_y + idx * (row_h + gap)
            num_box = _add_box(
                slide, f"AgNum_{idx+1}", slide_w * 0.05, y, slide_w * 0.11, row_h,
                theme["accent"] if idx % 2 == 0 else theme["accent2"]
            )
            _style_text(num_box, sec["num"], 18, theme["on_accent"], bold=True, align=2)
            card = _add_box(
                slide, f"AgCard_{idx+1}", slide_w * 0.17, y, slide_w * 0.78, row_h,
                theme["card"], border_rgb=theme["border"], border_weight=1.25
            )
            _style_text(card, f"{sec['title']}\n{sec['desc']}", 13.5, theme["title"], align=1)
            try:
                p1 = card.TextFrame.TextRange.Paragraphs(1)
                p1.Font.Size = 15.5
                p1.Font.Bold = MSO_TRUE
                p1.Font.Color.RGB = theme["accent"] if idx % 2 == 0 else theme["accent2"]
            except pywintypes.com_error:
                pass
            cards.append(card)
            bars.append([num_box])

    plan = [
        {"role": "title", "preset_id": "ent_editorial_slide_fade", "delay": 0.0},
        {"role": "cards", "preset_id": "ent_stagger_cascade", "delay": 0.15, "stagger_delay": 0.14},
    ]
    return _apply_plan_to_roles(
        slide,
        {"title": [title], "cards": cards, "_paired_bars": bars},
        plan,
        preset_map,
        click_mode=click_mode,
        items_per_click=items_per_click,
    )


def _build_kpi_or_cards_slide(
    slide: Any,
    slide_w: float,
    slide_h: float,
    theme: Dict[str, int],
    section_pill: str,
    heading: str,
    cards_data: List[Dict[str, str]],
    page_num: int,
    total_pages: int,
    preset_map: Dict[str, Dict[str, Any]],
    click_mode: str,
    items_per_click: int,
) -> int:
    _set_bg(slide, theme["bg"])
    _add_anchored_chrome(slide, slide_w, slide_h, theme, section_pill, page_num, total_pages)

    title = _add_textbox(
        slide, "SecTitle", slide_w * 0.05, slide_h * 0.13, slide_w * 0.90, slide_h * 0.10,
        heading, 28, theme["title"], bold=True
    )
    divider = _add_box(
        slide, "SecLine", slide_w * 0.05, slide_h * 0.24, slide_w * 0.22, 4.0,
        theme["accent"], shape_type=MSO_SHAPE_RECTANGLE
    )

    cards, bars = [], []
    n = len(cards_data)
    gap = 18.0
    col_w = (slide_w * 0.90 - gap * (n - 1)) / n
    for idx, item in enumerate(cards_data):
        x = slide_w * 0.05 + idx * (col_w + gap)
        y = slide_h * 0.31
        h = slide_h * 0.54
        card = _add_box(
            slide, f"DeckCard_{idx+1}", x, y, col_w, h,
            theme["card"], border_rgb=theme["border"], border_weight=1.5
        )
        bar = _add_box(
            slide, f"DeckCardBar_{idx+1}", x + 12, y + 6, col_w - 24, 5.0,
            theme["accent"] if idx % 2 == 0 else theme["accent2"], shape_type=MSO_SHAPE_RECTANGLE
        )
        _style_text(card, f"\n{item['metric']}\n{item['heading']}\n\n{item['body']}", 13.5, theme["title"], align=1)
        try:
            p2 = card.TextFrame.TextRange.Paragraphs(2)
            p2.Font.Size = 30
            p2.Font.Bold = MSO_TRUE
            p2.Font.Color.RGB = theme["accent"] if idx % 2 == 0 else theme["accent2"]
            p3 = card.TextFrame.TextRange.Paragraphs(3)
            p3.Font.Size = 15.5
            p3.Font.Bold = MSO_TRUE
        except pywintypes.com_error:
            pass
        cards.append(card)
        bars.append([bar])

    plan = [
        {"role": "title", "preset_id": "ent_editorial_slide_fade", "delay": 0.0},
        {"role": "divider", "preset_id": "ent_progress_bar_wipe", "delay": 0.12},
        {"role": "cards", "preset_id": "ent_stagger_cascade", "delay": 0.2, "stagger_delay": 0.14},
    ]
    return _apply_plan_to_roles(
        slide,
        {"title": [title], "divider": [divider], "cards": cards, "_paired_bars": bars},
        plan,
        preset_map,
        click_mode=click_mode,
        items_per_click=items_per_click,
    )


def _build_grid_2x2_slide(
    slide: Any,
    slide_w: float,
    slide_h: float,
    theme: Dict[str, int],
    section_pill: str,
    heading: str,
    items: List[Dict[str, str]],
    page_num: int,
    total_pages: int,
    preset_map: Dict[str, Dict[str, Any]],
    click_mode: str,
    items_per_click: int,
) -> int:
    _set_bg(slide, theme["bg"])
    _add_anchored_chrome(slide, slide_w, slide_h, theme, section_pill, page_num, total_pages)
    title = _add_textbox(
        slide, "GridTitle", slide_w * 0.05, slide_h * 0.13, slide_w * 0.90, slide_h * 0.10,
        heading, 26, theme["title"], bold=True
    )

    cards, badges = [], []
    cw, ch = slide_w * 0.43, slide_h * 0.28
    gx, gy = slide_w * 0.04, slide_h * 0.05
    for idx, item in enumerate(items[:4]):
        c, r = idx % 2, idx // 2
        x = slide_w * 0.05 + c * (cw + gx)
        y = slide_h * 0.28 + r * (ch + gy)
        card = _add_box(slide, f"G2Card_{idx+1}", x, y, cw, ch, theme["card"], border_rgb=theme["border"], border_weight=1.5)
        _style_text(card, f"         {item['heading']}\n\n         {item['body']}", 13, theme["title"], align=1)
        try:
            p1 = card.TextFrame.TextRange.Paragraphs(1)
            p1.Font.Size = 15.5
            p1.Font.Bold = MSO_TRUE
            p1.Font.Color.RGB = theme["accent"] if idx % 2 == 0 else theme["accent2"]
        except pywintypes.com_error:
            pass
        nd = 42.0
        node = _add_box(
            slide, f"G2Node_{idx+1}", x + 12, y + (ch - nd) / 2.0, nd, nd,
            theme["accent"] if idx % 2 == 0 else theme["accent2"], shape_type=MSO_SHAPE_OVAL
        )
        _style_text(node, item["metric"], 13, theme["on_accent"], bold=True, align=2, margin_lr=2, margin_tb=2)
        cards.append(card)
        badges.append([node])

    plan = [
        {"role": "title", "preset_id": "ent_editorial_slide_fade", "delay": 0.0},
        {"role": "cards", "preset_id": "ent_faded_zoom_soft", "delay": 0.15, "stagger_delay": 0.12},
    ]
    return _apply_plan_to_roles(
        slide,
        {"title": [title], "cards": cards, "_paired_bars": badges},
        plan,
        preset_map,
        click_mode=click_mode,
        items_per_click=items_per_click,
    )


def _build_compare_slide(
    slide: Any,
    slide_w: float,
    slide_h: float,
    theme: Dict[str, int],
    section_pill: str,
    heading: str,
    left_item: Dict[str, str],
    right_item: Dict[str, str],
    page_num: int,
    total_pages: int,
    preset_map: Dict[str, Dict[str, Any]],
    click_mode: str,
    items_per_click: int,
) -> int:
    _set_bg(slide, theme["bg"])
    _add_anchored_chrome(slide, slide_w, slide_h, theme, section_pill, page_num, total_pages)
    title = _add_textbox(
        slide, "CmpTitle", slide_w * 0.05, slide_h * 0.13, slide_w * 0.90, slide_h * 0.10,
        heading, 26, theme["title"], bold=True
    )
    cw, ch, cy = slide_w * 0.41, slide_h * 0.60, slide_h * 0.27

    ha = _add_box(slide, "CmpHeadA", slide_w * 0.05, cy, cw, 40.0, theme["accent2"])
    _style_text(ha, left_item["metric"], 13, theme["on_accent"], bold=True, align=2)
    ca = _add_box(slide, "CmpCardA", slide_w * 0.05, cy + 46, cw, ch - 46, theme["card"], border_rgb=theme["accent2"], border_weight=1.5)
    _style_text(ca, f"{left_item['heading']}\n\n{left_item['body']}", 13.5, theme["title"], align=1)

    hb = _add_box(slide, "CmpHeadB", slide_w * 0.54, cy, cw, 40.0, theme["accent"])
    _style_text(hb, right_item["metric"], 13, theme["on_accent"], bold=True, align=2)
    cb = _add_box(slide, "CmpCardB", slide_w * 0.54, cy + 46, cw, ch - 46, theme["card"], border_rgb=theme["accent"], border_weight=1.5)
    _style_text(cb, f"{right_item['heading']}\n\n{right_item['body']}", 13.5, theme["title"], align=1)

    vs = _add_box(
        slide, "CmpVS", slide_w / 2.0 - 30, cy + ch / 2.0 - 30, 60, 60,
        theme["accent"], border_rgb=theme["bg"], border_weight=3.0, shape_type=MSO_SHAPE_OVAL
    )
    _style_text(vs, "VS", 16, theme["on_accent"], bold=True, align=2, margin_lr=2, margin_tb=2)

    plan = [
        {"role": "title", "preset_id": "ent_editorial_slide_fade", "delay": 0.0},
        {"role": "cards", "preset_id": "ent_stagger_cascade", "delay": 0.15, "stagger_delay": 0.15},
        {"role": "hub", "preset_id": "ent_elastic_pop", "delay": 0.35},
    ]
    return _apply_plan_to_roles(
        slide,
        {"title": [title], "cards": [ca, cb], "_paired_bars": [[ha], [hb]], "hub": [vs]},
        plan,
        preset_map,
        click_mode=click_mode,
        items_per_click=items_per_click,
    )


def _build_wheel_member_slide(
    slide: Any,
    slide_w: float,
    slide_h: float,
    theme: Dict[str, int],
    angle_deg: float,
    member: Dict[str, Any],
    page_num: int,
    total_pages: int,
    preset_map: Dict[str, Dict[str, Any]],
    click_mode: str,
    items_per_click: int,
) -> int:
    """Slide Thành Viên với Bánh Xe Xoay Morph bên trái chuẩn Bí Kíp Slide (`!!wheel_hub`)."""
    _set_bg(slide, theme["bg"])
    _add_anchored_chrome(slide, slide_w, slide_h, theme, f"THÀNH VIÊN {member['num']}", page_num, total_pages)

    # Bánh xe đồng tâm lớn đặt sát mép trái -> tự xoay góc bằng Morph giữa các slide!
    d = slide_h * 0.88
    cx = slide_w * 0.02
    cy = slide_h * 0.52
    wheel_ring = _add_box(
        slide, "!!wheel_ring", cx - d / 2.0, cy - d / 2.0, d, d,
        theme["card"], border_rgb=theme["accent"], border_weight=5.0, shape_type=MSO_SHAPE_OVAL
    )
    try:
        wheel_ring.Rotation = angle_deg
    except pywintypes.com_error:
        pass

    hub_d = 140.0
    hub = _add_picture_frame(
        slide, "!!wheel_hub", "team_avatar_creative.jpg",
        slide_w * 0.16, cy - hub_d / 2.0, hub_d, hub_d,
        border_rgb=theme["accent"], border_weight=4.0, shape_type=MSO_SHAPE_OVAL
    )
    badge_num = _add_box(
        slide, "!!wheel_num", slide_w * 0.19, cy + hub_d / 2.0 - 16.0, 84.0, 28.0, theme["accent"]
    )
    _style_text(badge_num, f"{member['num']} · {member['role_short']}", 9.5, theme["on_accent"], bold=True, align=2, margin_lr=4, margin_tb=2)

    # Hồ sơ thành viên bên phải
    rx, rw = slide_w * 0.36, slide_w * 0.58
    name_tb = _add_textbox(slide, "MemName", rx, slide_h * 0.16, rw, slide_h * 0.11, member["name"], 30, theme["title"], bold=True)
    role_tb = _add_textbox(slide, "MemRole", rx, slide_h * 0.27, rw, slide_h * 0.07, member["role"], 15, theme["accent"], bold=True)
    bio_card = _add_box(slide, "MemBio", rx, slide_h * 0.36, rw, slide_h * 0.20, theme["card"], border_rgb=theme["border"], border_weight=1.5)
    _style_text(bio_card, member["bio"], 13.5, theme["title"], align=1)

    cards, bars = [bio_card], [None]
    for idx, (s_name, pct) in enumerate(member["skills"]):
        y = slide_h * 0.61 + idx * (slide_h * 0.14)
        lbl = _add_textbox(slide, f"MemSk_{idx+1}", rx, y, rw, 28, f"{s_name} — {pct}%", 13.5, theme["title"], bold=True)
        trk = _add_box(slide, f"MemTrk_{idx+1}", rx, y + 30, rw, 14, theme["card_alt"], border_rgb=theme["border"])
        bar = _add_box(slide, f"MemBar_{idx+1}", rx, y + 30, rw * (pct / 100.0), 14, theme["accent"] if idx == 0 else theme["accent2"])
        cards.append(lbl)
        bars.append([trk, bar])

    plan = [
        {"role": "title", "preset_id": "ent_slide_right_fade", "delay": 0.0},
        {"role": "cards", "preset_id": "ent_stagger_cascade", "delay": 0.15, "stagger_delay": 0.12},
    ]
    return _apply_plan_to_roles(
        slide,
        {"title": [name_tb, role_tb], "cards": cards, "_paired_bars": bars},
        plan,
        preset_map,
        click_mode=click_mode,
        items_per_click=items_per_click,
    )


def _build_pill_3slice_slide(
    slide: Any,
    slide_w: float,
    slide_h: float,
    theme: Dict[str, int],
    section_pill: str,
    heading: str,
    slices: List[Dict[str, str]],
    page_num: int,
    total_pages: int,
    preset_map: Dict[str, Dict[str, Any]],
    click_mode: str,
    items_per_click: int,
) -> int:
    """Bố cục 3 Khung Ảnh Dọc Pill-Capsule (3-Slice) chuẩn video Sunlit Serenity của Bí Kíp Slide."""
    _set_bg(slide, theme["bg"])
    _add_anchored_chrome(slide, slide_w, slide_h, theme, section_pill, page_num, total_pages)
    title = _add_textbox(
        slide, "PillTitle", slide_w * 0.05, slide_h * 0.13, slide_w * 0.90, slide_h * 0.10,
        heading, 28, theme["title"], bold=True, align=2
    )

    cards = []
    w = slide_w * 0.25
    gap = slide_w * 0.045
    start_x = (slide_w - (w * 3 + gap * 2)) / 2.0
    offsets = [0.27, 0.23, 0.27]
    for idx, sl in enumerate(slices[:3]):
        x = start_x + idx * (w + gap)
        y = slide_h * offsets[idx]
        h = slide_h * 0.60
        pill = _add_box(
            slide, f"PillSlice_{idx+1}", x, y, w, h,
            theme["card"], border_rgb=theme["accent"] if idx == 1 else theme["border"], border_weight=2.0,
            shape_type=MSO_SHAPE_ROUNDED_RECTANGLE, roundness=0.22
        )
        _style_text(
            pill,
            f"{sl['num']}\n\n{sl['title']}\n\n{sl['body']}\n\n[Chuột phải → Fill Picture]",
            13, theme["title"], align=2
        )
        try:
            p1 = pill.TextFrame.TextRange.Paragraphs(1)
            p1.Font.Size = 26
            p1.Font.Bold = MSO_TRUE
            p1.Font.Color.RGB = theme["accent"]
        except pywintypes.com_error:
            pass
        cards.append(pill)

    plan = [
        {"role": "title", "preset_id": "ent_editorial_slide_fade", "delay": 0.0},
        {"role": "cards", "preset_id": "ent_stagger_cascade", "delay": 0.15, "stagger_delay": 0.16},
    ]
    return _apply_plan_to_roles(
        slide, {"title": [title], "cards": cards}, plan, preset_map,
        click_mode=click_mode, items_per_click=items_per_click
    )


def _build_closing_slide(
    slide: Any,
    slide_w: float,
    slide_h: float,
    theme: Dict[str, int],
    heading: str,
    subtext: str,
    contact: str,
    page_num: int,
    total_pages: int,
    preset_map: Dict[str, Dict[str, Any]],
    with_focus_ring: bool = False,
) -> int:
    _set_bg(slide, theme["bg"])
    _add_anchored_chrome(slide, slide_w, slide_h, theme, None, page_num, total_pages)

    if with_focus_ring:
        d = 220.0
        _add_box(
            slide, "!!focus_ring", slide_w / 2.0 - d / 2.0, slide_h / 2.0 - d / 2.0, d, d,
            None, border_rgb=theme["accent"], border_weight=5.0, shape_type=MSO_SHAPE_OVAL
        )

    box = _add_box(
        slide, "CloseBox", slide_w * 0.14, slide_h * 0.24, slide_w * 0.72, slide_h * 0.50,
        theme["card"], border_rgb=theme["accent"], border_weight=2.0
    )
    title = _add_textbox(slide, "CloseTitle", slide_w * 0.18, slide_h * 0.32, slide_w * 0.64, slide_h * 0.15, heading, 38, theme["accent"], bold=True, align=2)
    sub = _add_textbox(slide, "CloseSub", slide_w * 0.18, slide_h * 0.48, slide_w * 0.64, slide_h * 0.10, subtext, 15, theme["title"], align=2)
    ct = _add_textbox(slide, "CloseContact", slide_w * 0.18, slide_h * 0.61, slide_w * 0.64, slide_h * 0.08, contact, 12, theme["body"], align=2)

    plan = [
        {"role": "badge", "preset_id": "ent_faded_zoom_soft", "delay": 0.0},
        {"role": "title", "preset_id": "ent_expand_title", "delay": 0.15},
        {"role": "cards", "preset_id": "ent_editorial_slide_fade", "delay": 0.3},
    ]
    return _apply_plan_to_roles(
        slide,
        {"badge": [box], "title": [title], "cards": [sub, ct]},
        plan,
        preset_map,
        click_mode="auto_all",
        items_per_click=1,
    )


def generate_deck_system(
    preset_map: Dict[str, Dict[str, Any]],
    deck_id: str,
    theme_name: Optional[str] = None,
    meta: Optional[Dict[str, str]] = None,
    click_mode: str = "by_item",
    items_per_click: int = 1,
    enable_morph_transitions: bool = True,
) -> Dict[str, Any]:
    """
    Chèn trọn bộ 1 hệ thống bài thuyết trình hoàn chỉnh gồm 5–7 slide nối tiếp nhau
    (có sẵn bố cục, màu sắc đồng bộ, header định vị, Morph Transition và nhịp bấm chuột linh hoạt)
    trong 1 lần bấm và 1 Undo Entry duy nhất.
    """
    deck = next((d for d in DECK_TEMPLATES if d["id"] == deck_id), DECK_TEMPLATES[0])
    theme = THEMES.get(theme_name or deck.get("theme", "modern_dark"), THEMES["modern_dark"])

    merged_meta = dict(deck["default_meta"])
    if meta:
        for k in ("deck_title", "subtitle", "author"):
            if meta.get(k):
                merged_meta[k] = str(meta[k]).strip()

    with com_session():
        try:
            ppt_app, active_window = get_active_powerpoint()
            pres = ppt_app.ActivePresentation
            slide_w = float(pres.PageSetup.SlideWidth)
            slide_h = float(pres.PageSetup.SlideHeight)

            try:
                insert_pos = int(active_window.View.Slide.SlideIndex)
            except Exception:
                insert_pos = int(pres.Slides.Count)

            ppt_app.StartNewUndoEntry()

            created_indices: List[int] = []
            total_effects = 0
            total_slides = int(deck["slide_count"])

            def _new_slide(morph: bool = True) -> Any:
                nonlocal insert_pos
                insert_pos += 1
                s = pres.Slides.Add(insert_pos, PP_LAYOUT_BLANK)
                created_indices.append(int(s.SlideIndex))
                if morph and enable_morph_transitions and len(created_indices) > 1:
                    _enable_morph(s, duration=0.9)
                return s

            did = deck["id"]

            if did == "deck_ceremonial_report":
                total_effects += _build_cover_slide(_new_slide(False), slide_w, slide_h, theme, merged_meta, preset_map, click_mode, items_per_click)
                total_effects += _build_agenda_or_stepped_slide(
                    _new_slide(), slide_w, slide_h, theme, "NỘI DUNG BÁO CÁO TỔNG KẾT",
                    [
                        {"num": "01", "title": "Tổng quan & Thành tích Nổi bật", "desc": "Điểm lại các chỉ tiêu hoàn thành vượt mức trong năm"},
                        {"num": "02", "title": "Tiến độ & Kết quả Thực hiện", "desc": "Các mốc triển khai trọng tâm qua 4 quý"},
                        {"num": "03", "title": "Đánh giá Ưu điểm & Hạn chế", "desc": "Phân tích khách quan bài học kinh nghiệm"},
                        {"num": "04", "title": "Kiến nghị & Giải pháp Trọng tâm", "desc": "Đề xuất hành động đột phá cho năm tới"},
                    ],
                    False, 2, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_kpi_or_cards_slide(
                    _new_slide(), slide_w, slide_h, theme, "PHẦN 01 · TỔNG QUAN", "Thành tích & Chỉ tiêu Nổi bật",
                    [
                        {"metric": "108%", "heading": "Hoàn thành Kế hoạch", "body": "Vượt 8% so với nghị quyết đề ra từ đầu năm."},
                        {"metric": "96.5%", "heading": "Hài lòng của Người dân", "body": "Cải cách thủ tục hành chính đạt hiệu quả cao."},
                        {"metric": "24", "heading": "Sáng kiến Tiêu biểu", "body": "Được công nhận và nhân rộng trong toàn đơn vị."},
                    ],
                    3, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_agenda_or_stepped_slide(
                    _new_slide(), slide_w, slide_h, theme, "Tiến độ Thực hiện Qua 4 Quý",
                    [
                        {"num": "Q1", "title": "Khởi động & Ban hành", "desc": "Triển khai kế hoạch hành động đồng bộ"},
                        {"num": "Q2", "title": "Tăng tốc Chuyển đổi", "desc": "Số hóa quy trình và kiểm tra định kỳ"},
                        {"num": "Q3", "title": "Sơ kết & Điều chỉnh", "desc": "Tháo gỡ điểm nghẽn, tối ưu nguồn lực"},
                        {"num": "Q4", "title": "Về đích Toàn diện", "desc": "Hoàn thành vượt mức các chỉ tiêu năm"},
                    ],
                    True, 4, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_compare_slide(
                    _new_slide(), slide_w, slide_h, theme, "PHẦN 03 · ĐÁNH GIÁ", "Nhìn nhận Ưu điểm & Hạn chế",
                    {"metric": "ƯU ĐIỂM NỔI BẬT", "heading": "Kết quả tích cực", "body": "• Tinh thần đoàn kết, kỷ luật cao\n• Ứng dụng công nghệ thông tin hiệu quả\n• Phối hợp liên ngành chặt chẽ"},
                    {"metric": "HẠN CHẾ & TỒN TẠI", "heading": "Cần khắc phục sớm", "body": "• Một số đầu việc còn chậm tiến độ\n• Nguồn lực chuyên sâu chưa đồng đều\n• Cần đẩy mạnh công tác truyền thông"},
                    5, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_grid_2x2_slide(
                    _new_slide(), slide_w, slide_h, theme, "PHẦN 04 · GIẢI PHÁP", "4 Nhóm Giải pháp Trọng tâm Năm tới",
                    [
                        {"metric": "01", "heading": "Hoàn thiện Cơ chế", "body": "Rà soát quy trình, phân công rõ người rõ việc."},
                        {"metric": "02", "heading": "Đẩy mạnh Số hóa", "body": "Ứng dụng dữ liệu tập trung vào điều hành."},
                        {"metric": "03", "heading": "Nâng cao Nhân lực", "body": "Bồi dưỡng kỹ năng chuyên môn và quản trị."},
                        {"metric": "04", "heading": "Kiểm tra & Giám sát", "body": "Đánh giá định kỳ theo KPI minh bạch."},
                    ],
                    6, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_closing_slide(
                    _new_slide(), slide_w, slide_h, theme, "TRÂN TRỌNG CẢM ƠN!",
                    "Kính chúc Quý vị Đại biểu Sức khỏe, Hạnh phúc & Thành công", merged_meta["author"],
                    7, total_slides, preset_map
                )

            elif did == "deck_thesis_defense":
                total_effects += _build_cover_slide(_new_slide(False), slide_w, slide_h, theme, merged_meta, preset_map, click_mode, items_per_click)
                total_effects += _build_agenda_or_stepped_slide(
                    _new_slide(), slide_w, slide_h, theme, "KẾT CẤU ĐỀ ÁN (4 CHƯƠNG)",
                    [
                        {"num": "CHƯƠNG 1", "title": "Tổng quan", "desc": "Lý do chọn đề tài, mục tiêu & phạm vi"},
                        {"num": "CHƯƠNG 2", "title": "Cơ sở Lý thuyết", "desc": "Mô hình nghiên cứu & giả thuyết khoa học"},
                        {"num": "CHƯƠNG 3", "title": "Thực nghiệm", "desc": "Phân tích dữ liệu & kết quả đo lường"},
                        {"num": "CHƯƠNG 4", "title": "Đề xuất", "desc": "Giải pháp ứng dụng & hướng phát triển"},
                    ],
                    True, 2, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_kpi_or_cards_slide(
                    _new_slide(), slide_w, slide_h, theme, "CHƯƠNG 1 · MỞ ĐẦU", "Lý do Chọn Đề tài & Mục tiêu Nghiên cứu",
                    [
                        {"metric": "01", "heading": "Tính cấp thiết", "body": "Giải quyết bài toán thực tiễn đang đặt ra hiện nay."},
                        {"metric": "02", "heading": "Mục tiêu cốt lõi", "body": "Xây dựng mô hình tối ưu có thể kiểm chứng định lượng."},
                        {"metric": "03", "heading": "Đóng góp mới", "body": "Đề xuất bộ công cụ triển khai khả thi và tiết kiệm."},
                    ],
                    3, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_grid_2x2_slide(
                    _new_slide(), slide_w, slide_h, theme, "CHƯƠNG 2 · MÔ HÌNH", "4 Nhân tố trong Mô hình Nghiên cứu",
                    [
                        {"metric": "H1", "heading": "Chất lượng Hệ thống", "body": "Tác động trực tiếp đến hiệu quả sử dụng."},
                        {"metric": "H2", "heading": "Tính Dễ sử dụng", "body": "Giảm rào cản tiếp cận của người dùng mới."},
                        {"metric": "H3", "heading": "Độ Tin cậy Dữ liệu", "body": "Nâng cao mức độ hài lòng và gắn kết."},
                        {"metric": "H4", "heading": "Hỗ trợ Tổ chức", "body": "Thúc đẩy tốc độ chuyển đổi bền vững."},
                    ],
                    4, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_kpi_or_cards_slide(
                    _new_slide(), slide_w, slide_h, theme, "CHƯƠNG 3 · KẾT QUẢ", "Kết quả Thực nghiệm & Kiểm định Dữ liệu",
                    [
                        {"metric": "N = 350", "heading": "Mẫu Khảo sát", "body": "Thu thập hợp lệ đạt tỷ lệ phản hồi 91.2%."},
                        {"metric": "0.87", "heading": "Cronbach's Alpha", "body": "Các thang đo đều đạt độ tin cậy cao (> 0.7)."},
                        {"metric": "R² = 68%", "heading": "Mức độ Giải thích", "body": "Mô hình phù hợp tốt với dữ liệu thực tế."},
                    ],
                    5, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_compare_slide(
                    _new_slide(), slide_w, slide_h, theme, "CHƯƠNG 4 · ĐỀ XUẤT", "Hàm ý Quản trị & Hướng Phát triển",
                    {"metric": "NGẮN HẠN (6 THÁNG)", "heading": "Giải pháp Triển khai ngay", "body": "• Chuẩn hóa quy trình vận hành\n• Đào tạo nhân sự nòng cốt\n• Thí điểm tại 2 bộ phận trọng điểm"},
                    {"metric": "DÀI HẠN (1–3 NĂM)", "heading": "Mở rộng Quy mô", "body": "• Tích hợp AI phân tích tự động\n• Nhân rộng mô hình toàn hệ thống\n• Đánh giá và cải tiến định kỳ"},
                    6, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_closing_slide(
                    _new_slide(), slide_w, slide_h, theme, "CẢM ƠN HỘI ĐỒNG!",
                    "Rất mong nhận được ý kiến đóng góp quý báu từ Quý Thầy Cô (Q&A)", merged_meta["author"],
                    7, total_slides, preset_map
                )

            elif did == "deck_corporate_kpi":
                total_effects += _build_cover_slide(_new_slide(False), slide_w, slide_h, theme, merged_meta, preset_map, click_mode, items_per_click)
                total_effects += _build_agenda_or_stepped_slide(
                    _new_slide(), slide_w, slide_h, theme, "NỘI DUNG BÁO CÁO KINH DOANH",
                    [
                        {"num": "01", "title": "Kết quả Kinh doanh Nổi bật", "desc": "Doanh thu, lợi nhuận & tăng trưởng khách hàng"},
                        {"num": "02", "title": "Hiệu quả Theo Phân khúc", "desc": "Đóng góp của từng kênh bán hàng & sản phẩm"},
                        {"num": "03", "title": "Đối chiếu Kế hoạch vs Thực tế", "desc": "Đánh giá chênh lệch và nguyên nhân"},
                        {"num": "04", "title": "Chiến lược Tăng trưởng Quý tới", "desc": "4 mũi nhọn hành động ưu tiên"},
                    ],
                    False, 2, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_kpi_or_cards_slide(
                    _new_slide(), slide_w, slide_h, theme, "01 · CHỈ SỐ CHÍNH", "Bứt phá Các Chỉ tiêu Tài chính",
                    [
                        {"metric": "2.450 Tỷ", "heading": "Tổng Doanh thu", "body": "Tăng +24.6% so với cùng kỳ năm trước."},
                        {"metric": "18.2%", "heading": "Biên Lợi nhuận Ròng", "body": "Tối ưu chi phí vận hành thêm 2.1 điểm %."},
                        {"metric": "1.2M+", "heading": "Khách hàng Hoạt động", "body": "Tỷ lệ giữ chân khách hàng đạt 93.4%."},
                    ],
                    3, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_pill_3slice_slide(
                    _new_slide(), slide_w, slide_h, theme, "02 · PHÂN KHÚC", "3 Động lực Tăng trưởng Chủ đạo",
                    [
                        {"num": "45%", "title": "Kênh Số (Digital)", "body": "Tăng trưởng nhanh nhất nhờ trải nghiệm ứng dụng mới."},
                        {"num": "35%", "title": "Khách hàng Doanh nghiệp", "body": "Mở rộng danh mục đối tác chiến lược lớn."},
                        {"num": "20%", "title": "Sản phẩm Mới", "body": "Ra mắt thành công 3 gói dịch vụ cao cấp."},
                    ],
                    4, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_compare_slide(
                    _new_slide(), slide_w, slide_h, theme, "03 · ĐỐI CHIẾU", "Kế hoạch Đầu năm vs Thực tế Đạt được",
                    {"metric": "KẾ HOẠCH ĐỀ RA", "heading": "Mục tiêu Ban đầu", "body": "• Doanh thu mục tiêu: 2.200 Tỷ\n• Khách hàng mới: 250.000\n• Tỷ lệ tự động hóa: 60%"},
                    {"metric": "THỰC TẾ ĐẠT ĐƯỢC", "heading": "Vượt Kế hoạch +11.4%", "body": "• Doanh thu thực tế: 2.450 Tỷ\n• Khách hàng mới: 318.000\n• Tỷ lệ tự động hóa: 74%"},
                    5, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_closing_slide(
                    _new_slide(), slide_w, slide_h, theme, "XIN TRÂN TRỌNG CẢM ƠN!",
                    "Sẵn sàng cho chặng đường Tăng trưởng Đột phá tiếp theo", merged_meta["author"],
                    6, total_slides, preset_map
                )

            elif did == "deck_teacher_lesson":
                total_effects += _build_cover_slide(_new_slide(False), slide_w, slide_h, theme, merged_meta, preset_map, click_mode, items_per_click)
                total_effects += _build_kpi_or_cards_slide(
                    _new_slide(), slide_w, slide_h, theme, "MỤC TIÊU BÀI HỌC", "3 Trọng tâm Cần Đạt Sau Tiết Học",
                    [
                        {"metric": "01", "heading": "Kiến thức", "body": "Hiểu rõ bối cảnh, nội dung cốt lõi và giá trị tác phẩm/sự kiện."},
                        {"metric": "02", "heading": "Kỹ năng", "body": "Phân tích, tổng hợp, thảo luận nhóm và thuyết trình tự tin."},
                        {"metric": "03", "heading": "Phẩm chất", "body": "Bồi đắp tình yêu quê hương, tư duy phản biện và sáng tạo."},
                    ],
                    2, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_agenda_or_stepped_slide(
                    _new_slide(), slide_w, slide_h, theme, "DIỄN BIẾN & DÒNG THỜI GIAN",
                    [
                        {"num": "MỐC 1", "title": "Hoàn cảnh Ra đời", "desc": "Bối cảnh lịch sử & nguồn cảm hứng"},
                        {"num": "MỐC 2", "title": "Khám phá Nội dung", "desc": "Phân tích chi tiết hình ảnh & dẫn chứng"},
                        {"num": "MỐC 3", "title": "Nghệ thuật Đặc sắc", "desc": "Bút pháp, cấu tứ và điểm nhấn sáng tạo"},
                        {"num": "MỐC 4", "title": "Liên hệ Thực tiễn", "desc": "Bài học ý nghĩa đối với thế hệ hôm nay"},
                    ],
                    True, 3, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_pill_3slice_slide(
                    _new_slide(), slide_w, slide_h, theme, "PHÂN TÍCH TRỌNG TÂM", "3 Luận điểm Nổi bật Trong Bài",
                    [
                        {"num": "Ý 1", "title": "Luận điểm Thứ nhất", "body": "Nhập dẫn chứng tiêu biểu và phân tích ngắn gọn."},
                        {"num": "Ý 2", "title": "Luận điểm Thứ hai", "body": "Làm nổi bật chiều sâu tư tưởng & cảm xúc."},
                        {"num": "Ý 3", "title": "Luận điểm Thứ ba", "body": "Khái quát giá trị nghệ thuật và thông điệp."},
                    ],
                    4, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_grid_2x2_slide(
                    _new_slide(), slide_w, slide_h, theme, "CÂU HỎI TƯƠNG TÁC", "Câu hỏi Nhanh: Chọn Đáp án Đúng Nhất?",
                    [
                        {"metric": "A", "heading": "Đáp án A", "body": "Nhập phương án lựa chọn thứ nhất tại đây."},
                        {"metric": "B", "heading": "Đáp án B (Đúng ★)", "body": "Nhập phương án trả lời chính xác tại đây."},
                        {"metric": "C", "heading": "Đáp án C", "body": "Nhập phương án lựa chọn thứ ba tại đây."},
                        {"metric": "D", "heading": "Đáp án D", "body": "Nhập phương án lựa chọn thứ tư tại đây."},
                    ],
                    5, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_closing_slide(
                    _new_slide(), slide_w, slide_h, theme, "CẢM ƠN CÁC EM!",
                    "Nhớ ôn lại sơ đồ bài học và chuẩn bị bài mới cho tiết sau nhé!", merged_meta["author"],
                    6, total_slides, preset_map
                )

            elif did == "deck_team_wheel_morph":
                total_effects += _build_cover_slide(_new_slide(False), slide_w, slide_h, theme, merged_meta, preset_map, click_mode, items_per_click)
                members = [
                    {
                        "num": "01", "role_short": "LEADER", "name": "Nguyễn Minh Anh",
                        "role": "Trưởng nhóm & Điều phối Dự án",
                        "bio": "Phụ trách định hướng chiến lược, quản lý tiến độ và kết nối các thành viên để đảm bảo chất lượng sản phẩm cao nhất.",
                        "skills": [("Quản lý Dự án", 94), ("Thuyết trình & Dẫn dắt", 90)],
                    },
                    {
                        "num": "02", "role_short": "DESIGN", "name": "Trần Hoàng Nam",
                        "role": "Chuyên gia Thiết kế & Motion Graphics",
                        "bio": "Phụ trách ngôn ngữ thị giác, hiệu ứng chuyển động Morph và xây dựng hệ thống nhận diện nhất quán cho toàn bài.",
                        "skills": [("Thiết kế Slide & UI", 96), ("Motion & Storytelling", 88)],
                    },
                    {
                        "num": "03", "role_short": "DATA", "name": "Lê Thảo Vy",
                        "role": "Phân tích Dữ liệu & Nội dung",
                        "bio": "Phụ trách nghiên cứu thị trường, tổng hợp số liệu thực tế và chuyển hóa dữ liệu thành thông điệp ngắn gọn, thuyết phục.",
                        "skills": [("Phân tích Dữ liệu", 92), ("Biên tập Nội dung", 89)],
                    },
                ]
                for idx, mem in enumerate(members):
                    total_effects += _build_wheel_member_slide(
                        _new_slide(), slide_w, slide_h, theme, angle_deg=idx * 60.0,
                        member=mem, page_num=idx + 2, total_pages=total_slides,
                        preset_map=preset_map, click_mode=click_mode, items_per_click=items_per_click
                    )
                total_effects += _build_closing_slide(
                    _new_slide(), slide_w, slide_h, theme, "CẢM ƠN ĐÃ LẮNG NGHE!",
                    "Đội ngũ chúng tôi luôn sẵn sàng đồng hành cùng bạn", merged_meta["author"],
                    5, total_slides, preset_map
                )

            elif did == "deck_teacher_measure_pro":
                # Slide 1: Bìa kèm ảnh Giáo dục 3D
                s1 = _new_slide(False)
                _set_bg(s1, theme["bg"])
                _add_picture_frame(
                    s1, "!!edu_hero", "education_3d_hero.jpg",
                    slide_w * 0.56, slide_h * 0.15, slide_w * 0.39, slide_h * 0.70,
                    border_rgb=theme["accent"], border_weight=2.0
                )
                b1 = _add_box(s1, "EduBadge", slide_w * 0.06, slide_h * 0.18, slide_w * 0.28, slide_h * 0.058, theme["accent"])
                _style_text(b1, "THI GIÁO VIÊN GIỎI", 11, theme["on_accent"], bold=True, align=2)
                t1 = _add_textbox(s1, "EduTitle", slide_w * 0.06, slide_h * 0.27, slide_w * 0.47, slide_h * 0.26, merged_meta["deck_title"], 32, theme["title"], bold=True)
                s1_sub = _add_textbox(s1, "EduSub", slide_w * 0.06, slide_h * 0.55, slide_w * 0.47, slide_h * 0.14, merged_meta["subtitle"], 14.5, theme["body"])
                s1_au = _add_textbox(s1, "EduAu", slide_w * 0.06, slide_h * 0.75, slide_w * 0.47, slide_h * 0.08, merged_meta["author"], 11.5, theme["accent2"], bold=True)
                total_effects += _apply_plan_to_roles(
                    s1, {"badge": [b1], "title": [t1], "cards": [s1_sub, s1_au]},
                    [{"role": "badge", "preset_id": "ent_drop_from_top"}, {"role": "title", "preset_id": "ent_editorial_slide_fade"}, {"role": "cards", "preset_id": "ent_slide_left_fade"}],
                    preset_map, click_mode="auto_all", items_per_click=1
                )

                # Slide 2: Mục lục 4 thẻ dọc số La Mã (I, II, III, IV) chuẩn _-fsaLzdIXE
                total_effects += _build_agenda_or_stepped_slide(
                    _new_slide(), slide_w, slide_h, theme, "NỘI DUNG CHÍNH BÁO CÁO",
                    [
                        {"num": "I", "title": "Mở đầu & Lý do", "desc": "Thực trạng lớp học và yêu cầu đổi mới"},
                        {"num": "II", "title": "Các Biện pháp", "desc": "4 giải pháp trọng tâm đã áp dụng hiệu quả"},
                        {"num": "III", "title": "Kết quả Thực tế", "desc": "So sánh số liệu trước & sau thực nghiệm"},
                        {"num": "IV", "title": "Kết luận & Kiến nghị", "desc": "Bài học kinh nghiệm & khả năng nhân rộng"},
                    ],
                    True, 2, total_slides, preset_map, click_mode, items_per_click
                )

                # Slide 3: Bước 01 (Thanh bước Morph 01..04)
                s3 = _new_slide()
                _set_bg(s3, theme["bg"])
                _add_step_bar_morph(s3, slide_w, slide_h, theme, 1, "LÝ DO CHỌN BIỆN PHÁP")
                total_effects += _build_kpi_or_cards_slide(
                    s3, slide_w, slide_h, theme, "", "Thực trạng & Tính Cấp thiết của Đề tài",
                    [
                        {"metric": "01", "heading": "Học sinh còn thụ động", "body": "Cần phương pháp trực quan giúp các em hứng thú tham gia bài học."},
                        {"metric": "02", "heading": "Yêu cầu Chương trình mới", "body": "Chuyển từ truyền thụ kiến thức sang phát triển phẩm chất, năng lực."},
                        {"metric": "03", "heading": "Ứng dụng Công nghệ số", "body": "Tận dụng học liệu tương tác để rút ngắn thời gian tiếp thu."},
                    ],
                    3, total_slides, preset_map, click_mode, items_per_click
                )

                # Slide 4: Bước 02 — 4 Biện pháp quanh ảnh 3D ở giữa chuẩn S4Vf3Ags2lc!
                s4 = _new_slide()
                _set_bg(s4, theme["bg"])
                _add_step_bar_morph(s4, slide_w, slide_h, theme, 2, "NỘI DUNG CÁC BIỆN PHÁP")
                t4 = _add_textbox(s4, "S4Title", slide_w * 0.05, slide_h * 0.13, slide_w * 0.90, slide_h * 0.09, "4 Biện pháp Cốt lõi Đã Triển khai", 26, theme["title"], bold=True, align=2)
                center_img = _add_picture_frame(
                    s4, "!!edu_hero", "education_3d_hero.jpg",
                    slide_w * 0.37, slide_h * 0.32, slide_w * 0.26, slide_h * 0.46,
                    border_rgb=theme["accent"], border_weight=2.5, shape_type=MSO_SHAPE_OVAL
                )
                coords = [
                    (slide_w * 0.04, slide_h * 0.27, "BP 01: Khởi động Trò chơi", "Tạo không khí hào hứng đầu giờ trong 3 phút."),
                    (slide_w * 0.04, slide_h * 0.58, "BP 02: Học nhóm Hợp tác", "Phân vai rõ ràng giúp mọi học sinh cùng tiến bộ."),
                    (slide_w * 0.66, slide_h * 0.27, "BP 03: Trực quan Hóa bài giảng", "Kết hợp sơ đồ tư duy & hiệu ứng chuyển động."),
                    (slide_w * 0.66, slide_h * 0.58, "BP 04: Đánh giá Khích lệ", "Ghi nhận tiến bộ hằng tuần tạo động lực tự học."),
                ]
                s4_cards = []
                for i, (cx, cy, chd, cbd) in enumerate(coords):
                    c = _add_box(s4, f"EduBP_{i+1}", cx, cy, slide_w * 0.30, slide_h * 0.25, theme["card"], border_rgb=theme["accent"], border_weight=1.5)
                    _style_text(c, f"{chd}\n\n{cbd}", 12.5, theme["title"], align=1)
                    s4_cards.append(c)
                total_effects += _apply_plan_to_roles(
                    s4, {"title": [t4], "hero": [center_img], "cards": s4_cards},
                    [{"role": "title", "preset_id": "ent_editorial_slide_fade"}, {"role": "hero", "preset_id": "ent_elastic_pop"}, {"role": "cards", "preset_id": "ent_faded_zoom_soft", "stagger_delay": 0.14}],
                    preset_map, click_mode=click_mode, items_per_click=items_per_click
                )

                # Slide 5: Bước 03 — Kết quả Trước vs Sau
                s5 = _new_slide()
                _set_bg(s5, theme["bg"])
                _add_step_bar_morph(s5, slide_w, slide_h, theme, 3, "KẾT QUẢ ĐẠT ĐƯỢC")
                total_effects += _build_compare_slide(
                    s5, slide_w, slide_h, theme, "", "Hiệu quả Trước & Sau Khi Áp dụng Biện pháp",
                    {"metric": "TRƯỚC KHI ÁP DỤNG", "heading": "Khảo sát Đầu năm", "body": "• Hứng thú tích cực: 58%\n• Tự tin phát biểu: 45%\n• Tỷ lệ Khá – Giỏi: 64%"},
                    {"metric": "SAU KHI ÁP DỤNG", "heading": "Chuyển biến Rõ rệt", "body": "• Hứng thú tích cực: 94% (+36%)\n• Tự tin phát biểu: 86% (+41%)\n• Tỷ lệ Khá – Giỏi: 91% (+27%)"},
                    5, total_slides, preset_map, click_mode, items_per_click
                )

                total_effects += _build_closing_slide(
                    _new_slide(), slide_w, slide_h, theme, "TRÂN TRỌNG CẢM ƠN!",
                    "Kính chúc Ban Giám khảo & Quý Thầy Cô Sức khỏe, Hạnh phúc!", merged_meta["author"],
                    6, total_slides, preset_map
                )

            elif did == "deck_vietnam_heritage":
                # Di sản văn hóa + Push Up scroll + ảnh heritage_lotus.jpg
                s1 = _new_slide(False)
                _set_bg(s1, theme["bg"])
                _add_picture_frame(s1, "!!her_art", "heritage_lotus.jpg", slide_w * 0.04, slide_h * 0.07, slide_w * 0.92, slide_h * 0.86, border_rgb=theme["accent"], border_weight=2.0)
                overlay = _add_box(s1, "HerCoverBox", slide_w * 0.09, slide_h * 0.24, slide_w * 0.54, slide_h * 0.50, theme["card"], border_rgb=theme["accent"], border_weight=2.0)
                _style_text(overlay, f"DI SẢN VIỆT NAM\n\n{merged_meta['deck_title']}\n\n{merged_meta['subtitle']}\n\n{merged_meta['author']}", 15, theme["title"], bold=True, align=1, margin_lr=22, margin_tb=18)
                total_effects += _apply_plan_to_roles(s1, {"cards": [overlay]}, [{"role": "cards", "preset_id": "ent_editorial_slide_fade"}], preset_map, click_mode="auto_all")

                for idx_s, (pill_lbl, head_lbl, body_cards) in enumerate([
                    ("01 · GIÁ TRỊ LỊCH SỬ", "Dấu ấn Kiến trúc & Lịch sử Nghìn năm", [
                        {"metric": "THẾ KỶ IV", "heading": "Nguồn gốc Hình thành", "body": "Khởi dựng từ thời kỳ hưng thịnh với kỹ thuật chạm khắc tinh xảo."},
                        {"metric": "UNESCO", "heading": "Di sản Thế giới", "body": "Được công nhận giá trị nổi bật toàn cầu về văn hóa & nghệ thuật."},
                        {"metric": "BIỂU TƯỢNG", "heading": "Bản sắc Dân tộc", "body": "Kết tinh trí tuệ, tâm hồn và bàn tay tài hoa của cha ông."},
                    ]),
                    ("02 · NGHỆ THUẬT ĐẶC SẮC", "Tinh hoa Hoa văn, Chất liệu & Không gian", [
                        {"metric": "01", "heading": "Họa tiết Mây & Sen", "body": "Đường nét mềm mại mang ý nghĩa thanh cao và trường tồn."},
                        {"metric": "02", "heading": "Kỹ thuật Thủ công", "body": "Bí quyết truyền đời tạo nên độ bền hàng trăm năm."},
                        {"metric": "03", "heading": "Cảnh quan Hài hòa", "body": "Gắn kết chặt chẽ giữa công trình và thiên nhiên bản địa."},
                    ]),
                ]):
                    s = _new_slide(False)
                    _enable_morph(s, duration=0.95, effect_code=TRANSITION_EFFECT_CODES["push_up"])
                    total_effects += _build_kpi_or_cards_slide(
                        s, slide_w, slide_h, theme, pill_lbl, head_lbl, body_cards,
                        idx_s + 2, total_slides, preset_map, click_mode, items_per_click
                    )

                s4 = _new_slide(False)
                _enable_morph(s4, duration=0.95, effect_code=TRANSITION_EFFECT_CODES["push_up"])
                total_effects += _build_grid_2x2_slide(
                    s4, slide_w, slide_h, theme, "03 · BẢO TỒN & PHÁT HUY", "4 Hướng Bảo tồn Di sản Trong Thời Đại Số",
                    [
                        {"metric": "01", "heading": "Số hóa 3D Di tích", "body": "Lưu trữ nguyên bản kiến trúc và hiện vật quý."},
                        {"metric": "02", "heading": "Du lịch Văn hóa", "body": "Kết hợp trải nghiệm làng nghề và kể chuyện di sản."},
                        {"metric": "03", "heading": "Giáo dục Thế hệ trẻ", "body": "Đưa di sản vào hoạt động ngoại khóa sinh động."},
                        {"metric": "04", "heading": "Quảng bá Quốc tế", "body": "Lan tỏa hình ảnh Việt Nam qua truyền thông số."},
                    ],
                    4, total_slides, preset_map, click_mode, items_per_click
                )
                s5 = _new_slide()
                total_effects += _build_closing_slide(s5, slide_w, slide_h, theme, "TRÂN TRỌNG CẢM ƠN!", "Chung tay Gìn giữ & Lan tỏa Di sản Văn hóa Việt Nam", merged_meta["author"], 5, total_slides, preset_map)

            elif did == "deck_philosophy_academic":
                # Triết học cổ điển + Pan Camera + Khung tròn viền vàng + Dải Filmstrip (HpWX_f3Iuq0)
                s1 = _new_slide(False)
                _set_bg(s1, theme["bg"])
                _add_picture_frame(s1, "!!phil_art", "philosophy_classical.jpg", slide_w * 0.56, slide_h * 0.12, slide_w * 0.38, slide_h * 0.76, border_rgb=theme["accent"], border_weight=2.5)
                t1 = _add_textbox(s1, "PhilT", slide_w * 0.06, slide_h * 0.24, slide_w * 0.47, slide_h * 0.28, merged_meta["deck_title"], 32, theme["accent"], bold=True)
                s1_sub = _add_textbox(s1, "PhilS", slide_w * 0.06, slide_h * 0.54, slide_w * 0.47, slide_h * 0.14, merged_meta["subtitle"], 14.5, theme["title"])
                s1_au = _add_textbox(s1, "PhilA", slide_w * 0.06, slide_h * 0.75, slide_w * 0.47, slide_h * 0.08, merged_meta["author"], 12, theme["body"])
                total_effects += _apply_plan_to_roles(s1, {"title": [t1], "cards": [s1_sub, s1_au]}, [{"role": "title", "preset_id": "ent_expand_title"}, {"role": "cards", "preset_id": "ent_editorial_slide_fade"}], preset_map, click_mode="auto_all")

                s2 = _new_slide(False)
                _enable_morph(s2, duration=1.0, effect_code=TRANSITION_EFFECT_CODES["pan_left"])
                total_effects += _build_compare_slide(
                    s2, slide_w, slide_h, theme, "01 · KHÁI NIỆM", "Phân biệt Cái Chung & Cái Riêng",
                    {"metric": "CÁI RIÊNG", "heading": "Sự vật, Hiện tượng Đơn lẻ", "body": "• Tồn tại trọn vẹn, phong phú và độc lập\n• Bao hàm cả cái chung lẫn cái đơn nhất\n• Không bao giờ lặp lại hoàn toàn"},
                    {"metric": "CÁI CHUNG", "heading": "Thuộc tính Lặp lại Ở Nhiều Sự vật", "body": "• Chỉ tồn tại trong cái riêng, thông qua cái riêng\n• Phản ánh bản chất sâu sắc và quy luật\n• Có thể chuyển hóa cùng cái đơn nhất"},
                    2, total_slides, preset_map, click_mode, items_per_click
                )

                # Slide 3: Ví dụ khung tròn viền vàng + đường nối pill
                s3 = _new_slide()
                _set_bg(s3, theme["bg"])
                _add_anchored_chrome(s3, slide_w, slide_h, theme, "02 · VÍ DỤ MINH HỌA", 3, total_slides)
                t3 = _add_textbox(s3, "P3T", slide_w * 0.05, slide_h * 0.13, slide_w * 0.90, slide_h * 0.09, "Minh họa Quan hệ Biện chứng Trong Thực tiễn", 26, theme["title"], bold=True)
                c_img = _add_picture_frame(s3, "!!phil_art", "philosophy_classical.jpg", slide_w * 0.08, slide_h * 0.28, 220, 220, border_rgb=theme["accent"], border_weight=3.5, shape_type=MSO_SHAPE_OVAL)
                p3_cards = []
                for idx_v, txt in enumerate([
                    "VÍ DỤ 1 · Tự nhiên: Mỗi chiếc lá có hình dáng riêng (Cái riêng) nhưng đều có diệp lục quang hợp (Cái chung).",
                    "VÍ DỤ 2 · Xã hội: Mỗi doanh nghiệp có mô hình riêng nhưng đều chịu quy luật cung – cầu của thị trường.",
                    "VÍ DỤ 3 · Học tập: Áp dụng quy luật chung nhưng cần phương pháp học phù hợp với từng cá nhân.",
                ]):
                    card = _add_box(s3, f"PhilEx_{idx_v+1}", slide_w * 0.36, slide_h * (0.28 + idx_v * 0.20), slide_w * 0.58, slide_h * 0.16, theme["card"], border_rgb=theme["accent"], border_weight=1.25)
                    _style_text(card, txt, 13, theme["title"], align=1)
                    p3_cards.append(card)
                total_effects += _apply_plan_to_roles(s3, {"title": [t3], "hero": [c_img], "cards": p3_cards}, [{"role": "title", "preset_id": "ent_editorial_slide_fade"}, {"role": "hero", "preset_id": "ent_wheel_clock"}, {"role": "cards", "preset_id": "ent_slide_right_fade", "stagger_delay": 0.14}], preset_map, click_mode=click_mode, items_per_click=items_per_click)

                # Slide 4: Trích dẫn + Dải Filmstrip ảnh cổ điển ở 1/3 dưới!
                s4 = _new_slide(False)
                _enable_morph(s4, duration=1.0, effect_code=TRANSITION_EFFECT_CODES["pan_left"])
                _set_bg(s4, theme["bg"])
                _add_anchored_chrome(s4, slide_w, slide_h, theme, "03 · TRÍCH DẪN KINH ĐIỂN", 4, total_slides)
                q4 = _add_box(s4, "PhilQuote", slide_w * 0.08, slide_h * 0.18, slide_w * 0.84, slide_h * 0.36, theme["card"], border_rgb=theme["accent"], border_weight=1.75)
                _style_text(q4, "“Cái riêng chỉ tồn tại trong mối liên hệ đưa tới cái chung.\nCái chung chỉ tồn tại trong cái riêng, thông qua cái riêng.”\n\n— V.I. Lênin (Bút ký Triết học)", 18, theme["title"], bold=True, align=2)
                # Dải Filmstrip 4 khung ảnh ở dưới cùng
                film_strip = _add_box(s4, "FilmStripBg", 0.0, slide_h * 0.62, slide_w, slide_h * 0.26, _rgb(18, 12, 10), shape_type=MSO_SHAPE_RECTANGLE)
                film_frames = []
                fw = slide_w * 0.21
                fgap = slide_w * 0.03
                fx0 = slide_w * 0.035
                for f_i in range(4):
                    ff = _add_picture_frame(s4, f"FilmFrame_{f_i+1}", "philosophy_classical.jpg" if f_i % 2 == 0 else "heritage_lotus.jpg", fx0 + f_i * (fw + fgap), slide_h * 0.65, fw, slide_h * 0.20, border_rgb=theme["accent"], border_weight=1.5, shape_type=MSO_SHAPE_RECTANGLE)
                    film_frames.append(ff)
                total_effects += _apply_plan_to_roles(s4, {"title": [q4], "badge": [film_strip], "cards": film_frames}, [{"role": "title", "preset_id": "ent_editorial_slide_fade"}, {"role": "badge", "preset_id": "ent_progress_bar_wipe"}, {"role": "cards", "preset_id": "ent_faded_zoom_soft", "stagger_delay": 0.1}], preset_map, click_mode=click_mode, items_per_click=items_per_click)

                total_effects += _build_closing_slide(_new_slide(), slide_w, slide_h, theme, "CẢM ƠN ĐÃ THEO DÕI!", "Ý nghĩa phương pháp luận: Kết hợp hài hòa giữa quy luật chung & đặc thù riêng", merged_meta["author"], 5, total_slides, preset_map)

            elif did == "deck_isometric_yearend":
                # Báo cáo cuối năm Isometric 3D Tech + Morph Tháp Dữ Liệu (g3x0_bBLzIU)
                s1 = _new_slide(False)
                _set_bg(s1, theme["bg"])
                _add_box(s1, "!!iso_header", 0.0, 0.0, slide_w, slide_h * 0.14, theme["accent"], shape_type=MSO_SHAPE_RECTANGLE)
                _add_picture_frame(s1, "!!iso_tower", "isometric_analytics.jpg", slide_w * 0.56, slide_h * 0.20, slide_w * 0.38, slide_h * 0.68, border_rgb=theme["border"], border_weight=1.5)
                t1 = _add_textbox(s1, "IsoT1", slide_w * 0.06, slide_h * 0.26, slide_w * 0.46, slide_h * 0.24, merged_meta["deck_title"], 32, theme["title"], bold=True)
                s1_sub = _add_textbox(s1, "IsoS1", slide_w * 0.06, slide_h * 0.52, slide_w * 0.46, slide_h * 0.14, merged_meta["subtitle"], 14.5, theme["body"])
                s1_au = _add_textbox(s1, "IsoA1", slide_w * 0.06, slide_h * 0.74, slide_w * 0.46, slide_h * 0.08, merged_meta["author"], 12, theme["accent"], bold=True)
                total_effects += _apply_plan_to_roles(s1, {"title": [t1], "cards": [s1_sub, s1_au]}, [{"role": "title", "preset_id": "ent_editorial_slide_fade"}, {"role": "cards", "preset_id": "ent_slide_left_fade"}], preset_map, click_mode="auto_all")

                # Slide 2: Tháp 3D Isometric ở chính giữa + 4 thẻ chú thích 2×2 bao quanh!
                s2 = _new_slide()
                _set_bg(s2, theme["bg"])
                hdr2 = _add_box(s2, "!!iso_header", 0.0, 0.0, slide_w, slide_h * 0.12, theme["accent"], shape_type=MSO_SHAPE_RECTANGLE)
                _style_text(hdr2, "   01 · TOÀN CẢNH 4 MŨI NHỌN TỔNG KẾT NĂM", 18, theme["on_accent"], bold=True, align=1)
                _add_picture_frame(s2, "!!iso_tower", "isometric_analytics.jpg", slide_w * 0.36, slide_h * 0.24, slide_w * 0.28, slide_h * 0.60, border_rgb=theme["accent"], border_weight=2.0)
                iso_cards = []
                for i, (ix, iy, ih, ib) in enumerate([
                    (slide_w * 0.04, slide_h * 0.22, "01 · Tăng trưởng Doanh thu", "Đạt 118% kế hoạch năm nhờ kênh số."),
                    (slide_w * 0.04, slide_h * 0.58, "02 · Tự động hóa Quy trình", "Giảm 42% thời gian xử lý hồ sơ."),
                    (slide_w * 0.68, slide_h * 0.22, "03 · Trải nghiệm Khách hàng", "Chỉ số NPS tăng lên mức kỷ lục 76."),
                    (slide_w * 0.68, slide_h * 0.58, "04 · Phát triển Đội ngũ", "100% nhân sự hoàn thành đào tạo AI."),
                ]):
                    c = _add_box(s2, f"IsoCallout_{i+1}", ix, iy, slide_w * 0.28, slide_h * 0.26, theme["card"], border_rgb=theme["accent"], border_weight=1.5)
                    _style_text(c, f"{ih}\n\n{ib}", 13, theme["title"], align=1)
                    iso_cards.append(c)
                total_effects += _apply_plan_to_roles(s2, {"cards": iso_cards}, [{"role": "cards", "preset_id": "ent_faded_zoom_soft", "stagger_delay": 0.14}], preset_map, click_mode=click_mode, items_per_click=items_per_click)

                # Slide 3: Morph Tháp 3D Isometric trượt sang phải + Thẻ phân tích lớn bên trái!
                s3 = _new_slide()
                _set_bg(s3, theme["bg"])
                hdr3 = _add_box(s3, "!!iso_header", 0.0, 0.0, slide_w, slide_h * 0.12, theme["accent"], shape_type=MSO_SHAPE_RECTANGLE)
                _style_text(hdr3, "   02 · PHÂN TÍCH CHUYÊN SÂU & BỨT PHÁ", 18, theme["on_accent"], bold=True, align=1)
                _add_picture_frame(s3, "!!iso_tower", "isometric_analytics.jpg", slide_w * 0.62, slide_h * 0.20, slide_w * 0.33, slide_h * 0.68, border_rgb=theme["accent"], border_weight=2.0)
                detail_card = _add_box(s3, "IsoDetailCard", slide_w * 0.05, slide_h * 0.20, slide_w * 0.53, slide_h * 0.68, theme["card"], border_rgb=theme["border"], border_weight=1.75)
                _style_text(detail_card, "ĐIỂM NHẤN CHUYỂN ĐỔI SỐ 2026\n\n• Hệ thống dữ liệu thời gian thực giúp ra quyết định nhanh hơn 3 lần.\n\n• Tự động hóa quy trình báo cáo tiết kiệm hơn 1.200 giờ công/năm.\n\n• Sẵn sàng hạ tầng mở rộng cho các sản phẩm chiến lược năm 2027.", 15, theme["title"], align=1, margin_lr=22, margin_tb=20)
                total_effects += _apply_plan_to_roles(s3, {"cards": [detail_card]}, [{"role": "cards", "preset_id": "ent_slide_left_fade"}], preset_map, click_mode=click_mode, items_per_click=items_per_click)

                total_effects += _build_kpi_or_cards_slide(
                    _new_slide(), slide_w, slide_h, theme, "03 · THÀNH TỰU", "3 Con số Biết nói Của Năm 2026",
                    [
                        {"metric": "+118%", "heading": "Hoàn thành Chỉ tiêu", "body": "Vượt kế hoạch doanh thu và lợi nhuận đề ra."},
                        {"metric": "1.200h", "heading": "Giờ công Tiết kiệm", "body": "Nhờ tự động hóa quy trình và báo cáo."},
                        {"metric": "99.9%", "heading": "Độ Ổn định Hệ thống", "body": "Vận hành liên tục, an toàn và bảo mật cao."},
                    ],
                    4, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_closing_slide(_new_slide(), slide_w, slide_h, theme, "CẢM ƠN & HẸN GẶP LẠI!", "Cùng nhau Chinh phục Những Cột mốc Mới trong Năm 2027", merged_meta["author"], 5, total_slides, preset_map)

            else:
                # deck_creative_story_5 (5 Slide + Focus Ring Morph + 3-Slice Pill + Ảnh eco_architecture.jpg)
                total_effects += _build_cover_slide(
                    _new_slide(False), slide_w, slide_h, theme, merged_meta, preset_map, click_mode, items_per_click, with_focus_ring=True
                )
                # Slide 2: Focus Ring phóng to & chuyển sang trái bằng Morph + ảnh eco_architecture.jpg!
                s2 = _new_slide()
                _set_bg(s2, theme["bg"])
                _add_anchored_chrome(s2, slide_w, slide_h, theme, "01 · Ý TƯỞNG CỐT LÕI", 2, total_slides)
                ring2 = _add_picture_frame(
                    s2, "!!focus_ring", "eco_architecture.jpg", slide_w * 0.06, slide_h * 0.20, 290, 290,
                    border_rgb=theme["accent"], border_weight=6.0, shape_type=MSO_SHAPE_OVAL
                )
                t2 = _add_textbox(s2, "S2Title", slide_w * 0.44, slide_h * 0.22, slide_w * 0.50, slide_h * 0.12, "Khởi nguồn Cảm hứng Sáng tạo", 28, theme["title"], bold=True)
                c2 = _add_box(s2, "S2Card", slide_w * 0.44, slide_h * 0.37, slide_w * 0.50, slide_h * 0.42, theme["card"], border_rgb=theme["border"], border_weight=1.5)
                _style_text(c2, "Vòng tròn bên trái tự động trượt và phóng to từ Trang Bìa sang nhờ hiệu ứng Morph Transition.\n\nBạn chỉ cần nhấp đúp vào khung này để thay câu chuyện của mình!", 14, theme["title"], align=1)
                total_effects += _apply_plan_to_roles(
                    s2, {"title": [t2], "cards": [c2]},
                    [{"role": "title", "preset_id": "ent_slide_right_fade", "delay": 0.1}, {"role": "cards", "preset_id": "ent_editorial_slide_fade", "delay": 0.25}],
                    preset_map, click_mode=click_mode, items_per_click=items_per_click
                )

                total_effects += _build_pill_3slice_slide(
                    _new_slide(), slide_w, slide_h, theme, "02 · BỘ 3 ĐIỂM NHẤN", "3 Mảnh Ghép Tạo Nên Sự Khác Biệt",
                    [
                        {"num": "01", "title": "Thẩm mỹ Tối giản", "body": "Bố cục thoáng, tập trung đúng điểm nhìn."},
                        {"num": "02", "title": "Chuyển động Mượt", "body": "Kết hợp Morph và Motion Path tự nhiên."},
                        {"num": "03", "title": "Dễ dàng Tùy biến", "body": "Đổi chữ, ảnh, màu chỉ trong vài giây."},
                    ],
                    3, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_kpi_or_cards_slide(
                    _new_slide(), slide_w, slide_h, theme, "03 · TÁC ĐỘNG", "Giá trị Mang Lại Cho Người Xem",
                    [
                        {"metric": "3x", "heading": "Ghi nhớ Thông điệp", "body": "Hình ảnh kết hợp chuyển động tăng khả năng ghi nhớ."},
                        {"metric": "80%", "heading": "Tiết kiệm Thời gian", "body": "Không cần dựng bố cục & hiệu ứng lại từ đầu."},
                        {"metric": "100%", "heading": "Dễ dàng Chỉnh sửa", "body": "Mọi khung chữ đều là đối tượng PowerPoint chuẩn."},
                    ],
                    4, total_slides, preset_map, click_mode, items_per_click
                )
                total_effects += _build_closing_slide(
                    _new_slide(), slide_w, slide_h, theme, "CẢM ƠN BẠN!",
                    "Hành trình mới bắt đầu từ chính bài thuyết trình hôm nay", merged_meta["author"],
                    5, total_slides, preset_map, with_focus_ring=True
                )

            # Chọn slide đầu tiên của bộ bài vừa chèn
            if created_indices:
                pres.Slides.Item(created_indices[0]).Select()

            return {
                "status": "ok",
                "deck_id": deck["id"],
                "deck_name": deck["name"],
                "created_slides": created_indices,
                "slides_count": len(created_indices),
                "effects_added": total_effects,
                "message": f"Đã chèn trọn bộ {len(created_indices)} slide '{deck['name']}' kèm {total_effects} hiệu ứng & chuyển cảnh Morph!",
            }

        except PowerPointError:
            raise
        except pywintypes.com_error as exc:
            raise PowerPointError(f"Lỗi COM khi chèn bộ bài thuyết trình: {exc}") from exc
