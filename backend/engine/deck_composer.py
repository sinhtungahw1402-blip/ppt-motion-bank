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
from backend.engine.deck_festival import build_festival_deck
from backend.engine.deck_iso_report import build_iso_report
from backend.engine.deck_ai import build_ai_deck
from backend.engine.deck_philo import build_philo_deck
from backend.engine.deck_pink import build_pink_deck
from backend.engine.deck_report import build_report_deck
from backend.engine.deck_xmas import build_xmas_deck
from backend.engine.deck_morph_themes import MORPH_THEMES, build_morph_theme_deck
from backend.engine.deck_scenes import (
    AGENDA_SCENES,
    COMPARE_SCENES,
    FAMILY_SCENES,
    GRID_SCENES,
    KPI_SCENES,
    Scene,
)
from backend.engine.transition_engine import TRANSITION_EFFECT_CODES

# 8 Hồ sơ Hiệu ứng Động & Chuyển cảnh Riêng Biệt (mỗi Bộ Bài có chất chuyển động riêng!)
MOTION_PROFILES: Dict[str, Dict[str, Any]] = {
    "ceremonial_grand": {
        "label": "Trang trọng Sân khấu (Mở màn + Tách mở)",
        "cover_transition": "curtains",
        "slide_transition": "morph_object",
        "badge": "ent_drop_from_top",
        "title": "ent_expand_title",
        "divider": "ent_progress_bar_wipe",
        "cards": "ent_split_open",
        "grid_cards": "ent_faded_zoom_soft",
        "hub": "ent_wheel_clock",
        "emphasis": "emp_spotlight_scale",
    },
    "kinetic_bounce": {
        "label": "Năng động Bật nảy (Bounce + Wave + Lắc)",
        "cover_transition": "zoom_in",
        "slide_transition": "push_left",
        "badge": "ent_elastic_pop",
        "title": "ent_bounce_drop",
        "divider": "ent_clean_wipe_reveal",
        "cards": "ent_elastic_pop",
        "grid_cards": "ent_bounce_drop",
        "hub": "ent_grow_and_turn",
        "emphasis": "emp_teeter_wiggle",
    },
    "3d_flip_gallery": {
        "label": "Thẻ 3D & Phòng Trưng Bày (Gallery 3D + Lật 3D)",
        "cover_transition": "gallery_left",
        "slide_transition": "gallery_left",
        "badge": "ent_grow_and_turn",
        "title": "ent_slide_left_fade",
        "divider": "ent_progress_bar_wipe",
        "cards": "ent_faded_swivel_3d",
        "grid_cards": "ent_faded_swivel_3d",
        "hub": "ent_grow_and_turn",
        "emphasis": "emp_orbit_spin_grow",
    },
    "scroll_heritage": {
        "label": "Cuộn Di Sản Mượt (Push Up + Bay nổi + Iris)",
        "cover_transition": "fade_smooth",
        "slide_transition": "push_up",
        "badge": "ent_circle_iris",
        "title": "ent_float_gentle",
        "divider": "ent_clean_wipe_reveal",
        "cards": "ent_float_gentle",
        "grid_cards": "ent_circle_iris",
        "hub": "ent_wheel_clock",
        "emphasis": "emp_spotlight_scale",
    },
    "cinema_pan_academic": {
        "label": "Lia Máy Quay Điện Ảnh (Pan + Wheel + Zoom)",
        "cover_transition": "reveal_left",
        "slide_transition": "pan_left",
        "badge": "ent_wheel_clock",
        "title": "ent_expand_title",
        "divider": "ent_progress_bar_wipe",
        "cards": "ent_slide_right_fade",
        "grid_cards": "ent_faded_zoom_soft",
        "hub": "ent_wheel_clock",
        "emphasis": "emp_text_wave",
    },
    "isometric_tech": {
        "label": "Công Nghệ 3D Cube & Morph (Cube + Trượt + KPI)",
        "cover_transition": "cube_left",
        "slide_transition": "morph_object",
        "badge": "ent_split_open",
        "title": "ent_slide_left_fade",
        "divider": "ent_progress_bar_wipe",
        "cards": "ent_stagger_cascade",
        "grid_cards": "ent_faded_zoom_soft",
        "hub": "ent_elastic_pop",
        "emphasis": "emp_kpi_pulse",
    },
    "silk_editorial": {
        "label": "Vén Màn Lụa Văn Học (Drape + Bay nổi + Giãn chữ)",
        "cover_transition": "drape_left",
        "slide_transition": "drape_left",
        "badge": "ent_drop_from_top",
        "title": "ent_expand_title",
        "divider": "ent_clean_wipe_reveal",
        "cards": "ent_float_gentle",
        "grid_cards": "ent_editorial_slide_fade",
        "hub": "ent_circle_iris",
        "emphasis": "emp_text_wave",
    },
    "rocket_startup": {
        "label": "Bùng Nổ Startup & Pitch (Reveal + Pop + Tăng trưởng)",
        "cover_transition": "reveal_left",
        "slide_transition": "cube_left",
        "badge": "ent_elastic_pop",
        "title": "ent_split_open",
        "divider": "ent_progress_bar_wipe",
        "cards": "ent_grow_and_turn",
        "grid_cards": "ent_elastic_pop",
        "hub": "ent_elastic_pop",
        "emphasis": "emp_kpi_pulse",
    },
}


# 20 Hệ thống Bài thuyết trình nhiều Slide hoàn chỉnh (học từ @Bi_kip_slide & @9Slide)
DECK_TEMPLATES: List[Dict[str, Any]] = [
    {
        "id": "deck_ceremonial_report",
        "name": "Báo Cáo Tổng Kết / Hội Nghị / Đại Hội (7 Slide)",
        "category": "report",
        "motion_profile": "ceremonial_grand",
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
        "motion_profile": "cinema_pan_academic",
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
        "motion_profile": "isometric_tech",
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
        "motion_profile": "kinetic_bounce",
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
        "motion_profile": "3d_flip_gallery",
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
        "motion_profile": "silk_editorial",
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
        "motion_profile": "kinetic_bounce",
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
        "motion_profile": "scroll_heritage",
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
        "motion_profile": "cinema_pan_academic",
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
        "motion_profile": "isometric_tech",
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
    {
        "id": "deck_iso_report_morph",
        "name": "Báo Cáo Tổng Kết Isometric Xanh — Morph Xuyên Suốt (20 Slide)",
        "category": "business",
        "motion_profile": "isometric_tech",
        "slide_count": 20,
        "theme": "clean_light",
        "inspiration": "Video mẫu báo cáo tổng kết isometric xanh thầy gửi 20/12/2026 — Morph thật giữa mọi slide",
        "description": "Dựng lại kỹ thuật của video mẫu: nền xanh gradient + vệt sáng chéo, sân isometric, tấm kính, số 01-04 khổ lớn; cùng đối tượng Morph di chuyển/biến hình xuyên suốt 20 slide (bìa → lời nói đầu → mục lục → 4 phần Đánh giá/Hoàn thành/Thiếu sót/Kế hoạch → cảm ơn).",
        "slides_outline": [
            "1. Bìa Mẫu Báo Cáo + Sân Isometric",
            "2. Lời Nói Đầu (Tấm Kính + Dải Isometric)",
            "3. Nội Dung 4 Thẻ Kính 01-04",
            "4. Chia Phần 01 Đánh Giá (Morph Số Phóng To)",
            "5-10. Nội Dung Nền Trắng: Trụ Giữa, Banner, Danh Sách, 3 Cột, Cung Tròn, Ô Biểu Tượng",
            "11. Chia Phần 02 Hoàn Thành",
            "12-15. Thẻ Dọc, Bảng Số Liệu, Ảnh + Kính, Biểu Đồ Cột",
            "16-17. Chia Phần 03 Thiếu Sót + Bốn Tấm Kính",
            "18-19. Chia Phần 04 Kế Hoạch + Tháp Trung Tâm",
            "20. Thank You (Morph Khép Vòng Về Bìa)",
        ],
        "default_meta": {
            "deck_title": "MẪU BÁO CÁO",
            "subtitle": "TỔNG KẾT CUỐI NĂM",
            "author": "Đơn vị báo cáo · Năm 2026",
        },
    },
    {
        "id": "deck_startup_pitch",
        "name": "Gọi Vốn Startup / Pitch Deck (6 Slide · Bùng nổ)",
        "category": "business",
        "motion_profile": "rocket_startup",
        "slide_count": 6,
        "theme": "modern_dark",
        "inspiration": "9Slide Startup Pitch Deck — Hiệu ứng Reveal + Cube 3D + Pop",
        "description": "Chuẩn bộ bài gọi vốn nhà đầu tư: Bìa Startup → Vấn đề & Cơ hội → Giải pháp Đột phá → Mô hình Tăng trưởng → Lộ trình 4 Quý → Kêu gọi Đầu tư.",
        "slides_outline": [
            "1. Bìa Pitch Deck & Tầm Nhìn Sản Phẩm",
            "2. Bài Toán Thị Trường vs Giải Pháp",
            "3. 3 Chỉ Số Tăng Trưởng Ấn Tượng (Traction)",
            "4. 4 Lợi Thế Cạnh Tranh Cốt Lõi (2×2)",
            "5. Lộ Trình Mở Rộng 4 Giai Đoạn",
            "6. Kêu Gọi Đầu Tư & Liên Hệ",
        ],
        "default_meta": {
            "deck_title": "PITCH DECK GỌI VỐN VÒNG SEED",
            "subtitle": "Nền tảng Tự động hóa Thông minh dành cho Doanh nghiệp SME",
            "author": "Founder & Co-Founders · 2026",
        },
    },
    {
        "id": "deck_bank_finance",
        "name": "Báo Cáo Tài Chính Ngân Hàng Pro (6 Slide · Isometric)",
        "category": "business",
        "motion_profile": "isometric_tech",
        "slide_count": 6,
        "theme": "modern_dark",
        "inspiration": "Bí Kíp Slide — MBBank / Vietcombank / BIDV Financial Report",
        "description": "Phong cách ngân hàng số cao cấp với ảnh Isometric 3D, chỉ số ROE/NIM/Tín dụng, đối chiếu kế hoạch và định hướng chuyển đổi số.",
        "slides_outline": [
            "1. Bìa Báo Cáo Tài Chính Ngân Hàng",
            "2. 4 Trụ Cột Kết Quả Tài Chính",
            "3. Chỉ Số An Toàn & Sinh Lời (3 KPI)",
            "4. Cơ Cấu Kênh Ngân Hàng Số (3-Slice)",
            "5. So Sánh Chỉ Tiêu Năm Trước vs Năm Nay",
            "6. Chiến Lược 2027 & Cảm Ơn",
        ],
        "default_meta": {
            "deck_title": "BÁO CÁO KẾT QUẢ TÀI CHÍNH NGÂN HÀNG",
            "subtitle": "Tăng trưởng Tín dụng Bền vững & Dẫn đầu Ngân hàng Số",
            "author": "Khối Tài chính & Kế hoạch Chiến lược",
        },
    },
    {
        "id": "deck_rung_chuong_vang",
        "name": "Trò Chơi Rung Chuông Vàng / Đố Vui Lớp Học (6 Slide · Nảy vui)",
        "category": "education",
        "motion_profile": "kinetic_bounce",
        "slide_count": 6,
        "theme": "editorial_warm",
        "inspiration": "Bí Kíp Slide — Game PPT Rung Chuông Vàng (Bounce + Lắc chú ý)",
        "description": "Hiệu ứng rơi nảy đàn hồi (Bounce), lắc thu hút chú ý (Teeter) và 4 câu hỏi trắc nghiệm 4 đáp án A/B/C/D sinh động cho tiết học tương tác!",
        "slides_outline": [
            "1. Bìa Trò Chơi Rung Chuông Vàng + Ảnh 3D",
            "2. Thể Lệ Cuộc Thi (3 Quy Tắc Vàng)",
            "3. Câu Hỏi 01 (4 Đáp Án A – B – C – D)",
            "4. Câu Hỏi 02 (4 Đáp Án A – B – C – D)",
            "5. Câu Hỏi 03 (4 Đáp Án A – B – C – D)",
            "6. Vinh Danh Người Chiến Thắng!",
        ],
        "default_meta": {
            "deck_title": "TRÒ CHƠI RUNG CHUÔNG VÀNG",
            "subtitle": "Thử tài Kiến thức — Học mà Chơi, Chơi mà Học!",
            "author": "Lớp học Tương tác · Năm học 2026–2027",
        },
    },
    {
        "id": "deck_vn_literature",
        "name": "Phân Tích Tác Phẩm Văn Học (6 Slide · Vén Màn Lụa)",
        "category": "culture",
        "motion_profile": "silk_editorial",
        "slide_count": 6,
        "theme": "editorial_warm",
        "inspiration": "Bí Kíp Slide — Văn Học Tây Tiến / Tràng Giang / Thu Hứng",
        "description": "Hiệu ứng vén màn lụa (Drape) + chữ giãn mở mượt (Expand) kèm tranh Sen & Mây cổ điển, bố cục chuẩn bài giảng Ngữ Văn.",
        "slides_outline": [
            "1. Bìa Tác Phẩm Văn Học + Tranh Cổ Điển",
            "2. Tác Giả & Hoàn Cảnh Sáng Tác (3 Điểm)",
            "3. Bố Cục 4 Phần Tác Phẩm (Bậc Thang)",
            "4. 3 Hình Tượng Nghệ Thuật Nổi Bật",
            "5. Giá Trị Nội Dung vs Giá Trị Nghệ Thuật",
            "6. Tổng Kết & Cảm Hứng Nhân Văn",
        ],
        "default_meta": {
            "deck_title": "PHÂN TÍCH TÁC PHẨM VĂN HỌC VIỆT NAM",
            "subtitle": "Khám phá Vẻ đẹp Ngôn từ, Hình tượng & Chiều sâu Tư tưởng",
            "author": "Bộ môn Ngữ Văn · Trình bày Chuyên đề",
        },
    },
    {
        "id": "deck_history_timeline",
        "name": "Chuyên Đề Lịch Sử & Dòng Thời Gian (6 Slide · Cuộn Đẩy)",
        "category": "culture",
        "motion_profile": "scroll_heritage",
        "slide_count": 6,
        "theme": "crimson_drama",
        "inspiration": "Bí Kíp Slide — Cách Mạng Tháng 8 / Văn Minh Văn Lang",
        "description": "Chuyển cảnh cuộn đẩy lên liền mạch (Push Up), dòng thời gian 4 cột mốc lịch sử, phân tích nguyên nhân – ý nghĩa và ảnh tư liệu.",
        "slides_outline": [
            "1. Bìa Chuyên Đề Lịch Sử Việt Nam",
            "2. Bối Cảnh Lịch Sử (3 Yếu Tố Chính)",
            "3. Diễn Biến Qua 4 Cột Mốc Quyết Định",
            "4. So Sánh Tương Quan & Bước Ngoặt",
            "5. 4 Ý Nghĩa Lịch Sử & Bài Học Thời Đại",
            "6. Ghi Nhớ & Lời Kết Trang Trọng",
        ],
        "default_meta": {
            "deck_title": "CHUYÊN ĐỀ LỊCH SỬ & CỘT MỐC VÀNG SON",
            "subtitle": "Hành trình Dựng nước, Giữ nước & Khát vọng Độc lập",
            "author": "Tổ Sử – Địa · Bài giảng Trực quan",
        },
    },
    {
        "id": "deck_product_launch",
        "name": "Ra Mắt Sản Phẩm Công Nghệ / Thương Hiệu (6 Slide · 3D Gallery)",
        "category": "business",
        "motion_profile": "3d_flip_gallery",
        "slide_count": 6,
        "theme": "modern_dark",
        "inspiration": "9Slide Apple / Vinamilk — Chuyển cảnh Gallery 3D + Lật thẻ 3D",
        "description": "Cực sang trọng với chuyển cảnh Phòng Trưng Bày 3D (Gallery), thẻ lật 3D (Faded Swivel) và 3 khung trình diễn tính năng sản phẩm.",
        "slides_outline": [
            "1. Bìa Ra Mắt Sản Phẩm Thế Hệ Mới",
            "2. 3 Đột Phá Công Nghệ Nổi Bật",
            "3. Trưng Bày 3 Phiên Bản / Thiết Kế (3-Slice)",
            "4. 4 Tính Năng Thông Minh (Lưới 2×2)",
            "5. So Sánh Thế Hệ Cũ vs Thế Hệ Mới",
            "6. Thời Điểm Mở Bán & Ưu Đãi Đặt Trước",
        ],
        "default_meta": {
            "deck_title": "RA MẮT SẢN PHẨM THẾ HỆ MỚI 2026",
            "subtitle": "Thiết kế Đột phá — Hiệu năng Vượt trội — Trải nghiệm Đỉnh cao",
            "author": "Product Marketing Team",
        },
    },
    {
        "id": "deck_marketing_plan",
        "name": "Kế Hoạch Marketing & Chiến Dịch Truyền Thông (6 Slide · Năng lượng)",
        "category": "business",
        "motion_profile": "rocket_startup",
        "slide_count": 6,
        "theme": "purple_mbti",
        "inspiration": "9Slide Video Marketing — Hiệu ứng Split + Pop + Tiến độ",
        "description": "Đầy đủ cấu trúc chiến dịch Marketing: Chân dung khách hàng → Mục tiêu KPI → 4 Kênh truyền thông → Lộ trình 4 tuần → Ngân sách vs ROI.",
        "slides_outline": [
            "1. Bìa Kế Hoạch Truyền Thông Tổng Thể",
            "2. Mục Tiêu Chiến Dịch (3 Chỉ Số KPI)",
            "3. 4 Kênh Tiếp Cận Khách Hàng (2×2)",
            "4. Lộ Trình Triển Khai 4 Giai Đoạn",
            "5. Phân Bổ Ngân Sách vs Dự Báo Hiệu Quả",
            "6. Tổng Kết & Hành Động Ngay",
        ],
        "default_meta": {
            "deck_title": "CHIẾN DỊCH MARKETING TỔNG LỰC Q4",
            "subtitle": "Phủ sóng Đa kênh — Chuyển đổi Bứt phá — Tối ưu Chi phí",
            "author": "Phòng Truyền thông & Digital Marketing",
        },
    },
    {
        "id": "deck_environment_green",
        "name": "Bảo Vệ Môi Trường & Năng Lượng Xanh (6 Slide · Có Ảnh Eco)",
        "category": "culture",
        "motion_profile": "scroll_heritage",
        "slide_count": 6,
        "theme": "eco_green",
        "inspiration": "Bí Kíp Slide — Bảo Vệ Môi Trường / Nông Nghiệp Xanh",
        "description": "Tông xanh lục bảo tươi sáng kèm ảnh Kiến trúc Xanh, chuyển cảnh cuộn mượt, phân tích thực trạng và 4 hành động xanh bền vững.",
        "slides_outline": [
            "1. Bìa Chủ Đề Bảo Vệ Môi Trường & Xanh Hóa",
            "2. 3 Con Số Báo Động Về Biến Đổi Khí Hậu",
            "3. 3 Giải Pháp Năng Lượng Tái Tạo (3-Slice)",
            "4. 4 Hành Động Xanh Mỗi Ngày (Lưới 2×2)",
            "5. Tác Động Trước vs Sau Chuyển Đổi Xanh",
            "6. Thông Điệp Hành Động Vì Trái Đất",
        ],
        "default_meta": {
            "deck_title": "HÀNH ĐỘNG XANH VÌ TƯƠNG LAI BỀN VỮNG",
            "subtitle": "Năng lượng Tái tạo, Kinh tế Tuần hoàn & Giảm phát thải",
            "author": "Dự án Cộng đồng Xanh · 2026",
        },
    },
    {
        "id": "deck_youth_union",
        "name": "Đại Hội Chi Đoàn / Hội Sinh Viên (6 Slide · Trang Trọng)",
        "category": "report",
        "motion_profile": "ceremonial_grand",
        "slide_count": 6,
        "theme": "ceremonial_red",
        "inspiration": "Bí Kíp Slide — Đại Hội Chi Đoàn TNCS Hồ Chí Minh",
        "description": "Mở màn sân khấu (Curtains) trang trọng với tông Đỏ Cờ – Vàng Sao, đầy đủ Báo cáo nhiệm kỳ, 4 Phong trào tiêu biểu và Phương hướng nhiệm kỳ mới.",
        "slides_outline": [
            "1. Bìa Đại Hội Chi Đoàn Nhiệm Kỳ Mới",
            "2. Chương Trình Làm Việc (4 Nội Dung)",
            "3. Kết Quả Công Tác Đoàn Nhiệm Kỳ Qua (3 KPI)",
            "4. 4 Phong Trào Thanh Niên Tiêu Biểu (2×2)",
            "5. Phương Hướng & Chỉ Tiêu Nhiệm Kỳ Mới",
            "6. Khẩu Hiệu Hành Động & Trân Trọng Cảm Ơn",
        ],
        "default_meta": {
            "deck_title": "ĐẠI HỘI CHI ĐOÀN NHIỆM KỲ 2026 – 2027",
            "subtitle": "Tuổi trẻ Tiên phong — Bản lĩnh — Đoàn kết — Sáng tạo",
            "author": "Ban Chấp hành Chi đoàn",
        },
    },
    {
        "id": "deck_personal_portfolio",
        "name": "Portfolio Cá Nhân & Motion CV Đa Trang (5 Slide · 3D Flip)",
        "category": "creative",
        "motion_profile": "3d_flip_gallery",
        "slide_count": 5,
        "theme": "purple_mbti",
        "inspiration": "9Slide Motion CV — Lật Thẻ 3D + Bánh Xe + Thanh Kỹ Năng",
        "description": "Bộ hồ sơ cá nhân ấn tượng 5 trang: Bìa giới thiệu → Hồ sơ & Thanh kỹ năng chạy ngang → 3 Dự án nổi bật (3-Slice) → 4 Thế mạnh → Liên hệ.",
        "slides_outline": [
            "1. Trang Bìa Portfolio Cá Nhân",
            "2. Giới Thiệu Bản Thân & Thanh Kỹ Năng",
            "3. 3 Dự Án Tiêu Biểu Đã Thực Hiện (3-Slice)",
            "4. 4 Thế Mạnh & Giải Thưởng (Lưới 2×2)",
            "5. Thông Tin Liên Hệ & Kết Nối",
        ],
        "default_meta": {
            "deck_title": "CREATIVE PORTFOLIO & MOTION CV",
            "subtitle": "Thiết kế Trải nghiệm, Trực quan hóa Dữ liệu & Sáng tạo Nội dung",
            "author": "Nguyễn Minh Anh · Portfolio 2026",
        },
    },
]


# --- Họ bố cục riêng cho từng bộ slide (v1.6.0) ---
# Mỗi bộ có một họ hình học + một tranh minh họa gốc riêng, học kỹ thuật từ
# các mẫu Bí Kíp Slide / 9Slide (thẻ hai cột có ảnh, khung tranh oval, mảnh
# ghép thành viên, ảnh tràn viền + lớp phủ, chia chéo, hub quỹ đạo, timeline
# có mốc, số liệu khổng lồ, mosaic bất đối xứng, thẻ quạt, trích dẫn lớn...).
MSO_SHAPE_PARALLELOGRAM = 2
MSO_SHAPE_TRAPEZOID = 3
MSO_SHAPE_TRIANGLE = 7
MSO_SHAPE_HEXAGON = 10
MSO_SHAPE_DONUT = 18
MSO_SHAPE_RIGHT_ARROW = 33
MSO_SHAPE_PENTAGON = 51
MSO_SHAPE_CHEVRON = 52

# Ngân hàng bộ mẫu Morph xuyên suốt học từ video mẫu (thay các bộ cũ chuyển động rời rạc)
_MORPH_DECK_DEFS = [
    ("deck_morph_heritage", "heritage", "Di Sản Văn Hóa — Kem Cam Morph (12 Slide)",
     "DI SẢN VĂN HÓA", "Thánh địa & trống đồng", "Bài thuyết trình lịch sử · địa phương"),
    ("deck_morph_philosophy", "philosophy", "Triết Học Bảo Tàng — Parchment Morph (12 Slide)",
     "TRIẾT HỌC", "Cặp phạm trù cơ bản", "Học phần Triết học Mác – Lênin"),
    ("deck_morph_ai_measure", "ai_measure", "Báo Cáo Biện Pháp AI — Xanh Công Nghệ Morph (12 Slide)",
     "BÁO CÁO BIỆN PHÁP", "Ứng dụng trí tuệ nhân tạo trong dạy học", "Hội thi giáo viên dạy giỏi"),
    ("deck_morph_culture", "culture", "Văn Hóa Ứng Xử Truyền Thống — Đỏ Be Morph (12 Slide)",
     "VĂN HÓA ỨNG XỬ", "Giao tiếp truyền thống Việt Nam", "Trình bày: Nhóm học tập"),
    ("deck_morph_pink_math", "pink_math", "Biện Pháp Toán Học — Hồng Mây Morph (12 Slide)",
     "BIỆN PHÁP NÂNG CAO CHẤT LƯỢNG", "Dạy học chủ đề Toán học", "Báo cáo biện pháp giáo dục"),
    ("deck_morph_homeroom", "homeroom", "Giáo Viên Chủ Nhiệm Giỏi — Xanh Nhạt Morph (12 Slide)",
     "GIÁO VIÊN CHỦ NHIỆM GIỎI", "Biện pháp trong công tác chủ nhiệm", "Hội thi giáo viên chủ nhiệm giỏi"),
    ("deck_morph_yellow_history", "yellow_history", "Biện Pháp Lịch Sử — Vàng Nắng Morph (12 Slide)",
     "BÁO CÁO BIỆN PHÁP", "Phương pháp dạy học Lịch sử", "Hội thi giáo viên dạy giỏi"),
    ("deck_morph_craft_village", "craft_village", "Làng Nghề Truyền Thống — Parchment Morph (12 Slide)",
     "LÀNG NGHỀ TRUYỀN THỐNG", "Hành trình từ truyền thống đến hiện đại", "Báo cáo chuyên đề địa phương"),
    ("deck_morph_member_intro", "member_intro", "Giới Thiệu Thành Viên — Mảnh Ghép Morph (12 Slide)",
     "GIỚI THIỆU THÀNH VIÊN", "Đội nhóm của chúng ta", "Thuyết trình nhóm"),
]

DECK_TEMPLATES = [
    {
        "id": "deck_philo_morph",
        "name": "Triết Học Cái Chung – Cái Riêng — Bảo Tàng Morph Xuyên Suốt (13 Slide)",
        "category": "morph",
        "motion_profile": "silk_editorial",
        "slide_count": 13,
        "theme": "clean_light",
        "inspiration": "Video Triết học Mác–Lê-nin thầy gửi — Morph thật xuyên suốt",
        "description": "Bộ Morph học riêng từ video: bìa đỏ vòng trăng vàng bồ câu, nội dung parchment dấu sáp I-IV hiền triết đọc sách, cái riêng polaroid thẻ ví dụ, cái chung/cái đơn nhất khung oval vàng, phòng bảo tàng gỗ tượng hai bên, duy vật biện chứng, Thứ 3/Thứ 4 nền nâu, vòm cung ý nghĩa phương pháp luận, trích dẫn Lê-nin dải phim, bài học nhận thức polaroid, cảm ơn đỏ khép vòng.",
        "slides_outline": ["1. Bìa đỏ Triết học", "2. Nội dung", "3-5. Khái niệm cái riêng/chung/đơn nhất",
                           "6-8. Mối quan hệ biện chứng", "9. Ý nghĩa phương pháp luận",
                           "10. Trích dẫn Lê-nin", "11-12. Bài học nhận thức", "13. Cảm ơn"],
        "default_meta": {"deck_title": "TRIẾT HỌC", "subtitle": "Cặp phạm trù cái chung và cái riêng",
                         "author": "Bài thuyết trình Triết học"},
    },
    {
        "id": "deck_ai_measure_morph",
        "name": "Báo Cáo AI Khung Công Nghệ — Robot Morph Xuyên Suốt (16 Slide)",
        "category": "morph",
        "motion_profile": "isometric_tech",
        "slide_count": 16,
        "theme": "clean_light",
        "inspiration": "Video Báo cáo biện pháp AI thầy gửi — Morph thật xuyên suốt",
        "description": "Bộ Morph học riêng từ video: bìa khung xanh công nghệ robot góc phải, nội dung chính sóng trắng 4 khiên Phần 1-4, thanh bên khiên Morph theo phần đang học, robot trên sách, thuận lợi donut, khó khăn ống robot, bảng lớp 4 thẻ, robot bàn laptop, hình ảnh thực tế, đường cong AI, kết quả 3 thẻ, bóng đèn 4 pill, kết luận quạt 5, cảm ơn vòng trống đồng xanh.",
        "slides_outline": ["1. Bìa công nghệ", "2. Nội dung chính", "3-6. Phần 1 Lý do chọn đề tài",
                           "7-12. Phần 2 Nội dung biện pháp", "13-14. Phần 3 Kết quả",
                           "15. Phần 4 Kết luận", "16. Cảm ơn"],
        "default_meta": {"deck_title": "ỨNG DỤNG TRÍ TUỆ NHÂN TẠO TRONG THIẾT KẾ TRÒ CHƠI VÀ HÌNH ẢNH SÁNG TẠO TRONG DẠY HỌC GIÚP HỌC SINH HỨNG THÚ HƠN",
                         "subtitle": "BÁO CÁO BIỆN PHÁP", "author": "GIÁO VIÊN: ...      ĐƠN VỊ: ..."},
    },
    {
        "id": "deck_pink_math8_morph",
        "name": "Báo Cáo Hồng Toán 8 Đường Tròn — Đường Sách Morph Xuyên Suốt (20 Slide)",
        "category": "morph",
        "motion_profile": "kinetic_bounce",
        "slide_count": 20,
        "theme": "clean_light",
        "inspiration": "Video Báo cáo biện pháp Toán 8 thầy gửi — Morph thật xuyên suốt",
        "description": "Bộ Morph học riêng từ video: bìa hồng con đường sách trên mây, nội dung chính 4 thẻ I-IV, chia phần thẻ trắng + học sinh/sách bóng đèn, đầu trang hồng mũ tốt nghiệp, ghim mục tiêu 4 màu, mũ tốt nghiệp trên sách, pill cam biện pháp 1-3, cảm ơn khép vòng về bìa.",
        "slides_outline": ["1. Bìa hồng", "2. Nội dung chính", "3. I. Mở đầu", "4-6. Tính cấp thiết, mục tiêu, đối tượng",
                           "7. II. Nội dung biện pháp", "8-14. Cơ sở lý luận, thực trạng, biện pháp 1-3, thực nghiệm",
                           "15. III. Kết luận", "16-18. Ưu/hạn chế, phương hướng, triển khai",
                           "19. IV. Tài liệu tham khảo", "20. Cảm ơn"],
        "default_meta": {"deck_title": "NĂNG LỰC TƯ DUY HÌNH HỌC QUA DẠY HỌC CHỦ ĐỀ “ĐƯỜNG TRÒN”",
                         "subtitle": "BÁO CÁO BIỆN PHÁP TOÁN 8", "author": "Giáo viên: ..."},
    },
    {
        "id": "deck_report_measure_morph",
        "name": "Báo Cáo Biện Pháp Vàng — Đám Mây Morph Xuyên Suốt (14 Slide)",
        "category": "morph",
        "motion_profile": "kinetic_bounce",
        "slide_count": 14,
        "theme": "clean_light",
        "inspiration": "Video Báo cáo biện pháp thầy gửi — Morph thật xuyên suốt",
        "description": "Bộ Morph học riêng từ video: bìa vàng đám mây trắng, mục lục 5 pill + cô giáo, chấm số bay thành thanh tiến trình, cán cân thuận lợi, cây khó khăn, thẻ biện pháp, ghim lộ trình, thẻ ruy băng, mũi tên hiệu quả, bia mục tiêu, cảm ơn khép vòng.",
        "slides_outline": ["1. Bìa", "2. Nội dung báo cáo", "3-5. Lý do chọn đề tài",
                           "6-7. Mô tả biện pháp", "8-9. Cách thức áp dụng",
                           "10-11. Tính mới & hiệu quả", "12-13. Khả năng áp dụng, khuyến nghị",
                           "14. Cảm ơn"],
        "default_meta": {"deck_title": "BIỆN PHÁP SỬ DỤNG MỘT SỐ PHƯƠNG PHÁP DẠY HỌC THEO ĐỊNH HƯỚNG PHÁT TRIỂN NĂNG LỰC",
                         "subtitle": "BÁO CÁO BIỆN PHÁP", "author": "GIÁO VIÊN: ...    ·    ĐƠN VỊ: ..."},
    },
    {
        "id": "deck_xmas_quiz_morph",
        "name": "Quiz Game Giáng Sinh — Kệ Quà Morph Xuyên Suốt (13 Slide)",
        "category": "morph",
        "motion_profile": "kinetic_bounce",
        "slide_count": 13,
        "theme": "clean_light",
        "inspiration": "Video Mẫu game Giáng Sinh thầy gửi — Morph thật xuyên suốt",
        "description": "Game quiz học riêng từ video: bìa đỏ Noel hai bên, bảng gỗ thể lệ, kệ quà 10 hộp trên nền tuyết, câu hỏi đáp án so le, sai đỏ ✕ đúng xanh ✓, hộp đã chọn biến mất khỏi kệ, Merry Christmas khép vòng.",
        "slides_outline": ["1. Bìa Quiz Game", "2. Thể lệ", "3. Kệ quà", "4-5. Câu 1 + đáp án",
                           "6. Kệ quà", "7-8. Câu 2 + đáp án", "9. Kệ quà", "10-11. Câu 3 + đáp án",
                           "12. Kệ quà", "13. Merry Christmas"],
        "default_meta": {"deck_title": "QUIZ GAME Giáng Sinh", "subtitle": "Bấm để bắt đầu",
                         "author": "Trò chơi lớp học"},
    },
    {
        "id": "deck_festival_water_morph",
        "name": "Lễ Hội Cúng Bến Nước — Thổ Cẩm Morph Xuyên Suốt (13 Slide)",
        "category": "morph",
        "motion_profile": "scroll_heritage",
        "slide_count": 13,
        "theme": "clean_light",
        "inspiration": "Video Lễ hội cúng bến nước thầy gửi — Morph thật xuyên suốt",
        "description": "Bộ Morph học riêng từ video: nền kem họa tiết thổ cẩm, dải thổ cẩm đổi bên, chiêng đồng bay qua lại, trống đồng mờ, ché rượu cần, thẻ trắng viền cam xuất hiện so le, cảm ơn Morph khép vòng về bìa.",
        "slides_outline": ["1. Bìa", "2. Thời gian & địa điểm", "3-4. Nguồn gốc & ý nghĩa",
                           "5. Nghi thức", "6-7. Trò chơi dân gian", "8-10. Trang phục & ẩm thực",
                           "11. Ý nghĩa văn hóa", "12. Kết luận", "13. Cảm ơn"],
        "default_meta": {"deck_title": "Lễ hội cúng bến nước",
                         "subtitle": "Văn hóa Tây Nguyên", "author": "Bài thuyết trình văn hóa địa phương"},
    },
] + [
    {
        "id": deck_id,
        "name": name,
        "category": "morph",
        "motion_profile": MORPH_THEMES[theme_key].get("profile", "isometric_tech"),
        "slide_count": 12,
        "theme": "clean_light",
        "inspiration": "Video mẫu thầy gửi — Morph thật xuyên suốt mọi slide",
        "description": "Bộ mẫu Morph xuyên suốt: đối tượng dùng chung di chuyển/biến hình mượt giữa từng slide liên tiếp, số mục lục phóng to thành số chia phần, cảm ơn Morph khép vòng về bìa.",
        "slides_outline": ["1. Bìa", "2. Nội dung chính", "3-11. Ba phần: chia phần + nội dung", "12. Xin cảm ơn"],
        "default_meta": {"deck_title": title, "subtitle": subtitle, "author": author},
        "morph_theme": theme_key,
    }
    for deck_id, theme_key, name, title, subtitle, author in _MORPH_DECK_DEFS
] + [d for d in DECK_TEMPLATES if d["id"] == "deck_iso_report_morph"]


LAYOUT_FAMILIES: Dict[str, str] = {
    "stage_symmetry": "Sân khấu đối xứng · khung viền kép, huy hiệu giữa",
    "editorial_column": "Biên tập học thuật · cột chữ hẹp, số chương lớn",
    "dashboard_bars": "Bảng điều khiển dữ liệu · cột biểu đồ, số khổng lồ",
    "playful_scatter": "Lớp học sinh động · thẻ xoay nhẹ, badge tròn chồng góc",
    "wheel_orbit": "Bánh xe quỹ đạo · vòng xoay Morph, thẻ vệ tinh",
    "focus_zoom": "Kể chuyện vòng focus · ảnh tràn viền, zoom Morph",
    "step_journey": "Hành trình bước · thanh bước Morph, đường mốc uốn",
    "scroll_column": "Cuộn di sản · cột ảnh dọc, thẻ giấy xếp lệch",
    "museum_frames": "Bảo tàng cổ điển · khung tranh oval viền vàng, serif",
    "isometric_cubes": "Khối isometric · tháp 3D, thẻ callout hai bên",
    "diagonal_rocket": "Chia chéo tăng tốc · hình thang chéo, số liệu lớn",
    "finance_columns": "Tài chính cột đá · header cố định, biểu đồ cột mọc",
    "bell_stage": "Sân khấu chuông vàng · vòng hào quang, thẻ đáp án lớn",
    "quote_lotus": "Trích dẫn văn học · hoa sen, chữ serif căn giữa",
    "timeline_drum": "Dòng thời gian trống đồng · trục mốc so le",
    "product_showcase": "Trưng bày sản phẩm · ảnh dọc giữa, thông số hai bên",
    "mosaic_megaphone": "Mosaic truyền thông · ô ảnh bất đối xứng, loa phóng",
    "fullbleed_nature": "Thiên nhiên tràn viền · ảnh toàn màn, dải chữ kính",
    "ribbon_flag": "Ruy băng đại hội · cờ sao, thẻ quạt mục lục",
    "mosaic_portfolio": "Mosaic portfolio · mảnh ghép ảnh, chữ tối thiểu",
    "iso_morph_report": "Isometric xanh Morph xuyên suốt · sân 3D, tấm kính, số 01-04",
    "festival_water": "Thổ cẩm Morph xuyên suốt · chiêng đồng, trống đồng, ché rượu cần",
    "xmas_quiz": "Game Giáng Sinh Morph · kệ quà, bảng gỗ thể lệ, đáp án đỏ/xanh",
    "report_measure": "Báo cáo biện pháp Morph · đám mây vàng, chấm tiến trình, cán cân",
    "pink_math8": "Báo cáo hồng Morph · đường sách trên mây, thẻ I-IV, pill cam",
    "ai_measure_tech": "Báo cáo AI Morph · khung công nghệ, khiên phần, robot",
    "philo_museum": "Triết học Morph · bìa đỏ, parchment dấu sáp, bảo tàng tượng",
    **{f"morph_{k}": f"Morph xuyên suốt · {k}" for k in
       ("heritage", "philosophy", "ai_measure", "culture", "pink_math",
        "homeroom", "yellow_history", "craft_village", "member_intro")},
}

DECK_DESIGN: Dict[str, Dict[str, str]] = {
    "deck_ceremonial_report": {"family": "stage_symmetry", "hero": "deck_ceremonial.jpg"},
    "deck_thesis_defense": {"family": "editorial_column", "hero": "deck_thesis.jpg"},
    "deck_corporate_kpi": {"family": "dashboard_bars", "hero": "deck_corporate.jpg"},
    "deck_teacher_lesson": {"family": "playful_scatter", "hero": "deck_teacher.jpg"},
    "deck_team_wheel_morph": {"family": "wheel_orbit", "hero": "deck_team_wheel.jpg"},
    "deck_creative_story_5": {"family": "focus_zoom", "hero": "deck_creative_story.jpg"},
    "deck_teacher_measure_pro": {"family": "step_journey", "hero": "deck_measure_pro.jpg"},
    "deck_vietnam_heritage": {"family": "scroll_column", "hero": "deck_heritage.jpg"},
    "deck_philosophy_academic": {"family": "museum_frames", "hero": "deck_philosophy.jpg"},
    "deck_isometric_yearend": {"family": "isometric_cubes", "hero": "deck_isometric.jpg"},
    "deck_startup_pitch": {"family": "diagonal_rocket", "hero": "deck_startup.jpg"},
    "deck_bank_finance": {"family": "finance_columns", "hero": "deck_bank.jpg"},
    "deck_rung_chuong_vang": {"family": "bell_stage", "hero": "deck_rung_chuong.jpg"},
    "deck_vn_literature": {"family": "quote_lotus", "hero": "deck_literature.jpg"},
    "deck_history_timeline": {"family": "timeline_drum", "hero": "deck_history.jpg"},
    "deck_product_launch": {"family": "product_showcase", "hero": "deck_product.jpg"},
    "deck_marketing_plan": {"family": "mosaic_megaphone", "hero": "deck_marketing.jpg"},
    "deck_environment_green": {"family": "fullbleed_nature", "hero": "deck_environment.jpg"},
    "deck_youth_union": {"family": "ribbon_flag", "hero": "deck_youth_union.jpg"},
    "deck_personal_portfolio": {"family": "mosaic_portfolio", "hero": "deck_portfolio.jpg"},
    "deck_iso_report_morph": {"family": "iso_morph_report", "hero": "iso_platform.png"},
    "deck_festival_water_morph": {"family": "festival_water", "hero": "festival_gongs.png"},
    "deck_xmas_quiz_morph": {"family": "xmas_quiz", "hero": "xmas_tree.png"},
    "deck_report_measure_morph": {"family": "report_measure", "hero": "school_items.png"},
    "deck_pink_math8_morph": {"family": "pink_math8", "hero": "pink_books.png"},
    "deck_ai_measure_morph": {"family": "ai_measure_tech", "hero": "robot_ai.png"},
    "deck_philo_morph": {"family": "philo_museum", "hero": "sage_statue.png"},
    **{d[0]: {"family": f"morph_{d[1]}", "hero": MORPH_THEMES[d[1]]["hero"]}
       for d in _MORPH_DECK_DEFS},
}

# Ngữ cảnh dựng deck hiện tại (profile/family/hero) để mọi builder dùng đúng
# hồ sơ hiệu ứng của bộ slide, kể cả các nhánh dựng tay trong generate_deck_system.
_CTX: Dict[str, Any] = {}


def _ctx_profile(profile: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    return profile or _CTX.get("profile") or MOTION_PROFILES["isometric_tech"]


def _ctx_family(family: Optional[str]) -> str:
    return family or _CTX.get("family") or "stage_symmetry"


def _ctx_hero(hero_image: Optional[str]) -> Optional[str]:
    return hero_image or _CTX.get("hero")


def _scene(slide, slide_w, slide_h, theme, prof) -> Scene:
    return Scene(slide, slide_w, slide_h, theme, prof, _ctx_hero(None), _add_anchored_chrome)


def list_deck_templates() -> List[Dict[str, Any]]:
    result = []
    for d in DECK_TEMPLATES:
        item = dict(d)
        prof_id = d.get("motion_profile", "isometric_tech")
        item["motion_label"] = MOTION_PROFILES.get(prof_id, {}).get("label", prof_id)
        design = DECK_DESIGN.get(d["id"], {})
        item["layout_family"] = design.get("family", "stage_symmetry")
        item["layout_label"] = LAYOUT_FAMILIES.get(item["layout_family"], item["layout_family"])
        item["hero_image"] = design.get("hero")
        result.append(item)
    return result


def list_motion_profiles() -> List[Dict[str, str]]:
    return [{"id": k, "label": v["label"]} for k, v in MOTION_PROFILES.items()]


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
    """Chrome nhận diện theo họ bố cục: pill góc trái / cột dọc trái / dải trên / chấm dưới."""
    family = _ctx_family(None)
    if family in ("editorial_column", "scroll_column", "museum_frames", "quote_lotus", "timeline_drum"):
        rail = _add_box(slide, "!!side_rail", 0, 0, slide_w * 0.028, slide_h, theme["accent"], shape_type=MSO_SHAPE_RECTANGLE)
        _ = rail
        if section_pill:
            tag = _add_textbox(slide, "!!section_pill", slide_w * 0.045, slide_h * 0.045, slide_w * 0.4, slide_h * 0.05,
                               section_pill, 11, theme["accent"], bold=True)
            _ = tag
    elif family in ("dashboard_bars", "finance_columns", "isometric_cubes", "product_showcase"):
        band = _add_box(slide, "!!top_band", 0, 0, slide_w, slide_h * 0.085, theme["card"], shape_type=MSO_SHAPE_RECTANGLE)
        _ = band
        if section_pill:
            tag = _add_textbox(slide, "!!section_pill", slide_w * 0.05, slide_h * 0.018, slide_w * 0.45, slide_h * 0.055,
                               section_pill, 12, theme["accent"], bold=True)
            _ = tag
    elif family in ("playful_scatter", "bell_stage", "step_journey"):
        for i in range(total_pages):
            d = 13.0
            dot = _add_box(slide, f"!!page_dot_{i+1}", slide_w * 0.05 + i * 24, slide_h * 0.945, d, d,
                           theme["accent"] if i + 1 == page_num else theme["card_alt"], shape_type=MSO_SHAPE_OVAL)
            _ = dot
        if section_pill:
            pill = _add_box(slide, "!!section_pill", slide_w * 0.05, slide_h * 0.045, slide_w * 0.34, slide_h * 0.055,
                            theme["accent"], shape_type=MSO_SHAPE_CHEVRON)
            _style_text(pill, f"  {section_pill}", 10.5, theme["on_accent"], bold=True, align=1, margin_lr=16, margin_tb=3)
    elif section_pill:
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
    profile: Optional[Dict[str, Any]] = None,
    hero_image: Optional[str] = None,
    family: Optional[str] = None,
) -> int:
    """Bìa theo họ bố cục: mỗi bộ một hình học bìa riêng, ảnh riêng."""
    prof = _ctx_profile(profile)
    fam = _ctx_family(family)
    hero = _ctx_hero(hero_image)
    _set_bg(slide, theme["bg"])
    shapes: Dict[str, list] = {"badge": [], "title": [], "divider": [], "cards": []}

    def img(name, x, y, w, h, shape_type=None):
        if not hero:
            return None
        kw = {}
        if shape_type:
            kw["shape_type"] = shape_type
        box = _add_picture_frame(slide, name, hero, x, y, w, h,
                                 border_rgb=theme["accent"], border_weight=2.5, **kw)
        shapes["badge"].append(box)
        return box

    def badge(x, y, w, text="BÀI THUYẾT TRÌNH", align=2, shape_type=None):
        kw = {"shape_type": shape_type} if shape_type else {}
        b = _add_box(slide, "CoverBadge", x, y, w, slide_h * 0.058, theme["accent"], **kw)
        _style_text(b, text, 11, theme["on_accent"], bold=True, align=align, margin_lr=10)
        shapes["badge"].append(b)
        return b

    def texts(x, y, w, align=1, title_size=34, color=None):
        t = _add_textbox(slide, "CoverTitle", x, y, w, slide_h * 0.20,
                         meta["deck_title"], title_size, color or theme["title"], bold=True, align=align)
        shapes["title"].append(t)
        div = _add_box(slide, "CoverLine", x if align == 1 else x + w * 0.36, y + slide_h * 0.21,
                       w * 0.28, 5.0, theme["accent"], shape_type=MSO_SHAPE_RECTANGLE)
        shapes["divider"].append(div)
        sub = _add_textbox(slide, "CoverSub", x, y + slide_h * 0.24, w, slide_h * 0.09,
                           meta["subtitle"], 15.5, theme["body"], align=align)
        au = _add_textbox(slide, "CoverAuthor", x, y + slide_h * 0.345, w, slide_h * 0.07,
                          meta["author"], 12.5, theme["accent2"], bold=True, align=align)
        shapes["cards"] += [sub, au]

    if fam in ("fullbleed_nature", "focus_zoom", "scroll_column"):
        # Ảnh tràn toàn màn + dải chữ kính ở đáy (Ken Burns bằng Morph)
        img("!!hero_full", 0, 0, slide_w, slide_h, shape_type=MSO_SHAPE_RECTANGLE)
        scrim = _add_box(slide, "CoverScrim", 0, slide_h * 0.58, slide_w, slide_h * 0.42,
                         theme["bg"], shape_type=MSO_SHAPE_RECTANGLE)
        try:
            scrim.Fill.Transparency = 0.22
        except Exception:
            pass
        shapes["badge"].append(scrim)
        badge(slide_w * 0.06, slide_h * 0.60, slide_w * 0.24)
        texts(slide_w * 0.06, slide_h * 0.68, slide_w * 0.86, title_size=30)
    elif fam in ("stage_symmetry", "ribbon_flag", "bell_stage"):
        # Đối xứng trục giữa, khung viền kép, ảnh tròn huy hiệu trên
        frame = _add_box(slide, "CoverFrame", slide_w * 0.04, slide_h * 0.05, slide_w * 0.92, slide_h * 0.90,
                         None, border_rgb=theme["accent"], border_weight=2.5)
        frame2 = _add_box(slide, "CoverFrame2", slide_w * 0.055, slide_h * 0.075, slide_w * 0.89, slide_h * 0.85,
                          None, border_rgb=theme["accent2"], border_weight=1.0)
        shapes["title"] += [frame, frame2]
        d = slide_h * 0.34
        img("!!hero_medallion", slide_w / 2 - d / 2, slide_h * 0.10, d, d, shape_type=MSO_SHAPE_OVAL)
        texts(slide_w * 0.14, slide_h * 0.50, slide_w * 0.72, align=2, title_size=32)
    elif fam in ("editorial_column", "museum_frames", "quote_lotus", "timeline_drum"):
        # Cột chữ hẹp trái, ảnh dọc tràn mép phải, số/chữ mờ nền
        ghost = _add_textbox(slide, "CoverGhost", slide_w * 0.50, slide_h * 0.66, slide_w * 0.14, slide_h * 0.28,
                             "§", 110, theme["card_alt"], bold=True)
        shapes["badge"].append(ghost)
        img("!!hero_column", slide_w * 0.66, 0, slide_w * 0.34, slide_h, shape_type=MSO_SHAPE_RECTANGLE)
        rail = _add_box(slide, "CoverRail", slide_w * 0.645, 0, 7, slide_h, theme["accent"], shape_type=MSO_SHAPE_RECTANGLE)
        shapes["divider"].append(rail)
        badge(slide_w * 0.07, slide_h * 0.16, slide_w * 0.26, align=1)
        texts(slide_w * 0.07, slide_h * 0.26, slide_w * 0.53, title_size=31)
    elif fam in ("diagonal_rocket", "mosaic_megaphone"):
        # Chia chéo: hình thang ảnh phải, chữ trái, mũi tên tăng tốc
        img("!!hero_diagonal", slide_w * 0.54, slide_h * 0.06, slide_w * 0.42, slide_h * 0.88,
            shape_type=MSO_SHAPE_PARALLELOGRAM)
        arrow = _add_box(slide, "CoverArrow", slide_w * 0.07, slide_h * 0.14, slide_w * 0.30, slide_h * 0.07,
                         theme["accent"], shape_type=MSO_SHAPE_RIGHT_ARROW)
        _style_text(arrow, "  BÀI THUYẾT TRÌNH", 11, theme["on_accent"], bold=True, align=1, margin_lr=12)
        shapes["badge"].append(arrow)
        texts(slide_w * 0.07, slide_h * 0.28, slide_w * 0.46, title_size=32)
    elif fam in ("dashboard_bars", "finance_columns", "isometric_cubes"):
        # Header cố định + ảnh thẻ lớn phải + 3 chip số liệu dưới tiêu đề
        band = _add_box(slide, "CoverBand", 0, 0, slide_w, slide_h * 0.11, theme["card"], shape_type=MSO_SHAPE_RECTANGLE)
        shapes["badge"].append(band)
        badge(slide_w * 0.05, slide_h * 0.025, slide_w * 0.26, align=1)
        img("!!hero_panel", slide_w * 0.60, slide_h * 0.20, slide_w * 0.35, slide_h * 0.62)
        texts(slide_w * 0.05, slide_h * 0.24, slide_w * 0.52, title_size=32)
        for i in range(3):
            chip = _add_box(slide, f"CoverChip_{i+1}", slide_w * (0.05 + i * 0.17), slide_h * 0.86,
                            slide_w * 0.15, slide_h * 0.07, theme["card_alt"], border_rgb=theme["accent"])
            _style_text(chip, ["KPI", "MỤC TIÊU", "KẾ HOẠCH"][i], 10.5, theme["accent"], bold=True, align=2)
            shapes["cards"].append(chip)
    elif fam in ("playful_scatter", "step_journey"):
        # Thẻ ảnh xoay nhẹ, badge tròn chồng góc, chữ trái
        pic = img("!!hero_tilted", slide_w * 0.60, slide_h * 0.14, slide_w * 0.34, slide_h * 0.66)
        if pic is not None:
            try:
                pic.Rotation = 3.0
            except Exception:
                pass
        circ = _add_box(slide, "CoverCircle", slide_w * 0.56, slide_h * 0.08, 92, 92,
                        theme["accent"], shape_type=MSO_SHAPE_OVAL)
        _style_text(circ, "★", 30, theme["on_accent"], bold=True, align=2, margin_lr=2, margin_tb=8)
        shapes["badge"].append(circ)
        badge(slide_w * 0.07, slide_h * 0.18, slide_w * 0.27, shape_type=MSO_SHAPE_CHEVRON)
        texts(slide_w * 0.07, slide_h * 0.29, slide_w * 0.50, title_size=32)
    else:
        # wheel_orbit / mosaic_portfolio / product_showcase: ảnh tròn lớn phải + vòng quỹ đạo
        d = slide_h * 0.78
        ring = _add_box(slide, "!!orbit_ring", slide_w * 0.58, slide_h * 0.11, d, d,
                        None, border_rgb=theme["accent"], border_weight=4.0, shape_type=MSO_SHAPE_OVAL)
        shapes["badge"].append(ring)
        img("!!hero_orbit", slide_w * 0.58 + d * 0.09, slide_h * 0.11 + d * 0.09, d * 0.82, d * 0.82,
            shape_type=MSO_SHAPE_OVAL)
        for i in range(4):
            ang = math.radians(45 + i * 90)
            x = slide_w * 0.58 + d / 2 + math.cos(ang) * d / 2 - 17
            y = slide_h * 0.11 + d / 2 + math.sin(ang) * d / 2 - 17
            node = _add_box(slide, f"CoverNode_{i+1}", x, y, 34, 34,
                            theme["accent"] if i % 2 == 0 else theme["accent2"], shape_type=MSO_SHAPE_OVAL)
            shapes["badge"].append(node)
        badge(slide_w * 0.07, slide_h * 0.20, slide_w * 0.27)
        texts(slide_w * 0.07, slide_h * 0.31, slide_w * 0.48, title_size=32)

    plan = [
        {"role": "badge", "preset_id": prof["badge"], "delay": 0.0},
        {"role": "title", "preset_id": prof["title"], "delay": 0.15},
        {"role": "divider", "preset_id": prof["divider"], "delay": 0.3},
        {"role": "cards", "preset_id": prof["cards"], "delay": 0.4, "stagger_delay": 0.12},
    ]
    return _apply_plan_to_roles(
        slide, shapes, plan, preset_map,
        click_mode="auto_all" if click_mode == "auto_all" else "by_section",
        items_per_click=items_per_click,
    )



def _build_timeline_slide(slide, slide_w, slide_h, theme, heading, sections, page_num, total_pages,
                          preset_map, click_mode, items_per_click, profile=None):
    """Trục thời gian ngang, thẻ so le trên/dưới trục, thanh tiến trình Morph."""
    prof = _ctx_profile(profile)
    _set_bg(slide, theme["bg"])
    _add_anchored_chrome(slide, slide_w, slide_h, theme, "DÒNG THỜI GIAN", page_num, total_pages)
    title = _add_textbox(slide, "TimelineTitle", slide_w * 0.05, slide_h * 0.13, slide_w * 0.9, slide_h * 0.1,
                         heading, 27, theme["title"], bold=True)
    axis_y = slide_h * 0.55
    axis = _add_box(slide, "!!timeline_axis", slide_w * 0.06, axis_y, slide_w * 0.88, 6,
                    theme["accent"], shape_type=MSO_SHAPE_RECTANGLE)
    cards, nodes = [], []
    n = max(len(sections), 1)
    col_w = slide_w * 0.88 / n
    for idx, sec in enumerate(sections):
        cx = slide_w * 0.06 + col_w * (idx + 0.5)
        above = idx % 2 == 0
        card_h = slide_h * 0.30
        y = axis_y - card_h - 34 if above else axis_y + 40
        card = _add_box(slide, f"TimelineCard_{idx+1}", cx - col_w * 0.44, y, col_w * 0.88, card_h,
                        theme["card"], border_rgb=theme["accent"] if above else theme["accent2"], border_weight=1.75)
        _style_text(card, f"{sec['num']}\n{sec['title']}\n{sec['desc']}", 12.5, theme["title"], align=2)
        try:
            p1 = card.TextFrame.TextRange.Paragraphs(1)
            p1.Font.Size = 17; p1.Font.Bold = MSO_TRUE
            p1.Font.Color.RGB = theme["accent"] if above else theme["accent2"]
            p2 = card.TextFrame.TextRange.Paragraphs(2)
            p2.Font.Size = 14; p2.Font.Bold = MSO_TRUE
        except Exception:
            pass
        node = _add_box(slide, f"!!timeline_node_{idx+1}", cx - 24, axis_y - 21, 48, 48,
                        theme["accent"] if above else theme["accent2"],
                        border_rgb=theme["bg"], border_weight=3.0, shape_type=MSO_SHAPE_OVAL)
        _style_text(node, str(idx + 1), 15, theme["on_accent"], bold=True, align=2, margin_lr=2, margin_tb=4)
        stem = _add_box(slide, f"TimelineStem_{idx+1}", cx - 2, min(y + card_h, axis_y), 4, 34,
                        theme["border"], shape_type=MSO_SHAPE_RECTANGLE)
        cards.append(card); nodes.append([node, stem])
    plan = [
        {"role": "title", "preset_id": prof["title"], "delay": 0.0},
        {"role": "divider", "preset_id": prof["divider"], "delay": 0.12},
        {"role": "cards", "preset_id": prof["cards"], "delay": 0.2, "stagger_delay": 0.16},
    ]
    return _apply_plan_to_roles(slide, {"title": [title], "divider": [axis], "cards": cards, "_paired_bars": nodes},
                                plan, preset_map, click_mode=click_mode, items_per_click=items_per_click)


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
    profile: Optional[Dict[str, Any]] = None,
) -> int:
    prof = _ctx_profile(profile)
    agenda_scene = FAMILY_SCENES.get(_ctx_family(None), {}).get("agenda")
    if agenda_scene == "timeline":
        return _build_timeline_slide(slide, slide_w, slide_h, theme, heading, sections,
                                     page_num, total_pages, preset_map, click_mode, items_per_click, profile)
    if agenda_scene in AGENDA_SCENES:
        ctx = _scene(slide, slide_w, slide_h, theme, prof)
        ctx.begin("NỘI DUNG CHÍNH", heading, page_num, total_pages)
        AGENDA_SCENES[agenda_scene](ctx, sections)
        return ctx.finish(preset_map, click_mode, items_per_click)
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
        {"role": "title", "preset_id": prof["title"], "delay": 0.0},
        {"role": "cards", "preset_id": prof["cards"], "delay": 0.15, "stagger_delay": 0.14},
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
    profile: Optional[Dict[str, Any]] = None,
) -> int:
    prof = _ctx_profile(profile)
    kpi_scene = FAMILY_SCENES.get(_ctx_family(None), {}).get("kpi")
    if kpi_scene in KPI_SCENES:
        ctx = _scene(slide, slide_w, slide_h, theme, prof)
        ctx.begin(section_pill, heading, page_num, total_pages)
        KPI_SCENES[kpi_scene](ctx, cards_data)
        return ctx.finish(preset_map, click_mode, items_per_click)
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
    fam = _ctx_family(None)
    rects = []
    if fam in ("dashboard_bars", "finance_columns", "diagonal_rocket", "product_showcase", "mosaic_megaphone") and n >= 2:
        # Số liệu khổng lồ: thẻ đầu chiếm nửa trái, các thẻ còn lại xếp dọc phải
        rects.append((slide_w * 0.05, slide_h * 0.30, slide_w * 0.44, slide_h * 0.56))
        rest_h = (slide_h * 0.56 - gap * (n - 2)) / max(n - 1, 1)
        for i in range(n - 1):
            rects.append((slide_w * 0.52, slide_h * 0.30 + i * (rest_h + gap), slide_w * 0.43, rest_h))
    elif fam in ("editorial_column", "museum_frames", "quote_lotus", "scroll_column"):
        # Hàng biên tập lệch dần + ảnh dọc mép phải
        if _ctx_hero(None):
            _add_picture_frame(slide, "!!kpi_side_img", _ctx_hero(None), slide_w * 0.80, slide_h * 0.28,
                               slide_w * 0.16, slide_h * 0.58, border_rgb=theme["accent"], border_weight=2.0,
                               shape_type=MSO_SHAPE_OVAL)
        row_h = (slide_h * 0.56 - gap * (n - 1)) / max(n, 1)
        for i in range(n):
            rects.append((slide_w * (0.07 + i * 0.035), slide_h * 0.30 + i * (row_h + gap), slide_w * 0.66, row_h))
    else:
        col_w = (slide_w * 0.90 - gap * (n - 1)) / n
        for i in range(n):
            stagger = slide_h * 0.035 * (i % 2) if fam in ("playful_scatter", "bell_stage", "wheel_orbit", "mosaic_portfolio") else 0
            rects.append((slide_w * 0.05 + i * (col_w + gap), slide_h * 0.31 + stagger, col_w, slide_h * 0.54 - stagger))
    for idx, item in enumerate(cards_data):
        x, y, col_w, h = rects[idx]
        card = _add_box(
            slide, f"DeckCard_{idx+1}", x, y, col_w, h,
            theme["card"], border_rgb=theme["border"], border_weight=1.5
        )
        if fam in ("playful_scatter", "bell_stage"):
            try:
                card.Rotation = (-1.6, 1.2, -1.0)[idx % 3]
            except Exception:
                pass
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
        {"role": "title", "preset_id": prof["title"], "delay": 0.0},
        {"role": "divider", "preset_id": prof["divider"], "delay": 0.12},
        {"role": "cards", "preset_id": prof["cards"], "delay": 0.2, "stagger_delay": 0.14},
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
    profile: Optional[Dict[str, Any]] = None,
) -> int:
    prof = _ctx_profile(profile)
    grid_scene = FAMILY_SCENES.get(_ctx_family(None), {}).get("grid")
    if grid_scene in GRID_SCENES:
        ctx = _scene(slide, slide_w, slide_h, theme, prof)
        ctx.begin(section_pill, heading, page_num, total_pages)
        GRID_SCENES[grid_scene](ctx, items)
        return ctx.finish(preset_map, click_mode, items_per_click)
    _set_bg(slide, theme["bg"])
    _add_anchored_chrome(slide, slide_w, slide_h, theme, section_pill, page_num, total_pages)
    title = _add_textbox(
        slide, "GridTitle", slide_w * 0.05, slide_h * 0.13, slide_w * 0.90, slide_h * 0.10,
        heading, 26, theme["title"], bold=True
    )

    cards, badges = [], []
    fam = _ctx_family(None)
    if fam in ("editorial_column", "mosaic_megaphone", "isometric_cubes", "wheel_orbit"):
        # Hub trung tâm tỏa 4 nhánh: vòng tròn giữa + 4 thẻ góc
        d = slide_h * 0.34
        hub = _add_box(slide, "!!grid_hub", slide_w / 2 - d / 2, slide_h * 0.57 - d / 2, d, d,
                       theme["accent"], border_rgb=theme["bg"], border_weight=4.0, shape_type=MSO_SHAPE_OVAL)
        _style_text(hub, "★", 34, theme["on_accent"], bold=True, align=2, margin_lr=2, margin_tb=10)
        if _ctx_hero(None):
            _add_picture_frame(slide, "!!grid_hub_img", _ctx_hero(None), slide_w / 2 - d * 0.36,
                               slide_h * 0.57 - d * 0.36, d * 0.72, d * 0.72,
                               border_rgb=theme["accent"], border_weight=3.0, shape_type=MSO_SHAPE_OVAL)
    rects = []
    if fam in ("mosaic_portfolio", "product_showcase", "fullbleed_nature"):
        rects = [(0.05, 0.28, 0.54, 0.30), (0.62, 0.28, 0.33, 0.30),
                 (0.05, 0.62, 0.33, 0.30), (0.41, 0.62, 0.54, 0.30)]
    elif fam in ("editorial_column", "mosaic_megaphone", "isometric_cubes", "wheel_orbit"):
        rects = [(0.05, 0.27, 0.36, 0.27), (0.59, 0.27, 0.36, 0.27),
                 (0.05, 0.62, 0.36, 0.27), (0.59, 0.62, 0.36, 0.27)]
    elif fam in ("playful_scatter", "bell_stage", "ribbon_flag", "stage_symmetry"):
        rects = [(0.05, 0.30, 0.42, 0.27), (0.53, 0.26, 0.42, 0.27),
                 (0.05, 0.62, 0.42, 0.27), (0.53, 0.58, 0.42, 0.27)]
    else:
        rects = [(0.05, 0.28, 0.43, 0.28), (0.52, 0.28, 0.43, 0.28),
                 (0.05, 0.61, 0.43, 0.28), (0.52, 0.61, 0.43, 0.28)]
    for idx, item in enumerate(items[:4]):
        rx, ry, rw, rh = rects[idx]
        x, y, cw, ch = slide_w * rx, slide_h * ry, slide_w * rw, slide_h * rh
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
        {"role": "title", "preset_id": prof["title"], "delay": 0.0},
        {"role": "cards", "preset_id": prof["grid_cards"], "delay": 0.15, "stagger_delay": 0.12},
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
    profile: Optional[Dict[str, Any]] = None,
) -> int:
    prof = _ctx_profile(profile)
    compare_scene = FAMILY_SCENES.get(_ctx_family(None), {}).get("compare")
    if compare_scene in COMPARE_SCENES:
        ctx = _scene(slide, slide_w, slide_h, theme, prof)
        ctx.begin(section_pill, heading, page_num, total_pages)
        COMPARE_SCENES[compare_scene](ctx, left_item, right_item)
        return ctx.finish(preset_map, click_mode, items_per_click)
    _set_bg(slide, theme["bg"])
    _add_anchored_chrome(slide, slide_w, slide_h, theme, section_pill, page_num, total_pages)
    title = _add_textbox(
        slide, "CmpTitle", slide_w * 0.05, slide_h * 0.13, slide_w * 0.90, slide_h * 0.10,
        heading, 26, theme["title"], bold=True
    )
    fam = _ctx_family(None)
    cw, ch, cy = slide_w * 0.41, slide_h * 0.60, slide_h * 0.27
    y_off_b = slide_h * 0.07 if fam in ("diagonal_rocket", "mosaic_megaphone", "playful_scatter") else 0
    head_shape = MSO_SHAPE_PARALLELOGRAM if fam in ("diagonal_rocket", "mosaic_megaphone") else MSO_SHAPE_ROUNDED_RECTANGLE
    if fam in ("editorial_column", "quote_lotus", "museum_frames", "scroll_column") and _ctx_hero(None):
        _add_picture_frame(slide, "!!cmp_side_img", _ctx_hero(None), slide_w * 0.86, slide_h * 0.27,
                           slide_w * 0.10, slide_h * 0.60, border_rgb=theme["accent"], border_weight=2.0)
        cw = slide_w * 0.36

    ha = _add_box(slide, "CmpHeadA", slide_w * 0.05, cy, cw, 40.0, theme["accent2"], shape_type=head_shape)
    _style_text(ha, left_item["metric"], 13, theme["on_accent"], bold=True, align=2)
    ca = _add_box(slide, "CmpCardA", slide_w * 0.05, cy + 46, cw, ch - 46, theme["card"], border_rgb=theme["accent2"], border_weight=1.5)
    _style_text(ca, f"{left_item['heading']}\n\n{left_item['body']}", 13.5, theme["title"], align=1)

    hb = _add_box(slide, "CmpHeadB", slide_w * 0.54, cy + y_off_b, cw, 40.0, theme["accent"], shape_type=head_shape)
    _style_text(hb, right_item["metric"], 13, theme["on_accent"], bold=True, align=2)
    cb = _add_box(slide, "CmpCardB", slide_w * 0.54, cy + y_off_b + 46, cw, ch - 46 - y_off_b, theme["card"], border_rgb=theme["accent"], border_weight=1.5)
    _style_text(cb, f"{right_item['heading']}\n\n{right_item['body']}", 13.5, theme["title"], align=1)

    vs = _add_box(
        slide, "CmpVS", slide_w / 2.0 - 30, cy + ch / 2.0 - 30, 60, 60,
        theme["accent"], border_rgb=theme["bg"], border_weight=3.0, shape_type=MSO_SHAPE_OVAL
    )
    _style_text(vs, "VS", 16, theme["on_accent"], bold=True, align=2, margin_lr=2, margin_tb=2)

    plan = [
        {"role": "title", "preset_id": prof["title"], "delay": 0.0},
        {"role": "cards", "preset_id": prof["cards"], "delay": 0.15, "stagger_delay": 0.15},
        {"role": "hub", "preset_id": prof["hub"], "delay": 0.35},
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
        slide, "!!wheel_hub", _ctx_hero("deck_team_wheel.jpg"),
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
        if idx == 1 and _ctx_hero(None):
            _add_picture_frame(slide, "!!pill_hero", _ctx_hero(None), x + 14, y + 14, w - 28, h * 0.34,
                               border_rgb=theme["accent"], border_weight=2.0)
        _style_text(
            pill,
            f"{sl['num']}\n\n{sl['title']}\n\n{sl['body']}",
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
    fam = _ctx_family(None)
    hero = _ctx_hero(None)
    _set_bg(slide, theme["bg"])
    _add_anchored_chrome(slide, slide_w, slide_h, theme, None, page_num, total_pages)
    badge_shapes = []

    if fam in ("fullbleed_nature", "focus_zoom", "scroll_column") and hero:
        pic = _add_picture_frame(slide, "!!hero_full", hero, 0, 0, slide_w, slide_h,
                                 border_rgb=theme["accent"], border_weight=0, shape_type=MSO_SHAPE_RECTANGLE)
        scrim = _add_box(slide, "CloseScrim", slide_w * 0.10, slide_h * 0.30, slide_w * 0.80, slide_h * 0.42,
                         theme["bg"], border_rgb=theme["accent"], border_weight=2.0)
        try:
            scrim.Fill.Transparency = 0.15
        except Exception:
            pass
        badge_shapes += [pic, scrim]
        tx, tw = slide_w * 0.14, slide_w * 0.72
    elif fam in ("editorial_column", "museum_frames", "quote_lotus", "timeline_drum") and hero:
        pic = _add_picture_frame(slide, "!!close_oval", hero, slide_w * 0.06, slide_h * 0.18,
                                 slide_w * 0.30, slide_h * 0.64,
                                 border_rgb=theme["accent"], border_weight=4.0, shape_type=MSO_SHAPE_OVAL)
        badge_shapes.append(pic)
        tx, tw = slide_w * 0.42, slide_w * 0.52
    elif fam in ("diagonal_rocket", "mosaic_megaphone", "mosaic_portfolio", "product_showcase") and hero:
        pic = _add_picture_frame(slide, "!!close_diagonal", hero, slide_w * 0.62, slide_h * 0.10,
                                 slide_w * 0.34, slide_h * 0.80,
                                 border_rgb=theme["accent"], border_weight=2.5,
                                 shape_type=MSO_SHAPE_PARALLELOGRAM)
        badge_shapes.append(pic)
        tx, tw = slide_w * 0.06, slide_w * 0.52
    else:
        if with_focus_ring or fam in ("stage_symmetry", "ribbon_flag", "bell_stage", "wheel_orbit"):
            d = 240.0
            ring = _add_box(slide, "!!focus_ring", slide_w / 2.0 - d / 2.0, slide_h * 0.16, d, d,
                            None, border_rgb=theme["accent"], border_weight=5.0, shape_type=MSO_SHAPE_OVAL)
            badge_shapes.append(ring)
            if hero:
                pic = _add_picture_frame(slide, "!!close_medallion", hero, slide_w / 2 - d * 0.42,
                                         slide_h * 0.16 + d * 0.08, d * 0.84, d * 0.84,
                                         border_rgb=theme["accent"], border_weight=2.0, shape_type=MSO_SHAPE_OVAL)
                badge_shapes.append(pic)
        box = _add_box(slide, "CloseBox", slide_w * 0.14, slide_h * 0.52, slide_w * 0.72, slide_h * 0.36,
                       theme["card"], border_rgb=theme["accent"], border_weight=2.0)
        badge_shapes.append(box)
        tx, tw = slide_w * 0.18, slide_w * 0.64

    align = 2 if tx > slide_w * 0.1 and tw > slide_w * 0.6 else 1
    title = _add_textbox(slide, "CloseTitle", tx, slide_h * 0.34 if align == 1 else slide_h * 0.56,
                         tw, slide_h * 0.16, heading, 36, theme["accent"], bold=True, align=align)
    sub = _add_textbox(slide, "CloseSub", tx, slide_h * 0.52 if align == 1 else slide_h * 0.71,
                       tw, slide_h * 0.10, subtext, 15, theme["title"], align=align)
    ct = _add_textbox(slide, "CloseContact", tx, slide_h * 0.64 if align == 1 else slide_h * 0.81,
                      tw, slide_h * 0.08, contact, 12, theme["body"], align=align)
    prof = _ctx_profile(None)
    plan = [
        {"role": "badge", "preset_id": prof["badge"], "delay": 0.0},
        {"role": "title", "preset_id": prof["title"], "delay": 0.15},
        {"role": "cards", "preset_id": prof["cards"], "delay": 0.3},
    ]
    return _apply_plan_to_roles(
        slide,
        {"badge": badge_shapes, "title": [title], "cards": [sub, ct]},
        plan, preset_map, click_mode="auto_all", items_per_click=1,
    )

def generate_deck_system(
    preset_map: Dict[str, Dict[str, Any]],
    deck_id: str,
    theme_name: Optional[str] = None,
    meta: Optional[Dict[str, str]] = None,
    click_mode: str = "by_item",
    items_per_click: int = 1,
    enable_morph_transitions: bool = True,
    motion_profile: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Chèn trọn bộ 1 hệ thống bài thuyết trình hoàn chỉnh gồm 5–7 slide nối tiếp nhau
    với hồ sơ hiệu ứng động & chuyển cảnh RIÊNG BIỆT cho từng bộ bài!
    """
    deck = next((d for d in DECK_TEMPLATES if d["id"] == deck_id), DECK_TEMPLATES[0])
    theme = THEMES.get(theme_name or deck.get("theme", "modern_dark"), THEMES["modern_dark"])
    prof_id = motion_profile or deck.get("motion_profile", "isometric_tech")
    prof = MOTION_PROFILES.get(prof_id, MOTION_PROFILES["isometric_tech"])
    cover_trn_code = TRANSITION_EFFECT_CODES.get(prof.get("cover_transition", "fade_smooth"), 3849)
    slide_trn_code = TRANSITION_EFFECT_CODES.get(prof.get("slide_transition", "morph_object"), 3954)

    design = DECK_DESIGN.get(deck["id"], {})
    _CTX.clear()
    _CTX.update({"profile": prof, "family": design.get("family", "stage_symmetry"),
                 "hero": design.get("hero"), "deck_id": deck["id"]})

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
                if enable_morph_transitions:
                    if len(created_indices) == 1:
                        _enable_morph(s, duration=1.1, effect_code=cover_trn_code)
                    elif morph:
                        _enable_morph(s, duration=0.95, effect_code=slide_trn_code)
                return s

            did = deck["id"]

            if did == "deck_philo_morph":
                def _philo_slide() -> Any:
                    s = _new_slide()
                    if enable_morph_transitions:
                        _enable_morph(s, duration=1.0, effect_code=3954)
                    return s
                total_effects += build_philo_deck(
                    _philo_slide, slide_w, slide_h, merged_meta, prof,
                    preset_map, click_mode, items_per_click)

            elif did == "deck_ai_measure_morph":
                def _ai_slide() -> Any:
                    s = _new_slide()
                    if enable_morph_transitions:
                        _enable_morph(s, duration=1.0, effect_code=3954)
                    return s
                total_effects += build_ai_deck(
                    _ai_slide, slide_w, slide_h, merged_meta, prof,
                    preset_map, click_mode, items_per_click)

            elif did == "deck_pink_math8_morph":
                def _pink_slide() -> Any:
                    s = _new_slide()
                    if enable_morph_transitions:
                        _enable_morph(s, duration=1.0, effect_code=3954)
                    return s
                total_effects += build_pink_deck(
                    _pink_slide, slide_w, slide_h, merged_meta, prof,
                    preset_map, click_mode, items_per_click)

            elif did == "deck_report_measure_morph":
                def _report_slide() -> Any:
                    s = _new_slide()
                    if enable_morph_transitions:
                        _enable_morph(s, duration=1.0, effect_code=3954)
                    return s
                total_effects += build_report_deck(
                    _report_slide, slide_w, slide_h, merged_meta, prof,
                    preset_map, click_mode, items_per_click)

            elif did == "deck_xmas_quiz_morph":
                def _xmas_slide() -> Any:
                    s = _new_slide()
                    if enable_morph_transitions:
                        _enable_morph(s, duration=1.0, effect_code=3954)
                    return s
                total_effects += build_xmas_deck(
                    _xmas_slide, slide_w, slide_h, merged_meta, prof,
                    preset_map, click_mode, items_per_click)

            elif did == "deck_festival_water_morph":
                def _fest_slide() -> Any:
                    s = _new_slide()
                    if enable_morph_transitions:
                        _enable_morph(s, duration=1.0, effect_code=3954)
                    return s
                total_effects += build_festival_deck(
                    _fest_slide, slide_w, slide_h, merged_meta, prof,
                    preset_map, click_mode, items_per_click)

            elif deck.get("morph_theme"):
                _trans_code = MORPH_THEMES[deck["morph_theme"]].get("transition_code", 3954)
                def _morph_slide() -> Any:
                    s = _new_slide()
                    if enable_morph_transitions:
                        _enable_morph(s, duration=1.0, effect_code=_trans_code)
                    return s
                total_effects += build_morph_theme_deck(
                    deck["morph_theme"], _morph_slide, slide_w, slide_h,
                    merged_meta, prof, preset_map, click_mode, items_per_click)

            elif did == "deck_iso_report_morph":
                # Morph thật ở mọi slide, kể cả bìa, đúng cơ chế video mẫu
                def _iso_slide() -> Any:
                    s = _new_slide()
                    if enable_morph_transitions:
                        _enable_morph(s, duration=1.0, effect_code=3954)
                    return s
                total_effects += build_iso_report(
                    _iso_slide, slide_w, slide_h, merged_meta, prof,
                    preset_map, click_mode, items_per_click)

            elif did == "deck_ceremonial_report":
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
                    s1, "!!edu_hero", "deck_measure_pro.jpg",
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
                    s4, "!!edu_hero", "deck_measure_pro.jpg",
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
                _add_picture_frame(s1, "!!her_art", "deck_heritage.jpg", slide_w * 0.04, slide_h * 0.07, slide_w * 0.92, slide_h * 0.86, border_rgb=theme["accent"], border_weight=2.0)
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
                _add_picture_frame(s1, "!!phil_art", "deck_philosophy.jpg", slide_w * 0.56, slide_h * 0.12, slide_w * 0.38, slide_h * 0.76, border_rgb=theme["accent"], border_weight=2.5)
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
                c_img = _add_picture_frame(s3, "!!phil_art", "deck_philosophy.jpg", slide_w * 0.08, slide_h * 0.28, 220, 220, border_rgb=theme["accent"], border_weight=3.5, shape_type=MSO_SHAPE_OVAL)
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
                    ff = _add_picture_frame(s4, f"FilmFrame_{f_i+1}", "deck_philosophy.jpg" if f_i % 2 == 0 else "deck_heritage.jpg", fx0 + f_i * (fw + fgap), slide_h * 0.65, fw, slide_h * 0.20, border_rgb=theme["accent"], border_weight=1.5, shape_type=MSO_SHAPE_RECTANGLE)
                    film_frames.append(ff)
                total_effects += _apply_plan_to_roles(s4, {"title": [q4], "badge": [film_strip], "cards": film_frames}, [{"role": "title", "preset_id": "ent_editorial_slide_fade"}, {"role": "badge", "preset_id": "ent_progress_bar_wipe"}, {"role": "cards", "preset_id": "ent_faded_zoom_soft", "stagger_delay": 0.1}], preset_map, click_mode=click_mode, items_per_click=items_per_click)

                total_effects += _build_closing_slide(_new_slide(), slide_w, slide_h, theme, "CẢM ƠN ĐÃ THEO DÕI!", "Ý nghĩa phương pháp luận: Kết hợp hài hòa giữa quy luật chung & đặc thù riêng", merged_meta["author"], 5, total_slides, preset_map)

            elif did == "deck_isometric_yearend":
                # Báo cáo cuối năm Isometric 3D Tech + Morph Tháp Dữ Liệu (g3x0_bBLzIU)
                s1 = _new_slide(False)
                _set_bg(s1, theme["bg"])
                _add_box(s1, "!!iso_header", 0.0, 0.0, slide_w, slide_h * 0.14, theme["accent"], shape_type=MSO_SHAPE_RECTANGLE)
                _add_picture_frame(s1, "!!iso_tower", "deck_isometric.jpg", slide_w * 0.56, slide_h * 0.20, slide_w * 0.38, slide_h * 0.68, border_rgb=theme["border"], border_weight=1.5)
                t1 = _add_textbox(s1, "IsoT1", slide_w * 0.06, slide_h * 0.26, slide_w * 0.46, slide_h * 0.24, merged_meta["deck_title"], 32, theme["title"], bold=True)
                s1_sub = _add_textbox(s1, "IsoS1", slide_w * 0.06, slide_h * 0.52, slide_w * 0.46, slide_h * 0.14, merged_meta["subtitle"], 14.5, theme["body"])
                s1_au = _add_textbox(s1, "IsoA1", slide_w * 0.06, slide_h * 0.74, slide_w * 0.46, slide_h * 0.08, merged_meta["author"], 12, theme["accent"], bold=True)
                total_effects += _apply_plan_to_roles(s1, {"title": [t1], "cards": [s1_sub, s1_au]}, [{"role": "title", "preset_id": "ent_editorial_slide_fade"}, {"role": "cards", "preset_id": "ent_slide_left_fade"}], preset_map, click_mode="auto_all")

                # Slide 2: Tháp 3D Isometric ở chính giữa + 4 thẻ chú thích 2×2 bao quanh!
                s2 = _new_slide()
                _set_bg(s2, theme["bg"])
                hdr2 = _add_box(s2, "!!iso_header", 0.0, 0.0, slide_w, slide_h * 0.12, theme["accent"], shape_type=MSO_SHAPE_RECTANGLE)
                _style_text(hdr2, "   01 · TOÀN CẢNH 4 MŨI NHỌN TỔNG KẾT NĂM", 18, theme["on_accent"], bold=True, align=1)
                _add_picture_frame(s2, "!!iso_tower", "deck_isometric.jpg", slide_w * 0.36, slide_h * 0.24, slide_w * 0.28, slide_h * 0.60, border_rgb=theme["accent"], border_weight=2.0)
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
                _add_picture_frame(s3, "!!iso_tower", "deck_isometric.jpg", slide_w * 0.62, slide_h * 0.20, slide_w * 0.33, slide_h * 0.68, border_rgb=theme["accent"], border_weight=2.0)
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

            elif did in (
                "deck_startup_pitch",
                "deck_bank_finance",
                "deck_rung_chuong_vang",
                "deck_vn_literature",
                "deck_history_timeline",
                "deck_product_launch",
                "deck_marketing_plan",
                "deck_environment_green",
                "deck_youth_union",
                "deck_personal_portfolio",
            ):
                total_effects += _generate_extra_deck(
                    did, _new_slide, slide_w, slide_h, theme, merged_meta,
                    total_slides, preset_map, click_mode, items_per_click, prof
                )

            else:
                # deck_creative_story_5 (5 Slide + Focus Ring Morph + 3-Slice Pill + Ảnh eco_architecture.jpg)
                total_effects += _build_cover_slide(
                    _new_slide(False), slide_w, slide_h, theme, merged_meta, preset_map, click_mode, items_per_click, with_focus_ring=True, profile=prof
                )
                # Slide 2: Focus Ring phóng to & chuyển sang trái bằng Morph + ảnh eco_architecture.jpg!
                s2 = _new_slide()
                _set_bg(s2, theme["bg"])
                _add_anchored_chrome(s2, slide_w, slide_h, theme, "01 · Ý TƯỞNG CỐT LÕI", 2, total_slides)
                ring2 = _add_picture_frame(
                    s2, "!!focus_ring", "deck_creative_story.jpg", slide_w * 0.06, slide_h * 0.20, 290, 290,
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
                "motion_profile": prof_id,
                "created_slides": created_indices,
                "slides_count": len(created_indices),
                "effects_added": total_effects,
                "message": f"Đã chèn trọn bộ {len(created_indices)} slide '{deck['name']}' (hiệu ứng: {prof['label']})!",
            }

        except PowerPointError:
            raise
        except pywintypes.com_error as exc:
            raise PowerPointError(f"Lỗi COM khi chèn bộ bài thuyết trình: {exc}") from exc


def _generate_extra_deck(
    did: str,
    _new_slide: Any,
    slide_w: float,
    slide_h: float,
    theme: Dict[str, int],
    meta: Dict[str, str],
    total_slides: int,
    preset_map: Dict[str, Dict[str, Any]],
    click_mode: str,
    items_per_click: int,
    prof: Dict[str, Any],
) -> int:
    """Sinh nội dung + hình ảnh + hiệu ứng riêng biệt cho 10 bộ bài mở rộng (#11 -> #20)."""
    fx = 0
    hero_map = {k: v["hero"] for k, v in DECK_DESIGN.items()}
    fx += _build_cover_slide(
        _new_slide(False), slide_w, slide_h, theme, meta, preset_map,
        click_mode, items_per_click, profile=prof, hero_image=hero_map.get(did)
    )

    if did == "deck_rung_chuong_vang":
        fx += _build_kpi_or_cards_slide(
            _new_slide(), slide_w, slide_h, theme, "THỂ LỆ CUỘC THI", "3 Quy Tắc Vàng Rung Chuông Vàng",
            [
                {"metric": "15s", "heading": "Thời gian Suy nghĩ", "body": "Mỗi câu hỏi có 15 giây suy nghĩ và giơ bảng đáp án."},
                {"metric": "A–D", "heading": "Chọn 1 Đáp án Đúng", "body": "Trả lời đúng được đi tiếp, sai tạm rời sàn thi đấu."},
                {"metric": "★", "heading": "Cứu trợ Đồng đội", "body": "Đội cứu trợ có thể đưa các bạn quay lại sàn đấu!"},
            ], 2, total_slides, preset_map, click_mode, items_per_click, profile=prof
        )
        for q_idx in range(1, 4):
            fx += _build_grid_2x2_slide(
                _new_slide(), slide_w, slide_h, theme, f"CÂU HỎI SỐ 0{q_idx}",
                f"Câu {q_idx}: Nhập nội dung câu hỏi trắc nghiệm tại đây?",
                [
                    {"metric": "A", "heading": "Phương án A", "body": "Nhập nội dung đáp án A..."},
                    {"metric": "B", "heading": "Phương án B", "body": "Nhập nội dung đáp án B..."},
                    {"metric": "C", "heading": "Phương án C (Đúng ★)", "body": "Nhập nội dung đáp án chính xác..."},
                    {"metric": "D", "heading": "Phương án D", "body": "Nhập nội dung đáp án D..."},
                ], q_idx + 2, total_slides, preset_map, click_mode, items_per_click, profile=prof
            )
        fx += _build_closing_slide(
            _new_slide(), slide_w, slide_h, theme, "CHÚC MỪNG NGƯỜI CHIẾN THẮNG!",
            "Cảm ơn tất cả các bạn đã tham gia nhiệt tình!", meta["author"], 6, total_slides, preset_map
        )
        return fx

    if did == "deck_personal_portfolio":
        fx += _build_wheel_member_slide(
            _new_slide(), slide_w, slide_h, theme, 30.0,
            {
                "num": "CV", "role_short": "CREATIVE", "name": "Nguyễn Minh Anh",
                "role": "Senior Visual Designer & Slide Strategist",
                "bio": "5+ năm kinh nghiệm thiết kế bài thuyết trình doanh nghiệp, Pitch Deck gọi vốn và Motion Graphics PowerPoint.",
                "skills": [("PowerPoint Morph & Motion", 96), ("Thiết kế UI & Đồ họa", 91)],
            }, 2, total_slides, preset_map, click_mode, items_per_click
        )
        fx += _build_pill_3slice_slide(
            _new_slide(), slide_w, slide_h, theme, "DỰ ÁN TIÊU BIỂU", "3 Dự Án Nổi Bật Đã Thực Hiện",
            [
                {"num": "01", "title": "Pitch Deck FinTech", "body": "Giúp Startup gọi vốn thành công vòng Seed 1.5 triệu USD."},
                {"num": "02", "title": "Báo cáo Thường niên", "body": "Hệ thống 40 slide trực quan cho Tập đoàn Tài chính."},
                {"num": "03", "title": "Bài giảng E-Learning", "body": "Bộ học liệu tương tác đạt giải Nhất cấp Thành phố."},
            ], 3, total_slides, preset_map, click_mode, items_per_click
        )
        fx += _build_grid_2x2_slide(
            _new_slide(), slide_w, slide_h, theme, "THẾ MẠNH & GIẢI THƯỞNG", "4 Giá Trị Tôi Mang Lại",
            [
                {"metric": "01", "heading": "Tư duy Hệ thống", "body": "Cấu trúc thông điệp mạch lạc, dễ theo dõi."},
                {"metric": "02", "heading": "Chuyển động Tinh tế", "body": "Morph & Animation mượt như video chuyên nghiệp."},
                {"metric": "03", "heading": "Tốc độ Bàn giao", "body": "Quy trình chuẩn hóa, đúng tiến độ 100%."},
                {"metric": "04", "heading": "Dễ dàng Chỉnh sửa", "body": "Tệp gốc gọn gàng, mọi người đều sửa được."},
            ], 4, total_slides, preset_map, click_mode, items_per_click, profile=prof
        )
        fx += _build_closing_slide(
            _new_slide(), slide_w, slide_h, theme, "HÃY KẾT NỐI CÙNG TÔI!",
            "Sẵn sàng đồng hành trong dự án tiếp theo của bạn", meta["author"], 5, total_slides, preset_map
        )
        return fx

    # 8 bộ bài 6-slide chuẩn với nội dung chuyên sâu theo từng lĩnh vực
    specs: Dict[str, Dict[str, Any]] = {
        "deck_startup_pitch": {
            "s2_cmp": ("01 · VẤN ĐỀ & GIẢI PHÁP", "Bài Toán Thị Trường vs Giải Pháp Của Chúng Tôi",
                       {"metric": "VẤN ĐỀ HIỆN TẠI", "heading": "Điểm nghẽn của SME", "body": "• Tốn 15 giờ/tuần xử lý thủ công\n• Chi phí vận hành cao & nhiều sai sót\n• Thiếu công cụ phân tích thời gian thực"},
                       {"metric": "GIẢI PHÁP ĐỘT PHÁ", "heading": "Tự động hóa 1 Chạm", "body": "• Cắt giảm 80% thời gian thao tác\n• AI cảnh báo & đề xuất hành động ngay\n• Chi phí chỉ bằng 1/5 nhân sự truyền thống"}),
            "s3_kpi": ("02 · TĂNG TRƯỞNG", "Kết Quả Đạt Được (Traction)", [
                {"metric": "12.5K", "heading": "Người dùng Hoạt động", "body": "Tăng trưởng tự nhiên 35% mỗi tháng (MoM)."},
                {"metric": "$48K", "heading": "Doanh thu Định kỳ (MRR)", "body": "Tỷ lệ khách hàng trả phí duy trì đạt 94%."},
                {"metric": "4.2x", "heading": "LTV / CAC", "body": "Hiệu quả thu hút khách hàng vượt chuẩn ngành."},
            ]),
            "s4_grid": ("03 · LỢI THẾ", "4 Lợi Thế Cạnh Tranh Bền Vững", [
                {"metric": "01", "heading": "Công nghệ Lõi Riêng", "body": "Tích hợp trực tiếp vào công cụ văn phòng sẵn có."},
                {"metric": "02", "heading": "Triển khai 5 Phút", "body": "Không cần đội IT, người dùng cài đặt 1 chạm."},
                {"metric": "03", "heading": "Bản địa hóa 100%", "body": "Thiết kế riêng cho quy trình doanh nghiệp Việt."},
                {"metric": "04", "heading": "Đội ngũ Giàu Kinh nghiệm", "body": "Từng xây dựng sản phẩm quy mô hàng triệu user."},
            ]),
            "s5_step": ("LỘ TRÌNH MỞ RỘNG 4 GIAI ĐOẠN", [
                {"num": "Q1", "title": "Hoàn thiện V1", "desc": "Chạm mốc 20.000 người dùng tại Việt Nam"},
                {"num": "Q2", "title": "Gói Doanh nghiệp", "desc": "Ra mắt tính năng đồng bộ nhóm & phân quyền"},
                {"num": "Q3", "title": "Mở rộng Đông Nam Á", "desc": "Bản địa hóa Thái Lan & Indonesia"},
                {"num": "Q4", "title": "Vòng Series A", "desc": "Mục tiêu ARR đạt 2 triệu USD"},
            ]),
            "close": ("CÙNG KIẾN TẠO TƯƠNG LAI!", "Kêu gọi đầu tư vòng Seed · Rất mong trao đổi chi tiết cùng Quý Nhà đầu tư"),
        },
        "deck_bank_finance": {
            "s2_cmp": ("01 · ĐỐI CHIẾU", "Chỉ Tiêu Tài Chính Năm Trước vs Năm Nay",
                       {"metric": "NĂM 2025", "heading": "Nền tảng Ổn định", "body": "• Tổng tài sản: 820 Nghìn tỷ\n• Tỷ lệ CASA: 34.5%\n• Giao dịch trên kênh số: 91%"},
                       {"metric": "NĂM 2026", "heading": "Bứt phá Dẫn đầu", "body": "• Tổng tài sản: 985 Nghìn tỷ (+20%)\n• Tỷ lệ CASA: 39.2% (+4.7%)\n• Giao dịch trên kênh số: 96.8%"}),
            "s3_kpi": ("02 · CHỈ SỐ AN TOÀN", "3 Chỉ Số Sinh Lời & An Toàn Vượt Trội", [
                {"metric": "22.4%", "heading": "Tỷ suất ROE", "body": "Thuộc nhóm dẫn đầu toàn hệ thống ngân hàng."},
                {"metric": "4.85%", "heading": "Biên lãi thuần (NIM)", "body": "Tối ưu chi phí vốn nhờ tăng trưởng CASA."},
                {"metric": "1.12%", "heading": "Tỷ lệ Nợ xấu (NPL)", "body": "Kiểm soát rủi ro chặt chẽ, bao phủ nợ xấu 145%."},
            ]),
            "s4_grid": ("03 · ĐỘNG LỰC", "4 Trụ Cột Chuyển Đổi Ngân Hàng Số", [
                {"metric": "01", "heading": "Siêu ứng dụng Di động", "body": "Phục vụ hơn 15 triệu khách hàng cá nhân."},
                {"metric": "02", "heading": "Tín dụng Doanh nghiệp SME", "body": "Phê duyệt hạn mức tự động trong 2 giờ."},
                {"metric": "03", "heading": "Quản trị Dữ liệu AI", "body": "Cá nhân hóa sản phẩm tài chính theo nhu cầu."},
                {"metric": "04", "heading": "Tài chính Xanh (ESG)", "body": "Ưu đãi lãi suất cho dự án năng lượng sạch."},
            ]),
            "s5_step": ("CHIẾN LƯỢC TĂNG TRƯỞNG 4 QUÝ", [
                {"num": "Q1", "title": "Tăng tốc CASA", "desc": "Mở rộng hệ sinh thái thanh toán không tiền mặt"},
                {"num": "Q2", "title": "Đẩy mạnh Bán lẻ", "desc": "Ra mắt gói vay tiêu dùng & thẻ tín dụng mới"},
                {"num": "Q3", "title": "Tối ưu CIR", "desc": "Tự động hóa vận hành giảm tỷ lệ chi phí/thu nhập"},
                {"num": "Q4", "title": "Về đích Kế hoạch", "desc": "Hoàn thành vượt mức lợi nhuận trước thuế"},
            ]),
            "close": ("TRÂN TRỌNG CẢM ƠN!", "Vững bước Dẫn đầu — Kiến tạo Giá trị Tài chính Bền vững"),
        },
        "deck_vn_literature": {
            "s2_cmp": ("01 · GIÁ TRỊ TÁC PHẨM", "Giá Trị Nội Dung vs Giá Trị Nghệ Thuật",
                       {"metric": "GIÁ TRỊ NỘI DUNG", "heading": "Chiều sâu Tư tưởng", "body": "• Khắc họa chân thực bức tranh thời đại\n• Đề cao vẻ đẹp tâm hồn & khát vọng con người\n• Giàu tinh thần nhân đạo sâu sắc"},
                       {"metric": "GIÁ TRỊ NGHỆ THUẬT", "heading": "Bút pháp Độc đáo", "body": "• Ngôn ngữ giàu nhạc điệu và hình ảnh\n• Kết hợp hài hòa giữa hiện thực & lãng mạn\n• Cấu tứ chặt chẽ, dư âm sâu lắng"}),
            "s3_kpi": ("02 · TÁC GIẢ & HOÀN CẢNH", "3 Dấu Ấn Quan Trọng Trước Khi Đọc Hiểu", [
                {"metric": "01", "heading": "Chân dung Tác giả", "body": "Phong cách sáng tác tiêu biểu và vị trí trên văn đàn."},
                {"metric": "02", "heading": "Hoàn cảnh Ra đời", "body": "Bối cảnh lịch sử – xã hội khơi nguồn cảm hứng sáng tác."},
                {"metric": "03", "heading": "Ý nghĩa Nhan đề", "body": "Gợi mở chủ đề trung tâm và mạch cảm xúc toàn bài."},
            ]),
            "s4_grid": ("03 · HÌNH TƯỢNG", "4 Hình Ảnh & Chi Tiết Đắt Giá", [
                {"metric": "I", "heading": "Không gian Nghệ thuật", "body": "Khung cảnh gợi cảm xúc chủ đạo ngay từ mở đầu."},
                {"metric": "II", "heading": "Nhân vật Trung tâm", "body": "Vẻ đẹp phẩm chất, lý tưởng và diễn biến nội tâm."},
                {"metric": "III", "heading": "Biện pháp Tu từ", "body": "Ẩn dụ, nhân hóa, tương phản tạo sức gợi lớn."},
                {"metric": "IV", "heading": "Âm hưởng Kết đọng", "body": "Thông điệp nhân văn vượt thời gian gửi tới bạn đọc."},
            ]),
            "s5_step": ("BỐ CỤC PHÂN TÍCH 4 PHẦN", [
                {"num": "P1", "title": "Mở bài & Giới thiệu", "desc": "Khái quát tác giả, tác phẩm & vấn đề nghị luận"},
                {"num": "P2", "title": "Phân tích Chi tiết", "desc": "Bám sát dẫn chứng, bình giảng từ ngữ đặc sắc"},
                {"num": "P3", "title": "Đánh giá Nghệ thuật", "desc": "Chỉ ra nét tài hoa và đóng góp của nhà văn"},
                {"num": "P4", "title": "Liên hệ & Mở rộng", "desc": "Kết nối cảm xúc và thông điệp với hôm nay"},
            ]),
            "close": ("CẢM ƠN THẦY CÔ & CÁC BẠN!", "Văn học là nhân học — Lưu giữ vẻ đẹp ngôn từ Việt Nam"),
        },
        "deck_history_timeline": {
            "s2_cmp": ("01 · BƯỚC NGOẶT", "Tương Quan Trước & Sau Sự Kiện Lịch Sử",
                       {"metric": "TRƯỚC SỰ KIỆN", "heading": "Bối cảnh Thử thách", "body": "• Nhiều khó khăn chồng chất về kinh tế – xã hội\n• Yêu cầu cấp bách phải đổi mới đường lối\n• Lòng dân sục sôi khát vọng độc lập"},
                       {"metric": "SAU SỰ KIỆN", "heading": "Mở ra Kỷ nguyên Mới", "body": "• Khẳng định chủ quyền và vị thế dân tộc\n• Tạo nền tảng vững chắc cho công cuộc kiến thiết\n• Để lại bài học kinh nghiệm vô giá"}),
            "s3_kpi": ("02 · BỐI CẢNH", "3 Nguyên Nhân Dẫn Đến Thắng Lợi", [
                {"metric": "01", "heading": "Đường lối Đúng đắn", "body": "Chớp thời cơ lịch sử với chiến lược linh hoạt, sáng tạo."},
                {"metric": "02", "heading": "Sức mạnh Đại đoàn kết", "body": "Sự đồng lòng của toàn dân tộc vượt qua mọi gian khó."},
                {"metric": "03", "heading": "Bối cảnh Quốc tế", "body": "Tranh thủ sự ủng hộ của bạn bè yêu chuộng hòa bình."},
            ]),
            "s4_grid": ("03 · Ý NGHĨA", "4 Ý Nghĩa Lịch Sử & Bài Học Thời Đại", [
                {"metric": "01", "heading": "Khẳng định Bản lĩnh", "body": "Chứng minh ý chí kiên cường không khuất phục."},
                {"metric": "02", "heading": "Bước ngoặt Dân tộc", "body": "Thay đổi căn bản vận mệnh đất nước."},
                {"metric": "03", "heading": "Tầm vóc Thời đại", "body": "Cổ vũ mạnh mẽ phong trào tiến bộ thế giới."},
                {"metric": "04", "heading": "Bài học Hôm nay", "body": "Phát huy tinh thần tự lực, sáng tạo trong xây dựng đất nước."},
            ]),
            "s5_step": ("4 CỘT MỐC DIỄN BIẾN QUYẾT ĐỊNH", [
                {"num": "M1", "title": "Chuẩn bị Lực lượng", "desc": "Xây dựng căn cứ địa và tập hợp quần chúng"},
                {"num": "M2", "title": "Thời cơ Chín muồi", "desc": "Phát động cao trào hành động rộng khắp"},
                {"num": "M3", "title": "Tiến công Quyết định", "desc": "Giành thắng lợi tại các địa bàn chiến lược"},
                {"num": "M4", "title": "Thắng lợi Trọn vẹn", "desc": "Mở ra trang sử mới vẻ vang của dân tộc"},
            ]),
            "close": ("GHI NHỚ LỊCH SỬ — VỮNG BƯỚC TƯƠNG LAI!", "Trân trọng cảm ơn Quý Thầy Cô và các bạn đã lắng nghe"),
        },
        "deck_product_launch": {
            "s2_cmp": ("01 · NÂNG CẤP", "Thế Hệ Cũ vs Thế Hệ Mới 2026",
                       {"metric": "THẾ HỆ TRƯỚC", "heading": "Phiên bản Tiền nhiệm", "body": "• Tốc độ xử lý tiêu chuẩn\n• Thời lượng pin 10 giờ\n• Thiết kế khung truyền thống"},
                       {"metric": "THẾ HỆ MỚI 2026", "heading": "Bước Nhảy Vọt Hiệu Năng", "body": "• Nhanh hơn 2.4x nhờ chip thế hệ mới\n• Thời lượng pin lên tới 18 giờ\n• Siêu mỏng nhẹ, tích hợp AI thông minh"}),
            "s3_kpi": ("02 · ĐỘT PHÁ", "3 Thông Số Gây Ấn Tượng Mạnh Nhất", [
                {"metric": "2.4x", "heading": "Hiệu năng Xử lý", "body": "Mượt mà mọi tác vụ nặng & đồ họa chuyên sâu."},
                {"metric": "18 Giờ", "heading": "Thời lượng Pin", "body": "Đồng hành trọn vẹn cả ngày dài làm việc."},
                {"metric": "380g", "heading": "Siêu Nhẹ & Bền bỉ", "body": "Chất liệu hợp kim cao cấp thân thiện môi trường."},
            ]),
            "s4_grid": ("03 · TÍNH NĂNG", "4 Trải Nghiệm Thông Minh Độc Quyền", [
                {"metric": "01", "heading": "Trợ lý AI Tích hợp", "body": "Tóm tắt, sáng tạo và hỗ trợ công việc tức thì."},
                {"metric": "02", "heading": "Màn hình Sắc nét", "body": "Độ phủ màu chuẩn điện ảnh, bảo vệ mắt tối ưu."},
                {"metric": "03", "heading": "Kết nối Liền mạch", "body": "Đồng bộ tức thời giữa điện thoại & máy tính."},
                {"metric": "04", "heading": "Bảo mật Phần cứng", "body": "Mã hóa dữ liệu đa lớp an toàn tuyệt đối."},
            ]),
            "s5_step": ("LỘ TRÌNH MỞ BÁN & ƯU ĐÃI", [
                {"num": "B1", "title": "Đặt trước Online", "desc": "Nhận ngay bộ quà tặng trị giá 2.000.000đ"},
                {"num": "B2", "title": "Trải nghiệm Cửa hàng", "desc": "Dùng thử trực tiếp tại 50 showroom toàn quốc"},
                {"num": "B3", "title": "Giao hàng Đợt 1", "desc": "Ưu tiên giao sớm cho khách đặt trước"},
                {"num": "B4", "title": "Bảo hành VIP", "desc": "1 đổi 1 trong 30 ngày & hỗ trợ 24/7"},
            ]),
            "close": ("TRẢI NGHIỆM TƯƠNG LAI NGAY HÔM NAY!", "Quét mã QR hoặc truy cập website để đặt trước với ưu đãi độc quyền"),
        },
        "deck_marketing_plan": {
            "s2_cmp": ("01 · NGÂN SÁCH & ROI", "Phân Bổ Ngân Sách vs Dự Báo Hiệu Quả",
                       {"metric": "NGÂN SÁCH ĐẦU TƯ", "heading": "Cơ cấu Chi phí", "body": "• Digital Ads (Facebook/TikTok): 50%\n• KOL / KOC & Content Video: 30%\n• Sự kiện & Kích hoạt thương hiệu: 20%"},
                       {"metric": "DỰ BÁO HIỆU QUẢ", "heading": "Mục tiêu Chuyển đổi", "body": "• Tổng lượt tiếp cận: 5.000.000+\n• Khách hàng tiềm năng (Leads): 25.000\n• Tỷ suất hoàn vốn (ROAS): 4.5x"}),
            "s3_kpi": ("02 · MỤC TIÊU KPI", "3 Chỉ Số Thành Công Của Chiến Dịch", [
                {"metric": "5M+", "heading": "Lượt Tiếp cận", "body": "Phủ sóng nhận diện thương hiệu trên 4 nền tảng."},
                {"metric": "25K", "heading": "Khách hàng Tiềm năng", "body": "Tối ưu chi phí mỗi Lead giảm 22% so với Q3."},
                {"metric": "4.5x", "heading": "Hiệu suất ROAS", "body": "Tạo doanh thu trực tiếp ngay trong 4 tuần chạy."},
            ]),
            "s4_grid": ("03 · ĐA KÊNH", "4 Kênh Truyền Thông Chủ Lực", [
                {"metric": "01", "heading": "Video Ngắn (TikTok/Reels)", "body": "Nội dung bắt trend thu hút tệp khách 18–35 tuổi."},
                {"metric": "02", "heading": "Quảng cáo Chuyển đổi", "body": "Nhắm mục tiêu chính xác & bám đuổi thông minh."},
                {"metric": "03", "heading": "Cộng đồng & KOC", "body": "Đánh giá chân thực tăng niềm tin mua hàng."},
                {"metric": "04", "heading": "Email & Zalo OA", "body": "Chăm sóc tự động & kích thích mua lại."},
            ]),
            "s5_step": ("LỘ TRÌNH TRIỂN KHAI 4 TUẦN", [
                {"num": "W1", "title": "Teasing Khởi động", "desc": "Tung video nhá hàng & thu hút quan tâm"},
                {"num": "W2", "title": "Bùng nổ Ra mắt", "desc": "Phủ sóng đồng loạt KOL + Livestream"},
                {"num": "W3", "title": "Tối ưu Chuyển đổi", "desc": "Retargeting khách quan tâm & tung ưu đãi"},
                {"num": "W4", "title": "Tổng kết & Duy trì", "desc": "Đo lường ROI & chăm sóc khách hàng mới"},
            ]),
            "close": ("SẴN SÀNG BÙNG NỔ CHIẾN DỊCH!", "Cảm ơn Ban Lãnh đạo đã lắng nghe — Chốt kế hoạch & triển khai ngay!"),
        },
        "deck_environment_green": {
            "s2_cmp": ("01 · TÁC ĐỘNG", "Mô Hình Truyền Thống vs Kinh Tế Tuần Hoàn Xanh",
                       {"metric": "MÔ HÌNH CŨ", "heading": "Khai thác — Thải bỏ", "body": "• Phát thải khí nhà kính ngày càng tăng\n• Lãng phí tài nguyên & rác thải nhựa\n• Chi phí xử lý ô nhiễm lớn"},
                       {"metric": "KINH TẾ XANH", "heading": "Tái tạo — Bền vững", "body": "• Giảm 45% lượng khí thải CO₂\n• Tái chế & kéo dài vòng đời vật liệu\n• Tiết kiệm năng lượng dài hạn"}),
            "s3_kpi": ("02 · THỰC TRẠNG", "3 Con Số Cần Hành Động Ngay Hôm Nay", [
                {"metric": "+1.5°C", "heading": "Ngưỡng Cảnh báo", "body": "Nhiệt độ toàn cầu tăng nhanh đe dọa hệ sinh thái."},
                {"metric": "8 Triệu", "heading": "Tấn Rác thải Nhựa", "body": "Đổ ra đại dương mỗi năm nếu không thay đổi thói quen."},
                {"metric": "70%", "heading": "Tiềm năng Tái tạo", "body": "Có thể thay thế bằng điện mặt trời & điện gió."},
            ]),
            "s4_grid": ("03 · HÀNH ĐỘNG", "4 Hành Động Xanh Bắt Đầu Từ Hôm Nay", [
                {"metric": "01", "heading": "Giảm Nhựa Dùng 1 Lần", "body": "Ưu tiên bình cá nhân, túi vải & bao bì sinh học."},
                {"metric": "02", "heading": "Tiết kiệm Điện – Nước", "body": "Tắt thiết bị khi không dùng & tận dụng ánh sáng tự nhiên."},
                {"metric": "03", "heading": "Phân loại Rác Tại nguồn", "body": "Tách rác hữu cơ và rác tái chế ngay tại nhà."},
                {"metric": "04", "heading": "Trồng Thêm Cây Xanh", "body": "Mỗi cây xanh hấp thụ ~22kg CO₂ mỗi năm."},
            ]),
            "s5_step": ("4 BƯỚC XÂY DỰNG CỘNG ĐỒNG XANH", [
                {"num": "B1", "title": "Nâng cao Nhận thức", "desc": "Truyền thông lối sống xanh trong trường học & cơ quan"},
                {"num": "B2", "title": "Thay đổi Thói quen", "desc": "Thực hành 3R (Giảm thiểu – Tái sử dụng – Tái chế)"},
                {"num": "B3", "title": "Ứng dụng Công nghệ", "desc": "Dùng năng lượng sạch & thiết bị tiết kiệm điện"},
                {"num": "B4", "title": "Lan tỏa Cộng đồng", "desc": "Nhân rộng mô hình xanh tới mọi gia đình"},
            ]),
            "close": ("VÌ MỘT HÀNH TINH XANH!", "Mỗi hành động nhỏ hôm nay tạo nên tương lai bền vững cho ngày mai"),
        },
        "deck_youth_union": {
            "s2_cmp": ("01 · ĐÁNH GIÁ NHIỆM KỲ", "Kết Quả Đạt Được vs Mục Tiêu Nhiệm Kỳ Mới",
                       {"metric": "NHIỆM KỲ QUA", "heading": "Dấu ấn Tự hào", "body": "• 100% đoàn viên hoàn thành tốt nhiệm vụ\n• Tổ chức 12 hoạt động tình nguyện cộng đồng\n• Giới thiệu 08 đoàn viên ưu tú kết nạp Đảng"},
                       {"metric": "NHIỆM KỲ MỚI", "heading": "Đột phá & Sáng tạo", "body": "• Đẩy mạnh chuyển đổi số trong sinh hoạt Chi đoàn\n• Xây dựng 03 công trình thanh niên tiêu biểu\n• 100% đoàn viên tích cực rèn luyện kỹ năng số"}),
            "s3_kpi": ("02 · THÀNH TÍCH", "3 Con Số Tiêu Biểu Nhiệm Kỳ Qua", [
                {"metric": "100%", "heading": "Đoàn viên Xếp loại Tốt", "body": "Nêu cao tinh thần xung kích, gương mẫu."},
                {"metric": "12+", "heading": "Hoạt động Tình nguyện", "body": "Thu hút đông đảo thanh niên tham gia vì cộng đồng."},
                {"metric": "08", "heading": "Đoàn viên Ưu tú", "body": "Được bồi dưỡng và giới thiệu phát triển Đảng."},
            ]),
            "s4_grid": ("03 · PHONG TRÀO", "4 Phong Trào Thanh Niên Trọng Tâm", [
                {"metric": "01", "heading": "Thanh niên Tình nguyện", "body": "Chung tay vì cộng đồng và an sinh xã hội."},
                {"metric": "02", "heading": "Tuổi trẻ Sáng tạo", "body": "Nghiên cứu khoa học, sáng kiến cải tiến công việc."},
                {"metric": "03", "heading": "Xung kích Chuyển đổi số", "body": "Tiên phong ứng dụng công nghệ mới trong học tập."},
                {"metric": "04", "heading": "Đồng hành Rèn luyện", "body": "Thể thao, văn nghệ và phát triển kỹ năng mềm."},
            ]),
            "s5_step": ("CHƯƠNG TRÌNH HÀNH ĐỘNG 4 QUÝ", [
                {"num": "Q1", "title": "Tháng Thanh niên", "desc": "Phát động công trình thanh niên chào mừng 26/3"},
                {"num": "Q2", "title": "Chiến dịch Mùa hè Xanh", "desc": "Hoạt động tình nguyện và hỗ trợ cộng đồng"},
                {"num": "Q3", "title": "Học tập & Sáng tạo", "desc": "Tọa đàm kỹ năng số và sáng kiến trẻ"},
                {"num": "Q4", "title": "Tổng kết & Biểu dương", "desc": "Đánh giá thi đua và khen thưởng cá nhân xuất sắc"},
            ]),
            "close": ("CHÚC ĐẠI HỘI THÀNH CÔNG RỰC RỠ!", "Tuổi trẻ Tiên phong — Bản lĩnh — Đoàn kết — Sáng tạo — Phát triển"),
        },
    }

    sp = specs[did]
    fx += _build_compare_slide(
        _new_slide(), slide_w, slide_h, theme, sp["s2_cmp"][0], sp["s2_cmp"][1],
        sp["s2_cmp"][2], sp["s2_cmp"][3], 2, total_slides, preset_map, click_mode, items_per_click, profile=prof
    )
    fx += _build_kpi_or_cards_slide(
        _new_slide(), slide_w, slide_h, theme, sp["s3_kpi"][0], sp["s3_kpi"][1],
        sp["s3_kpi"][2], 3, total_slides, preset_map, click_mode, items_per_click, profile=prof
    )
    fx += _build_grid_2x2_slide(
        _new_slide(), slide_w, slide_h, theme, sp["s4_grid"][0], sp["s4_grid"][1],
        sp["s4_grid"][2], 4, total_slides, preset_map, click_mode, items_per_click, profile=prof
    )
    fx += _build_agenda_or_stepped_slide(
        _new_slide(), slide_w, slide_h, theme, sp["s5_step"][0], sp["s5_step"][1],
        True, 5, total_slides, preset_map, click_mode, items_per_click, profile=prof
    )
    fx += _build_closing_slide(
        _new_slide(), slide_w, slide_h, theme, sp["close"][0], sp["close"][1],
        meta["author"], 6, total_slides, preset_map
    )
    return fx
