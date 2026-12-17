from __future__ import annotations

import uuid
from typing import Any, Dict, List, Optional

import pywintypes

from backend.engine.animation_engine import apply_animation_layers_to_shape
from backend.engine.morph_engine import MORPH_MODE_CODES
from backend.engine.ppt_connector import (
    MSO_TRUE,
    PowerPointError,
    com_session,
    get_active_powerpoint,
)
from backend.preset_store import get_resource_base_dir

# PowerPoint AutoShape constants
MSO_SHAPE_RECTANGLE = 1
MSO_SHAPE_ROUNDED_RECTANGLE = 5
MSO_SHAPE_OVAL = 9
MSO_TEXT_ORIENTATION_HORIZONTAL = 1
PP_LAYOUT_BLANK = 12


def _rgb(r: int, g: int, b: int) -> int:
    """Chuyển RGB (0-255) sang mã màu BGR integer của Office COM."""
    return (b << 16) | (g << 8) | r


# 6 bảng màu thiết kế chuẩn phong cách 9Slide
THEMES: Dict[str, Dict[str, int]] = {
    "modern_dark": {
        "bg": _rgb(11, 17, 32),         # Deep Navy Slate
        "card": _rgb(23, 33, 54),       # Elevated Card
        "card_alt": _rgb(30, 41, 66),
        "accent": _rgb(56, 189, 248),   # Cyan Neon
        "accent2": _rgb(129, 140, 248), # Indigo Glow
        "title": _rgb(248, 250, 252),
        "body": _rgb(203, 213, 225),
        "border": _rgb(51, 65, 85),
        "on_accent": _rgb(11, 17, 32),
    },
    "clean_light": {
        "bg": _rgb(248, 250, 252),
        "card": _rgb(255, 255, 255),
        "card_alt": _rgb(241, 245, 249),
        "accent": _rgb(37, 99, 235),    # Royal Blue
        "accent2": _rgb(14, 165, 233),  # Sky Blue
        "title": _rgb(15, 23, 42),
        "body": _rgb(71, 85, 105),
        "border": _rgb(203, 213, 225),
        "on_accent": _rgb(255, 255, 255),
    },
    "editorial_warm": {
        "bg": _rgb(252, 249, 243),      # Warm Cream
        "card": _rgb(255, 255, 255),
        "card_alt": _rgb(247, 241, 230),
        "accent": _rgb(234, 88, 12),    # Terracotta Orange
        "accent2": _rgb(217, 119, 6),   # Amber Gold
        "title": _rgb(28, 25, 23),
        "body": _rgb(87, 83, 78),
        "border": _rgb(214, 211, 209),
        "on_accent": _rgb(255, 255, 255),
    },
    "purple_mbti": {
        "bg": _rgb(30, 17, 54),         # Deep Royal Purple (9Slide Tâm lý học)
        "card": _rgb(47, 29, 82),
        "card_alt": _rgb(60, 38, 102),
        "accent": _rgb(250, 204, 21),   # Bright Yellow Highlight
        "accent2": _rgb(192, 132, 252), # Soft Violet
        "title": _rgb(255, 255, 255),
        "body": _rgb(221, 214, 254),
        "border": _rgb(91, 61, 145),
        "on_accent": _rgb(30, 17, 54),
    },
    "eco_green": {
        "bg": _rgb(246, 251, 247),      # Clean Eco White (9Slide Kiến trúc xanh)
        "card": _rgb(255, 255, 255),
        "card_alt": _rgb(232, 245, 235),
        "accent": _rgb(16, 185, 129),   # Emerald Green
        "accent2": _rgb(5, 150, 105),   # Deep Green
        "title": _rgb(17, 24, 39),
        "body": _rgb(75, 85, 99),
        "border": _rgb(187, 247, 208),
        "on_accent": _rgb(255, 255, 255),
    },
    "crimson_drama": {
        "bg": _rgb(36, 11, 19),         # Deep Maroon (9Slide Ô nhiễm / Kể chuyện)
        "card": _rgb(58, 19, 31),
        "card_alt": _rgb(76, 26, 42),
        "accent": _rgb(245, 158, 11),   # Gold Highlight
        "accent2": _rgb(244, 63, 94),   # Rose Accent
        "title": _rgb(255, 251, 235),
        "body": _rgb(253, 230, 138),
        "border": _rgb(112, 41, 63),
        "on_accent": _rgb(36, 11, 19),
    },
    "ceremonial_red": {
        "bg": _rgb(127, 29, 29),        # Đỏ cờ trang trọng (Bí Kíp Slide Hội Nghị / Đại Hội)
        "card": _rgb(153, 27, 27),
        "card_alt": _rgb(185, 28, 28),
        "accent": _rgb(250, 204, 21),   # Vàng sao kim
        "accent2": _rgb(254, 240, 138), # Vàng nhạt sang trọng
        "title": _rgb(255, 255, 255),
        "body": _rgb(254, 243, 199),
        "border": _rgb(217, 119, 6),
        "on_accent": _rgb(127, 29, 29),
    },
}


# 10 Mẫu Slide hoàn chỉnh chuẩn phong cách 9Slide — chèn trực tiếp vào Slide trắng đang mở!
SLIDE_TEMPLATES: List[Dict[str, Any]] = [
    {
        "id": "tpl_editorial_kpi",
        "name": "Thẻ Số liệu KPI & Tiêu đề Editorial",
        "category": "cards",
        "inspiration": "9Slide Kinh tế / Startup / Marketing",
        "description": "Khung nhãn mở đầu + Tiêu đề lớn + Thanh kẻ màu quét ngang + 3 thẻ KPI có thanh màu đỉnh, sẵn khung văn bản để sửa số liệu.",
        "layout": "kpi_cards",
        "theme": "modern_dark",
        "slide_count": 1,
        "effects_plan": [
            {"role": "badge", "preset_id": "ent_drop_from_top", "trigger": "on_click", "delay": 0.0},
            {"role": "title", "preset_id": "ent_editorial_slide_fade", "trigger": "with_previous", "delay": 0.1},
            {"role": "divider", "preset_id": "ent_clean_wipe_reveal", "trigger": "with_previous", "delay": 0.25},
            {"role": "cards", "preset_id": "ent_stagger_cascade", "trigger": "with_previous", "delay": 0.35, "stagger_delay": 0.14},
            {"role": "accent_bars", "preset_id": "ent_progress_bar_wipe", "trigger": "with_previous", "delay": 0.55, "stagger_delay": 0.14},
            {"role": "highlight_card", "preset_id": "emp_kpi_pulse", "trigger": "after_previous", "delay": 0.15},
        ],
        "default_content": {
            "badge": "BÁO CÁO TĂNG TRƯỞNG",
            "title": "Kết quả Nổi bật Quý 4",
            "subtitle": "Nhấp trực tiếp vào từng khung chữ bên dưới để sửa nội dung và kéo đổi kích thước",
            "items": [
                {"metric": "+142%", "heading": "Doanh thu", "body": "Tăng trưởng vượt kế hoạch nhờ mở rộng kênh mới."},
                {"metric": "98.4%", "heading": "Hài lòng", "body": "Điểm đánh giá dịch vụ trung bình từ khách hàng."},
                {"metric": "3.2x", "heading": "Hiệu suất", "body": "Tốc độ xử lý tự động hóa tăng gấp 3 lần."},
            ],
        },
    },
    {
        "id": "tpl_9slide_2x2_glass",
        "name": "Lưới 2×2 Thẻ Biểu tượng (4 Lợi thế)",
        "category": "cards",
        "inspiration": "9Slide PowerPoint 365 Nhanh - Gọn - Đẹp",
        "description": "Bố cục 4 khung thẻ 2×2 kèm vòng tròn đánh số nổi bật bên trái từng thẻ, hiệu ứng trượt đối xứng 2 bên cực mượt.",
        "layout": "grid_2x2",
        "theme": "modern_dark",
        "slide_count": 1,
        "effects_plan": [
            {"role": "badge", "preset_id": "ent_drop_from_top", "trigger": "on_click", "delay": 0.0},
            {"role": "title", "preset_id": "ent_editorial_slide_fade", "trigger": "with_previous", "delay": 0.1},
            {"role": "left_cards", "preset_id": "ent_slide_left_fade", "trigger": "with_previous", "delay": 0.25, "stagger_delay": 0.14},
            {"role": "right_cards", "preset_id": "ent_slide_right_fade", "trigger": "with_previous", "delay": 0.32, "stagger_delay": 0.14},
            {"role": "nodes", "preset_id": "ent_elastic_pop", "trigger": "with_previous", "delay": 0.45, "stagger_delay": 0.1},
        ],
        "default_content": {
            "badge": "4 LỢI THẾ CẠNH TRANH",
            "title": "Nền tảng Phát triển Bền vững",
            "subtitle": "Thay chữ trong 4 khung thẻ bên dưới theo chủ đề bài thuyết trình của bạn",
            "items": [
                {"metric": "01", "heading": "Tài nguyên", "body": "Nguồn lực dồi dào, sẵn sàng mở rộng quy mô."},
                {"metric": "02", "heading": "Nhân sự", "body": "Đội ngũ giàu kinh nghiệm và sáng tạo cao."},
                {"metric": "03", "heading": "Thị trường", "body": "Nhu cầu tăng trưởng ổn định ở mọi phân khúc."},
                {"metric": "04", "heading": "Công nghệ", "body": "Ứng dụng tự động hóa tối ưu chi phí vận hành."},
            ],
        },
    },
    {
        "id": "tpl_process_timeline",
        "name": "Lộ trình Thời gian 4 Mốc Năng động",
        "category": "diagram",
        "inspiration": "9Slide Biến đổi khí hậu / Lịch sử Trà",
        "description": "Thanh trục thời gian quét ngang + 4 nút tròn đánh số bật nảy + 4 khung thẻ mô tả có viền nổi bật nối tiếp.",
        "layout": "timeline_4",
        "theme": "clean_light",
        "slide_count": 1,
        "effects_plan": [
            {"role": "badge", "preset_id": "ent_drop_from_top", "trigger": "on_click", "delay": 0.0},
            {"role": "title", "preset_id": "ent_editorial_slide_fade", "trigger": "with_previous", "delay": 0.1},
            {"role": "divider", "preset_id": "ent_progress_bar_wipe", "trigger": "with_previous", "delay": 0.22},
            {"role": "nodes", "preset_id": "ent_elastic_pop", "trigger": "with_previous", "delay": 0.38, "stagger_delay": 0.14},
            {"role": "cards", "preset_id": "ent_stagger_cascade", "trigger": "with_previous", "delay": 0.5, "stagger_delay": 0.14},
            {"role": "accent_node", "preset_id": "emp_badge_spin", "trigger": "after_previous", "delay": 0.15},
        ],
        "default_content": {
            "badge": "LỘ TRÌNH TRIỂN KHAI",
            "title": "4 Giai đoạn Chuyển đổi Toàn diện",
            "subtitle": "Sửa mốc năm hoặc tên từng bước trực tiếp ngay trên slide",
            "items": [
                {"metric": "01", "heading": "Khảo sát", "body": "Thu thập dữ liệu & xác định điểm nghẽn."},
                {"metric": "02", "heading": "Thiết kế", "body": "Xây dựng giải pháp và khung thực thi."},
                {"metric": "03", "heading": "Triển khai", "body": "Áp dụng thử nghiệm và đo lường thực tế."},
                {"metric": "04", "heading": "Mở rộng", "body": "Nhân rộng quy mô toàn hệ thống."},
            ],
        },
    },
    {
        "id": "tpl_9slide_mbti_hub",
        "name": "Sơ đồ Ma trận 4 Nhánh (Hub Trung tâm)",
        "category": "diagram",
        "inspiration": "9Slide Tâm lý học MBTI / Trái cây",
        "description": "Vòng tròn trung tâm bật nảy & xoay nhẹ, tỏa ra 4 nhánh kết nối với 4 khung văn bản đối xứng 2 bên.",
        "layout": "hub_4",
        "theme": "purple_mbti",
        "slide_count": 1,
        "effects_plan": [
            {"role": "title", "preset_id": "ent_drop_from_top", "trigger": "on_click", "delay": 0.0},
            {"role": "hub", "preset_id": "ent_elastic_pop", "trigger": "with_previous", "delay": 0.15},
            {"role": "connectors", "preset_id": "ent_clean_wipe_reveal", "trigger": "with_previous", "delay": 0.35, "stagger_delay": 0.08},
            {"role": "left_cards", "preset_id": "ent_slide_left_fade", "trigger": "with_previous", "delay": 0.45, "stagger_delay": 0.12},
            {"role": "right_cards", "preset_id": "ent_slide_right_fade", "trigger": "with_previous", "delay": 0.5, "stagger_delay": 0.12},
            {"role": "hub_ring", "preset_id": "emp_orbit_spin_grow", "trigger": "after_previous", "delay": 0.15},
        ],
        "default_content": {
            "badge": "TRỌNG TÂM",
            "title": "Mô hình 4 Trụ cột Cốt lõi",
            "subtitle": "Sơ đồ phân nhánh giúp trình bày khái niệm trực quan",
            "items": [
                {"metric": "A", "heading": "Nhánh 1: Tư duy", "body": "Xác định mục tiêu rõ ràng và đo lường được."},
                {"metric": "B", "heading": "Nhánh 2: Sáng tạo", "body": "Tạo điểm khác biệt từ trải nghiệm thực tế."},
                {"metric": "C", "heading": "Nhánh 3: Kết nối", "body": "Đồng bộ đội nhóm và chia sẻ giá trị chung."},
                {"metric": "D", "heading": "Nhánh 4: Hành động", "body": "Triển khai nhanh và tối ưu liên tục."},
            ],
        },
    },
    {
        "id": "tpl_9slide_split_showcase",
        "name": "Chia đôi Màn hình & Khung Ảnh tròn",
        "category": "cards",
        "inspiration": "9Slide Kiến trúc xanh / Nhà hàng / Smartphone",
        "description": "Cột trái là khung tròn viền kép sẵn sàng dán ảnh (Fill Picture); cột phải là số chương lớn, tiêu đề & 3 khung nội dung có thanh viền trái.",
        "layout": "split_circle",
        "theme": "eco_green",
        "slide_count": 1,
        "effects_plan": [
            {"role": "hero", "preset_id": "ent_hero_zoom_settle", "trigger": "on_click", "delay": 0.0},
            {"role": "badge", "preset_id": "ent_drop_from_top", "trigger": "with_previous", "delay": 0.15},
            {"role": "title", "preset_id": "ent_slide_right_fade", "trigger": "with_previous", "delay": 0.22},
            {"role": "divider", "preset_id": "ent_progress_bar_wipe", "trigger": "with_previous", "delay": 0.32},
            {"role": "cards", "preset_id": "ent_slide_right_fade", "trigger": "with_previous", "delay": 0.42, "stagger_delay": 0.14},
        ],
        "default_content": {
            "badge": "01 · CHỦ ĐỀ CHÍNH",
            "title": "Giải pháp Kiến trúc Xanh",
            "subtitle": "Nhấp chuột phải vào vòng tròn bên trái → Fill → Picture để thay ảnh của bạn",
            "items": [
                {"metric": "01", "heading": "Tối ưu Năng lượng", "body": "Giảm 40% điện năng tiêu thụ nhờ ánh sáng tự nhiên."},
                {"metric": "02", "heading": "Vật liệu Thân thiện", "body": "Sử dụng vật liệu tái chế có độ bền cao."},
                {"metric": "03", "heading": "Không gian Mở", "body": "Kết nối hài hòa giữa con người và thiên nhiên."},
            ],
        },
    },
    {
        "id": "tpl_9slide_compare_vs",
        "name": "So sánh 2 Cột Đối lập (A vs B)",
        "category": "diagram",
        "inspiration": "9Slide Samsung–Apple / Khởi nghiệp Elite",
        "description": "2 khung so sánh đối xứng trượt vào từ 2 phía, ở giữa là vòng tròn VS bật nảy & xoay nổi bật.",
        "layout": "compare_vs",
        "theme": "editorial_warm",
        "slide_count": 1,
        "effects_plan": [
            {"role": "title", "preset_id": "ent_drop_from_top", "trigger": "on_click", "delay": 0.0},
            {"role": "left_cards", "preset_id": "ent_slide_left_fade", "trigger": "with_previous", "delay": 0.18, "stagger_delay": 0.12},
            {"role": "right_cards", "preset_id": "ent_slide_right_fade", "trigger": "with_previous", "delay": 0.22, "stagger_delay": 0.12},
            {"role": "hub", "preset_id": "ent_elastic_pop", "trigger": "with_previous", "delay": 0.45},
            {"role": "hub_ring", "preset_id": "emp_orbit_spin_grow", "trigger": "after_previous", "delay": 0.15},
        ],
        "default_content": {
            "badge": "VS",
            "title": "So sánh 2 Phương án Triển khai",
            "subtitle": "Đặt hai quan điểm hoặc hai giải pháp cạnh nhau để làm rõ ưu điểm",
            "items": [
                {"metric": "PHƯƠNG ÁN A", "heading": "Cách làm Truyền thống", "body": "• Chi phí đầu tư ban đầu thấp\n• Thời gian xử lý thủ công lâu\n• Khó đồng bộ dữ liệu nhiều nơi"},
                {"metric": "PHƯƠNG ÁN B", "heading": "Giải pháp Tự động hóa", "body": "• Tiết kiệm 70% thời gian thao tác\n• Giảm sai sót xuống gần bằng 0\n• Dễ dàng mở rộng và cập nhật"},
            ],
        },
    },
    {
        "id": "tpl_9slide_kinetic_quote",
        "name": "Kinetic Typography & Trích dẫn Neon",
        "category": "kinetic",
        "inspiration": "9Slide Batman / Thuốc lá / Trái Đất",
        "description": "Khung trích dẫn phong cách điện ảnh tối giản: đường viền nhấn góc, chữ lớn trượt đối xứng & thanh quét sáng.",
        "layout": "kinetic_quote",
        "theme": "crimson_drama",
        "slide_count": 1,
        "effects_plan": [
            {"role": "accent_bars", "preset_id": "ent_clean_wipe_reveal", "trigger": "on_click", "delay": 0.0, "stagger_delay": 0.1},
            {"role": "badge", "preset_id": "ent_elastic_pop", "trigger": "with_previous", "delay": 0.12},
            {"role": "title", "preset_id": "ent_editorial_slide_fade", "trigger": "with_previous", "delay": 0.22},
            {"role": "divider", "preset_id": "ent_progress_bar_wipe", "trigger": "with_previous", "delay": 0.42},
            {"role": "cards", "preset_id": "ent_slide_left_fade", "trigger": "with_previous", "delay": 0.52},
        ],
        "default_content": {
            "badge": "THÔNG ĐIỆP CỐT LÕI",
            "title": "“Thiết kế không chỉ là vẻ bề ngoài,\nđó là cách ý tưởng chuyển động.”",
            "subtitle": "— Thay câu trích dẫn hoặc thông điệp nhấn mạnh của bài thuyết trình tại đây",
            "items": [
                {"metric": "KEY TAKEAWAY", "heading": "Điểm ghi nhớ quan trọng", "body": "Một câu nói ngắn gọn kết hợp chuyển động mượt sẽ giữ trọn sự tập trung của khán giả."},
            ],
        },
    },
    {
        "id": "tpl_9slide_motion_cv",
        "name": "Hồ sơ Cá nhân / Motion CV & Thanh Kỹ năng",
        "category": "kinetic",
        "inspiration": "9Slide Motion CV Sáng tạo",
        "description": "Cột trái là khung giới thiệu & ảnh đại diện tròn; cột phải là 3 thanh kỹ năng có hiệu ứng thanh tiến độ tự chạy đầy cực đẹp.",
        "layout": "motion_cv",
        "theme": "clean_light",
        "slide_count": 1,
        "effects_plan": [
            {"role": "left_cards", "preset_id": "ent_slide_left_fade", "trigger": "on_click", "delay": 0.0},
            {"role": "hero", "preset_id": "ent_elastic_pop", "trigger": "with_previous", "delay": 0.18},
            {"role": "title", "preset_id": "ent_slide_right_fade", "trigger": "with_previous", "delay": 0.25},
            {"role": "cards", "preset_id": "ent_stagger_cascade", "trigger": "with_previous", "delay": 0.35, "stagger_delay": 0.12},
            {"role": "accent_bars", "preset_id": "ent_progress_bar_wipe", "trigger": "with_previous", "delay": 0.5, "stagger_delay": 0.18},
        ],
        "default_content": {
            "badge": "XIN CHÀO, TÔI LÀ",
            "title": "Nguyễn Minh Anh",
            "subtitle": "Chuyên viên Thiết kế & Truyền thông Sáng tạo",
            "items": [
                {"metric": "92%", "heading": "Thiết kế Slide & Motion Graphics", "body": "92"},
                {"metric": "85%", "heading": "Kể chuyện Dữ liệu (Data Storytelling)", "body": "85"},
                {"metric": "78%", "heading": "Thuyết trình & Điều phối Dự án", "body": "78"},
            ],
        },
    },
    {
        "id": "tpl_9slide_stat_spotlight",
        "name": "Con số Ấn tượng Toàn màn hình (Big Number)",
        "category": "kinetic",
        "inspiration": "9Slide Dân số / Béo phì / Trái Đất",
        "description": "Con số khổng lồ bật nảy & đập nhịp ở trung tâm, đi kèm khung giải thích viền sáng và 3 thẻ thông số phụ bên dưới.",
        "layout": "stat_spotlight",
        "theme": "modern_dark",
        "slide_count": 1,
        "effects_plan": [
            {"role": "badge", "preset_id": "ent_drop_from_top", "trigger": "on_click", "delay": 0.0},
            {"role": "hero", "preset_id": "ent_elastic_pop", "trigger": "with_previous", "delay": 0.12},
            {"role": "divider", "preset_id": "ent_progress_bar_wipe", "trigger": "with_previous", "delay": 0.35},
            {"role": "title", "preset_id": "ent_editorial_slide_fade", "trigger": "with_previous", "delay": 0.4},
            {"role": "cards", "preset_id": "ent_stagger_cascade", "trigger": "with_previous", "delay": 0.52, "stagger_delay": 0.12},
            {"role": "highlight_card", "preset_id": "emp_kpi_pulse", "trigger": "after_previous", "delay": 0.15},
        ],
        "default_content": {
            "badge": "CON SỐ BIẾT NÓI",
            "title": "8,6 TRIỆU",
            "subtitle": "Lượt tương tác mỗi ngày — Nhấp để thay con số và nội dung diễn giải của bạn",
            "items": [
                {"metric": "50%", "heading": "Tỷ lệ tăng trưởng", "body": "So với cùng kỳ năm trước"},
                {"metric": "24/7", "heading": "Hoạt động liên tục", "body": "Đáp ứng mọi khung giờ"},
                {"metric": "#1", "heading": "Mức độ tin cậy", "body": "Được người dùng bình chọn"},
            ],
        },
    },
    {
        "id": "tpl_morph_hero_story",
        "name": "Kể chuyện Hero → Split Morph (2 Slide)",
        "category": "morph",
        "inspiration": "9Slide Morph PowerPoint 365",
        "description": "Chèn khung tiêu điểm lên Slide hiện tại rồi tự nhân đôi sang Slide kế tiếp bằng Morph Transition trượt khối sang trái + mở 3 thẻ phân tích.",
        "layout": "morph_split_story",
        "theme": "editorial_warm",
        "slide_count": 2,
        "effects_plan": [
            {"role": "hero", "preset_id": "ent_hero_zoom_settle", "trigger": "on_click", "delay": 0.0},
            {"role": "title", "preset_id": "ent_editorial_slide_fade", "trigger": "with_previous", "delay": 0.2},
            {"role": "morph_transition", "preset_id": "morph_hero_to_split", "duration": 1.0},
            {"role": "cards", "preset_id": "ent_stagger_cascade", "trigger": "with_previous", "delay": 0.25, "stagger_delay": 0.15},
        ],
        "default_content": {
            "badge": "GIẢI PHÁP CHỦ ĐẠO",
            "title": "Định hình Trải nghiệm Thế hệ Mới",
            "subtitle": "Thay hình ảnh hoặc nội dung khối tiêu điểm bên trái",
            "items": [
                {"metric": "01", "heading": "Tối giản & Tinh tế", "body": "Thiết kế tập trung vào thông điệp cốt lõi."},
                {"metric": "02", "heading": "Chuyển động Mượt mà", "body": "Kết hợp Morph và Motion Path tự nhiên."},
                {"metric": "03", "heading": "Dễ dàng Tùy biến", "body": "Sửa chữ, đổi màu hoặc thay ảnh chỉ trong vài giây."},
            ],
        },
    },
]


def list_slide_templates() -> List[Dict[str, Any]]:
    return SLIDE_TEMPLATES


def _style_text(
    shape: Any,
    text: str,
    font_size: float,
    color_rgb: int,
    bold: bool = False,
    font_name: str = "Segoe UI",
    align: int = 1,
    margin_lr: float = 12.0,
    margin_tb: float = 8.0,
) -> None:
    tf = shape.TextFrame
    tf.WordWrap = MSO_TRUE
    try:
        tf.MarginLeft = margin_lr
        tf.MarginRight = margin_lr
        tf.MarginTop = margin_tb
        tf.MarginBottom = margin_tb
    except pywintypes.com_error:
        pass
    tr = tf.TextRange
    tr.Text = text
    tr.Font.Name = font_name
    tr.Font.Size = font_size
    tr.Font.Bold = MSO_TRUE if bold else 0
    tr.Font.Color.RGB = color_rgb
    try:
        tr.ParagraphFormat.Alignment = align
    except pywintypes.com_error:
        pass


def get_asset_image_path(filename: str) -> Optional[str]:
    """Trả về đường dẫn tuyệt đối tới ảnh minh họa trong backend/assets/images/ (hỗ trợ cả PyInstaller)."""
    candidates = [
        get_resource_base_dir() / "backend" / "assets" / "images" / filename,
        get_resource_base_dir().parent / "backend" / "assets" / "images" / filename,
    ]
    for p in candidates:
        if p.exists():
            return str(p.resolve())
    return None


def _fill_shape_with_image(shape: Any, filename: str) -> bool:
    """Đổ ảnh trực tiếp vào Shape (hình tròn, pill-capsule, khung bo góc...) bằng Fill.UserPicture."""
    img_path = get_asset_image_path(filename)
    if not img_path:
        return False
    try:
        shape.Fill.UserPicture(img_path)
        return True
    except pywintypes.com_error:
        return False


def _add_picture_frame(
    slide: Any,
    name: str,
    filename: str,
    left: float,
    top: float,
    width: float,
    height: float,
    border_rgb: Optional[int] = None,
    border_weight: float = 2.0,
    shape_type: int = MSO_SHAPE_ROUNDED_RECTANGLE,
    roundness: Optional[float] = None,
) -> Any:
    """Tạo khung hình có sẵn ảnh minh họa chất lượng cao (người dùng chỉ cần chuột phải -> Change Picture nếu muốn đổi)."""
    shp = _add_box(
        slide,
        name,
        left,
        top,
        width,
        height,
        None,
        border_rgb=border_rgb,
        border_weight=border_weight,
        shape_type=shape_type,
        roundness=roundness,
    )
    _fill_shape_with_image(shp, filename)
    return shp


def _set_bg(slide: Any, color_rgb: int) -> None:
    try:
        slide.FollowMasterBackground = 0
        slide.Background.Fill.Solid()
        slide.Background.Fill.ForeColor.RGB = color_rgb
    except pywintypes.com_error:
        pass


def _add_box(
    slide: Any,
    name: str,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_rgb: Optional[int],
    border_rgb: Optional[int] = None,
    border_weight: float = 1.25,
    shape_type: int = MSO_SHAPE_ROUNDED_RECTANGLE,
    roundness: Optional[float] = None,
) -> Any:
    shp = slide.Shapes.AddShape(shape_type, left, top, width, height)
    shp.Name = name
    if fill_rgb is not None:
        shp.Fill.Solid()
        shp.Fill.ForeColor.RGB = fill_rgb
    else:
        shp.Fill.Visible = 0

    if border_rgb is not None:
        shp.Line.Visible = MSO_TRUE
        shp.Line.ForeColor.RGB = border_rgb
        shp.Line.Weight = border_weight
    else:
        shp.Line.Visible = 0

    if roundness is not None and shape_type == MSO_SHAPE_ROUNDED_RECTANGLE:
        try:
            shp.Adjustments.Item(1, roundness)
        except Exception:
            try:
                shp.Adjustments[1] = roundness
            except Exception:
                pass
    return shp


def _add_textbox(
    slide: Any,
    name: str,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    font_size: float,
    color_rgb: int,
    bold: bool = False,
    align: int = 1,
) -> Any:
    tb = slide.Shapes.AddTextbox(MSO_TEXT_ORIENTATION_HORIZONTAL, left, top, width, height)
    tb.Name = name
    _style_text(tb, text, font_size, color_rgb, bold=bold, align=align, margin_lr=4.0, margin_tb=2.0)
    return tb


def _resolve_preset(store_presets: Dict[str, Dict[str, Any]], preset_id: str) -> Optional[Dict[str, Any]]:
    return store_presets.get(preset_id)


INTRO_ROLES = {"badge", "title", "divider", "hero", "hub", "connectors"}
ITEM_ROLES = {"cards", "left_cards", "right_cards", "nodes"}
EMPHASIS_ROLES = {"highlight_card", "accent_node", "hub_ring", "accent_bars"}


def _apply_plan_to_roles(
    slide: Any,
    role_shapes: Dict[str, List[Any]],
    effects_plan: List[Dict[str, Any]],
    preset_map: Dict[str, Dict[str, Any]],
    click_mode: str = "by_item",
    items_per_click: int = 1,
) -> int:
    """
    Áp dụng chuỗi hiệu ứng theo chế độ nhịp bấm chuột linh hoạt:
    - 'auto_all': 1 lần bấm chuột duy nhất chạy toàn bộ slide nhịp nhàng.
    - 'by_section': Bấm theo từng khu vực (Click 1: Mở đầu, Click 2: Các khung nội dung, Click 3: Điểm nhấn).
    - 'by_item': Click 1: Mở đầu; sau đó mỗi lần bấm hiện từng ô/thẻ/nhánh một.
    - 'custom_group': Click 1: Mở đầu; sau đó mỗi lần bấm chạy cùng lúc `items_per_click` ô/phần (1, 2, 3, 4...).
    """
    mode = (click_mode or "by_item").lower()
    group_size = max(1, int(items_per_click or 1))
    if mode == "by_item":
        group_size = 1

    total = 0
    has_started_slide = False
    section_started = {"intro": False, "content": False, "emphasis": False}
    item_counter = 0

    for step in effects_plan:
        role = step.get("role", "")
        shapes = role_shapes.get(role, [])
        if not shapes:
            continue
        preset = _resolve_preset(preset_map, str(step.get("preset_id", "")))
        if not preset or not preset.get("animation"):
            continue

        overrides = dict(step.get("overrides", {}))
        stagger = float(step.get("stagger_delay", 0.12))
        if role in ("highlight_card", "accent_node", "hub_ring"):
            overrides["clear_existing"] = False

        section = (
            "intro"
            if role in INTRO_ROLES
            else ("emphasis" if role in EMPHASIS_ROLES else "content")
        )

        # Kiểm tra xem role có nhóm phụ (ví dụ Motion CV: mỗi kỹ năng gồm [lbl, track, bar])
        paired_bars = role_shapes.get("_paired_bars", []) if role == "cards" else []

        for idx, shp in enumerate(shapes):
            if mode == "auto_all":
                trigger = "on_click" if not has_started_slide else "with_previous"
                delay = float(step.get("delay", 0.0)) + idx * stagger
            elif mode == "by_section":
                if not section_started[section]:
                    trigger = "on_click"
                    section_started[section] = True
                    delay = 0.0
                else:
                    trigger = "with_previous"
                    delay = (0.12 if idx == 0 else idx * stagger)
            else:
                # by_item hoặc custom_group (gộp N phần/ô mỗi lần bấm)
                if section == "intro":
                    if not section_started["intro"]:
                        trigger = "on_click"
                        section_started["intro"] = True
                        delay = 0.0
                    else:
                        trigger = "with_previous"
                        delay = min(0.6, float(step.get("delay", 0.12)) + idx * 0.08)
                elif section == "content":
                    pos_in_group = item_counter % group_size
                    if pos_in_group == 0:
                        trigger = "on_click"
                        delay = 0.0
                    else:
                        trigger = "with_previous"
                        delay = pos_in_group * max(0.08, min(0.18, stagger))
                    item_counter += 1
                else:
                    # Emphasis / Accent bars chạy nối tiếp ngay sau nhóm trước
                    trigger = "after_previous" if (idx == 0 and role in ("highlight_card", "accent_node", "hub_ring")) else "with_previous"
                    delay = 0.08 + idx * 0.1

            has_started_slide = True
            ov_local = dict(overrides)
            ov_local["stagger_delay"] = 0.0
            total += apply_animation_layers_to_shape(
                slide=slide,
                shape=shp,
                anim_cfg=preset["animation"],
                overrides=ov_local,
                shape_order_index=0,
                extra_base_delay=delay,
                force_first_trigger=trigger,
            )

            # Nếu có shape đi kèm cùng ô (ví dụ thanh tiến độ của cùng kỹ năng) -> chạy ngay cùng nhịp click đó
            if idx < len(paired_bars) and paired_bars[idx] is not None:
                bar_preset = _resolve_preset(preset_map, "ent_progress_bar_wipe")
                if bar_preset and bar_preset.get("animation"):
                    for extra_shp in paired_bars[idx]:
                        total += apply_animation_layers_to_shape(
                            slide=slide,
                            shape=extra_shp,
                            anim_cfg=bar_preset["animation"],
                            overrides={"stagger_delay": 0.0},
                            shape_order_index=0,
                            extra_base_delay=delay + 0.15,
                            force_first_trigger="with_previous",
                        )
    return total


def generate_composed_slide(
    preset_map: Dict[str, Dict[str, Any]],
    template_id: Optional[str] = None,
    custom_preset_ids: Optional[List[str]] = None,
    theme_name: str = "modern_dark",
    content: Optional[Dict[str, Any]] = None,
    bundle_steps: Optional[List[Dict[str, Any]]] = None,
    target_mode: str = "insert_current",
    apply_background: bool = True,
    click_mode: str = "by_item",
    items_per_click: int = 1,
) -> Dict[str, Any]:
    """
    Chèn trọn bộ Mẫu Slide (có sẵn khung chữ, màu sắc, yếu tố trang trí và chuỗi hiệu ứng phối hợp)
    trực tiếp vào Slide trắng đang mở (`target_mode='insert_current'`) hoặc tạo Slide mới (`'new_slide'`).
    Tất cả đều nằm trong 1 `StartNewUndoEntry()` để 1 lần bấm Ctrl+Z hoàn tác sạch sẽ.
    """
    template = next((t for t in SLIDE_TEMPLATES if t["id"] == template_id), SLIDE_TEMPLATES[0])
    layout = template["layout"]
    theme = THEMES.get(theme_name or template.get("theme", "modern_dark"), THEMES["modern_dark"])

    merged_content = dict(template["default_content"])
    if content:
        for k in ("badge", "title", "subtitle"):
            if content.get(k):
                merged_content[k] = str(content[k])
        if isinstance(content.get("items"), list) and content["items"]:
            merged_content["items"] = content["items"]

    effects_plan = list(template["effects_plan"])
    if bundle_steps:
        effects_plan = bundle_steps
    elif custom_preset_ids:
        roles = ["title", "divider", "cards", "badge", "highlight_card"]
        effects_plan = []
        for i, pid in enumerate(custom_preset_ids[:5]):
            role = roles[i % len(roles)]
            effects_plan.append(
                {
                    "role": role,
                    "preset_id": pid,
                    "trigger": "on_click" if i == 0 else "with_previous",
                    "delay": round(i * 0.18, 2),
                    "stagger_delay": 0.14 if role == "cards" else 0.0,
                }
            )

    with com_session():
        try:
            ppt_app, active_window = get_active_powerpoint()
            pres = ppt_app.ActivePresentation
            slide_w = float(pres.PageSetup.SlideWidth)
            slide_h = float(pres.PageSetup.SlideHeight)

            ppt_app.StartNewUndoEntry()

            # Chọn đích: chèn thẳng vào Slide hiện tại hay thêm Slide mới
            if target_mode == "new_slide":
                try:
                    insert_after = int(active_window.View.Slide.SlideIndex)
                except Exception:
                    insert_after = int(pres.Slides.Count)
                target_slide = pres.Slides.Add(insert_after + 1, PP_LAYOUT_BLANK)
            else:
                target_slide = active_window.View.Slide

            if apply_background:
                _set_bg(target_slide, theme["bg"])

            role_shapes: Dict[str, List[Any]] = {
                "badge": [],
                "title": [],
                "divider": [],
                "cards": [],
                "left_cards": [],
                "right_cards": [],
                "nodes": [],
                "hero": [],
                "hub": [],
                "hub_ring": [],
                "connectors": [],
                "accent_bars": [],
                "highlight_card": [],
                "accent_node": [],
            }
            created_slides = [int(target_slide.SlideIndex)]
            effects_added = 0
            items = merged_content.get("items", [])

            if layout == "morph_split_story":
                hero_tag = f"!!hero_{uuid.uuid4().hex[:5]}"
                hero = _add_box(
                    target_slide,
                    hero_tag,
                    slide_w * 0.27,
                    slide_h * 0.14,
                    slide_w * 0.46,
                    slide_h * 0.44,
                    theme["accent"],
                    border_rgb=theme["accent2"],
                    border_weight=2.0,
                )
                _style_text(
                    hero,
                    f"{merged_content['badge']}\n\n[Nhấp đúp sửa chữ hoặc chuột phải -> Fill Picture để chèn ảnh]",
                    16,
                    theme["on_accent"],
                    bold=True,
                    align=2,
                )
                title_tb = _add_textbox(
                    target_slide,
                    f"!!title_{uuid.uuid4().hex[:5]}",
                    slide_w * 0.1,
                    slide_h * 0.63,
                    slide_w * 0.8,
                    slide_h * 0.14,
                    merged_content["title"],
                    30,
                    theme["title"],
                    bold=True,
                    align=2,
                )
                sub_tb = _add_textbox(
                    target_slide,
                    "Subtitle",
                    slide_w * 0.15,
                    slide_h * 0.78,
                    slide_w * 0.7,
                    slide_h * 0.1,
                    merged_content["subtitle"],
                    14,
                    theme["body"],
                    align=2,
                )
                role_shapes["hero"] = [hero]
                role_shapes["title"] = [title_tb, sub_tb]

                effects_added += _apply_plan_to_roles(
                    target_slide,
                    role_shapes,
                    [s for s in effects_plan if s.get("role") in ("hero", "title")],
                    preset_map,
                    click_mode=click_mode,
                    items_per_click=items_per_click,
                )

                # Nhân đôi Slide 1 -> Slide 2 Morph
                slide2 = target_slide.Duplicate().Item(1)
                created_slides.append(int(slide2.SlideIndex))
                s2_shapes = [slide2.Shapes.Item(i) for i in range(1, int(slide2.Shapes.Count) + 1)]
                s2_hero = next((s for s in s2_shapes if str(s.Name) == hero_tag), s2_shapes[-3])
                s2_title = next((s for s in s2_shapes if str(s.Name).startswith("!!title_")), s2_shapes[-2])
                s2_sub = s2_shapes[-1]

                s2_hero.Left = slide_w * 0.06
                s2_hero.Top = slide_h * 0.14
                s2_hero.Width = slide_w * 0.36
                s2_hero.Height = slide_h * 0.72

                s2_title.Left = slide_w * 0.46
                s2_title.Top = slide_h * 0.11
                s2_title.Width = slide_w * 0.48
                s2_title.TextFrame.TextRange.Font.Size = 24
                try:
                    s2_title.TextFrame.TextRange.ParagraphFormat.Alignment = 1
                except pywintypes.com_error:
                    pass
                s2_sub.Top = -(float(s2_sub.Height) + 40.0)

                card_shapes = []
                card_top = slide_h * 0.27
                card_h = slide_h * 0.18
                gap = slide_h * 0.035
                for idx, item in enumerate(items[:3]):
                    card = _add_box(
                        slide2,
                        f"StoryCard_{idx + 1}",
                        slide_w * 0.46,
                        card_top + idx * (card_h + gap),
                        slide_w * 0.48,
                        card_h,
                        theme["card"],
                        border_rgb=theme["border"],
                    )
                    text = f"{item.get('metric', f'0{idx+1}')}  {item.get('heading', 'Tiêu đề')}\n{item.get('body', 'Nhập nội dung tại đây...')}"
                    _style_text(card, text, 13, theme["title"], align=1)
                    card_shapes.append(card)

                slide2.SlideShowTransition.EntryEffect = MORPH_MODE_CODES["object"]
                slide2.SlideShowTransition.Duration = 1.0

                cards_step = next((s for s in effects_plan if s.get("role") == "cards"), None)
                if cards_step:
                    effects_added += _apply_plan_to_roles(
                        slide2, {"cards": card_shapes}, [cards_step], preset_map,
                        click_mode=click_mode, items_per_click=items_per_click,
                    )
                slide2.Select()

            elif layout == "grid_2x2":
                badge = _add_box(
                    target_slide, "Badge", slide_w * 0.36, slide_h * 0.06, slide_w * 0.28, slide_h * 0.055, theme["accent"]
                )
                _style_text(badge, merged_content["badge"], 11, theme["on_accent"], bold=True, align=2)

                title_tb = _add_textbox(
                    target_slide, "Title", slide_w * 0.08, slide_h * 0.13, slide_w * 0.84, slide_h * 0.1,
                    merged_content["title"], 30, theme["title"], bold=True, align=2
                )
                sub_tb = _add_textbox(
                    target_slide, "Subtitle", slide_w * 0.12, slide_h * 0.23, slide_w * 0.76, slide_h * 0.06,
                    merged_content["subtitle"], 13, theme["body"], align=2
                )

                left_cards, right_cards, nodes = [], [], []
                card_w = slide_w * 0.415
                card_h = slide_h * 0.27
                gap_x = slide_w * 0.04
                gap_y = slide_h * 0.045
                start_x = slide_w * 0.065
                start_y = slide_h * 0.33

                for idx in range(4):
                    item = items[idx] if idx < len(items) else {"metric": f"0{idx+1}", "heading": f"Mục {idx+1}", "body": "Nhập mô tả ngắn..."}
                    col = idx % 2
                    row = idx // 2
                    x = start_x + col * (card_w + gap_x)
                    y = start_y + row * (card_h + gap_y)

                    card = _add_box(
                        target_slide, f"GridCard_{idx+1}", x, y, card_w, card_h,
                        theme["card"], border_rgb=theme["border"], border_weight=1.5
                    )
                    _style_text(
                        card,
                        f"          {item.get('heading', '')}\n\n          {item.get('body', '')}",
                        13, theme["title"], align=1, margin_lr=18.0, margin_tb=14.0
                    )
                    try:
                        p1 = card.TextFrame.TextRange.Paragraphs(1)
                        p1.Font.Size = 16
                        p1.Font.Bold = MSO_TRUE
                        p1.Font.Color.RGB = theme["accent"] if idx % 2 == 0 else theme["accent2"]
                    except pywintypes.com_error:
                        pass

                    node_d = 46.0
                    node = _add_box(
                        target_slide, f"GridIcon_{idx+1}",
                        x + 14.0, y + (card_h - node_d) / 2.0, node_d, node_d,
                        theme["accent"] if idx % 2 == 0 else theme["accent2"],
                        shape_type=MSO_SHAPE_OVAL
                    )
                    _style_text(node, str(item.get("metric", f"0{idx+1}")), 14, theme["on_accent"], bold=True, align=2, margin_lr=2, margin_tb=2)

                    if col == 0:
                        left_cards.append(card)
                    else:
                        right_cards.append(card)
                    nodes.append(node)

                role_shapes["badge"] = [badge]
                role_shapes["title"] = [title_tb, sub_tb]
                role_shapes["left_cards"] = left_cards
                role_shapes["right_cards"] = right_cards
                role_shapes["cards"] = left_cards + right_cards
                role_shapes["nodes"] = nodes
                effects_added += _apply_plan_to_roles(
                    target_slide, role_shapes, effects_plan, preset_map,
                    click_mode=click_mode, items_per_click=items_per_click,
                )

            elif layout == "timeline_4":
                badge = _add_box(
                    target_slide, "Badge", slide_w * 0.06, slide_h * 0.07, slide_w * 0.24, slide_h * 0.055, theme["accent"]
                )
                _style_text(badge, merged_content["badge"], 11, theme["on_accent"], bold=True, align=2)

                title_tb = _add_textbox(
                    target_slide, "Title", slide_w * 0.06, slide_h * 0.14, slide_w * 0.88, slide_h * 0.1,
                    merged_content["title"], 30, theme["title"], bold=True
                )
                sub_tb = _add_textbox(
                    target_slide, "Subtitle", slide_w * 0.06, slide_h * 0.24, slide_w * 0.88, slide_h * 0.065,
                    merged_content["subtitle"], 13, theme["body"]
                )
                divider = _add_box(
                    target_slide, "TimelineTrack", slide_w * 0.08, slide_h * 0.42, slide_w * 0.84, 5.0,
                    theme["accent"], shape_type=MSO_SHAPE_RECTANGLE
                )

                nodes, cards = [], []
                n_items = 4
                col_w = (slide_w * 0.88) / n_items
                for idx in range(n_items):
                    item = items[idx] if idx < len(items) else {"metric": f"0{idx+1}", "heading": f"Bước {idx+1}", "body": "Nhập mô tả..."}
                    cx = slide_w * 0.06 + col_w * idx + col_w / 2.0
                    node_d = 48.0
                    node = _add_box(
                        target_slide, f"StepNode_{idx+1}",
                        cx - node_d / 2.0, slide_h * 0.42 - node_d / 2.0 + 2.5, node_d, node_d,
                        theme["accent"] if idx % 2 == 0 else theme["accent2"],
                        border_rgb=theme["bg"], border_weight=3.0, shape_type=MSO_SHAPE_OVAL
                    )
                    _style_text(node, str(item.get("metric", f"0{idx+1}")), 14, theme["on_accent"], bold=True, align=2, margin_lr=2, margin_tb=2)
                    nodes.append(node)

                    card = _add_box(
                        target_slide, f"StepCard_{idx+1}",
                        slide_w * 0.06 + col_w * idx + 8.0, slide_h * 0.52, col_w - 16.0, slide_h * 0.37,
                        theme["card"], border_rgb=theme["border"], border_weight=1.5
                    )
                    _style_text(
                        card,
                        f"{item.get('heading', f'Bước {idx+1}')}\n\n{item.get('body', 'Nhập nội dung...')}",
                        13, theme["title"], align=2
                    )
                    try:
                        p1 = card.TextFrame.TextRange.Paragraphs(1)
                        p1.Font.Size = 16
                        p1.Font.Bold = MSO_TRUE
                        p1.Font.Color.RGB = theme["accent"] if idx % 2 == 0 else theme["accent2"]
                    except pywintypes.com_error:
                        pass
                    cards.append(card)

                role_shapes["badge"] = [badge]
                role_shapes["title"] = [title_tb, sub_tb]
                role_shapes["divider"] = [divider]
                role_shapes["nodes"] = nodes
                role_shapes["cards"] = cards
                role_shapes["accent_node"] = [nodes[0]]
                effects_added += _apply_plan_to_roles(
                    target_slide, role_shapes, effects_plan, preset_map,
                    click_mode=click_mode, items_per_click=items_per_click,
                )

            elif layout == "hub_4":
                title_tb = _add_textbox(
                    target_slide, "Title", slide_w * 0.08, slide_h * 0.06, slide_w * 0.84, slide_h * 0.095,
                    merged_content["title"], 28, theme["title"], bold=True, align=2
                )
                sub_tb = _add_textbox(
                    target_slide, "Subtitle", slide_w * 0.15, slide_h * 0.15, slide_w * 0.7, slide_h * 0.06,
                    merged_content["subtitle"], 13, theme["body"], align=2
                )

                hub_d = 148.0
                cx, cy = slide_w / 2.0, slide_h * 0.56
                hub_ring = _add_box(
                    target_slide, "HubRing",
                    cx - (hub_d + 22) / 2.0, cy - (hub_d + 22) / 2.0, hub_d + 22, hub_d + 22,
                    None, border_rgb=theme["accent2"], border_weight=2.5, shape_type=MSO_SHAPE_OVAL
                )
                hub = _add_box(
                    target_slide, "HubCenter",
                    cx - hub_d / 2.0, cy - hub_d / 2.0, hub_d, hub_d,
                    theme["accent"], shape_type=MSO_SHAPE_OVAL
                )
                _style_text(hub, merged_content["badge"], 16, theme["on_accent"], bold=True, align=2)

                left_cards, right_cards, connectors = [], [], []
                card_w, card_h = slide_w * 0.30, slide_h * 0.24
                positions = [
                    (slide_w * 0.05, slide_h * 0.28, True),
                    (slide_w * 0.05, slide_h * 0.62, True),
                    (slide_w * 0.65, slide_h * 0.28, False),
                    (slide_w * 0.65, slide_h * 0.62, False),
                ]
                for idx, (x, y, is_left) in enumerate(positions):
                    item = items[idx] if idx < len(items) else {"metric": str(idx+1), "heading": f"Nhánh {idx+1}", "body": "Nhập mô tả..."}
                    # Thanh nối
                    conn_x = (x + card_w) if is_left else (cx + hub_d / 2.0 + 6.0)
                    conn_w = max(16.0, (cx - hub_d / 2.0 - 6.0) - (x + card_w)) if is_left else max(16.0, x - (cx + hub_d / 2.0 + 6.0))
                    conn = _add_box(
                        target_slide, f"Connector_{idx+1}", conn_x, y + card_h / 2.0 - 2.0, conn_w, 4.0,
                        theme["accent"] if idx % 2 == 0 else theme["accent2"], shape_type=MSO_SHAPE_RECTANGLE
                    )
                    connectors.append(conn)

                    card = _add_box(
                        target_slide, f"HubCard_{idx+1}", x, y, card_w, card_h,
                        theme["card"], border_rgb=theme["accent"] if idx % 2 == 0 else theme["accent2"], border_weight=1.5
                    )
                    _style_text(
                        card,
                        f"[{item.get('metric', idx+1)}]  {item.get('heading', '')}\n\n{item.get('body', '')}",
                        12.5, theme["title"], align=1
                    )
                    try:
                        p1 = card.TextFrame.TextRange.Paragraphs(1)
                        p1.Font.Size = 14.5
                        p1.Font.Bold = MSO_TRUE
                        p1.Font.Color.RGB = theme["accent"] if idx % 2 == 0 else theme["accent2"]
                    except pywintypes.com_error:
                        pass
                    if is_left:
                        left_cards.append(card)
                    else:
                        right_cards.append(card)

                role_shapes["title"] = [title_tb, sub_tb]
                role_shapes["hub"] = [hub, hub_ring]
                role_shapes["hub_ring"] = [hub_ring]
                role_shapes["connectors"] = connectors
                role_shapes["left_cards"] = left_cards
                role_shapes["right_cards"] = right_cards
                role_shapes["cards"] = left_cards + right_cards
                effects_added += _apply_plan_to_roles(
                    target_slide, role_shapes, effects_plan, preset_map,
                    click_mode=click_mode, items_per_click=items_per_click,
                )

            elif layout == "split_circle":
                # Khung tròn dán ảnh bên trái + viền trang trí kép
                d = min(slide_w * 0.34, slide_h * 0.62)
                cx = slide_w * 0.24
                cy = slide_h * 0.50
                outer_ring = _add_box(
                    target_slide, "PhotoRing",
                    cx - (d + 24) / 2.0, cy - (d + 24) / 2.0, d + 24, d + 24,
                    None, border_rgb=theme["accent"], border_weight=3.0, shape_type=MSO_SHAPE_OVAL
                )
                photo_circle = _add_picture_frame(
                    target_slide, "PhotoFrame", "eco_architecture.jpg",
                    cx - d / 2.0, cy - d / 2.0, d, d,
                    border_rgb=theme["accent2"], border_weight=2.0, shape_type=MSO_SHAPE_OVAL
                )

                # Cột phải: Nhãn + Tiêu đề + Đường kẻ + 3 khung văn bản có thanh màu bên trái
                rx = slide_w * 0.46
                rw = slide_w * 0.48
                badge = _add_box(
                    target_slide, "ChapterBadge", rx, slide_h * 0.09, slide_w * 0.22, slide_h * 0.055, theme["accent"]
                )
                _style_text(badge, merged_content["badge"], 11, theme["on_accent"], bold=True, align=2)

                title_tb = _add_textbox(
                    target_slide, "Title", rx, slide_h * 0.16, rw, slide_h * 0.1,
                    merged_content["title"], 28, theme["title"], bold=True
                )
                divider = _add_box(
                    target_slide, "Divider", rx, slide_h * 0.27, rw * 0.45, 4.0,
                    theme["accent"], shape_type=MSO_SHAPE_RECTANGLE
                )

                cards = []
                card_h = slide_h * 0.165
                gap = slide_h * 0.035
                start_y = slide_h * 0.33
                for idx, item in enumerate(items[:3]):
                    y = start_y + idx * (card_h + gap)
                    # Thanh màu nhấn bên trái thẻ
                    _add_box(
                        target_slide, f"LeftBar_{idx+1}", rx, y, 6.0, card_h,
                        theme["accent"] if idx % 2 == 0 else theme["accent2"], shape_type=MSO_SHAPE_RECTANGLE
                    )
                    card = _add_box(
                        target_slide, f"SplitCard_{idx+1}", rx + 6.0, y, rw - 6.0, card_h,
                        theme["card"], border_rgb=theme["border"], shape_type=MSO_SHAPE_RECTANGLE
                    )
                    _style_text(
                        card,
                        f"{item.get('metric', f'0{idx+1}')}  {item.get('heading', '')}\n{item.get('body', '')}",
                        13, theme["title"], align=1
                    )
                    try:
                        p1 = card.TextFrame.TextRange.Paragraphs(1)
                        p1.Font.Size = 15
                        p1.Font.Bold = MSO_TRUE
                        p1.Font.Color.RGB = theme["accent"] if idx % 2 == 0 else theme["accent2"]
                    except pywintypes.com_error:
                        pass
                    cards.append(card)

                role_shapes["hero"] = [outer_ring, photo_circle]
                role_shapes["badge"] = [badge]
                role_shapes["title"] = [title_tb]
                role_shapes["divider"] = [divider]
                role_shapes["cards"] = cards
                effects_added += _apply_plan_to_roles(
                    target_slide, role_shapes, effects_plan, preset_map,
                    click_mode=click_mode, items_per_click=items_per_click,
                )

            elif layout == "compare_vs":
                title_tb = _add_textbox(
                    target_slide, "Title", slide_w * 0.08, slide_h * 0.07, slide_w * 0.84, slide_h * 0.095,
                    merged_content["title"], 28, theme["title"], bold=True, align=2
                )
                sub_tb = _add_textbox(
                    target_slide, "Subtitle", slide_w * 0.14, slide_h * 0.16, slide_w * 0.72, slide_h * 0.06,
                    merged_content["subtitle"], 13, theme["body"], align=2
                )

                col_w = slide_w * 0.40
                col_h = slide_h * 0.62
                col_y = slide_h * 0.26
                item_a = items[0] if len(items) > 0 else {"metric": "PHƯƠNG ÁN A", "heading": "Bên A", "body": "• Điểm 1\n• Điểm 2"}
                item_b = items[1] if len(items) > 1 else {"metric": "PHƯƠNG ÁN B", "heading": "Bên B", "body": "• Điểm 1\n• Điểm 2"}

                # Cột Trái (A)
                bar_a = _add_box(target_slide, "HeaderA", slide_w * 0.06, col_y, col_w, 42.0, theme["accent2"])
                _style_text(bar_a, str(item_a.get("metric", "PHƯƠNG ÁN A")), 13, theme["on_accent"], bold=True, align=2)
                card_a = _add_box(target_slide, "CardA", slide_w * 0.06, col_y + 48.0, col_w, col_h - 48.0, theme["card"], border_rgb=theme["accent2"], border_weight=1.75)
                _style_text(card_a, f"{item_a.get('heading', '')}\n\n{item_a.get('body', '')}", 14, theme["title"], align=1, margin_lr=18, margin_tb=16)

                # Cột Phải (B)
                bar_b = _add_box(target_slide, "HeaderB", slide_w * 0.54, col_y, col_w, 42.0, theme["accent"])
                _style_text(bar_b, str(item_b.get("metric", "PHƯƠNG ÁN B")), 13, theme["on_accent"], bold=True, align=2)
                card_b = _add_box(target_slide, "CardB", slide_w * 0.54, col_y + 48.0, col_w, col_h - 48.0, theme["card"], border_rgb=theme["accent"], border_weight=1.75)
                _style_text(card_b, f"{item_b.get('heading', '')}\n\n{item_b.get('body', '')}", 14, theme["title"], align=1, margin_lr=18, margin_tb=16)

                # Huy hiệu VS ở giữa
                vs_d = 66.0
                vs_badge = _add_box(
                    target_slide, "VSBadge",
                    slide_w / 2.0 - vs_d / 2.0, col_y + col_h / 2.0 - vs_d / 2.0, vs_d, vs_d,
                    theme["accent"], border_rgb=theme["bg"], border_weight=4.0, shape_type=MSO_SHAPE_OVAL
                )
                _style_text(vs_badge, merged_content.get("badge", "VS"), 18, theme["on_accent"], bold=True, align=2, margin_lr=2, margin_tb=2)

                role_shapes["title"] = [title_tb, sub_tb]
                role_shapes["left_cards"] = [bar_a, card_a]
                role_shapes["right_cards"] = [bar_b, card_b]
                role_shapes["cards"] = [card_a, card_b]
                role_shapes["hub"] = [vs_badge]
                role_shapes["hub_ring"] = [vs_badge]
                effects_added += _apply_plan_to_roles(
                    target_slide, role_shapes, effects_plan, preset_map,
                    click_mode=click_mode, items_per_click=items_per_click,
                )

            elif layout == "kinetic_quote":
                # Khung nền trích dẫn + 2 thanh viền góc ấn tượng
                top_bar = _add_box(target_slide, "TopAccent", slide_w * 0.08, slide_h * 0.14, slide_w * 0.16, 6.0, theme["accent"], shape_type=MSO_SHAPE_RECTANGLE)
                bot_bar = _add_box(target_slide, "BotAccent", slide_w * 0.76, slide_h * 0.84, slide_w * 0.16, 6.0, theme["accent2"], shape_type=MSO_SHAPE_RECTANGLE)

                quote_frame = _add_box(
                    target_slide, "QuoteBox", slide_w * 0.08, slide_h * 0.18, slide_w * 0.84, slide_h * 0.62,
                    theme["card"], border_rgb=theme["border"], border_weight=1.5
                )
                badge = _add_box(target_slide, "QuoteBadge", slide_w * 0.12, slide_h * 0.22, slide_w * 0.24, slide_h * 0.055, theme["accent"])
                _style_text(badge, merged_content["badge"], 11, theme["on_accent"], bold=True, align=2)

                title_tb = _add_textbox(
                    target_slide, "QuoteText", slide_w * 0.12, slide_h * 0.31, slide_w * 0.76, slide_h * 0.24,
                    merged_content["title"], 32, theme["title"], bold=True, align=1
                )
                divider = _add_box(target_slide, "QuoteDivider", slide_w * 0.12, slide_h * 0.58, slide_w * 0.32, 4.0, theme["accent"], shape_type=MSO_SHAPE_RECTANGLE)
                sub_tb = _add_textbox(
                    target_slide, "QuoteAuthor", slide_w * 0.12, slide_h * 0.61, slide_w * 0.76, slide_h * 0.08,
                    merged_content["subtitle"], 14, theme["body"], align=1
                )

                role_shapes["accent_bars"] = [top_bar, bot_bar]
                role_shapes["badge"] = [badge]
                role_shapes["title"] = [quote_frame, title_tb]
                role_shapes["divider"] = [divider]
                role_shapes["cards"] = [sub_tb]
                effects_added += _apply_plan_to_roles(
                    target_slide, role_shapes, effects_plan, preset_map,
                    click_mode=click_mode, items_per_click=items_per_click,
                )

            elif layout == "motion_cv":
                # Cột trái: Panel thông tin cá nhân + Ảnh đại diện tròn
                left_panel = _add_box(
                    target_slide, "CVLeftPanel", slide_w * 0.05, slide_h * 0.08, slide_w * 0.32, slide_h * 0.84,
                    theme["card"], border_rgb=theme["border"], border_weight=1.5
                )
                av_d = 128.0
                avatar = _add_picture_frame(
                    target_slide, "CVAvatar", "team_avatar_creative.jpg",
                    slide_w * 0.05 + (slide_w * 0.32 - av_d) / 2.0, slide_h * 0.14, av_d, av_d,
                    border_rgb=theme["accent2"], border_weight=3.0, shape_type=MSO_SHAPE_OVAL
                )

                info_tb = _add_textbox(
                    target_slide, "CVBio", slide_w * 0.075, slide_h * 0.44, slide_w * 0.27, slide_h * 0.42,
                    f"{merged_content['badge']}\n{merged_content['title']}\n\n{merged_content['subtitle']}\n\n• Email: ban@email.com\n• SĐT: 09xx xxx xxx",
                    13, theme["title"], align=2
                )

                # Cột phải: Tiêu đề Kỹ năng + 3 Thanh tiến độ chạy ngang
                rx = slide_w * 0.42
                rw = slide_w * 0.52
                skill_title = _add_textbox(
                    target_slide, "SkillHeader", rx, slide_h * 0.10, rw, slide_h * 0.09,
                    "KỸ NĂNG & THÀNH TÍCH NỔI BẬT", 22, theme["title"], bold=True
                )

                cards, bars = [], []
                row_y = slide_h * 0.25
                row_gap = slide_h * 0.21
                for idx, item in enumerate(items[:3]):
                    y = row_y + idx * row_gap
                    lbl = _add_textbox(
                        target_slide, f"SkillLabel_{idx+1}", rx, y, rw, 34.0,
                        f"{item.get('heading', f'Kỹ năng {idx+1}')}   —   {item.get('metric', '85%')}",
                        15, theme["title"], bold=True
                    )
                    # Nền thanh tiến độ
                    track = _add_box(
                        target_slide, f"SkillTrack_{idx+1}", rx, y + 38.0, rw, 18.0,
                        theme["card_alt"], border_rgb=theme["border"]
                    )
                    try:
                        pct = min(100.0, max(20.0, float(str(item.get("body", "85")).replace("%", "")))) / 100.0
                    except ValueError:
                        pct = 0.85
                    bar = _add_box(
                        target_slide, f"SkillFill_{idx+1}", rx, y + 38.0, rw * pct, 18.0,
                        theme["accent"] if idx % 2 == 0 else theme["accent2"]
                    )
                    cards.append(lbl)
                    bars.append([track, bar])

                role_shapes["hero"] = [left_panel, avatar, info_tb]
                role_shapes["title"] = [skill_title]
                role_shapes["cards"] = cards
                role_shapes["_paired_bars"] = bars
                effects_added += _apply_plan_to_roles(
                    target_slide, role_shapes, effects_plan, preset_map,
                    click_mode=click_mode, items_per_click=items_per_click,
                )

            elif layout == "stat_spotlight":
                badge = _add_box(target_slide, "StatBadge", slide_w * 0.36, slide_h * 0.07, slide_w * 0.28, slide_h * 0.055, theme["accent"])
                _style_text(badge, merged_content["badge"], 11, theme["on_accent"], bold=True, align=2)

                big_box = _add_box(
                    target_slide, "BigNumberBox", slide_w * 0.14, slide_h * 0.16, slide_w * 0.72, slide_h * 0.28,
                    theme["card"], border_rgb=theme["accent"], border_weight=2.0
                )
                _style_text(big_box, merged_content["title"], 58, theme["accent"], bold=True, align=2)

                divider = _add_box(target_slide, "StatDivider", slide_w * 0.34, slide_h * 0.47, slide_w * 0.32, 4.0, theme["accent2"], shape_type=MSO_SHAPE_RECTANGLE)
                sub_tb = _add_textbox(
                    target_slide, "StatDesc", slide_w * 0.12, slide_h * 0.50, slide_w * 0.76, slide_h * 0.09,
                    merged_content["subtitle"], 15, theme["title"], align=2
                )

                cards = []
                n_cards = 3
                gap = 18.0
                card_w = (slide_w * 0.84 - gap * (n_cards - 1)) / n_cards
                for idx in range(n_cards):
                    item = items[idx] if idx < len(items) else {"metric": "100%", "heading": f"Chỉ số {idx+1}", "body": "Ghi chú ngắn"}
                    card = _add_box(
                        target_slide, f"SubStat_{idx+1}",
                        slide_w * 0.08 + idx * (card_w + gap), slide_h * 0.64, card_w, slide_h * 0.25,
                        theme["card"], border_rgb=theme["border"], border_weight=1.25
                    )
                    _style_text(card, f"{item.get('metric', '')}\n{item.get('heading', '')}\n{item.get('body', '')}", 13, theme["title"], align=2)
                    try:
                        p1 = card.TextFrame.TextRange.Paragraphs(1)
                        p1.Font.Size = 24
                        p1.Font.Bold = MSO_TRUE
                        p1.Font.Color.RGB = theme["accent"] if idx != 1 else theme["accent2"]
                    except pywintypes.com_error:
                        pass
                    cards.append(card)

                role_shapes["badge"] = [badge]
                role_shapes["hero"] = [big_box]
                role_shapes["highlight_card"] = [big_box]
                role_shapes["divider"] = [divider]
                role_shapes["title"] = [sub_tb]
                role_shapes["cards"] = cards
                effects_added += _apply_plan_to_roles(
                    target_slide, role_shapes, effects_plan, preset_map,
                    click_mode=click_mode, items_per_click=items_per_click,
                )

            else:
                # Default: Editorial Hero & 3 Thẻ KPI có thanh màu đỉnh
                badge = _add_box(
                    target_slide, "Badge", slide_w * 0.06, slide_h * 0.07, slide_w * 0.24, slide_h * 0.055, theme["accent"]
                )
                _style_text(badge, merged_content["badge"], 11, theme["on_accent"], bold=True, align=2)

                title_tb = _add_textbox(
                    target_slide, "Title", slide_w * 0.06, slide_h * 0.14, slide_w * 0.88, slide_h * 0.11,
                    merged_content["title"], 34, theme["title"], bold=True
                )
                sub_tb = _add_textbox(
                    target_slide, "Subtitle", slide_w * 0.06, slide_h * 0.25, slide_w * 0.88, slide_h * 0.065,
                    merged_content["subtitle"], 14, theme["body"]
                )
                divider = _add_box(
                    target_slide, "AccentDivider", slide_w * 0.06, slide_h * 0.33, slide_w * 0.24, 4.5,
                    theme["accent"], shape_type=MSO_SHAPE_RECTANGLE
                )

                cards, accent_bars = [], []
                n_cards = min(4, max(2, len(items)))
                gap = 18.0
                usable_w = slide_w * 0.88 - gap * (n_cards - 1)
                card_w = usable_w / n_cards
                for idx in range(n_cards):
                    item = items[idx] if idx < len(items) else {"metric": "+99%", "heading": f"Mục {idx+1}", "body": "Nhập nội dung..."}
                    x = slide_w * 0.06 + idx * (card_w + gap)
                    y = slide_h * 0.40
                    h = slide_h * 0.48
                    card = _add_box(
                        target_slide, f"KPICard_{idx+1}", x, y, card_w, h,
                        theme["card"], border_rgb=theme["border"], border_weight=1.5
                    )
                    # Thanh màu nhấn ở đỉnh mỗi thẻ
                    bar = _add_box(
                        target_slide, f"KPITopBar_{idx+1}", x + 12.0, y + 6.0, card_w - 24.0, 5.0,
                        theme["accent"] if idx % 2 == 0 else theme["accent2"], shape_type=MSO_SHAPE_RECTANGLE
                    )
                    text = f"\n{item.get('metric', '')}\n{item.get('heading', '')}\n\n{item.get('body', '')}"
                    _style_text(card, text, 14, theme["title"], align=1, margin_lr=16.0, margin_tb=12.0)
                    try:
                        p2 = card.TextFrame.TextRange.Paragraphs(2)
                        p2.Font.Size = 32
                        p2.Font.Bold = MSO_TRUE
                        p2.Font.Color.RGB = theme["accent"] if idx % 2 == 0 else theme["accent2"]
                        p3 = card.TextFrame.TextRange.Paragraphs(3)
                        p3.Font.Size = 16
                        p3.Font.Bold = MSO_TRUE
                    except pywintypes.com_error:
                        pass
                    cards.append(card)
                    accent_bars.append(bar)

                role_shapes["badge"] = [badge]
                role_shapes["title"] = [title_tb, sub_tb]
                role_shapes["divider"] = [divider]
                role_shapes["cards"] = cards
                role_shapes["accent_bars"] = accent_bars
                role_shapes["highlight_card"] = [cards[0]] if cards else []
                effects_added += _apply_plan_to_roles(
                    target_slide, role_shapes, effects_plan, preset_map,
                    click_mode=click_mode, items_per_click=items_per_click,
                )

            if layout != "morph_split_story":
                target_slide.Select()

            mode_label = "vào Slide hiện tại" if target_mode != "new_slide" else "ra Slide mới"
            return {
                "status": "ok",
                "template_id": template["id"],
                "template_name": template["name"],
                "created_slides": created_slides,
                "effects_added": effects_added,
                "message": f"Đã chèn mẫu '{template['name']}' {mode_label} (Slide #{created_slides[0]}) kèm {effects_added} hiệu ứng sẵn có!",
            }

        except PowerPointError:
            raise
        except pywintypes.com_error as exc:
            raise PowerPointError(f"Lỗi COM khi chèn mẫu Slide: {exc}") from exc
