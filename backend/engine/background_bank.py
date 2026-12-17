from __future__ import annotations

from typing import Any, Dict, List, Optional, Set

import pywintypes

from backend.engine.ppt_connector import (
    PowerPointError,
    com_session,
    get_active_powerpoint,
)
from backend.engine.template_composer import _rgb, get_asset_image_path

# MsoGradientStyle constants
MSO_GRADIENT_HORIZONTAL = 1
MSO_GRADIENT_VERTICAL = 2
MSO_GRADIENT_DIAGONAL_UP = 3
MSO_GRADIENT_DIAGONAL_DOWN = 4

# 12 Mẫu Background chuyên nghiệp phù hợp với từng loại Slide mẫu
BACKGROUND_BANK: List[Dict[str, Any]] = [
    {
        "id": "bg_img_heritage",
        "name": "Di sản Sen & Mây Cổ",
        "category": "culture",
        "suitable_for": "Di sản, Văn học, Lịch sử, Văn hóa Việt Nam",
        "bg_type": "image",
        "image_file": "heritage_lotus.jpg",
        "preview_css": "linear-gradient(135deg, #f3e5c8 0%, #d9a05b 55%, #8b2e2e 100%)",
    },
    {
        "id": "bg_img_education",
        "name": "Học đường 3D Năng động",
        "category": "education",
        "suitable_for": "Giáo viên giỏi, Bài giảng, Trò chơi lớp học",
        "bg_type": "image",
        "image_file": "education_3d_hero.jpg",
        "preview_css": "linear-gradient(135deg, #e0f2fe 0%, #7dd3fc 55%, #fb923c 100%)",
    },
    {
        "id": "bg_img_isometric",
        "name": "Công nghệ Isometric 3D",
        "category": "business",
        "suitable_for": "Báo cáo tổng kết, Ngân hàng, Chuyển đổi số",
        "bg_type": "image",
        "image_file": "isometric_analytics.jpg",
        "preview_css": "linear-gradient(135deg, #f8fafc 0%, #38bdf8 55%, #1d4ed8 100%)",
    },
    {
        "id": "bg_img_philosophy",
        "name": "Học thuật Cổ điển Sepia",
        "category": "academic",
        "suitable_for": "Triết học, Nghiên cứu, Khóa luận, Trích dẫn",
        "bg_type": "image",
        "image_file": "philosophy_classical.jpg",
        "preview_css": "linear-gradient(135deg, #3b2314 0%, #784826 55%, #d4a359 100%)",
    },
    {
        "id": "bg_img_creative",
        "name": "Không gian Sáng tạo 3D",
        "category": "creative",
        "suitable_for": "Giới thiệu nhóm, Motion CV, Portfolio, Startup",
        "bg_type": "image",
        "image_file": "team_avatar_creative.jpg",
        "preview_css": "linear-gradient(135deg, #1e1038 0%, #7e22ce 55%, #f97316 100%)",
    },
    {
        "id": "bg_img_eco",
        "name": "Kiến trúc Xanh & Ánh nắng",
        "category": "culture",
        "suitable_for": "Môi trường, Kiến trúc xanh, Du lịch, Kể chuyện",
        "bg_type": "image",
        "image_file": "eco_architecture.jpg",
        "preview_css": "linear-gradient(135deg, #064e3b 0%, #10b981 55%, #fef3c7 100%)",
    },
    {
        "id": "bg_grad_ceremonial",
        "name": "Đỏ Cờ Đại Hội & Hội Nghị",
        "category": "report",
        "suitable_for": "Đại hội, Hội nghị tổng kết, Tham luận, Đoàn – Đội",
        "bg_type": "gradient",
        "color1": (153, 27, 27),
        "color2": (88, 12, 18),
        "gradient_style": MSO_GRADIENT_DIAGONAL_DOWN,
        "preview_css": "linear-gradient(135deg, #991b1b 0%, #580c12 100%)",
    },
    {
        "id": "bg_grad_neon_navy",
        "name": "Đêm Navy Hiện Đại (Tech)",
        "category": "business",
        "suitable_for": "Báo cáo KPI, Pitch Deck, Công nghệ, Kinh doanh",
        "bg_type": "gradient",
        "color1": (15, 23, 42),
        "color2": (30, 58, 138),
        "gradient_style": MSO_GRADIENT_DIAGONAL_UP,
        "preview_css": "linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%)",
    },
    {
        "id": "bg_grad_clean_sky",
        "name": "Xanh Sáng Tối Giản (Khóa Luận)",
        "category": "academic",
        "suitable_for": "Khóa luận tốt nghiệp, Đồ án, Báo cáo chuyên môn",
        "bg_type": "gradient",
        "color1": (248, 250, 252),
        "color2": (219, 234, 254),
        "gradient_style": MSO_GRADIENT_DIAGONAL_DOWN,
        "preview_css": "linear-gradient(135deg, #f8fafc 0%, #dbeafe 100%)",
    },
    {
        "id": "bg_grad_royal_purple",
        "name": "Tím Hoàng Gia (Tâm lý / Sáng tạo)",
        "category": "creative",
        "suitable_for": "Tâm lý học MBTI, Sơ đồ tư duy, Giới thiệu nhóm",
        "bg_type": "gradient",
        "color1": (30, 17, 54),
        "color2": (76, 29, 149),
        "gradient_style": MSO_GRADIENT_DIAGONAL_UP,
        "preview_css": "linear-gradient(135deg, #1e1136 0%, #4c1d95 100%)",
    },
    {
        "id": "bg_grad_warm_cream",
        "name": "Kem Ấm Editorial (Văn học)",
        "category": "education",
        "suitable_for": "Bài giảng Văn học, Lịch sử, Kể chuyện nhẹ nhàng",
        "bg_type": "gradient",
        "color1": (255, 251, 235),
        "color2": (254, 215, 170),
        "gradient_style": MSO_GRADIENT_DIAGONAL_DOWN,
        "preview_css": "linear-gradient(135deg, #fffbeb 0%, #fed7aa 100%)",
    },
    {
        "id": "bg_grad_emerald_fresh",
        "name": "Ngọc Bích Tươi Mới (Eco)",
        "category": "culture",
        "suitable_for": "Nông nghiệp xanh, Y tế, Giáo dục kỹ năng sống",
        "bg_type": "gradient",
        "color1": (236, 253, 245),
        "color2": (167, 243, 208),
        "gradient_style": MSO_GRADIENT_DIAGONAL_DOWN,
        "preview_css": "linear-gradient(135deg, #ecfdf5 0%, #a7f3d0 100%)",
    },
]


def list_backgrounds() -> List[Dict[str, Any]]:
    return BACKGROUND_BANK


def parse_slide_range(spec: str, total_slides: int) -> List[int]:
    """
    Phân tích chuỗi chỉ định slide như '1, 3, 5' hoặc '2-4' hoặc '1, 3-6'
    thành danh sách chỉ số slide hợp lệ (1..total_slides), đã sắp xếp và loại trùng.
    """
    if not spec or not spec.strip():
        return []
    result: Set[int] = set()
    parts = spec.replace(";", ",").split(",")
    for raw in parts:
        token = raw.strip()
        if not token:
            continue
        if "-" in token:
            bounds = token.split("-", 1)
            try:
                start = int(bounds[0].strip())
                end = int(bounds[1].strip())
                if start > end:
                    start, end = end, start
                for idx in range(max(1, start), min(total_slides, end) + 1):
                    result.add(idx)
            except ValueError:
                continue
        else:
            try:
                idx = int(token)
                if 1 <= idx <= total_slides:
                    result.add(idx)
            except ValueError:
                continue
    return sorted(result)


def apply_background_preset(
    background_id: str,
    scope: str = "current",
    slide_range: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Áp dụng mẫu Background (ảnh độ phân giải cao hoặc gradient 2 màu) cho:
    - scope == 'current': Slide hiện tại đang chọn
    - scope == 'all': Toàn bộ các Slide trong bài thuyết trình
    - scope == 'range': Một số Slide cụ thể theo chuỗi `slide_range` (vd: '1, 3-5')
    """
    bg = next((b for b in BACKGROUND_BANK if b["id"] == background_id), None)
    if not bg:
        raise PowerPointError(f"Không tìm thấy mẫu nền '{background_id}'.")

    img_path: Optional[str] = None
    if bg["bg_type"] == "image":
        img_path = get_asset_image_path(bg["image_file"])
        if not img_path:
            raise PowerPointError(f"Không tìm thấy tệp ảnh nền '{bg['image_file']}'.")

    with com_session():
        try:
            ppt_app, active_window = get_active_powerpoint()
            pres = ppt_app.ActivePresentation
            total_slides = int(pres.Slides.Count)
            if total_slides == 0:
                raise PowerPointError("Bài thuyết trình hiện chưa có slide nào.")

            scope_norm = (scope or "current").lower()
            if scope_norm == "all":
                target_indices = list(range(1, total_slides + 1))
            elif scope_norm == "range":
                target_indices = parse_slide_range(slide_range or "", total_slides)
                if not target_indices:
                    raise PowerPointError(
                        f"Danh sách trang slide '{slide_range}' không hợp lệ (hiện có {total_slides} slide). Hãy nhập kiểu: 1, 3-5"
                    )
            else:
                curr_idx = int(active_window.View.Slide.SlideIndex)
                target_indices = [curr_idx]

            ppt_app.StartNewUndoEntry()

            for idx in target_indices:
                slide = pres.Slides.Item(idx)
                slide.FollowMasterBackground = 0
                fill = slide.Background.Fill
                if bg["bg_type"] == "image" and img_path:
                    fill.UserPicture(img_path)
                else:
                    c1 = bg["color1"]
                    c2 = bg["color2"]
                    style = int(bg.get("gradient_style", MSO_GRADIENT_DIAGONAL_DOWN))
                    fill.TwoColorGradient(style, 1)
                    fill.ForeColor.RGB = _rgb(*c1)
                    fill.BackColor.RGB = _rgb(*c2)

            return {
                "status": "ok",
                "background_id": bg["id"],
                "background_name": bg["name"],
                "scope": scope_norm,
                "slides_affected": target_indices,
                "count": len(target_indices),
                "message": (
                    f"Đã áp dụng nền '{bg['name']}' cho toàn bộ {len(target_indices)} slide!"
                    if scope_norm == "all"
                    else f"Đã áp dụng nền '{bg['name']}' cho {len(target_indices)} slide ({', '.join(str(i) for i in target_indices)})!"
                ),
            }
        except PowerPointError:
            raise
        except pywintypes.com_error as exc:
            raise PowerPointError(f"Lỗi COM khi áp dụng Background: {exc}") from exc
