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

# PowerPoint AutoShape constants
MSO_SHAPE_RECTANGLE = 1
MSO_SHAPE_ROUNDED_RECTANGLE = 5
MSO_SHAPE_OVAL = 9
MSO_TEXT_ORIENTATION_HORIZONTAL = 1
PP_LAYOUT_BLANK = 12


def _rgb(r: int, g: int, b: int) -> int:
    """Chuyển RGB (0-255) sang mã màu BGR integer của Office COM."""
    return (b << 16) | (g << 8) | r


THEMES: Dict[str, Dict[str, int]] = {
    "modern_dark": {
        "bg": _rgb(15, 23, 42),        # Slate 900
        "card": _rgb(30, 41, 59),      # Slate 800
        "accent": _rgb(56, 189, 248),  # Sky 400
        "accent2": _rgb(129, 140, 248),# Indigo 400
        "title": _rgb(248, 250, 252),  # Slate 50
        "body": _rgb(203, 213, 225),   # Slate 300
        "border": _rgb(51, 65, 85),
    },
    "clean_light": {
        "bg": _rgb(248, 250, 252),     # Slate 50
        "card": _rgb(255, 255, 255),   # White
        "accent": _rgb(37, 99, 235),   # Blue 600
        "accent2": _rgb(14, 165, 233), # Sky 500
        "title": _rgb(15, 23, 42),     # Slate 900
        "body": _rgb(71, 85, 105),     # Slate 600
        "border": _rgb(226, 232, 240),
    },
    "editorial_warm": {
        "bg": _rgb(250, 247, 242),     # Warm Ivory
        "card": _rgb(255, 255, 255),
        "accent": _rgb(234, 88, 12),   # Orange 600
        "accent2": _rgb(217, 119, 6),  # Amber 600
        "title": _rgb(28, 25, 23),     # Stone 900
        "body": _rgb(87, 83, 78),      # Stone 600
        "border": _rgb(231, 229, 228),
    },
}


# Danh sách mẫu Slide kết hợp nhiều hiệu ứng sẵn có
SLIDE_TEMPLATES: List[Dict[str, Any]] = [
    {
        "id": "tpl_editorial_kpi",
        "name": "Editorial Hero & 3 Thẻ KPI",
        "description": "Kết hợp 4 hiệu ứng: Tiêu đề trượt mượt + Đường kẻ quét + 3 thẻ KPI xuất hiện nối tiếp + Nhịp đập KPI nổi bật.",
        "layout": "kpi_cards",
        "theme": "modern_dark",
        "slide_count": 1,
        "effects_plan": [
            {"role": "badge", "preset_id": "ent_elastic_pop", "trigger": "on_click", "delay": 0.0},
            {"role": "title", "preset_id": "ent_editorial_slide_fade", "trigger": "with_previous", "delay": 0.1},
            {"role": "divider", "preset_id": "ent_clean_wipe_reveal", "trigger": "with_previous", "delay": 0.25},
            {"role": "cards", "preset_id": "ent_stagger_cascade", "trigger": "with_previous", "delay": 0.4, "stagger_delay": 0.15},
            {"role": "highlight_card", "preset_id": "emp_kpi_pulse", "trigger": "after_previous", "delay": 0.2},
        ],
        "default_content": {
            "badge": "BÁO CÁO NỔI BẬT",
            "title": "Kết quả Tăng trưởng Quý 4",
            "subtitle": "Nhấp vào từng thẻ bên dưới để nhập số liệu và nội dung của bạn",
            "items": [
                {"metric": "+142%", "heading": "Doanh thu", "body": "Tăng trưởng vượt kế hoạch nhờ mở rộng kênh mới."},
                {"metric": "98.4%", "heading": "Hài lòng", "body": "Điểm đánh giá dịch vụ trung bình từ khách hàng."},
                {"metric": "3.2x", "heading": "Hiệu suất", "body": "Tốc độ xử lý tự động hóa tăng gấp 3 lần."},
            ],
        },
    },
    {
        "id": "tpl_process_timeline",
        "name": "Lộ trình 4 Bước Năng động",
        "description": "Kết hợp đường kẻ quét ngang, 4 mốc tròn bật nảy, vòng xoay nhấn mạnh và nội dung trượt mượt theo nhịp.",
        "layout": "timeline_4",
        "theme": "clean_light",
        "slide_count": 1,
        "effects_plan": [
            {"role": "title", "preset_id": "ent_editorial_slide_fade", "trigger": "on_click", "delay": 0.0},
            {"role": "divider", "preset_id": "ent_clean_wipe_reveal", "trigger": "with_previous", "delay": 0.2},
            {"role": "nodes", "preset_id": "ent_elastic_pop", "trigger": "with_previous", "delay": 0.35, "stagger_delay": 0.14},
            {"role": "cards", "preset_id": "ent_stagger_cascade", "trigger": "with_previous", "delay": 0.5, "stagger_delay": 0.14},
            {"role": "accent_node", "preset_id": "emp_badge_spin", "trigger": "after_previous", "delay": 0.15},
        ],
        "default_content": {
            "badge": "QUY TRÌNH TRIỂN KHAI",
            "title": "4 Bước Chuyển đổi Số Toàn diện",
            "subtitle": "Chỉnh sửa trực tiếp tên bước và mô tả ngay trên slide PowerPoint",
            "items": [
                {"metric": "01", "heading": "Khảo sát", "body": "Thu thập dữ liệu & xác định điểm nghẽn."},
                {"metric": "02", "heading": "Thiết kế", "body": "Xây dựng kiến trúc giải pháp tối ưu."},
                {"metric": "03", "heading": "Triển khai", "body": "Áp dụng thử nghiệm và đo lường thực tế."},
                {"metric": "04", "heading": "Mở rộng", "body": "Nhân rộng quy mô toàn doanh nghiệp."},
            ],
        },
    },
    {
        "id": "tpl_morph_hero_story",
        "name": "Kể chuyện Hero → Split Morph (2 Slide)",
        "description": "Tự tạo cặp 2 Slide nối tiếp bằng Morph Transition: Slide 1 giới thiệu tiêu điểm, Slide 2 trượt khối chủ đạo sang trái & mở 3 ý phân tích.",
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
) -> None:
    tf = shape.TextFrame
    tf.WordWrap = MSO_TRUE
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


def _set_bg(slide: Any, color_rgb: int) -> None:
    try:
        slide.FollowMasterBackground = 0
        slide.Background.Fill.Solid()
        slide.Background.Fill.ForeColor.RGB = color_rgb
    except pywintypes.com_error:
        pass


def _add_rounded_box(
    slide: Any,
    name: str,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_rgb: int,
    border_rgb: Optional[int] = None,
    shape_type: int = MSO_SHAPE_ROUNDED_RECTANGLE,
) -> Any:
    shp = slide.Shapes.AddShape(shape_type, left, top, width, height)
    shp.Name = name
    shp.Fill.Solid()
    shp.Fill.ForeColor.RGB = fill_rgb
    if border_rgb is not None:
        shp.Line.Visible = MSO_TRUE
        shp.Line.ForeColor.RGB = border_rgb
        shp.Line.Weight = 1.0
    else:
        shp.Line.Visible = 0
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
    _style_text(tb, text, font_size, color_rgb, bold=bold, align=align)
    return tb


def _resolve_preset(store_presets: Dict[str, Dict[str, Any]], preset_id: str) -> Optional[Dict[str, Any]]:
    return store_presets.get(preset_id)


def generate_composed_slide(
    preset_map: Dict[str, Dict[str, Any]],
    template_id: Optional[str] = None,
    custom_preset_ids: Optional[List[str]] = None,
    theme_name: str = "modern_dark",
    content: Optional[Dict[str, Any]] = None,
    bundle_steps: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """
    Tự động tạo 1 (hoặc 2 với Morph) Slide mẫu có bố cục đẹp mắt, sẵn các khung chữ để nhập nội dung
    và tự động phối hợp nhiều hiệu ứng Animation/Morph trong 1 Undo Entry duy nhất.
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

    # Xây dựng kế hoạch hiệu ứng (từ bundle_steps, custom_preset_ids, hoặc template mặc định)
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

            try:
                insert_after = int(active_window.View.Slide.SlideIndex)
            except Exception:
                insert_after = int(pres.Slides.Count)

            ppt_app.StartNewUndoEntry()

            new_slide = pres.Slides.Add(insert_after + 1, PP_LAYOUT_BLANK)
            _set_bg(new_slide, theme["bg"])

            role_shapes: Dict[str, List[Any]] = {
                "badge": [],
                "title": [],
                "subtitle": [],
                "divider": [],
                "cards": [],
                "nodes": [],
                "hero": [],
                "highlight_card": [],
                "accent_node": [],
            }
            created_slides = [int(new_slide.SlideIndex)]
            effects_added = 0
            items = merged_content.get("items", [])

            if layout == "morph_split_story":
                # Slide 1: Hero ở giữa + Tiêu đề lớn
                hero_tag = f"!!hero_{uuid.uuid4().hex[:5]}"
                hero = _add_rounded_box(
                    new_slide,
                    hero_tag,
                    slide_w * 0.28,
                    slide_h * 0.16,
                    slide_w * 0.44,
                    slide_h * 0.42,
                    theme["accent"],
                )
                _style_text(
                    hero,
                    f"{merged_content['badge']}\n\n[Nhấp đúp để thay nội dung hoặc dán ảnh chủ đạo]",
                    18,
                    _rgb(255, 255, 255),
                    bold=True,
                    align=2,
                )
                title_tb = _add_textbox(
                    new_slide,
                    f"!!title_{uuid.uuid4().hex[:5]}",
                    slide_w * 0.1,
                    slide_h * 0.64,
                    slide_w * 0.8,
                    slide_h * 0.15,
                    merged_content["title"],
                    32,
                    theme["title"],
                    bold=True,
                    align=2,
                )
                sub_tb = _add_textbox(
                    new_slide,
                    "Subtitle",
                    slide_w * 0.15,
                    slide_h * 0.79,
                    slide_w * 0.7,
                    slide_h * 0.1,
                    merged_content["subtitle"],
                    14,
                    theme["body"],
                    align=2,
                )
                role_shapes["hero"] = [hero]
                role_shapes["title"] = [title_tb, sub_tb]

                # Áp hiệu ứng xuất hiện cho Slide 1
                for step in effects_plan:
                    if step.get("role") in ("hero", "title"):
                        preset = _resolve_preset(preset_map, step["preset_id"])
                        if preset and preset.get("animation"):
                            for idx, shp in enumerate(role_shapes[step["role"]]):
                                effects_added += apply_animation_layers_to_shape(
                                    new_slide,
                                    shp,
                                    preset["animation"],
                                    step.get("overrides", {}),
                                    shape_order_index=idx,
                                    extra_base_delay=float(step.get("delay", 0.0)),
                                    force_first_trigger=step.get("trigger"),
                                )

                # Nhân đôi Slide 1 -> Slide 2 với Morph Transition
                slide2 = new_slide.Duplicate().Item(1)
                created_slides.append(int(slide2.SlideIndex))
                s2_hero = slide2.Shapes.Item(1)
                s2_title = slide2.Shapes.Item(2)
                s2_sub = slide2.Shapes.Item(3)

                # Chuyển Hero sang cột trái 36%
                s2_hero.Left = slide_w * 0.06
                s2_hero.Top = slide_h * 0.14
                s2_hero.Width = slide_w * 0.36
                s2_hero.Height = slide_h * 0.72

                # Đưa Title lên góc phải trên
                s2_title.Left = slide_w * 0.46
                s2_title.Top = slide_h * 0.12
                s2_title.Width = slide_w * 0.48
                s2_title.TextFrame.TextRange.Font.Size = 24
                try:
                    s2_title.TextFrame.TextRange.ParagraphFormat.Alignment = 1
                except pywintypes.com_error:
                    pass
                s2_sub.Top = -(float(s2_sub.Height) + 40.0)

                # Thêm 3 thẻ nội dung bên phải trên Slide 2
                card_shapes = []
                card_top = slide_h * 0.28
                card_h = slide_h * 0.17
                gap = slide_h * 0.03
                for idx, item in enumerate(items[:3]):
                    card = _add_rounded_box(
                        slide2,
                        f"StoryCard_{idx + 1}",
                        slide_w * 0.46,
                        card_top + idx * (card_h + gap),
                        slide_w * 0.48,
                        card_h,
                        theme["card"],
                        theme["border"],
                    )
                    text = f"{item.get('metric', f'0{idx+1}')}  {item.get('heading', 'Tiêu đề')}\n{item.get('body', 'Nhập nội dung tại đây...')}"
                    _style_text(card, text, 13, theme["title"], bold=False, align=1)
                    card_shapes.append(card)

                # Bật Morph trên Slide 2
                slide2.SlideShowTransition.EntryEffect = MORPH_MODE_CODES["object"]
                slide2.SlideShowTransition.Duration = 1.0

                # Áp hiệu ứng Stagger cho các thẻ trên Slide 2
                cards_step = next((s for s in effects_plan if s.get("role") == "cards"), None)
                if cards_step:
                    preset = _resolve_preset(preset_map, cards_step["preset_id"])
                    if preset and preset.get("animation"):
                        ov = dict(cards_step.get("overrides", {}))
                        if "stagger_delay" in cards_step:
                            ov["stagger_delay"] = cards_step["stagger_delay"]
                        for idx, shp in enumerate(card_shapes):
                            effects_added += apply_animation_layers_to_shape(
                                slide2,
                                shp,
                                preset["animation"],
                                ov,
                                shape_order_index=idx,
                                extra_base_delay=float(cards_step.get("delay", 0.2)),
                                force_first_trigger="with_previous",
                            )
                slide2.Select()

            elif layout == "timeline_4":
                badge = _add_rounded_box(
                    new_slide,
                    "Badge",
                    slide_w * 0.06,
                    slide_h * 0.07,
                    slide_w * 0.22,
                    slide_h * 0.055,
                    theme["accent"],
                )
                _style_text(badge, merged_content["badge"], 11, _rgb(255, 255, 255), bold=True, align=2)

                title_tb = _add_textbox(
                    new_slide,
                    "Title",
                    slide_w * 0.06,
                    slide_h * 0.14,
                    slide_w * 0.88,
                    slide_h * 0.11,
                    merged_content["title"],
                    30,
                    theme["title"],
                    bold=True,
                )
                sub_tb = _add_textbox(
                    new_slide,
                    "Subtitle",
                    slide_w * 0.06,
                    slide_h * 0.24,
                    slide_w * 0.88,
                    slide_h * 0.07,
                    merged_content["subtitle"],
                    13,
                    theme["body"],
                )
                divider = _add_rounded_box(
                    new_slide,
                    "TimelineLine",
                    slide_w * 0.08,
                    slide_h * 0.43,
                    slide_w * 0.84,
                    4.0,
                    theme["accent"],
                    shape_type=MSO_SHAPE_RECTANGLE,
                )

                nodes = []
                cards = []
                n_items = min(4, max(3, len(items)))
                col_w = (slide_w * 0.88) / n_items
                for idx in range(n_items):
                    item = items[idx] if idx < len(items) else {"metric": f"0{idx+1}", "heading": f"Bước {idx+1}", "body": "Nhập mô tả..."}
                    cx = slide_w * 0.06 + col_w * idx + col_w / 2.0
                    node_size = 44.0
                    node = _add_rounded_box(
                        new_slide,
                        f"StepNode_{idx + 1}",
                        cx - node_size / 2.0,
                        slide_h * 0.43 - node_size / 2.0 + 2.0,
                        node_size,
                        node_size,
                        theme["accent"] if idx % 2 == 0 else theme["accent2"],
                        shape_type=MSO_SHAPE_OVAL,
                    )
                    _style_text(node, str(item.get("metric", f"0{idx+1}")), 14, _rgb(255, 255, 255), bold=True, align=2)
                    nodes.append(node)

                    card = _add_rounded_box(
                        new_slide,
                        f"StepCard_{idx + 1}",
                        slide_w * 0.06 + col_w * idx + 8.0,
                        slide_h * 0.52,
                        col_w - 16.0,
                        slide_h * 0.36,
                        theme["card"],
                        theme["border"],
                    )
                    _style_text(
                        card,
                        f"{item.get('heading', f'Bước {idx+1}')}\n\n{item.get('body', 'Nhập nội dung tại đây')}",
                        13,
                        theme["title"],
                        bold=False,
                        align=2,
                    )
                    cards.append(card)

                role_shapes["badge"] = [badge]
                role_shapes["title"] = [title_tb, sub_tb]
                role_shapes["divider"] = [divider]
                role_shapes["nodes"] = nodes
                role_shapes["cards"] = cards
                role_shapes["accent_node"] = [nodes[0]] if nodes else []

                effects_added += _apply_plan_to_roles(new_slide, role_shapes, effects_plan, preset_map)
                new_slide.Select()

            else:
                # Default: Editorial Hero & 3 KPI Cards
                badge = _add_rounded_box(
                    new_slide,
                    "Badge",
                    slide_w * 0.06,
                    slide_h * 0.08,
                    slide_w * 0.21,
                    slide_h * 0.055,
                    theme["accent"],
                )
                _style_text(badge, merged_content["badge"], 11, _rgb(15, 23, 42), bold=True, align=2)

                title_tb = _add_textbox(
                    new_slide,
                    "Title",
                    slide_w * 0.06,
                    slide_h * 0.15,
                    slide_w * 0.88,
                    slide_h * 0.12,
                    merged_content["title"],
                    34,
                    theme["title"],
                    bold=True,
                )
                sub_tb = _add_textbox(
                    new_slide,
                    "Subtitle",
                    slide_w * 0.06,
                    slide_h * 0.26,
                    slide_w * 0.88,
                    slide_h * 0.07,
                    merged_content["subtitle"],
                    14,
                    theme["body"],
                )
                divider = _add_rounded_box(
                    new_slide,
                    "AccentDivider",
                    slide_w * 0.06,
                    slide_h * 0.34,
                    slide_w * 0.22,
                    4.0,
                    theme["accent"],
                    shape_type=MSO_SHAPE_RECTANGLE,
                )

                cards = []
                n_cards = min(4, max(2, len(items)))
                gap = 18.0
                usable_w = slide_w * 0.88 - gap * (n_cards - 1)
                card_w = usable_w / n_cards
                for idx in range(n_cards):
                    item = items[idx] if idx < len(items) else {"metric": "+99%", "heading": f"Mục {idx+1}", "body": "Nhập nội dung..."}
                    card = _add_rounded_box(
                        new_slide,
                        f"KPICard_{idx + 1}",
                        slide_w * 0.06 + idx * (card_w + gap),
                        slide_h * 0.41,
                        card_w,
                        slide_h * 0.46,
                        theme["card"],
                        theme["border"],
                    )
                    text = f"{item.get('metric', '')}\n{item.get('heading', '')}\n\n{item.get('body', '')}"
                    _style_text(card, text, 16, theme["title"], bold=False, align=1)
                    try:
                        # Tô màu nổi bật cho dòng metric đầu tiên
                        first_para = card.TextFrame.TextRange.Paragraphs(1)
                        first_para.Font.Size = 32
                        first_para.Font.Bold = MSO_TRUE
                        first_para.Font.Color.RGB = theme["accent"] if idx == 0 else theme["accent2"]
                        second_para = card.TextFrame.TextRange.Paragraphs(2)
                        second_para.Font.Size = 16
                        second_para.Font.Bold = MSO_TRUE
                    except pywintypes.com_error:
                        pass
                    cards.append(card)

                role_shapes["badge"] = [badge]
                role_shapes["title"] = [title_tb, sub_tb]
                role_shapes["divider"] = [divider]
                role_shapes["cards"] = cards
                role_shapes["highlight_card"] = [cards[0]] if cards else []

                effects_added += _apply_plan_to_roles(new_slide, role_shapes, effects_plan, preset_map)
                new_slide.Select()

            return {
                "status": "ok",
                "template_id": template["id"],
                "template_name": template["name"],
                "created_slides": created_slides,
                "effects_added": effects_added,
                "message": f"Đã tạo thành công {len(created_slides)} slide mẫu '{template['name']}' với {effects_added} hiệu ứng phối hợp!",
            }

        except PowerPointError:
            raise
        except pywintypes.com_error as exc:
            raise PowerPointError(f"Lỗi COM khi tạo slide mẫu: {exc}") from exc


def _apply_plan_to_roles(
    slide: Any,
    role_shapes: Dict[str, List[Any]],
    effects_plan: List[Dict[str, Any]],
    preset_map: Dict[str, Dict[str, Any]],
) -> int:
    total = 0
    for step in effects_plan:
        role = step.get("role", "")
        shapes = role_shapes.get(role, [])
        if not shapes:
            continue
        preset = _resolve_preset(preset_map, str(step.get("preset_id", "")))
        if not preset or not preset.get("animation"):
            continue

        overrides = dict(step.get("overrides", {}))
        if "stagger_delay" in step:
            overrides["stagger_delay"] = step["stagger_delay"]
        if role in ("highlight_card", "accent_node"):
            overrides["clear_existing"] = False

        for idx, shp in enumerate(shapes):
            total += apply_animation_layers_to_shape(
                slide=slide,
                shape=shp,
                anim_cfg=preset["animation"],
                overrides=overrides,
                shape_order_index=idx,
                extra_base_delay=float(step.get("delay", 0.0)),
                force_first_trigger=step.get("trigger"),
            )
    return total
