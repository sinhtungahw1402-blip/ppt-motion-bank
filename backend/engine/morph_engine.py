from __future__ import annotations

import math
import uuid
from typing import Any, Dict, List, Optional, Tuple

import pythoncom
import pywintypes
import win32com.client

# Hằng số PowerPoint Object Model
PP_SELECTION_SHAPES = 2
PP_SELECTION_TEXT = 3
MSO_TRUE = -1
MSO_FALSE = 0

# Mã EntryEffect chuẩn cho Morph trên PowerPoint 2019 / 2021 / 2024 / Microsoft 365
MORPH_MODE_CODES: Dict[str, int] = {
    "object": 3954,      # ppEffectMorphByObject
    "word": 3955,        # ppEffectMorphByWord
    "character": 3956,   # ppEffectMorphByChar
}


class PowerPointMorphError(RuntimeError):
    """Lỗi nghiệp vụ trả về thông báo rõ ràng cho giao diện người dùng."""


def _get_active_powerpoint() -> Any:
    try:
        ppt_app = win32com.client.GetActiveObject("PowerPoint.Application")
    except pywintypes.com_error as exc:
        raise PowerPointMorphError(
            "Không tìm thấy Microsoft PowerPoint đang mở. Hãy mở một bài thuyết trình trước."
        ) from exc

    if ppt_app.Presentations.Count == 0:
        raise PowerPointMorphError("PowerPoint chưa mở tệp trình chiếu (.pptx) nào.")

    try:
        active_window = ppt_app.ActiveWindow
    except pywintypes.com_error as exc:
        raise PowerPointMorphError(
            "Không thể thao tác khi PowerPoint đang ở chế độ trình chiếu hoặc thu nhỏ."
        ) from exc

    return ppt_app, active_window


def _scale_text_font(shape: Any, font_scale_factor: float) -> None:
    """Thu phóng cỡ chữ bên trong Shape, hỗ trợ cả ô chữ có nhiều cỡ font khác nhau."""
    if not font_scale_factor or math.isclose(font_scale_factor, 1.0, rel_tol=1e-3):
        return

    try:
        if shape.HasTextFrame != MSO_TRUE or shape.TextFrame.HasText != MSO_TRUE:
            return
        text_range = shape.TextFrame.TextRange
        base_size = text_range.Font.Size
        if base_size and base_size > 0:
            text_range.Font.Size = max(6.0, round(base_size * font_scale_factor, 1))
        else:
            for idx in range(1, text_range.Runs().Count + 1):
                run = text_range.Runs(idx)
                if run.Font.Size and run.Font.Size > 0:
                    run.Font.Size = max(6.0, round(run.Font.Size * font_scale_factor, 1))
    except pywintypes.com_error:
        pass


def _resize_shape(
    shape: Any,
    new_width: float,
    new_height: Optional[float],
    lock_aspect_ratio: bool,
) -> None:
    """Thay đổi kích thước an toàn, ưu tiên giữ đúng tỷ lệ ảnh/nhóm nếu được bật."""
    original_lock = None
    try:
        original_lock = shape.LockAspectRatio
        shape.LockAspectRatio = MSO_TRUE if lock_aspect_ratio else MSO_FALSE
    except pywintypes.com_error:
        pass

    shape.Width = max(4.0, float(new_width))
    if not lock_aspect_ratio and new_height is not None:
        shape.Height = max(4.0, float(new_height))

    if original_lock is not None:
        try:
            shape.LockAspectRatio = original_lock
        except pywintypes.com_error:
            pass


def _compute_group_bounds(shapes: List[Any]) -> Tuple[float, float, float, float]:
    left = min(float(s.Left) for s in shapes)
    top = min(float(s.Top) for s in shapes)
    right = max(float(s.Left) + float(s.Width) for s in shapes)
    bottom = max(float(s.Top) + float(s.Height) for s in shapes)
    return left, top, max(1.0, right - left), max(1.0, bottom - top)


def _apply_selected_transform(
    shapes: List[Any],
    transform: Dict[str, Any],
    slide_w: float,
    slide_h: float,
) -> None:
    align = transform.get("align", "relative")
    scale_factor = float(transform.get("scale_factor", 1.0))
    rotation_delta = float(transform.get("rotation_delta", 0.0))
    lock_aspect = bool(transform.get("lock_aspect_ratio", True))
    font_scale = float(transform.get("font_scale_factor", 1.0))

    g_left, g_top, g_width, g_height = _compute_group_bounds(shapes)
    g_cx = g_left + g_width / 2.0
    g_cy = g_top + g_height / 2.0

    if align == "center_middle":
        target_cx = slide_w / 2.0
        target_cy = slide_h / 2.0
        for shape in shapes:
            cx = float(shape.Left) + float(shape.Width) / 2.0
            cy = float(shape.Top) + float(shape.Height) / 2.0

            rel_x = (cx - g_cx) * scale_factor
            rel_y = (cy - g_cy) * scale_factor

            new_w = float(shape.Width) * scale_factor
            new_h = float(shape.Height) * scale_factor
            _resize_shape(shape, new_w, new_h, lock_aspect)

            shape.Left = target_cx + rel_x - float(shape.Width) / 2.0
            shape.Top = target_cy + rel_y - float(shape.Height) / 2.0

    elif align == "target_box":
        target_left = float(transform.get("target_left_ratio", 0.1)) * slide_w
        target_top = float(transform.get("target_top_ratio", 0.15)) * slide_h
        target_width = float(transform.get("target_width_ratio", 0.4)) * slide_w
        ratio = target_width / g_width

        for shape in shapes:
            offset_x = (float(shape.Left) - g_left) * ratio
            offset_y = (float(shape.Top) - g_top) * ratio

            new_w = float(shape.Width) * ratio
            new_h = float(shape.Height) * ratio
            _resize_shape(shape, new_w, new_h, lock_aspect)

            shape.Left = target_left + offset_x
            shape.Top = target_top + offset_y

    else:  # "relative"
        dx = float(transform.get("delta_x_ratio", 0.0)) * slide_w
        dy = float(transform.get("delta_y_ratio", 0.0)) * slide_h

        for shape in shapes:
            cx = float(shape.Left) + float(shape.Width) / 2.0
            cy = float(shape.Top) + float(shape.Height) / 2.0

            new_w = float(shape.Width) * scale_factor
            new_h = float(shape.Height) * scale_factor
            _resize_shape(shape, new_w, new_h, lock_aspect)

            shape.Left = (cx + dx) - float(shape.Width) / 2.0
            shape.Top = (cy + dy) - float(shape.Height) / 2.0

    for shape in shapes:
        if rotation_delta:
            try:
                shape.Rotation = (float(shape.Rotation) + rotation_delta) % 360.0
            except pywintypes.com_error:
                pass
        _scale_text_font(shape, font_scale)


def _apply_unselected_behavior(
    shapes: List[Any],
    behavior: str,
    morph_cfg: Dict[str, Any],
    slide_w: float,
    slide_h: float,
) -> None:
    if not shapes or behavior == "keep_still":
        return

    margin = 36.0  # 0.5 inch ra ngoài mép slide

    if behavior == "push_off_canvas_top":
        for shape in shapes:
            shape.Top = -(float(shape.Height) + margin)

    elif behavior == "push_left":
        for shape in shapes:
            shape.Left = -(float(shape.Width) + margin)

    elif behavior == "push_off_canvas_radial":
        offset_ratio = float(morph_cfg.get("unselected_offset_ratio", 1.15))
        center_x = slide_w / 2.0
        center_y = slide_h / 2.0
        push_dist = math.hypot(slide_w, slide_h) * 0.6 * offset_ratio

        for shape in shapes:
            cx = float(shape.Left) + float(shape.Width) / 2.0
            cy = float(shape.Top) + float(shape.Height) / 2.0
            vx = cx - center_x
            vy = cy - center_y
            norm = math.hypot(vx, vy)
            if norm < 1e-3:
                vx, vy, norm = 0.0, 1.0, 1.0

            new_cx = center_x + (vx / norm) * push_dist
            new_cy = center_y + (vy / norm) * push_dist
            shape.Left = new_cx - float(shape.Width) / 2.0
            shape.Top = new_cy - float(shape.Height) / 2.0

    elif behavior in ("dock_bottom_row", "shrink_to_bottom"):
        dock_scale = float(morph_cfg.get("dock_scale_factor", 0.35))
        bottom_margin = float(morph_cfg.get("dock_bottom_margin_ratio", 0.05)) * slide_h
        gap = 14.0

        for shape in shapes:
            _resize_shape(
                shape,
                float(shape.Width) * dock_scale,
                float(shape.Height) * dock_scale,
                lock_aspect_ratio=True,
            )

        total_w = sum(float(s.Width) for s in shapes) + gap * max(0, len(shapes) - 1)
        max_row_w = slide_w * 0.90
        if total_w > max_row_w and total_w > 0:
            fit_ratio = max_row_w / total_w
            for shape in shapes:
                _resize_shape(
                    shape,
                    float(shape.Width) * fit_ratio,
                    float(shape.Height) * fit_ratio,
                    lock_aspect_ratio=True,
                )
            total_w = sum(float(s.Width) for s in shapes) + gap * max(0, len(shapes) - 1)

        cursor_x = (slide_w - total_w) / 2.0
        bottom_line = slide_h - bottom_margin
        for shape in shapes:
            shape.Left = cursor_x
            shape.Top = bottom_line - float(shape.Height)
            cursor_x += float(shape.Width) + gap


def apply_morph_preset(
    preset: Dict[str, Any],
    overrides: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    Áp dụng một Morph Preset lên các Shape đang chọn trên Slide hiện tại:
    1. Bắt đầu Undo Entry duy nhất.
    2. Gắn tiền tố '!!' cho các Shape được chọn (nếu chưa có).
    3. Nhân đôi Slide hiện tại -> Slide đích.
    4. Biến đổi trạng thái đích cho nhóm Shape chọn & nhóm Shape nền.
    5. Bật Morph Transition (Object / Word / Character) và chọn Slide đích.
    """
    overrides = overrides or {}
    morph_cfg = dict(preset.get("morph", {}))
    selected_transform = dict(morph_cfg.get("selected_transform", {}))

    for key in (
        "duration",
        "mode",
        "unselected_behavior",
        "unselected_offset_ratio",
        "dock_scale_factor",
        "dock_bottom_margin_ratio",
    ):
        if key in overrides:
            morph_cfg[key] = overrides[key]

    for key in (
        "align",
        "scale_factor",
        "rotation_delta",
        "delta_x_ratio",
        "delta_y_ratio",
        "target_left_ratio",
        "target_top_ratio",
        "target_width_ratio",
        "font_scale_factor",
        "lock_aspect_ratio",
    ):
        if key in overrides:
            selected_transform[key] = overrides[key]

    pythoncom.CoInitialize()
    try:
        ppt_app, active_window = _get_active_powerpoint()
        pres = ppt_app.ActivePresentation
        selection = active_window.Selection

        if selection.Type not in (PP_SELECTION_SHAPES, PP_SELECTION_TEXT):
            raise PowerPointMorphError(
                "Bạn chưa chọn đối tượng (Shape, Ảnh hoặc Ô chữ) nào trên Slide."
            )

        selected_range = selection.ShapeRange
        if selected_range.Count == 0:
            raise PowerPointMorphError("Danh sách đối tượng đang chọn đang trống.")

        current_slide = active_window.View.Slide
        slide_w = float(pres.PageSetup.SlideWidth)
        slide_h = float(pres.PageSetup.SlideHeight)

        selected_ids = {
            selected_range.Item(i).Id for i in range(1, selected_range.Count + 1)
        }

        ppt_app.StartNewUndoEntry()

        auto_prefix = bool(morph_cfg.get("auto_prefix_bang", True))
        selected_indices: List[int] = []
        unselected_indices: List[int] = []

        total_shapes = current_slide.Shapes.Count
        for idx in range(1, total_shapes + 1):
            shp = current_slide.Shapes.Item(idx)
            if shp.Id in selected_ids:
                if auto_prefix and not str(shp.Name).startswith("!!"):
                    shp.Name = f"!!mb_{uuid.uuid4().hex[:6]}"
                selected_indices.append(idx)
            else:
                unselected_indices.append(idx)

        new_slide = current_slide.Duplicate().Item(1)

        new_selected = [new_slide.Shapes.Item(i) for i in selected_indices]
        new_unselected = [new_slide.Shapes.Item(i) for i in unselected_indices]

        _apply_selected_transform(new_selected, selected_transform, slide_w, slide_h)
        _apply_unselected_behavior(
            new_unselected,
            str(morph_cfg.get("unselected_behavior", "keep_still")),
            morph_cfg,
            slide_w,
            slide_h,
        )

        mode = str(morph_cfg.get("mode", "object")).lower()
        effect_code = int(
            MORPH_MODE_CODES.get(mode, morph_cfg.get("entry_effect_code", 3954))
        )
        duration = max(0.1, float(morph_cfg.get("duration", 1.0)))

        transition = new_slide.SlideShowTransition
        transition.EntryEffect = effect_code
        transition.Duration = duration

        new_slide.Select()

        return {
            "status": "ok",
            "preset_id": preset.get("id"),
            "source_slide_index": int(current_slide.SlideIndex),
            "new_slide_index": int(new_slide.SlideIndex),
            "morphed_shapes_count": len(new_selected),
            "mode": mode,
            "duration": duration,
        }

    except PowerPointMorphError:
        raise
    except pywintypes.com_error as exc:
        raise PowerPointMorphError(f"Lỗi giao tiếp COM với PowerPoint: {exc}") from exc
    finally:
        pythoncom.CoUninitialize()
