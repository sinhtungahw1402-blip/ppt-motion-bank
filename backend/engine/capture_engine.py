from __future__ import annotations

import uuid
from typing import Any, Dict, List, Optional

import pywintypes

from backend.engine.animation_engine import (
    ANIM_DIRECTION_CODES,
    ANIM_EFFECT_CODES,
    ANIM_TRIGGER_CODES,
)
from backend.engine.morph_engine import MORPH_MODE_CODES
from backend.engine.ppt_connector import (
    MSO_TRUE,
    PowerPointError,
    com_session,
    get_active_powerpoint,
    get_selected_shapes,
)

# Reverse lookup maps (giá trị chính thức từ PowerPoint COM TypeLib)
CODE_TO_EFFECT_KEY = {
    10: ("fade", "msoAnimEffectFade"),
    22: ("wipe", "msoAnimEffectWipe"),
    2: ("fly_in", "msoAnimEffectFly"),
    23: ("zoom", "msoAnimEffectZoom"),
    59: ("grow_shrink", "msoAnimEffectGrowShrink"),
    61: ("spin", "msoAnimEffectSpin"),
    148: ("custom_motion_path", "msoAnimEffectPathUp"),
    127: ("custom_motion_path", "msoAnimEffectPathDown"),
    120: ("custom_motion_path", "msoAnimEffectPathLeft"),
    149: ("custom_motion_path", "msoAnimEffectPathRight"),
}

CODE_TO_DIRECTION = {
    1: ("from_bottom", "msoAnimDirectionUp"),
    2: ("from_left", "msoAnimDirectionRight"),
    3: ("from_top", "msoAnimDirectionDown"),
    4: ("from_right", "msoAnimDirectionLeft"),
}

CODE_TO_TRIGGER = {v: k for k, v in ANIM_TRIGGER_CODES.items()}
CODE_TO_MORPH_MODE = {v: k for k, v in MORPH_MODE_CODES.items()}


def capture_from_slide(
    mode: str = "animation",
    name: Optional[str] = None,
    description: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Reverse-Capture hiệu ứng trực tiếp từ PowerPoint đang mở thành Preset JSON chuẩn v1.0.0:
    - mode == 'animation': đọc toàn bộ MainSequence trên các Shape đang chọn.
    - mode == 'morph': so sánh các Shape trùng tên (hoặc tiền tố !!) giữa Slide N và Slide N+1.
    """
    mode = (mode or "animation").lower()
    if mode not in ("animation", "morph"):
        raise PowerPointError("Chế độ học hiệu ứng không hợp lệ. Chỉ hỗ trợ 'animation' hoặc 'morph'.")

    with com_session():
        try:
            ppt_app, active_window = get_active_powerpoint()
            if mode == "animation":
                return _capture_animation(active_window, name=name, description=description)
            return _capture_morph(ppt_app, active_window, name=name, description=description)
        except PowerPointError:
            raise
        except pywintypes.com_error as exc:
            raise PowerPointError(f"Lỗi COM khi học hiệu ứng từ Slide: {exc}") from exc


def _capture_animation(
    active_window: Any,
    name: Optional[str] = None,
    description: Optional[str] = None,
) -> Dict[str, Any]:
    shapes = get_selected_shapes(active_window)
    slide = active_window.View.Slide
    selected_ids = {int(s.Id) for s in shapes}

    seq = slide.TimeLine.MainSequence
    layers: List[Dict[str, Any]] = []
    first_shape_id = int(shapes[0].Id)

    for idx in range(1, int(seq.Count) + 1):
        try:
            eff = seq.Item(idx)
            if int(eff.Shape.Id) != first_shape_id:
                continue

            effect_type = int(eff.EffectType)
            effect_key, com_enum_name = CODE_TO_EFFECT_KEY.get(
                effect_type, ("fade", f"msoAnimEffect({effect_type})")
            )

            timing = eff.Timing
            trigger_code = int(getattr(timing, "TriggerType", 1))
            trigger = CODE_TO_TRIGGER.get(trigger_code, "on_click")
            duration = round(max(0.1, float(getattr(timing, "Duration", 0.5))), 2)
            delay = round(max(0.0, float(getattr(timing, "TriggerDelayTime", 0.0))), 2)

            layer: Dict[str, Any] = {
                "effect_key": effect_key,
                "com_enum_name": com_enum_name,
                "trigger": trigger,
                "duration": duration,
                "delay": delay,
            }

            try:
                if timing.SmoothStart == MSO_TRUE:
                    layer["smooth_start"] = round(float(getattr(timing, "Accelerate", 0.3)), 2)
                if timing.SmoothEnd == MSO_TRUE:
                    layer["smooth_end"] = round(float(getattr(timing, "Decelerate", 0.6)), 2)
                if timing.BounceEnd == MSO_TRUE:
                    layer["bounce_end"] = round(float(getattr(timing, "BounceEndIntensity", 0.3)), 2)
                if timing.AutoReverse == MSO_TRUE:
                    layer["auto_reverse"] = True
                rep = int(getattr(timing, "RepeatCount", 1))
                if rep > 1:
                    layer["repeat_count"] = rep
            except pywintypes.com_error:
                pass

            # Đọc hướng Wipe / góc Spin / đường dẫn MotionPath
            if effect_key == "wipe":
                try:
                    dir_code = int(eff.EffectParameters.Direction)
                    d_key, d_enum = CODE_TO_DIRECTION.get(dir_code, ("from_left", "msoAnimDirectionRight"))
                    layer["direction"] = d_key
                    layer["com_direction_name"] = d_enum
                except pywintypes.com_error:
                    pass
            elif effect_key == "spin":
                try:
                    layer["rotation_degrees"] = round(float(eff.EffectParameters.Amount), 1)
                except pywintypes.com_error:
                    layer["rotation_degrees"] = 360.0
            elif effect_key == "grow_shrink":
                try:
                    if eff.Behaviors.Count >= 1:
                        layer["scale_x"] = round(float(eff.Behaviors.Item(1).ScaleEffect.ByX) / 100.0, 2)
                        layer["scale_y"] = round(float(eff.Behaviors.Item(1).ScaleEffect.ByY) / 100.0, 2)
                except pywintypes.com_error:
                    layer["scale_x"] = 1.15
                    layer["scale_y"] = 1.15
            else:
                # Kiểm tra nếu có MotionEffect.Path
                try:
                    if eff.Behaviors.Count >= 1:
                        vml = str(eff.Behaviors.Item(1).MotionEffect.Path or "").strip()
                        if vml:
                            layer["effect_key"] = "custom_motion_path"
                            layer["com_enum_name"] = "msoAnimEffectPathUp"
                            layer["path_vml"] = vml
                except pywintypes.com_error:
                    pass

            layers.append(layer)
        except pywintypes.com_error:
            continue

    if not layers:
        raise PowerPointError(
            "Đối tượng đang chọn chưa có hiệu ứng Animation nào trên MainSequence để học."
        )

    # Ước lượng stagger_delay nếu chọn nhiều hơn 1 đối tượng
    stagger_delay = 0.0
    if len(selected_ids) > 1:
        delays_by_shape: Dict[int, float] = {}
        for idx in range(1, int(seq.Count) + 1):
            try:
                eff = seq.Item(idx)
                sid = int(eff.Shape.Id)
                if sid in selected_ids and sid not in delays_by_shape:
                    delays_by_shape[sid] = float(eff.Timing.TriggerDelayTime)
            except pywintypes.com_error:
                continue
        sorted_delays = sorted(delays_by_shape.values())
        if len(sorted_delays) >= 2:
            diffs = [round(sorted_delays[i + 1] - sorted_delays[i], 2) for i in range(len(sorted_delays) - 1)]
            positive = [d for d in diffs if d > 0]
            if positive:
                stagger_delay = round(sum(positive) / len(positive), 2)

    primary_dur = layers[0].get("duration", 0.6)
    preset_name = (name or "").strip() or f"Học từ Slide #{int(slide.SlideIndex)} ({shapes[0].Name})"
    preset_desc = (description or "").strip() or (
        f"Tự động trích xuất {len(layers)} tầng hiệu ứng từ đối tượng '{shapes[0].Name}' trên Slide #{int(slide.SlideIndex)}."
    )

    return {
        "id": f"cap_anim_{uuid.uuid4().hex[:8]}",
        "name": preset_name,
        "category": "custom",
        "engine_type": "animation",
        "tags": ["captured", "custom", "animation"],
        "description": preset_desc,
        "animation": {
            "clear_existing": True,
            "stagger_delay": stagger_delay,
            "layers": layers,
        },
        "preview": {
            "initial": {"opacity": 0, "y": 16, "scale": 0.95},
            "animate": {"opacity": 1, "y": 0, "scale": 1},
            "transition": {"duration": primary_dur, "ease": "easeOut"},
        },
        "editable_params": [
            {
                "key": "duration",
                "label": "Thời lượng (s)",
                "type": "slider",
                "min": 0.15,
                "max": 3.0,
                "step": 0.05,
                "default": primary_dur,
            },
            {
                "key": "delay",
                "label": "Độ trễ (s)",
                "type": "slider",
                "min": 0.0,
                "max": 3.0,
                "step": 0.1,
                "default": layers[0].get("delay", 0.0),
            },
            {
                "key": "stagger_delay",
                "label": "Giãn cách nối tiếp (s)",
                "type": "slider",
                "min": 0.0,
                "max": 0.5,
                "step": 0.02,
                "default": stagger_delay,
            },
        ],
    }


def _capture_morph(
    ppt_app: Any,
    active_window: Any,
    name: Optional[str] = None,
    description: Optional[str] = None,
) -> Dict[str, Any]:
    pres = ppt_app.ActivePresentation
    current_slide = active_window.View.Slide
    curr_idx = int(current_slide.SlideIndex)
    total_slides = int(pres.Slides.Count)

    if curr_idx >= total_slides:
        raise PowerPointError(
            "Không có Slide kế tiếp (Slide N+1) để so sánh hiệu ứng Morph. Hãy đứng ở Slide gốc trước Slide Morph."
        )

    next_slide = pres.Slides.Item(curr_idx + 1)
    slide_w = max(1.0, float(pres.PageSetup.SlideWidth))
    slide_h = max(1.0, float(pres.PageSetup.SlideHeight))

    # Ưu tiên đối tượng đang chọn trên Slide hiện tại; nếu không chọn, tự tìm cặp trùng tên (ưu tiên tiền tố !!)
    source_shapes: List[Any] = []
    try:
        source_shapes = get_selected_shapes(active_window)
    except PowerPointError:
        source_shapes = [
            current_slide.Shapes.Item(i)
            for i in range(1, int(current_slide.Shapes.Count) + 1)
        ]

    next_by_name: Dict[str, Any] = {}
    for i in range(1, int(next_slide.Shapes.Count) + 1):
        shp = next_slide.Shapes.Item(i)
        next_by_name[str(shp.Name)] = shp

    matched_pair = None
    # Ưu tiên tên bắt đầu bằng !!
    for src in source_shapes:
        sname = str(src.Name)
        if sname.startswith("!!") and sname in next_by_name:
            matched_pair = (src, next_by_name[sname])
            break
    if matched_pair is None:
        for src in source_shapes:
            sname = str(src.Name)
            if sname in next_by_name:
                matched_pair = (src, next_by_name[sname])
                break

    if matched_pair is None:
        raise PowerPointError(
            "Không tìm thấy đối tượng trùng tên (hoặc cùng tiền tố '!!') giữa Slide hiện tại và Slide kế tiếp."
        )

    src, dst = matched_pair
    src_cx = float(src.Left) + float(src.Width) / 2.0
    src_cy = float(src.Top) + float(src.Height) / 2.0
    dst_cx = float(dst.Left) + float(dst.Width) / 2.0
    dst_cy = float(dst.Top) + float(dst.Height) / 2.0

    delta_x_ratio = round((dst_cx - src_cx) / slide_w, 3)
    delta_y_ratio = round((dst_cy - src_cy) / slide_h, 3)
    scale_factor = round(float(dst.Width) / max(1.0, float(src.Width)), 2)
    rotation_delta = round((float(dst.Rotation) - float(src.Rotation)) % 360.0, 1)
    if rotation_delta > 180.0:
        rotation_delta -= 360.0

    transition = next_slide.SlideShowTransition
    entry_code = int(getattr(transition, "EntryEffect", 3954))
    morph_mode = CODE_TO_MORPH_MODE.get(entry_code, "object")
    if entry_code not in CODE_TO_MORPH_MODE:
        entry_code = 3954
    duration = round(max(0.2, float(getattr(transition, "Duration", 1.0))), 2)

    preset_name = (name or "").strip() or f"Morph Slide #{curr_idx}→#{curr_idx + 1}"
    preset_desc = (description or "").strip() or (
        f"Học Morph ({morph_mode}) từ '{src.Name}': dịch ({delta_x_ratio:+.0%}, {delta_y_ratio:+.0%}), tỷ lệ {scale_factor}x, xoay {rotation_delta}°."
    )

    return {
        "id": f"cap_morph_{uuid.uuid4().hex[:8]}",
        "name": preset_name,
        "category": "morph_text" if morph_mode in ("word", "character") else "morph",
        "engine_type": "morph",
        "tags": ["captured", "custom", "morph", morph_mode],
        "description": preset_desc,
        "morph": {
            "mode": morph_mode,
            "entry_effect_code": entry_code,
            "duration": duration,
            "auto_prefix_bang": True,
            "selected_transform": {
                "align": "relative",
                "delta_x_ratio": delta_x_ratio,
                "delta_y_ratio": delta_y_ratio,
                "scale_factor": scale_factor,
                "rotation_delta": rotation_delta,
                "lock_aspect_ratio": True,
            },
            "unselected_behavior": "keep_still",
        },
        "preview": {
            "initial": {"x": 0, "y": 0, "scale": 0.9, "rotate": 0},
            "animate": {
                "x": round(max(-24, min(24, delta_x_ratio * 50)), 1),
                "y": round(max(-16, min(16, delta_y_ratio * 40)), 1),
                "scale": round(max(0.6, min(1.3, scale_factor)), 2),
                "rotate": rotation_delta,
            },
            "transition": {"duration": duration, "ease": [0.22, 1, 0.36, 1]},
        },
        "editable_params": [
            {
                "key": "duration",
                "label": "Thời lượng Morph (s)",
                "type": "slider",
                "min": 0.3,
                "max": 2.5,
                "step": 0.1,
                "default": duration,
            },
            {
                "key": "scale_factor",
                "label": "Tỷ lệ phóng đại",
                "type": "slider",
                "min": 0.4,
                "max": 2.5,
                "step": 0.05,
                "default": scale_factor,
            },
            {
                "key": "delta_x_ratio",
                "label": "Dịch ngang (% slide)",
                "type": "slider",
                "min": -0.8,
                "max": 0.8,
                "step": 0.02,
                "default": delta_x_ratio,
            },
            {
                "key": "delta_y_ratio",
                "label": "Dịch dọc (% slide)",
                "type": "slider",
                "min": -0.8,
                "max": 0.8,
                "step": 0.02,
                "default": delta_y_ratio,
            },
        ],
    }
