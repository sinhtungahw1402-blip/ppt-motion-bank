from __future__ import annotations

import re
from typing import Any, Dict, List, Optional

import pywintypes

from backend.engine.ppt_connector import (
    MSO_TRUE,
    PowerPointError,
    com_session,
    get_active_powerpoint,
    get_selected_shapes,
)

# MsoAnimEffect constants (giá trị chính thức từ PowerPoint COM TypeLib)
ANIM_EFFECT_CODES: Dict[str, int] = {
    "appear": 1,                # msoAnimEffectAppear
    "fly_in": 2,                # msoAnimEffectFly
    "blinds": 3,                # msoAnimEffectBlinds
    "box": 4,                   # msoAnimEffectBox
    "circle": 6,                # msoAnimEffectCircle
    "dissolve": 9,              # msoAnimEffectDissolve
    "fade": 10,                 # msoAnimEffectFade
    "split": 16,                # msoAnimEffectSplit
    "swivel": 19,               # msoAnimEffectSwivel
    "wedge": 20,                # msoAnimEffectWedge
    "wheel": 21,                # msoAnimEffectWheel
    "wipe": 22,                 # msoAnimEffectWipe
    "zoom": 23,                 # msoAnimEffectZoom
    "bounce": 26,               # msoAnimEffectBounce
    "float": 30,                # msoAnimEffectFloat
    "grow_and_turn": 31,        # msoAnimEffectGrowAndTurn
    "rise_up": 34,              # msoAnimEffectRiseUp
    "ascend": 39,               # msoAnimEffectAscend
    "faded_swivel": 41,         # msoAnimEffectFadedSwivel
    "descend": 42,              # msoAnimEffectDescend
    "faded_zoom": 48,           # msoAnimEffectFadedZoom
    "expand": 50,               # msoAnimEffectExpand
    "grow_shrink": 59,          # msoAnimEffectGrowShrink
    "spin": 61,                 # msoAnimEffectSpin
    "transparency": 62,         # msoAnimEffectTransparency
    "teeter": 80,               # msoAnimEffectTeeter
    "wave": 82,                 # msoAnimEffectWave
    "path_circle": 86,          # msoAnimEffectPathCircle
    "path_arc_down": 122,       # msoAnimEffectPathArcDown
    "path_sine_wave": 125,      # msoAnimEffectPathSineWave
    "path_arc_up": 129,         # msoAnimEffectPathArcUp
    "path_diagonal_up": 141,    # msoAnimEffectPathDiagonalUpRight
    "custom_motion_path": 148,  # msoAnimEffectPathUp
    "msoAnimEffectAppear": 1,
    "msoAnimEffectFly": 2,
    "msoAnimEffectBox": 4,
    "msoAnimEffectCircle": 6,
    "msoAnimEffectFade": 10,
    "msoAnimEffectSplit": 16,
    "msoAnimEffectSwivel": 19,
    "msoAnimEffectWedge": 20,
    "msoAnimEffectWheel": 21,
    "msoAnimEffectWipe": 22,
    "msoAnimEffectZoom": 23,
    "msoAnimEffectBounce": 26,
    "msoAnimEffectFloat": 30,
    "msoAnimEffectGrowAndTurn": 31,
    "msoAnimEffectRiseUp": 34,
    "msoAnimEffectAscend": 39,
    "msoAnimEffectFadedSwivel": 41,
    "msoAnimEffectDescend": 42,
    "msoAnimEffectFadedZoom": 48,
    "msoAnimEffectExpand": 50,
    "msoAnimEffectGrowShrink": 59,
    "msoAnimEffectSpin": 61,
    "msoAnimEffectTransparency": 62,
    "msoAnimEffectTeeter": 80,
    "msoAnimEffectWave": 82,
    "msoAnimEffectPathCircle": 86,
    "msoAnimEffectPathArcUp": 129,
    "msoAnimEffectPathSineWave": 125,
    "msoAnimEffectPathDiagonalUpRight": 141,
    "msoAnimEffectPathUp": 148,
    "msoAnimEffectPathDown": 127,
    "msoAnimEffectPathLeft": 120,
    "msoAnimEffectPathRight": 149,
}

# MsoAnimDirection constants (PowerPoint Object Model)
# Wipe: Up=1 (from bottom), Right=2 (from left), Down=3 (from top), Left=4 (from right)
ANIM_DIRECTION_CODES: Dict[str, int] = {
    "from_bottom": 1,   # msoAnimDirectionUp
    "from_left": 2,     # msoAnimDirectionRight
    "from_top": 3,      # msoAnimDirectionDown
    "from_right": 4,    # msoAnimDirectionLeft
    "up": 1,
    "right": 2,
    "down": 3,
    "left": 4,
    "msoAnimDirectionUp": 1,
    "msoAnimDirectionRight": 2,
    "msoAnimDirectionDown": 3,
    "msoAnimDirectionLeft": 4,
}

# MsoAnimTriggerType constants
ANIM_TRIGGER_CODES: Dict[str, int] = {
    "on_click": 1,       # msoAnimTriggerOnPageClick
    "with_previous": 2,  # msoAnimTriggerWithPrevious
    "after_previous": 3, # msoAnimTriggerAfterPrevious
}

MSO_ANIMATE_LEVEL_NONE = 0


def scale_vml_path(path_vml: str, travel_distance: Optional[float]) -> str:
    """
    Điều chỉnh khoảng trượt trong đường dẫn VML (ví dụ 'M 0 0.06 L 0 0')
    khi người dùng kéo thanh trượt travel_distance.
    """
    if travel_distance is None:
        return path_vml

    numbers = [float(m.group(0)) for m in re.finditer(r"-?\d+(?:\.\d+)?", path_vml)]
    non_zero = [abs(n) for n in numbers if abs(n) > 1e-6]
    if not non_zero:
        return path_vml

    current_max = max(non_zero)
    if current_max <= 1e-6:
        return path_vml

    factor = float(travel_distance) / current_max

    def _replace(match: re.Match[str]) -> str:
        val = float(match.group(0))
        if abs(val) < 1e-6:
            return "0"
        scaled = round(val * factor, 4)
        return f"{scaled:g}"

    return re.sub(r"-?\d+(?:\.\d+)?", _replace, path_vml)


def clear_shape_animations(slide: Any, shape_id: int) -> int:
    """Xóa toàn bộ hiệu ứng hiện có trên MainSequence gắn với shape_id."""
    seq = slide.TimeLine.MainSequence
    removed = 0
    for idx in range(int(seq.Count), 0, -1):
        try:
            eff = seq.Item(idx)
            if int(eff.Shape.Id) == shape_id:
                eff.Delete()
                removed += 1
        except pywintypes.com_error:
            continue
    return removed


def apply_animation_layers_to_shape(
    slide: Any,
    shape: Any,
    anim_cfg: Dict[str, Any],
    overrides: Dict[str, Any],
    shape_order_index: int = 0,
    extra_base_delay: float = 0.0,
    force_first_trigger: Optional[str] = None,
) -> int:
    """
    Áp dụng các layer hiệu ứng từ cấu hình animation lên 1 Shape cụ thể.
    Trả về số lượng hiệu ứng (Effect) đã thêm vào MainSequence.
    """
    seq = slide.TimeLine.MainSequence
    layers: List[Dict[str, Any]] = anim_cfg.get("layers", [])
    if not layers:
        return 0

    clear_existing = bool(
        overrides.get("clear_existing", anim_cfg.get("clear_existing", True))
    )
    if clear_existing:
        clear_shape_animations(slide, int(shape.Id))

    stagger_delay = float(
        overrides.get("stagger_delay", anim_cfg.get("stagger_delay", 0.0))
    )
    base_delay_override = overrides.get("delay")
    added_count = 0

    for layer_idx, raw_layer in enumerate(layers):
        layer = dict(raw_layer)
        effect_key = str(layer.get("effect_key", "fade")).lower()
        com_enum_name = str(layer.get("com_enum_name", ""))

        effect_id = ANIM_EFFECT_CODES.get(
            effect_key, ANIM_EFFECT_CODES.get(com_enum_name, 10)
        )

        # Trigger
        if layer_idx == 0 and force_first_trigger:
            trigger_key = force_first_trigger
        elif layer_idx == 0 and shape_order_index > 0 and stagger_delay > 0:
            trigger_key = "with_previous"
        else:
            trigger_key = str(layer.get("trigger", "on_click")).lower()
        trigger_code = ANIM_TRIGGER_CODES.get(trigger_key, 1)

        eff = seq.AddEffect(shape, effect_id, MSO_ANIMATE_LEVEL_NONE, trigger_code)

        # Nếu là hiệu ứng Biến mất (Exit)
        if bool(overrides.get("exit", layer.get("exit", False))):
            try:
                eff.Exit = MSO_TRUE
            except pywintypes.com_error:
                pass

        # Timing
        duration = float(overrides.get("duration", layer.get("duration", 0.5)))
        layer_delay = (
            float(base_delay_override)
            if base_delay_override is not None
            else float(layer.get("delay", 0.0))
        )
        total_delay = max(
            0.0, layer_delay + extra_base_delay + (shape_order_index * stagger_delay)
        )

        timing = eff.Timing
        timing.Duration = max(0.05, duration)
        timing.TriggerDelayTime = total_delay

        smooth_start = float(
            overrides.get("smooth_start", layer.get("smooth_start", 0.0))
        )
        smooth_end = float(overrides.get("smooth_end", layer.get("smooth_end", 0.0)))
        bounce_end = float(overrides.get("bounce_end", layer.get("bounce_end", 0.0)))

        # Trong PowerPoint COM: Accelerate + Decelerate không được vượt quá 1.0
        if smooth_start > 0 and smooth_end > 0 and (smooth_start + smooth_end) > 0.98:
            scale_sum = 0.98 / (smooth_start + smooth_end)
            smooth_start *= scale_sum
            smooth_end *= scale_sum

        if smooth_start > 0:
            try:
                timing.SmoothStart = MSO_TRUE
            except pywintypes.com_error:
                pass
            try:
                timing.Accelerate = min(0.95, max(0.0, smooth_start))
            except pywintypes.com_error:
                pass

        if smooth_end > 0:
            try:
                timing.SmoothEnd = MSO_TRUE
            except pywintypes.com_error:
                pass
            try:
                timing.Decelerate = min(0.95, max(0.0, smooth_end))
            except pywintypes.com_error:
                pass

        if bounce_end > 0:
            try:
                timing.BounceEnd = MSO_TRUE
            except pywintypes.com_error:
                pass
            try:
                timing.BounceEndIntensity = min(1.0, max(0.0, bounce_end))
            except pywintypes.com_error:
                pass

        auto_reverse = bool(
            overrides.get("auto_reverse", layer.get("auto_reverse", False))
        )
        if auto_reverse:
            try:
                timing.AutoReverse = MSO_TRUE
            except pywintypes.com_error:
                pass

        repeat_count = int(overrides.get("repeat_count", layer.get("repeat_count", 1)))
        if repeat_count > 1:
            try:
                timing.RepeatCount = repeat_count
            except pywintypes.com_error:
                pass

        # Effect-specific parameters
        if effect_key == "wipe":
            direction = str(
                overrides.get("direction", layer.get("direction", "from_left"))
            )
            dir_code = ANIM_DIRECTION_CODES.get(
                direction,
                ANIM_DIRECTION_CODES.get(str(layer.get("com_direction_name", "")), 2),
            )
            try:
                eff.EffectParameters.Direction = dir_code
            except pywintypes.com_error:
                pass

        elif effect_key == "spin":
            rot_deg = float(
                overrides.get("rotation_degrees", layer.get("rotation_degrees", 360.0))
            )
            try:
                eff.EffectParameters.Amount = rot_deg
            except pywintypes.com_error:
                pass

        elif effect_key == "grow_shrink":
            scale_x = float(overrides.get("scale_x", layer.get("scale_x", 1.12)))
            scale_y = float(overrides.get("scale_y", overrides.get("scale_x", layer.get("scale_y", scale_x))))
            try:
                # PowerPoint GrowShrink Behavior ScaleEffect dùng phần trăm (112 = 112%)
                if eff.Behaviors.Count >= 1:
                    eff.Behaviors.Item(1).ScaleEffect.ByX = scale_x * 100.0
                    eff.Behaviors.Item(1).ScaleEffect.ByY = scale_y * 100.0
                else:
                    eff.EffectParameters.Size = scale_x
            except pywintypes.com_error:
                try:
                    eff.EffectParameters.Size = scale_x
                except pywintypes.com_error:
                    pass

        elif effect_key == "transparency":
            amount = float(overrides.get("transparency", layer.get("transparency", 0.55)))
            try:
                eff.EffectParameters.Amount = min(0.95, max(0.1, amount))
            except pywintypes.com_error:
                pass

        elif effect_key == "custom_motion_path":
            raw_vml = str(layer.get("path_vml", "M 0 0.06 L 0 0"))
            travel_dist = overrides.get("travel_distance")
            path_vml = scale_vml_path(
                raw_vml, float(travel_dist) if travel_dist is not None else None
            )
            try:
                if eff.Behaviors.Count >= 1:
                    eff.Behaviors.Item(1).MotionEffect.Path = path_vml
            except pywintypes.com_error:
                pass

        added_count += 1

    return added_count


def apply_animation_preset(
    preset: Dict[str, Any],
    overrides: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    Áp dụng một Animation Preset (1 hoặc nhiều layer) lên tất cả Shape đang chọn.
    Gói toàn bộ trong 1 StartNewUndoEntry() để Ctrl+Z hoàn tác trọn vẹn.
    """
    overrides = overrides or {}
    anim_cfg = dict(preset.get("animation", {}))
    if not anim_cfg.get("layers"):
        raise PowerPointError(
            f"Preset '{preset.get('name', preset.get('id'))}' không có cấu hình animation layers."
        )

    with com_session():
        try:
            ppt_app, active_window = get_active_powerpoint()
            shapes = get_selected_shapes(active_window)
            slide = active_window.View.Slide

            ppt_app.StartNewUndoEntry()

            total_effects = 0
            for idx, shape in enumerate(shapes):
                total_effects += apply_animation_layers_to_shape(
                    slide=slide,
                    shape=shape,
                    anim_cfg=anim_cfg,
                    overrides=overrides,
                    shape_order_index=idx,
                )

            return {
                "status": "ok",
                "preset_id": preset.get("id"),
                "slide_index": int(slide.SlideIndex),
                "affected_shapes_count": len(shapes),
                "effects_added": total_effects,
            }
        except PowerPointError:
            raise
        except pywintypes.com_error as exc:
            raise PowerPointError(f"Lỗi giao tiếp COM với PowerPoint: {exc}") from exc
