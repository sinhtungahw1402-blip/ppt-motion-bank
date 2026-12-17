from __future__ import annotations

from typing import Any, Dict, Optional

import pywintypes

from backend.engine.ppt_connector import (
    PowerPointError,
    com_session,
    get_active_powerpoint,
)

# Mã PpEntryEffect chính thức từ PowerPoint COM TypeLib
TRANSITION_EFFECT_CODES: Dict[str, int] = {
    "morph_object": 3954,
    "morph_word": 3955,
    "morph_char": 3956,
    "fade_smooth": 3849,
    "push_up": 3855,
    "push_down": 3852,
    "push_left": 3853,
    "push_right": 3854,
    "pan_left": 3930,
    "pan_right": 3932,
    "pan_up": 3931,
    "pan_down": 3933,
    "wipe_left": 2817,
    "wipe_right": 2819,
    "zoom_in": 3345,
    "zoom_out": 3347,
    "gallery_left": 3880,
    "gallery_right": 3881,
    "cube_left": 3914,
    "cube_right": 3916,
    "rotate_left": 3918,
    "drape_left": 3936,
    "curtains": 3938,
    "reveal_left": 3894,
}


def apply_transition_preset(
    preset: Dict[str, Any],
    overrides: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    Áp dụng hiệu ứng Chuyển cảnh Slide (Slide Transition) cho Slide hiện tại
    hoặc toàn bộ các Slide trong bài thuyết trình (khi bật `apply_to_all`),
    gói gọn trong 1 `StartNewUndoEntry()`.
    """
    overrides = overrides or {}
    trn_cfg = dict(preset.get("transition", {}))

    effect_key = str(overrides.get("effect_key", trn_cfg.get("effect_key", "fade_smooth"))).lower()
    effect_code = int(
        TRANSITION_EFFECT_CODES.get(
            effect_key, trn_cfg.get("entry_effect_code", 3849)
        )
    )
    duration = max(0.2, float(overrides.get("duration", trn_cfg.get("duration", 0.9))))
    apply_to_all = bool(overrides.get("apply_to_all", trn_cfg.get("apply_to_all", False)))

    with com_session():
        try:
            ppt_app, active_window = get_active_powerpoint()
            pres = ppt_app.ActivePresentation
            current_slide = active_window.View.Slide

            ppt_app.StartNewUndoEntry()

            slides_affected = 0
            if apply_to_all:
                for idx in range(1, int(pres.Slides.Count) + 1):
                    s = pres.Slides.Item(idx)
                    s.SlideShowTransition.EntryEffect = effect_code
                    s.SlideShowTransition.Duration = duration
                    slides_affected += 1
            else:
                current_slide.SlideShowTransition.EntryEffect = effect_code
                current_slide.SlideShowTransition.Duration = duration
                slides_affected = 1

            return {
                "status": "ok",
                "preset_id": preset.get("id"),
                "slides_affected": slides_affected,
                "slide_index": int(current_slide.SlideIndex),
                "duration": duration,
                "apply_to_all": apply_to_all,
                "message": (
                    f"Đã áp dụng chuyển cảnh '{preset.get('name')}' cho toàn bộ {slides_affected} slide!"
                    if apply_to_all
                    else f"Đã áp dụng chuyển cảnh '{preset.get('name')}' cho Slide #{int(current_slide.SlideIndex)}!"
                ),
            }
        except PowerPointError:
            raise
        except pywintypes.com_error as exc:
            raise PowerPointError(f"Lỗi COM khi áp dụng chuyển cảnh Slide: {exc}") from exc
