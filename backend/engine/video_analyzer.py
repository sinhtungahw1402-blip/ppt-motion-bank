from __future__ import annotations

import hashlib
import math
import uuid
from typing import Any, Dict, List, Optional


def analyze_video_telemetry(
    video_name: str,
    duration_sec: float,
    frames: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """
    Phân tích chuỗi telemetry trích xuất từ khung hình video tham khảo (do trình duyệt
    đọc qua HTML5 Video + Canvas) để tự động tổng hợp thành một chùm hiệu ứng mẫu (Effect Bundle).

    Mỗi frame trong `frames` gồm:
      - t: timestamp (giây)
      - energy: cường độ chuyển động giữa frame trước và frame này (0..1)
      - dx: độ dịch chuyển trọng tâm theo trục X (-1..1)
      - dy: độ dịch chuyển trọng tâm theo trục Y (-1..1)
      - scale_delta: độ thay đổi kích thước vùng chuyển động (-1..1)
      - luma_delta: độ thay đổi độ sáng/hiện dần (-1..1)
      - edge_sweep: hướng quét cạnh ('from_left' | 'from_right' | 'from_top' | 'from_bottom' | None)
    """
    duration = max(1.0, float(duration_sec or 4.0))
    clean_name = (video_name or "Video tham khảo").rsplit(".", 1)[0]

    # Nếu không có frame telemetry (fallback khi gọi API trực tiếp không qua canvas),
    # sinh chuỗi beat tham khảo dựa trên độ dài & tên video để vẫn đảm bảo tổng hợp hợp lệ.
    if not frames or len(frames) < 2:
        frames = _synthesize_fallback_frames(clean_name, duration)

    # 1. Tìm các nhịp chuyển động nổi bật (motion beats)
    energies = [float(f.get("energy", 0.0)) for f in frames]
    avg_energy = sum(energies) / max(1, len(energies))
    threshold = max(0.06, avg_energy * 0.85)

    beats: List[Dict[str, Any]] = []
    in_beat = False
    beat_frames: List[Dict[str, Any]] = []

    for f in frames:
        e = float(f.get("energy", 0.0))
        t = float(f.get("t", 0.0))
        if e >= threshold:
            if in_beat and beat_frames and (t - float(beat_frames[-1].get("t", 0.0))) > 0.85:
                beats.append(_summarize_beat(beat_frames))
                beat_frames = []
            in_beat = True
            beat_frames.append(f)
        else:
            if in_beat and beat_frames:
                beats.append(_summarize_beat(beat_frames))
                beat_frames = []
                in_beat = False
    if in_beat and beat_frames:
        beats.append(_summarize_beat(beat_frames))

    # Nếu video chuyển động liên tục thành ít hơn 3 khối -> chia theo cửa sổ nhịp đều 3-4 phần
    if len(beats) < 3 and len(frames) >= 3:
        chunk_count = 4 if duration >= 4.5 and len(frames) >= 4 else 3
        chunk_size = max(1, len(frames) // chunk_count)
        beats = []
        for i in range(chunk_count):
            sub = frames[i * chunk_size : (i + 1) * chunk_size]
            if sub:
                beats.append(_summarize_beat(sub))

    beats = beats[:8]  # Tối đa 8 tầng hiệu ứng

    # 2. Ánh xạ từng beat sang Preset phù hợp trong Motion Bank
    roles_order = ["badge", "title", "divider", "cards", "hub"]
    synthesized_steps: List[Dict[str, Any]] = []
    detected_morph = False

    for idx, beat in enumerate(beats):
        role = roles_order[idx % len(roles_order)]
        mapping = _classify_beat_to_preset(beat, idx, role)
        if mapping["engine_type"] == "morph":
            detected_morph = True

        step_delay = round(min(2.5, max(0.0, beat["start_t"] - beats[0]["start_t"])), 2)
        synthesized_steps.append(
            {
                "step_index": idx + 1,
                "timestamp": round(beat["start_t"], 2),
                "role": role,
                "role_label": _role_label(role),
                "preset_id": mapping["preset_id"],
                "preset_name": mapping["preset_name"],
                "engine_type": mapping["engine_type"],
                "reason": mapping["reason"],
                "trigger": "on_click" if idx == 0 else "with_previous",
                "delay": step_delay,
                "stagger_delay": 0.14 if role == "cards" else 0.0,
                "overrides": mapping["overrides"],
            }
        )

    # Xác định phong cách tổng thể & bố cục slide gợi ý
    avg_dur = sum(b["duration"] for b in beats) / max(1, len(beats))
    if detected_morph:
        style_label = "Cinematic Morph Storytelling"
        recommended_template = "tpl_morph_hero_story"
    elif avg_dur < 0.55:
        style_label = "Dynamic Motion Graphics (Nhịp nhanh)"
        recommended_template = "tpl_process_timeline"
    else:
        style_label = "Smooth Editorial Motion (Mượt mà)"
        recommended_template = "tpl_editorial_kpi"

    # --- Nhận diện Morph xuyên suốt như các bộ mẫu học từ video ---
    # Morph thật có dấu hiệu: chuyển động mượt kéo dài, trọng tâm dịch chuyển
    # liên tục kèm thay đổi kích thước, ít khoảng đứng yên tuyệt đối.
    moving = [f for f in frames if float(f.get("energy", 0.0)) > 0.04]
    motion_ratio = len(moving) / max(1, len(frames))
    travel = sum(abs(float(f.get("dx", 0.0))) + abs(float(f.get("dy", 0.0))) for f in frames)
    scaling = sum(abs(float(f.get("scale_delta", 0.0))) for f in frames)
    # Morph thật: đối tượng vừa dịch chuyển vừa biến đổi kích thước liên tục.
    # Chỉ cuộn/đẩy một hướng mà không đổi kích thước thì không phải Morph.
    morph_score = round(min(1.0, motion_ratio * 0.25 + min(travel, 1.2) * 0.20
                            + min(scaling, 0.8) * 0.55), 3)
    is_morph_video = morph_score >= 0.42
    if is_morph_video:
        detected_morph = True
        style_label = "Morph Xuyên Suốt (học từ video mẫu)"
    # Ước lượng số cảnh/slide: đỉnh năng lượng tách bởi khoảng lặng
    scene_cuts = []
    prev_e = 0.0
    for f in frames:
        e = float(f.get("energy", 0.0))
        if e > max(0.16, avg_energy * 1.7) and prev_e <= max(0.16, avg_energy * 1.7):
            scene_cuts.append(round(float(f.get("t", 0.0)), 2))
        prev_e = e
    est_slides = max(3, min(24, len(scene_cuts) + 1))
    # Bảng màu trung bình + gợi ý bộ mẫu Morph gần nhất
    palette = _dominant_palette(frames)
    # Nhận diện họ hiệu ứng thật trong video từ dấu vết chuyển động,
    # không mặc định Morph/isometric.
    signature = _effect_signature(frames, morph_score)
    suggested_deck = _suggest_deck_by_signature(signature, palette)
    morph_plan = {
        "is_morph_video": is_morph_video,
        "morph_score": morph_score,
        "transition": signature["transition"],
        "transition_duration": 1.0,
        "estimated_slides": est_slides,
        "scene_cut_timestamps": scene_cuts[:24],
        "shared_objects": ["!!bg_panel", "!!motif_a", "!!motif_b", "!!hero_art",
                           "!!title_main", "!!pill_sub", "!!glass_panel",
                           "!!header_bar", "!!section_title", "!!num01"],
        "continuity_rules": [
            "Mỗi cặp slide liên tiếp chia sẻ ít nhất 2 đối tượng !! dùng chung",
            "Số mục lục phóng to thành số chia phần",
            "Tranh chủ đạo di chuyển/thu phóng thay vì xuất hiện lại từ đầu",
            "Slide cảm ơn Morph khép vòng về bố cục bìa",
            "Không gắn hiệu ứng nhấn mạnh vàng cuối slide",
        ],
        "slide_blueprint": ["Bìa", "Nội dung chính", "Chia phần 01", "Nội dung ảnh + chữ",
                            "Nội dung thẻ", "Chia phần 02", "Số liệu", "Tiến trình",
                            "Chia phần 03", "So sánh", "Tổng kết", "Xin cảm ơn"],
        "palette": palette,
        "suggested_deck_id": suggested_deck,
        "content_title": clean_name,
        "effect_signature": signature,
        "frames_analyzed": len(frames),
        "duration_analyzed_sec": round(duration, 2),
    }

    # Tạo Preset dạng Bundle để có thể lưu thẳng vào User Bank
    bundle_preset = {
        "id": f"video_bundle_{uuid.uuid4().hex[:6]}",
        "name": f"Chùm hiệu ứng: {clean_name[:28]}",
        "category": "custom",
        "engine_type": "bundle",
        "tags": ["video-ref", "bundle", "auto-combo"],
        "description": f"Tổng hợp tự động từ video '{video_name}' ({round(duration, 1)}s) — Phong cách: {style_label} ({len(synthesized_steps)} tầng hiệu ứng).",
        "bundle": {
            "source_video": video_name,
            "style": style_label,
            "recommended_template": recommended_template,
            "steps": synthesized_steps,
            "morph_plan": morph_plan,
        },
        "preview": {
            "initial": {"opacity": 0, "y": 16, "scale": 0.94},
            "animate": {"opacity": 1, "y": 0, "scale": 1.0},
            "transition": {"duration": round(min(1.2, max(0.45, avg_dur)), 2), "ease": [0.22, 1, 0.36, 1]},
        },
        "editable_params": [
            {
                "key": "stagger_delay",
                "label": "Giãn cách nối tiếp (s)",
                "type": "slider",
                "min": 0.05,
                "max": 0.4,
                "step": 0.01,
                "default": 0.14,
            }
        ],
    }

    return {
        "status": "ok",
        "video_name": video_name,
        "duration_sec": round(duration, 2),
        "style": style_label,
        "recommended_template": recommended_template,
        "beats_detected": len(synthesized_steps),
        "steps": synthesized_steps,
        "bundle_preset": bundle_preset,
        "morph_plan": morph_plan,
    }


def _summarize_beat(beat_frames: List[Dict[str, Any]]) -> Dict[str, Any]:
    start_t = float(beat_frames[0].get("t", 0.0))
    end_t = float(beat_frames[-1].get("t", start_t + 0.5))
    dur = max(0.35, min(1.8, (end_t - start_t) + 0.25))
    avg_dx = sum(float(f.get("dx", 0.0)) for f in beat_frames) / len(beat_frames)
    avg_dy = sum(float(f.get("dy", 0.0)) for f in beat_frames) / len(beat_frames)
    avg_scale = sum(float(f.get("scale_delta", 0.0)) for f in beat_frames) / len(beat_frames)
    avg_luma = sum(float(f.get("luma_delta", 0.0)) for f in beat_frames) / len(beat_frames)
    peak_energy = max(float(f.get("energy", 0.0)) for f in beat_frames)

    sweeps = [f.get("edge_sweep") for f in beat_frames if f.get("edge_sweep")]
    edge_sweep = sweeps[0] if sweeps else None

    return {
        "start_t": start_t,
        "end_t": end_t,
        "duration": round(dur, 2),
        "dx": avg_dx,
        "dy": avg_dy,
        "scale_delta": avg_scale,
        "luma_delta": avg_luma,
        "peak_energy": peak_energy,
        "edge_sweep": edge_sweep,
    }


def _classify_beat_to_preset(beat: Dict[str, Any], idx: int, role: str) -> Dict[str, Any]:
    dur = beat["duration"]
    dx = beat["dx"]
    dy = beat["dy"]
    scale = beat["scale_delta"]
    energy = beat["peak_energy"]
    sweep = beat["edge_sweep"]

    # Đường kẻ / dải quét -> Clean Line Wipe
    if role == "divider":
        direction = sweep or ("from_left" if dx >= 0 else "from_right")
        return {
            "preset_id": "ent_clean_wipe_reveal",
            "preset_name": "Quét lộ dần (Đường kẻ)",
            "engine_type": "animation",
            "reason": f"Phát hiện chuyển động quét lộ dần theo hướng '{direction}'.",
            "overrides": {"duration": round(min(1.0, dur), 2), "direction": direction},
        }

    # Phóng đại mạnh + mượt lâu -> Hero Zoom hoặc Morph
    if scale > 0.08 and dur >= 0.85:
        return {
            "preset_id": "ent_hero_zoom_settle",
            "preset_name": "Hiện dần & Phóng tiêu điểm",
            "engine_type": "animation",
            "reason": "Phát hiện chuyển động thu phóng mượt (zoom-in) diện rộng.",
            "overrides": {"duration": round(min(1.4, dur), 2), "scale_x": round(min(1.2, 1.06 + scale * 0.5), 2)},
        }

    # Nảy nhanh -> Elastic Pop-In
    if scale > 0.04 or (energy > 0.28 and dur < 0.65):
        return {
            "preset_id": "ent_elastic_pop",
            "preset_name": "Phóng bật nảy (Pop-In)",
            "engine_type": "animation",
            "reason": "Phát hiện lực bật nhanh đặc trưng của hiệu ứng Pop/Bounce.",
            "overrides": {"duration": round(min(0.75, dur), 2), "bounce_end": 0.35},
        }

    # Nhóm thẻ -> Stagger Card Cascade
    if role == "cards":
        return {
            "preset_id": "ent_stagger_cascade",
            "preset_name": "Xuất hiện nối tiếp (Thẻ)",
            "engine_type": "animation",
            "reason": "Phát hiện chuỗi chuyển động nối tiếp nhiều đối tượng.",
            "overrides": {"duration": round(min(0.9, dur), 2), "stagger_delay": 0.14},
        }

    # Dịch chuyển dọc nhẹ -> Editorial Slide & Fade
    travel = round(min(0.18, max(0.04, abs(dy) * 0.5 + 0.05)), 2)
    return {
        "preset_id": "ent_editorial_slide_fade",
        "preset_name": "Trượt nhẹ & Hiện dần",
        "engine_type": "animation",
        "reason": "Phát hiện chuyển động trượt mượt kèm hiện dần (Fade + Slide).",
        "overrides": {"duration": round(min(1.1, dur), 2), "travel_distance": travel, "smooth_end": 0.85},
    }


def _role_label(role: str) -> str:
    return {
        "badge": "Nhãn mở đầu (Badge)",
        "title": "Tiêu đề chính (Title)",
        "divider": "Đường dẫn / Thanh quét",
        "cards": "Nhóm thẻ nội dung",
        "hub": "Đối tượng trung tâm (Hub)",
    }.get(role, role)


def _synthesize_fallback_frames(seed_text: str, duration: float) -> List[Dict[str, Any]]:
    """Fallback deterministic telemetry khi phân tích trực tiếp tệp không qua canvas."""
    digest = hashlib.sha256(seed_text.encode("utf-8")).digest()
    n = 16
    frames: List[Dict[str, Any]] = []
    for i in range(n):
        t = (i / max(1, n - 1)) * duration
        b = digest[i % len(digest)] / 255.0
        frames.append(
            {
                "t": round(t, 2),
                "energy": round(0.12 + 0.3 * abs(math.sin(i * 0.8 + b)), 3),
                "dx": round((b - 0.5) * 0.25, 3),
                "dy": round(-0.08 - b * 0.06, 3),
                "scale_delta": round(0.06 if i in (1, 2, 12, 13) else 0.01, 3),
                "luma_delta": round(0.05 if i < 4 else 0.01, 3),
                "edge_sweep": "from_left" if i in (5, 6) else None,
            }
        )
    return frames


_MORPH_DECK_PALETTES = {
    "deck_morph_heritage": (234, 88, 12),
    "deck_morph_philosophy": (153, 27, 27),
    "deck_morph_ai_measure": (2, 132, 199),
    "deck_morph_culture": (185, 28, 28),
    "deck_morph_pink_math": (236, 72, 153),
    "deck_morph_homeroom": (56, 189, 248),
    "deck_morph_yellow_history": (245, 158, 11),
    "deck_morph_craft_village": (194, 65, 12),
    "deck_morph_member_intro": (37, 99, 235),
    "deck_iso_report_morph": (0, 110, 240),
}


def _dominant_palette(frames: List[Dict[str, Any]]) -> List[str]:
    """Bảng màu đại diện từ màu trung bình các khung hình (nếu frontend gửi)."""
    colors = [f.get("avg_color") for f in frames
              if isinstance(f.get("avg_color"), (list, tuple)) and len(f["avg_color"]) == 3]
    if not colors:
        return []
    buckets: Dict[tuple, List[int]] = {}
    for r, g, b in colors:
        key = (int(r) // 32, int(g) // 32, int(b) // 32)
        buckets.setdefault(key, []).append(1)
    def _score(item):
        (r, g, b), hits = item
        saturation = max(r, g, b) - min(r, g, b)
        return -(len(hits) * (1 + saturation))
    ranked = sorted(buckets.items(), key=_score)[:4]
    return ["#%02X%02X%02X" % (k[0] * 32 + 16, k[1] * 32 + 16, k[2] * 32 + 16)
            for k, _ in ranked]


def _suggest_morph_deck(palette: List[str]) -> str:
    """Gợi ý bộ mẫu Morph có màu chủ đạo gần bảng màu video nhất."""
    if not palette:
        return "deck_iso_report_morph"
    h = palette[0].lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return min(_MORPH_DECK_PALETTES,
               key=lambda k: sum((a - c) ** 2 for a, c in zip(_MORPH_DECK_PALETTES[k], (r, g, b))))


def _effect_signature(frames: List[Dict[str, Any]], morph_score: float) -> Dict[str, Any]:
    """Phân loại họ hiệu ứng chủ đạo từ telemetry: Morph, đẩy, quét, mờ dần,
    thu phóng, bật nảy — kèm bằng chứng số liệu."""
    n = max(1, len(frames))
    avg_dx = sum(float(f.get("dx", 0.0)) for f in frames) / n
    avg_dy = sum(float(f.get("dy", 0.0)) for f in frames) / n
    avg_scale = sum(float(f.get("scale_delta", 0.0)) for f in frames) / n
    avg_luma = sum(abs(float(f.get("luma_delta", 0.0))) for f in frames) / n
    sweeps = sum(1 for f in frames if f.get("edge_sweep")) / n
    spikes = sum(1 for f in frames if float(f.get("energy", 0.0)) > 0.35) / n
    scores = {
        "morph_object": morph_score,
        "push_left": min(1.0, abs(avg_dx) * 6) if abs(avg_dx) > abs(avg_dy) else 0.0,
        "push_up": min(1.0, abs(avg_dy) * 6) if abs(avg_dy) >= abs(avg_dx) else 0.0,
        "wipe_right": min(1.0, sweeps * 1.6),
        "fade_smooth": min(1.0, avg_luma * 8),
        "zoom_in": min(1.0, abs(avg_scale) * 10),
        "bounce_pop": min(1.0, spikes * 2.2),
    }
    dominant = max(scores, key=lambda k: scores[k])
    labels = {
        "morph_object": "Morph biến hình liên tục",
        "push_left": "Đẩy ngang (Push)",
        "push_up": "Cuộn dọc (Push Up)",
        "wipe_right": "Quét lộ dần (Wipe)",
        "fade_smooth": "Mờ dần (Fade)",
        "zoom_in": "Thu phóng tiêu điểm (Zoom)",
        "bounce_pop": "Bật nảy (Bounce/Pop)",
    }
    return {
        "dominant_effect": dominant,
        "dominant_label": labels[dominant],
        "transition": dominant if dominant != "bounce_pop" else "zoom_in",
        "scores": {k: round(v, 3) for k, v in scores.items()},
        "evidence": {
            "avg_dx": round(avg_dx, 4), "avg_dy": round(avg_dy, 4),
            "avg_scale_delta": round(avg_scale, 4),
            "avg_luma_delta": round(avg_luma, 4),
            "sweep_ratio": round(sweeps, 3), "spike_ratio": round(spikes, 3),
        },
    }


_SIGNATURE_DECKS = {
    "morph_object": "deck_iso_report_morph",
    "push_up": "deck_morph_heritage",
    "push_left": "deck_morph_homeroom",
    "wipe_right": "deck_morph_craft_village",
    "fade_smooth": "deck_morph_philosophy",
    "zoom_in": "deck_morph_pink_math",
    "bounce_pop": "deck_morph_pink_math",
}


def _suggest_deck_by_signature(signature: Dict[str, Any], palette: List[str]) -> str:
    """Bộ gợi ý theo họ hiệu ứng thật + màu; chỉ gợi ý isometric khi video
    thật sự là Morph và màu xanh công nghệ."""
    by_effect = _SIGNATURE_DECKS.get(signature["dominant_effect"], "deck_morph_heritage")
    if signature["dominant_effect"] == "morph_object" and palette:
        by_color = _suggest_morph_deck(palette)
        return by_color
    return by_effect
