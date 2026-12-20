from __future__ import annotations

from pathlib import Path
from typing import Any, Callable, Dict, List, Optional

from fastapi import FastAPI, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from backend.engine.animation_engine import apply_animation_preset
from backend.engine.background_bank import apply_background_preset, list_backgrounds
from backend.engine.capture_engine import capture_from_slide
from backend.engine.deck_composer import generate_deck_system, list_deck_templates, list_motion_profiles
from backend.engine.morph_engine import PowerPointMorphError, apply_morph_preset
from backend.engine.ppt_connector import PowerPointError, get_ppt_status
from backend.engine.template_composer import generate_composed_slide, list_slide_templates
from backend.engine.transition_engine import apply_transition_preset
from backend.engine.video_analyzer import analyze_video_telemetry
from backend.preset_store import PresetStore, get_resource_base_dir
from backend.updater import check_for_updates, download_and_launch_update
from backend.version import APP_VERSION

app = FastAPI(title="PPT Motion Bank API", version=APP_VERSION)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

store = PresetStore()

# Callback tùy chọn do launcher.py đăng ký để focus/ghim cửa sổ pywebview
_window_focus_callback: Optional[Callable[[], None]] = None
_window_topmost_callback: Optional[Callable[[bool], None]] = None


def register_window_callbacks(
    on_focus: Optional[Callable[[], None]] = None,
    on_topmost: Optional[Callable[[bool], None]] = None,
) -> None:
    global _window_focus_callback, _window_topmost_callback
    _window_focus_callback = on_focus
    _window_topmost_callback = on_topmost


class ApplyRequest(BaseModel):
    overrides: Dict[str, Any] = Field(default_factory=dict)


class CaptureRequest(BaseModel):
    mode: str = "animation"
    name: Optional[str] = None
    description: Optional[str] = None
    save_to_bank: bool = True


class ComposeSlideRequest(BaseModel):
    template_id: Optional[str] = "tpl_editorial_kpi"
    custom_preset_ids: Optional[List[str]] = None
    theme: str = "modern_dark"
    content: Optional[Dict[str, Any]] = None
    bundle_steps: Optional[List[Dict[str, Any]]] = None
    target_mode: str = "insert_current"
    apply_background: bool = True
    click_mode: str = "by_item"
    items_per_click: int = 1


class ComposeDeckRequest(BaseModel):
    deck_id: str = "deck_ceremonial_report"
    theme: Optional[str] = None
    meta: Optional[Dict[str, str]] = None
    click_mode: str = "by_item"
    items_per_click: int = 1
    enable_morph_transitions: bool = True
    motion_profile: Optional[str] = None


class ApplyBackgroundRequest(BaseModel):
    background_id: str
    scope: str = "current"
    slide_range: Optional[str] = None


class VideoAnalyzeRequest(BaseModel):
    video_name: str = "reference.mp4"
    duration_sec: float = 4.0
    frames: List[Dict[str, Any]] = Field(default_factory=list)
    auto_save: bool = False


class SettingsUpdateRequest(BaseModel):
    user_bank_dir: Optional[str] = None
    always_on_top: Optional[bool] = None
    update_manifest_url: Optional[str] = None
    auto_check_updates: Optional[bool] = None


class UpdateInstallRequest(BaseModel):
    download_url: str
    sha256: Optional[str] = None
    silent: bool = True


@app.get("/api/health")
def health() -> Dict[str, Any]:
    return {"status": "ok", "app": "PPT Motion Bank", "version": APP_VERSION}


@app.get("/api/status")
def api_status() -> Dict[str, Any]:
    return get_ppt_status()


@app.get("/api/presets")
def api_list_presets() -> Dict[str, Any]:
    presets = store.list_presets()
    return {
        "schema_version": "1.0.0",
        "count": len(presets),
        "presets": presets,
    }


@app.post("/api/presets")
def api_create_preset(payload: Dict[str, Any]) -> Dict[str, Any]:
    if not isinstance(payload, dict) or not payload.get("name"):
        raise HTTPException(status_code=400, detail="Preset mới phải có tên ('name').")
    created = store.create_preset(payload)
    return {"status": "ok", "preset": created}


@app.put("/api/presets/{preset_id}")
def api_update_preset(preset_id: str, payload: Dict[str, Any]) -> Dict[str, Any]:
    try:
        updated = store.update_preset(preset_id, payload)
        return {"status": "ok", "preset": updated}
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc


@app.delete("/api/presets/{preset_id}")
def api_delete_preset(preset_id: str) -> Dict[str, Any]:
    try:
        store.delete_preset(preset_id)
        return {"status": "ok", "deleted_id": preset_id}
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc


@app.post("/api/presets/reload")
def api_reload_presets() -> Dict[str, Any]:
    summary = store.reload()
    return {"status": "ok", **summary}


@app.get("/api/presets/export")
def api_export_presets(include_defaults: bool = False) -> JSONResponse:
    data = store.export_presets(include_defaults=include_defaults)
    return JSONResponse(content=data)


@app.post("/api/presets/import")
def api_import_presets(payload: Dict[str, Any]) -> Dict[str, Any]:
    try:
        count, imported = store.import_presets(payload)
        return {"status": "ok", "imported_count": count, "presets": imported}
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/apply/{preset_id}")
def api_apply_preset(preset_id: str, body: Optional[ApplyRequest] = None) -> Dict[str, Any]:
    preset = store.get_preset(preset_id)
    if not preset:
        raise HTTPException(status_code=404, detail=f"Không tìm thấy preset '{preset_id}'.")

    overrides = body.overrides if body else {}
    engine_type = str(preset.get("engine_type", "animation")).lower()

    try:
        if engine_type == "morph":
            return apply_morph_preset(preset, overrides=overrides)
        if engine_type == "transition":
            return apply_transition_preset(preset, overrides=overrides)
        if engine_type == "bundle":
            bundle_cfg = preset.get("bundle", {})
            preset_map = {p["id"]: p for p in store.list_presets()}
            plan = bundle_cfg.get("morph_plan") or {}
            if plan.get("suggested_deck_id"):
                title = (plan.get("content_title") or "").strip()
                return generate_deck_system(
                    preset_map=preset_map,
                    deck_id=plan["suggested_deck_id"],
                    meta={"deck_title": title.upper()} if title else None,
                    enable_morph_transitions=True,
                )
            return generate_composed_slide(
                preset_map=preset_map,
                template_id=bundle_cfg.get("recommended_template", "tpl_editorial_kpi"),
                bundle_steps=bundle_cfg.get("steps", []),
            )
        return apply_animation_preset(preset, overrides=overrides)
    except (PowerPointError, PowerPointMorphError) as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Lỗi nội bộ khi áp dụng hiệu ứng: {exc}") from exc


@app.post("/api/capture")
def api_capture(body: CaptureRequest) -> Dict[str, Any]:
    try:
        captured = capture_from_slide(
            mode=body.mode,
            name=body.name,
            description=body.description,
        )
        if body.save_to_bank:
            saved = store.create_preset(captured)
            return {"status": "ok", "saved": True, "preset": saved}
        return {"status": "ok", "saved": False, "preset": captured}
    except PowerPointError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/api/templates")
def api_list_templates() -> Dict[str, Any]:
    return {"status": "ok", "templates": list_slide_templates()}


@app.post("/api/templates/compose")
def api_compose_slide(body: ComposeSlideRequest) -> Dict[str, Any]:
    preset_map = {p["id"]: p for p in store.list_presets()}
    try:
        return generate_composed_slide(
            preset_map=preset_map,
            template_id=body.template_id,
            custom_preset_ids=body.custom_preset_ids,
            theme_name=body.theme,
            content=body.content,
            bundle_steps=body.bundle_steps,
            target_mode=body.target_mode,
            apply_background=body.apply_background,
            click_mode=body.click_mode,
            items_per_click=body.items_per_click,
        )
    except PowerPointError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/api/decks")
def api_list_decks() -> Dict[str, Any]:
    return {
        "status": "ok",
        "decks": list_deck_templates(),
        "motion_profiles": list_motion_profiles(),
    }


@app.post("/api/decks/compose")
def api_compose_deck(body: ComposeDeckRequest) -> Dict[str, Any]:
    preset_map = {p["id"]: p for p in store.list_presets()}
    try:
        return generate_deck_system(
            preset_map=preset_map,
            deck_id=body.deck_id,
            theme_name=body.theme,
            meta=body.meta,
            click_mode=body.click_mode,
            items_per_click=body.items_per_click,
            enable_morph_transitions=body.enable_morph_transitions,
            motion_profile=body.motion_profile,
        )
    except PowerPointError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/api/backgrounds")
def api_list_backgrounds() -> Dict[str, Any]:
    return {"status": "ok", "backgrounds": list_backgrounds()}


@app.post("/api/backgrounds/apply")
def api_apply_background(body: ApplyBackgroundRequest) -> Dict[str, Any]:
    try:
        return apply_background_preset(
            background_id=body.background_id,
            scope=body.scope,
            slide_range=body.slide_range,
        )
    except PowerPointError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/api/assets/images/{filename}")
def api_get_asset_image(filename: str) -> FileResponse:
    safe_name = Path(filename).name
    img_path = get_resource_base_dir() / "backend" / "assets" / "images" / safe_name
    if not img_path.exists():
        raise HTTPException(status_code=404, detail="Không tìm thấy ảnh minh họa.")
    return FileResponse(str(img_path))


@app.post("/api/video/analyze")
def api_analyze_video(body: VideoAnalyzeRequest) -> Dict[str, Any]:
    result = analyze_video_telemetry(
        video_name=body.video_name,
        duration_sec=body.duration_sec,
        frames=body.frames,
    )
    if body.auto_save and result.get("bundle_preset"):
        saved = store.create_preset(result["bundle_preset"])
        result["bundle_preset"] = saved
        result["saved"] = True
    else:
        result["saved"] = False
    return result


@app.get("/api/settings")
def api_get_settings() -> Dict[str, Any]:
    return store.get_settings()


@app.put("/api/settings")
def api_update_settings(body: SettingsUpdateRequest) -> Dict[str, Any]:
    updates = body.model_dump(exclude_none=True)
    updated = store.update_settings(updates)
    if "always_on_top" in updates and _window_topmost_callback is not None:
        try:
            _window_topmost_callback(bool(updates["always_on_top"]))
        except Exception:
            pass
    return {"status": "ok", "settings": updated}


@app.post("/api/window/focus")
def api_window_focus() -> Dict[str, Any]:
    if _window_focus_callback is not None:
        try:
            _window_focus_callback()
        except Exception:
            pass
    return {"status": "ok"}


@app.get("/api/update/check")
def api_check_update(manifest_url: Optional[str] = None) -> Dict[str, Any]:
    url = manifest_url or store.get_settings().get("update_manifest_url")
    return check_for_updates(manifest_url=url)


@app.post("/api/update/install")
def api_install_update(body: UpdateInstallRequest) -> Dict[str, Any]:
    try:
        return download_and_launch_update(
            download_url=body.download_url,
            expected_sha256=body.sha256,
            silent=body.silent,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Lỗi tải bản cập nhật: {exc}") from exc


# Phục vụ giao diện Frontend tĩnh khi chạy bản Production / PyInstaller
def _resolve_frontend_dist() -> Optional[Path]:
    candidates = [
        get_resource_base_dir() / "frontend" / "dist",
        Path(__file__).resolve().parent.parent / "frontend" / "dist",
    ]
    for path in candidates:
        if path.exists() and (path / "index.html").exists():
            return path
    return None


_DIST_DIR = _resolve_frontend_dist()
if _DIST_DIR is not None:
    assets_dir = _DIST_DIR / "assets"
    if assets_dir.exists():
        app.mount("/assets", StaticFiles(directory=str(assets_dir)), name="assets")

    @app.get("/{full_path:path}")
    def serve_spa(full_path: str, request: Request) -> FileResponse:
        if full_path.startswith("api/"):
            raise HTTPException(status_code=404, detail="API endpoint not found")
        candidate = _DIST_DIR / full_path
        if full_path and candidate.exists() and candidate.is_file():
            return FileResponse(str(candidate))
        return FileResponse(str(_DIST_DIR / "index.html"))
