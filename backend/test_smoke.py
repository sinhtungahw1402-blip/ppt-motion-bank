from __future__ import annotations

import json
import sys
from pathlib import Path
from unittest.mock import MagicMock, patch

import pytest
from fastapi.testclient import TestClient

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from backend import main as backend_main
from backend.engine.animation_engine import scale_vml_path
from backend.engine.ppt_connector import PowerPointError
from backend.preset_store import PresetStore


@pytest.fixture()
def isolated_client(tmp_path: Path):
    """Dùng User Bank tạm thời để không ảnh hưởng tới thư mục Documents của người dùng."""
    temp_store = PresetStore(
        default_bank_path=ROOT / "backend" / "presets" / "default_bank.json",
        user_bank_dir_override=tmp_path / "user_bank",
    )
    original_store = backend_main.store
    backend_main.store = temp_store
    try:
        yield TestClient(backend_main.app)
    finally:
        backend_main.store = original_store


def test_default_bank_schema_15_presets():
    bank_path = ROOT / "backend" / "presets" / "default_bank.json"
    data = json.loads(bank_path.read_text(encoding="utf-8"))
    assert data["schema_version"] == "1.0.0"
    presets = data["presets"]
    assert len(presets) == 50

    ids = set()
    for p in presets:
        assert p["id"] not in ids
        ids.add(p["id"])
        assert p["name"]
        assert p["engine_type"] in ("animation", "morph", "transition")
        assert "preview" in p
        assert "editable_params" in p
        if p["engine_type"] == "animation":
            assert p["animation"]["layers"]
        elif p["engine_type"] == "morph":
            assert p["morph"]["entry_effect_code"] in (3954, 3955, 3956)
        else:
            assert p["transition"]["entry_effect_code"] > 0


def test_scale_vml_path():
    assert scale_vml_path("M 0 0.06 L 0 0", 0.12) == "M 0 0.12 L 0 0"
    assert scale_vml_path("M 0 0.06 L 0 0", None) == "M 0 0.06 L 0 0"


def test_presets_crud_export_import(isolated_client: TestClient):
    res = isolated_client.get("/api/presets")
    assert res.status_code == 200
    assert res.json()["count"] == 50

    # Create custom preset
    new_preset = {
        "name": "My Custom Slide In",
        "category": "custom",
        "engine_type": "animation",
        "description": "Test preset",
        "animation": {
            "clear_existing": True,
            "stagger_delay": 0.1,
            "layers": [
                {"effect_key": "fade", "trigger": "on_click", "duration": 0.5, "delay": 0.0}
            ],
        },
    }
    res_create = isolated_client.post("/api/presets", json=new_preset)
    assert res_create.status_code == 200
    created_id = res_create.json()["preset"]["id"]

    # Update custom preset
    res_update = isolated_client.put(
        f"/api/presets/{created_id}", json={"name": "Renamed Slide In"}
    )
    assert res_update.status_code == 200
    assert res_update.json()["preset"]["name"] == "Renamed Slide In"

    # Cannot delete default preset
    res_del_default = isolated_client.delete("/api/presets/ent_editorial_slide_fade")
    assert res_del_default.status_code == 403

    # Export & Import
    res_exp = isolated_client.get("/api/presets/export")
    assert res_exp.status_code == 200
    exported = res_exp.json()
    assert len(exported["presets"]) == 1

    res_imp = isolated_client.post("/api/presets/import", json=exported)
    assert res_imp.status_code == 200
    assert res_imp.json()["imported_count"] == 1

    # Delete custom preset
    res_del = isolated_client.delete(f"/api/presets/{created_id}")
    assert res_del.status_code == 200


def test_apply_handles_powerpoint_not_running_gracefully(isolated_client: TestClient):
    with patch(
        "backend.engine.animation_engine.get_active_powerpoint",
        side_effect=PowerPointError("Không tìm thấy Microsoft PowerPoint đang mở."),
    ):
        res = isolated_client.post(
            "/api/apply/ent_editorial_slide_fade",
            json={"overrides": {"duration": 0.8}},
        )
        assert res.status_code == 400
        assert "PowerPoint" in res.json()["detail"]


def test_status_when_powerpoint_not_running(isolated_client: TestClient):
    with patch(
        "backend.engine.ppt_connector.get_active_powerpoint",
        side_effect=PowerPointError("PowerPoint chưa mở."),
    ):
        res = isolated_client.get("/api/status")
        assert res.status_code == 200
        body = res.json()
        assert body["connected"] is False
        assert "PowerPoint" in body["error"]


def test_animation_apply_mocked_com_calls_start_new_undo_entry(isolated_client: TestClient):
    fake_ppt = MagicMock()
    fake_win = MagicMock()
    fake_slide = MagicMock()
    fake_slide.SlideIndex = 2
    fake_slide.TimeLine.MainSequence.Count = 0

    fake_eff = MagicMock()
    fake_eff.Behaviors.Count = 1
    fake_slide.TimeLine.MainSequence.AddEffect.return_value = fake_eff

    fake_shape = MagicMock()
    fake_shape.Id = 101
    fake_shape.Name = "Title 1"

    fake_win.View.Slide = fake_slide

    with (
        patch("backend.engine.animation_engine.get_active_powerpoint", return_value=(fake_ppt, fake_win)),
        patch("backend.engine.animation_engine.get_selected_shapes", return_value=[fake_shape]),
    ):
        res = isolated_client.post(
            "/api/apply/ent_editorial_slide_fade",
            json={"overrides": {"duration": 0.75, "travel_distance": 0.1}},
        )
        assert res.status_code == 200
        data = res.json()
        assert data["status"] == "ok"
        assert data["effects_added"] == 2
        fake_ppt.StartNewUndoEntry.assert_called_once()


def test_templates_and_video_analyzer(isolated_client: TestClient):
    res_tpl = isolated_client.get("/api/templates")
    assert res_tpl.status_code == 200
    assert len(res_tpl.json()["templates"]) >= 10

    res_vid = isolated_client.post(
        "/api/video/analyze",
        json={
            "video_name": "promo_motion.mp4",
            "duration_sec": 5.0,
            "frames": [
                {"t": 0.2, "energy": 0.35, "dx": 0.0, "dy": -0.15, "scale_delta": 0.02, "luma_delta": 0.1},
                {"t": 0.6, "energy": 0.02, "dx": 0.0, "dy": 0.0, "scale_delta": 0.0, "luma_delta": 0.0},
                {"t": 1.2, "energy": 0.28, "dx": 0.2, "dy": 0.0, "scale_delta": 0.0, "luma_delta": 0.02, "edge_sweep": "from_left"},
                {"t": 2.4, "energy": 0.42, "dx": 0.0, "dy": -0.05, "scale_delta": 0.08, "luma_delta": 0.03},
                {"t": 3.8, "energy": 0.38, "dx": 0.0, "dy": 0.0, "scale_delta": 0.12, "luma_delta": 0.0},
            ],
            "auto_save": True,
        },
    )
    assert res_vid.status_code == 200
    body = res_vid.json()
    assert body["status"] == "ok"
    assert body["beats_detected"] >= 3
    assert body["saved"] is True
    assert body["bundle_preset"]["engine_type"] == "bundle"


def test_capture_animation_and_morph_mocked_com(isolated_client: TestClient):
    # 1. Mock Capture Animation
    fake_ppt = MagicMock()
    fake_win = MagicMock()
    fake_slide = MagicMock()
    fake_slide.SlideIndex = 1

    fake_shape = MagicMock()
    fake_shape.Id = 55
    fake_shape.Name = "HeroCard"

    fake_eff = MagicMock()
    fake_eff.Shape.Id = 55
    fake_eff.EffectType = 10  # Fade
    fake_eff.Timing.TriggerType = 1
    fake_eff.Timing.Duration = 0.7
    fake_eff.Timing.TriggerDelayTime = 0.1
    fake_eff.Timing.SmoothStart = 0
    fake_eff.Timing.SmoothEnd = -1
    fake_eff.Timing.Decelerate = 0.8
    fake_eff.Timing.BounceEnd = 0
    fake_eff.Timing.AutoReverse = 0
    fake_eff.Timing.RepeatCount = 1
    fake_eff.Behaviors.Count = 0

    fake_slide.TimeLine.MainSequence.Count = 1
    fake_slide.TimeLine.MainSequence.Item.return_value = fake_eff
    fake_win.View.Slide = fake_slide

    with (
        patch("backend.engine.capture_engine.get_active_powerpoint", return_value=(fake_ppt, fake_win)),
        patch("backend.engine.capture_engine.get_selected_shapes", return_value=[fake_shape]),
    ):
        res = isolated_client.post(
            "/api/capture",
            json={"mode": "animation", "name": "Captured Fade", "save_to_bank": True},
        )
        assert res.status_code == 200
        body = res.json()
        assert body["saved"] is True
        assert body["preset"]["name"] == "Captured Fade"
        assert body["preset"]["animation"]["layers"][0]["effect_key"] == "fade"

    # 2. Mock Capture Morph (Slide 1 -> Slide 2)
    src_shp = MagicMock()
    src_shp.Name = "!!hero_1"
    src_shp.Left = 100.0
    src_shp.Top = 100.0
    src_shp.Width = 200.0
    src_shp.Height = 100.0
    src_shp.Rotation = 0.0

    dst_shp = MagicMock()
    dst_shp.Name = "!!hero_1"
    dst_shp.Left = 300.0
    dst_shp.Top = 100.0
    dst_shp.Width = 300.0
    dst_shp.Height = 150.0
    dst_shp.Rotation = 45.0

    slide1 = MagicMock()
    slide1.SlideIndex = 1
    slide1.Shapes.Count = 1
    slide1.Shapes.Item.return_value = src_shp

    slide2 = MagicMock()
    slide2.SlideIndex = 2
    slide2.Shapes.Count = 1
    slide2.Shapes.Item.return_value = dst_shp
    slide2.SlideShowTransition.EntryEffect = 3954
    slide2.SlideShowTransition.Duration = 1.2

    fake_ppt.ActivePresentation.Slides.Count = 2
    fake_ppt.ActivePresentation.Slides.Item.return_value = slide2
    fake_ppt.ActivePresentation.PageSetup.SlideWidth = 960.0
    fake_ppt.ActivePresentation.PageSetup.SlideHeight = 540.0
    fake_win.View.Slide = slide1

    with (
        patch("backend.engine.capture_engine.get_active_powerpoint", return_value=(fake_ppt, fake_win)),
        patch("backend.engine.capture_engine.get_selected_shapes", return_value=[src_shp]),
    ):
        res_m = isolated_client.post(
            "/api/capture",
            json={"mode": "morph", "name": "Captured Morph", "save_to_bank": True},
        )
        assert res_m.status_code == 200
        m_preset = res_m.json()["preset"]
        assert m_preset["engine_type"] == "morph"
        assert m_preset["morph"]["entry_effect_code"] == 3954
        assert m_preset["morph"]["selected_transform"]["scale_factor"] == 1.5
        assert m_preset["morph"]["selected_transform"]["rotation_delta"] == 45.0


def test_morph_engine_prefix_lock_aspect_and_multifont_textbox(isolated_client: TestClient):
    """Kiểm thử biên Morph: !! prefix, LockAspectRatio cho ảnh/group, TextBox nhiều cỡ chữ & StartNewUndoEntry."""
    from backend.engine.morph_engine import _resize_shape, _scale_text_font

    # Test Picture/Group LockAspectRatio preservation
    pic = MagicMock()
    pic.LockAspectRatio = -1
    pic.Width = 200.0
    pic.Height = 100.0
    _resize_shape(pic, 400.0, 200.0, lock_aspect_ratio=True)
    assert pic.Width == 400.0
    assert pic.LockAspectRatio == -1

    # Test TextBox with mixed font sizes (base_size = -1 -> iterates Runs())
    run1 = MagicMock()
    run1.Font.Size = 20.0
    run2 = MagicMock()
    run2.Font.Size = 12.0
    runs = MagicMock()
    runs.Count = 2
    runs.side_effect = lambda idx: run1 if idx == 1 else run2

    tb = MagicMock()
    tb.HasTextFrame = -1
    tb.TextFrame.HasText = -1
    tb.TextFrame.TextRange.Font.Size = -1  # Mixed font sizes in PowerPoint COM
    tb.TextFrame.TextRange.Runs.return_value = runs
    tb.TextFrame.TextRange.Runs.side_effect = lambda *args: runs if not args else (run1 if args[0] == 1 else run2)

    _scale_text_font(tb, 0.5)
    assert run1.Font.Size == 10.0
    assert run2.Font.Size == 6.0


def test_template_composer_mocked_com_calls_undo(isolated_client: TestClient):
    fake_ppt = MagicMock()
    fake_win = MagicMock()
    fake_pres = MagicMock()
    fake_pres.PageSetup.SlideWidth = 960.0
    fake_pres.PageSetup.SlideHeight = 540.0
    fake_pres.Slides.Count = 1

    new_slide = MagicMock()
    new_slide.SlideIndex = 2
    new_slide.TimeLine.MainSequence.Count = 0
    fake_eff = MagicMock()
    fake_eff.Behaviors.Count = 1
    new_slide.TimeLine.MainSequence.AddEffect.return_value = fake_eff

    def _make_shape(*args, **kwargs):
        s = MagicMock()
        s.Id = 10
        return s

    new_slide.Shapes.AddShape.side_effect = _make_shape
    new_slide.Shapes.AddTextbox.side_effect = _make_shape
    fake_pres.Slides.Add.return_value = new_slide
    fake_ppt.ActivePresentation = fake_pres
    fake_win.View.Slide = new_slide

    with patch(
        "backend.engine.template_composer.get_active_powerpoint",
        return_value=(fake_ppt, fake_win),
    ):
        for tpl_id in ("tpl_editorial_kpi", "tpl_9slide_2x2_glass", "tpl_9slide_mbti_hub", "tpl_9slide_split_showcase", "tpl_9slide_compare_vs", "tpl_9slide_kinetic_quote", "tpl_9slide_motion_cv", "tpl_9slide_stat_spotlight"):
            res = isolated_client.post(
                "/api/templates/compose",
                json={"template_id": tpl_id, "theme": "modern_dark", "target_mode": "insert_current"},
            )
            assert res.status_code == 200
            body = res.json()
            assert body["status"] == "ok"
            assert body["effects_added"] > 0
        for mode, grp in (("by_item", 1), ("custom_group", 2), ("by_section", 1), ("auto_all", 1)):
            res = isolated_client.post(
                "/api/templates/compose",
                json={
                    "template_id": "tpl_9slide_motion_cv",
                    "theme": "crimson_drama",
                    "target_mode": "insert_current",
                    "click_mode": mode,
                    "items_per_click": grp,
                },
            )
            assert res.status_code == 200
            assert res.json()["effects_added"] > 0
        assert fake_ppt.StartNewUndoEntry.call_count == 12


def test_auto_updater_version_comparison_and_api(isolated_client: TestClient):
    from backend.updater import _normalize_manifest, is_newer_version, parse_version

    from backend.version import DEFAULT_UPDATE_MANIFEST_URL

    # Không kiểm tra cập nhật qua GitHub API (bị rate limit theo IP dùng chung)
    assert "api.github.com" not in DEFAULT_UPDATE_MANIFEST_URL
    assert DEFAULT_UPDATE_MANIFEST_URL.endswith("/releases/latest/download/latest.json")

    assert parse_version("v1.2.3") == (1, 2, 3)
    assert is_newer_version("1.1.0", "1.0.0") is True
    assert is_newer_version("1.0.0", "1.0.0") is False
    assert is_newer_version("0.9.9", "1.0.0") is False

    digest = "a" * 64
    release = _normalize_manifest(
        {
            "tag_name": "v1.6.0",
            "body": "- Bản mới",
            "html_url": "https://github.com/example/releases/tag/v1.6.0",
            "published_at": "2026-12-20T00:00:00Z",
            "assets": [
                {
                    "name": "latest.json",
                    "browser_download_url": "https://example.com/latest.json",
                    "digest": f"sha256:{'b' * 64}",
                },
                {
                    "name": "PPTMotionBank_Setup_1.6.0.exe",
                    "browser_download_url": "https://example.com/PPTMotionBank_Setup_1.6.0.exe",
                    "digest": f"sha256:{digest}",
                },
            ],
        }
    )
    assert release["version"] == "1.6.0"
    assert release["download_url"].endswith("PPTMotionBank_Setup_1.6.0.exe")
    assert release["sha256"] == digest

    fake_remote = {
        "status": "ok",
        "current_version": "1.0.0",
        "latest_version": "1.2.0",
        "update_available": True,
        "changelog": "- Thêm hiệu ứng mới",
        "download_url": "https://example.com/PPTMotionBank_Setup_1.2.0.exe",
        "message": "Đã có phiên bản mới v1.2.0!",
    }
    with patch("backend.main.check_for_updates", return_value=fake_remote):
        res = isolated_client.get("/api/update/check")
        assert res.status_code == 200
        body = res.json()
        assert body["update_available"] is True
        assert body["latest_version"] == "1.2.0"


def test_all_6_multi_slide_decks_mocked_com(isolated_client: TestClient):
    res_list = isolated_client.get("/api/decks")
    assert res_list.status_code == 200
    decks = res_list.json()["decks"]
    assert len(decks) == 16
    assert len(res_list.json()["motion_profiles"]) == 8

    fake_ppt = MagicMock()
    fake_win = MagicMock()
    fake_pres = MagicMock()
    fake_pres.PageSetup.SlideWidth = 960.0
    fake_pres.PageSetup.SlideHeight = 540.0
    fake_pres.Slides.Count = 1

    slide_counter = {"n": 1}

    def _add_slide(pos, layout):
        slide_counter["n"] += 1
        s = MagicMock()
        s.SlideIndex = slide_counter["n"]
        s.TimeLine.MainSequence.Count = 0
        eff = MagicMock()
        eff.Behaviors.Count = 1
        s.TimeLine.MainSequence.AddEffect.return_value = eff
        s.Shapes.AddShape.side_effect = lambda *a, **k: MagicMock(Id=10)
        s.Shapes.AddTextbox.side_effect = lambda *a, **k: MagicMock(Id=11)
        return s

    fake_pres.Slides.Add.side_effect = _add_slide
    fake_ppt.ActivePresentation = fake_pres
    fake_win.View.Slide.SlideIndex = 1

    with patch(
        "backend.engine.deck_composer.get_active_powerpoint",
        return_value=(fake_ppt, fake_win),
    ):
        for d in decks:
            res = isolated_client.post(
                "/api/decks/compose",
                json={
                    "deck_id": d["id"],
                    "click_mode": "by_item",
                    "enable_morph_transitions": True,
                },
            )
            assert res.status_code == 200
            body = res.json()
            assert body["status"] == "ok"
            assert body["slides_count"] == d["slide_count"]
            assert body["effects_added"] > 0

        assert fake_ppt.StartNewUndoEntry.call_count == 16


def test_decks_have_distinct_layout_family_and_hero(isolated_client: TestClient):
    decks = isolated_client.get("/api/decks").json()["decks"]
    assert len({d["layout_family"] for d in decks}) == len(decks) == 16
    assert all(d["hero_image"] for d in decks)
    missing = [d for d in decks
               if not (ROOT / "backend" / "assets" / "images" / d["hero_image"]).exists()]
    if missing:
        sys.path.insert(0, str(ROOT / "scripts"))
        import generate_deck_art
        generate_deck_art.main()
    for d in decks:
        assert d["layout_label"]
        assert (ROOT / "backend" / "assets" / "images" / d["hero_image"]).exists()


def test_extra_decks_geometry_signatures_differ(isolated_client: TestClient):
    decks = isolated_client.get("/api/decks").json()["decks"]
    extra_ids = [d["id"] for d in decks if d["id"] != "deck_iso_report_morph"]
    signatures = {}
    for deck_id in extra_ids:
        calls = []
        fake_ppt = MagicMock()
        fake_win = MagicMock()
        fake_pres = MagicMock()
        fake_pres.PageSetup.SlideWidth = 960.0
        fake_pres.PageSetup.SlideHeight = 540.0
        fake_pres.Slides.Count = 1
        counter = {"n": 1}

        def _add_slide(pos, layout, calls=calls, counter=counter):
            counter["n"] += 1
            s = MagicMock()
            s.SlideIndex = counter["n"]
            s.TimeLine.MainSequence.Count = 0
            eff = MagicMock()
            eff.Behaviors.Count = 1
            s.TimeLine.MainSequence.AddEffect.return_value = eff

            def _shape(shape_type, x, y, w, h):
                calls.append(("shape", shape_type, round(x), round(y), round(w), round(h)))
                return MagicMock(Id=10)

            def _textbox(_orient, x, y, w, h):
                calls.append(("text", round(x), round(y), round(w), round(h)))
                return MagicMock(Id=11)

            s.Shapes.AddShape.side_effect = _shape
            s.Shapes.AddTextbox.side_effect = _textbox
            return s

        fake_pres.Slides.Add.side_effect = _add_slide
        fake_ppt.ActivePresentation = fake_pres
        fake_win.View.Slide.SlideIndex = 1
        with patch(
            "backend.engine.deck_composer.get_active_powerpoint",
            return_value=(fake_ppt, fake_win),
        ):
            res = isolated_client.post(
                "/api/decks/compose",
                json={"deck_id": deck_id, "click_mode": "by_item", "enable_morph_transitions": True},
            )
            assert res.status_code == 200, deck_id
        signatures[deck_id] = tuple(calls)
    # Cả 20 bộ trước đây dùng chung khuôn thẻ; nay chữ ký hình học phải khác nhau hết
    assert len(set(signatures.values())) == len(extra_ids)


def test_installer_addin_fallback_when_powerpoint_locks_file(tmp_path, monkeypatch):
    """PowerPoint đang mở khóa MotionBank.ppam (WinError 32) thì cài bản mới
    dưới tên theo phiên bản thay vì làm hỏng toàn bộ quá trình cập nhật."""
    import importlib.util
    import shutil as shutil_mod
    import types

    fake_winreg = types.SimpleNamespace(
        HKEY_CURRENT_USER=object(),
        REG_SZ=1,
        REG_DWORD=4,
        CreateKey=lambda *a, **k: MagicMock(
            __enter__=lambda s, *x: MagicMock(), __exit__=lambda s, *x: False
        ),
        SetValueEx=lambda *a, **k: None,
    )
    monkeypatch.setitem(sys.modules, "winreg", fake_winreg)
    spec = importlib.util.spec_from_file_location(
        "setup_wizard_under_test", ROOT / "installer" / "setup_wizard.py"
    )
    wizard = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(wizard)

    payload = tmp_path / "payload"
    payload.mkdir()
    (payload / "MotionBank.ppam").write_bytes(b"new-addin")
    addins = tmp_path / "AddIns"
    addins.mkdir()
    (addins / "MotionBank.ppam").write_bytes(b"old-addin")
    monkeypatch.setattr(wizard, "ADDINS_DIR", addins)

    real_copy2 = shutil_mod.copy2
    calls = {"n": 0}

    def flaky_copy2(src, dst, *a, **k):
        calls["n"] += 1
        if calls["n"] == 1:
            raise PermissionError(32, "file is being used by another process")
        return real_copy2(src, dst, *a, **k)

    monkeypatch.setattr(wizard.shutil, "copy2", flaky_copy2)
    logs = []
    assert wizard._install_powerpoint_addin(payload, logs.append) is True
    versioned = list(addins.glob("MotionBank_v*.ppam"))
    assert len(versioned) == 1
    assert versioned[0].read_bytes() == b"new-addin"
    assert any("bị khóa" in m for m in logs)


def test_background_bank_and_slide_range_parser(isolated_client: TestClient):
    from backend.engine.background_bank import parse_slide_range

    assert parse_slide_range("1, 3-5, 2", 6) == [1, 2, 3, 4, 5]
    assert parse_slide_range("2-10", 5) == [2, 3, 4, 5]

    res_bg = isolated_client.get("/api/backgrounds")
    assert res_bg.status_code == 200
    bgs = res_bg.json()["backgrounds"]
    assert len(bgs) == 12

    fake_ppt = MagicMock()
    fake_win = MagicMock()
    fake_pres = MagicMock()
    fake_pres.Slides.Count = 6
    fake_slide = MagicMock()
    fake_slide.SlideIndex = 2
    fake_pres.Slides.Item.return_value = fake_slide
    fake_ppt.ActivePresentation = fake_pres
    fake_win.View.Slide = fake_slide

    with patch(
        "backend.engine.background_bank.get_active_powerpoint",
        return_value=(fake_ppt, fake_win),
    ):
        # All slides (image background)
        r_all = isolated_client.post(
            "/api/backgrounds/apply",
            json={"background_id": "bg_img_heritage", "scope": "all"},
        )
        assert r_all.status_code == 200
        assert r_all.json()["count"] == 6

        # Specific slide range (gradient background)
        r_rng = isolated_client.post(
            "/api/backgrounds/apply",
            json={"background_id": "bg_grad_ceremonial", "scope": "range", "slide_range": "1, 3-5"},
        )
        assert r_rng.status_code == 200
        assert r_rng.json()["slides_affected"] == [1, 3, 4, 5]


def test_transition_preset_apply_mocked_com(isolated_client: TestClient):
    fake_ppt = MagicMock()
    fake_win = MagicMock()
    fake_slide = MagicMock()
    fake_slide.SlideIndex = 1
    fake_win.View.Slide = fake_slide
    fake_ppt.ActivePresentation.Slides.Count = 3
    fake_ppt.ActivePresentation.Slides.Item.return_value = fake_slide

    with patch(
        "backend.engine.transition_engine.get_active_powerpoint",
        return_value=(fake_ppt, fake_win),
    ):
        res = isolated_client.post(
            "/api/apply/trn_push_up_scroll",
            json={"overrides": {"duration": 1.0, "apply_to_all": True}},
        )
        assert res.status_code == 200
        body = res.json()
        assert body["status"] == "ok"
        assert body["slides_affected"] == 3
        fake_ppt.StartNewUndoEntry.assert_called_once()


if __name__ == "__main__":
    raise SystemExit(pytest.main([__file__, "-v"]))


def test_iso_report_morph_continuity(isolated_client: TestClient):
    """Bộ isometric xanh: 20 slide, mọi slide Morph, đối tượng !! liên tục
    giữa các slide liên tiếp để PowerPoint nội suy chuyển động mượt."""
    from backend.engine import deck_composer as dc
    from backend.preset_store import PresetStore

    store = PresetStore(
        default_bank_path=ROOT / "backend" / "presets" / "default_bank.json",
        user_bank_dir_override=ROOT / "backend" / "presets",
    )
    preset_map = {p["id"]: p for p in store.list_presets()}
    # tranh iso phải tồn tại (sinh khi build; test tự sinh nếu thiếu)
    if not (ROOT / "backend" / "assets" / "images" / "iso_platform.png").exists():
        sys.path.insert(0, str(ROOT / "scripts"))
        import generate_deck_art
        generate_deck_art.main()

    slides_names = []
    transitions = []
    fake_ppt = MagicMock(); fake_win = MagicMock(); fake_pres = MagicMock()
    fake_pres.PageSetup.SlideWidth = 960.0; fake_pres.PageSetup.SlideHeight = 540.0
    fake_pres.Slides.Count = 1
    counter = {"n": 1}

    def add_slide(pos, layout):
        counter["n"] += 1
        s = MagicMock(); s.SlideIndex = counter["n"]
        s.TimeLine.MainSequence.Count = 0
        eff = MagicMock(); eff.Behaviors.Count = 1
        s.TimeLine.MainSequence.AddEffect.return_value = eff
        names = []
        slides_names.append(names)
        transitions.append(s.SlideShowTransition)

        def shape(t, x, y, w, h):
            m = MagicMock(Id=10)
            type(m).Name = property(lambda self: getattr(self, "_name", ""),
                                    lambda self, v: (setattr(self, "_name", v), names.append(v)))
            return m

        def textbox(o, x, y, w, h):
            return shape(0, x, y, w, h)

        def picture(path, link, save, x, y, w, h):
            return shape(13, x, y, w, h)

        s.Shapes.AddShape.side_effect = shape
        s.Shapes.AddTextbox.side_effect = textbox
        s.Shapes.AddPicture.side_effect = picture
        return s

    fake_pres.Slides.Add.side_effect = add_slide
    fake_ppt.ActivePresentation = fake_pres
    fake_win.View.Slide.SlideIndex = 1
    with patch("backend.engine.deck_composer.get_active_powerpoint",
               return_value=(fake_ppt, fake_win)):
        result = dc.generate_deck_system(preset_map, "deck_iso_report_morph")

    assert len(slides_names) == 20, f"phải có 20 slide, thấy {len(slides_names)}"
    # mọi slide đều bật Morph (3954)
    for tr in transitions:
        assert tr.EntryEffect == 3954
    # liên tục Morph: mỗi cặp slide liên tiếp chia sẻ ít nhất 2 đối tượng !!
    morph_sets = [{n for n in names if n.startswith("!!")} for names in slides_names]
    for i in range(len(morph_sets) - 1):
        shared = morph_sets[i] & morph_sets[i + 1]
        assert len(shared) >= 2, f"slide {i+1}->{i+2} chỉ chia sẻ {shared}"
    # số mục lục phóng to ở slide chia phần
    assert "!!num01" in morph_sets[2] and "!!num01" in morph_sets[3]
    assert "!!iso_platform" in morph_sets[0] and "!!iso_platform" in morph_sets[1]


def test_no_yellow_emphasis_effects_in_deck_plans():
    """Thầy yêu cầu xóa loạt hiệu ứng nhấn mạnh vàng cuối slide (phình to thẻ):
    không kế hoạch hiệu ứng nào được chứa bước highlight/accent/hub emphasis."""
    for rel in ("backend/engine/deck_scenes.py", "backend/engine/deck_iso_report.py",
                "backend/engine/deck_composer.py", "backend/engine/template_composer.py"):
        src = (ROOT / rel).read_text(encoding="utf-8")
        for role in ("highlight_card", "accent_node", "hub_ring"):
            assert f'{{"role": "{role}"' not in src, f"{rel} còn bước nhấn mạnh {role}"


def test_all_morph_theme_decks_continuity(isolated_client: TestClient):
    """Mọi bộ Morph học từ video mẫu: 12 slide, Morph mọi slide, đối tượng !!
    liên tục giữa từng cặp slide liên tiếp."""
    from backend.engine import deck_composer as dc
    from backend.preset_store import PresetStore

    store = PresetStore(
        default_bank_path=ROOT / "backend" / "presets" / "default_bank.json",
        user_bank_dir_override=ROOT / "backend" / "presets",
    )
    preset_map = {p["id"]: p for p in store.list_presets()}
    decks = [d for d in dc.list_deck_templates() if d["id"].startswith("deck_morph_")]
    assert len(decks) == 9
    for deck in decks:
        slides_names, transitions = [], []
        fake_ppt = MagicMock(); fake_win = MagicMock(); fake_pres = MagicMock()
        fake_pres.PageSetup.SlideWidth = 960.0; fake_pres.PageSetup.SlideHeight = 540.0
        fake_pres.Slides.Count = 1
        counter = {"n": 1}

        def add_slide(pos, layout, _names=slides_names, _tr=transitions, _c=counter):
            _c["n"] += 1
            s = MagicMock(); s.SlideIndex = _c["n"]
            s.TimeLine.MainSequence.Count = 0
            eff = MagicMock(); eff.Behaviors.Count = 1
            s.TimeLine.MainSequence.AddEffect.return_value = eff
            names = []
            _names.append(names); _tr.append(s.SlideShowTransition)

            def shape(t, x, y, w, h, _n=names):
                m = MagicMock(Id=10)
                type(m).Name = property(lambda self: getattr(self, "_name", ""),
                                        lambda self, v: (setattr(self, "_name", v), _n.append(v)))
                return m

            s.Shapes.AddShape.side_effect = shape
            s.Shapes.AddTextbox.side_effect = lambda o, x, y, w, h: shape(0, x, y, w, h)
            s.Shapes.AddPicture.side_effect = lambda *a: shape(13, a[3], a[4], a[5], a[6])
            return s

        fake_pres.Slides.Add.side_effect = add_slide
        fake_ppt.ActivePresentation = fake_pres
        fake_win.View.Slide.SlideIndex = 1
        with patch("backend.engine.deck_composer.get_active_powerpoint",
                   return_value=(fake_ppt, fake_win)):
            dc.generate_deck_system(preset_map, deck["id"])
        assert len(slides_names) == 12, deck["id"]
        assert len({tr.EntryEffect for tr in transitions}) == 1, deck["id"]
        morph_sets = [{n for n in names if n.startswith("!!")} for names in slides_names]
        for i in range(len(morph_sets) - 1):
            shared = morph_sets[i] & morph_sets[i + 1]
            assert len(shared) >= 2, f"{deck['id']} slide {i+1}->{i+2}: {shared}"


def test_video_analyzer_morph_plan():
    """Học video: nhận diện Morph, bảng màu, gợi ý bộ mẫu, không hiệu ứng vàng."""
    from backend.engine.video_analyzer import analyze_video_telemetry

    frames = [
        {"t": i * 0.5, "energy": 0.22, "dx": 0.05, "dy": -0.03,
         "scale_delta": 0.04, "luma_delta": 0.01, "avg_color": [20, 110, 235]}
        for i in range(24)
    ]
    result = analyze_video_telemetry("mau-morph.mp4", 12.0, frames)
    plan = result["morph_plan"]
    assert plan["is_morph_video"] is True
    assert plan["transition"] == "morph_object"
    assert plan["suggested_deck_id"] in ("deck_iso_report_morph", "deck_morph_ai_measure",
                                         "deck_morph_member_intro", "deck_morph_homeroom")
    assert plan["palette"]
    assert all(not s["preset_id"].startswith("emp_") for s in result["steps"])


def test_video_learning_full_duration_diverse_steps():
    """Video 44s: phân tích toàn bộ thời lượng, hiệu ứng đa dạng không toàn quét."""
    from backend.engine.video_analyzer import analyze_video_telemetry

    frames = []
    for i in range(88):
        frames.append({"t": i * 0.5, "energy": 0.25 if i % 6 == 0 else 0.08,
                       "dx": 0.04, "dy": -0.02, "scale_delta": 0.05,
                       "luma_delta": 0.01, "edge_sweep": "from_left",
                       "avg_color": [240, 180, 90]})
    result = analyze_video_telemetry("Mẫu Slide Di sản văn hóa - Thánh địa Mỹ Sơn.mp4", 44.0, frames)
    plan = result["morph_plan"]
    assert plan["duration_analyzed_sec"] == 44.0
    assert plan["frames_analyzed"] == 88
    assert plan["suggested_deck_id"] in ("deck_morph_heritage", "deck_morph_yellow_history", "deck_morph_craft_village")
    presets = {s["preset_id"] for s in result["steps"]}
    assert len(presets) >= 2, presets


def test_morph_decks_distinct_effects_and_scenes():
    """9 bộ mẫu phải khác nhau hoàn toàn: chuyển cảnh, hồ sơ hiệu ứng, chuỗi cảnh."""
    from backend.engine.deck_morph_themes import MORPH_THEMES

    themes = list(MORPH_THEMES.values())
    assert len({t["variant"] for t in themes}) == 9
    assert len({tuple(t["scenes"]) for t in themes}) == 9
    assert len({t["transition_code"] for t in themes}) >= 8
    assert len({t["profile"] for t in themes}) >= 6
    # Chỉ bộ thành viên dùng Morph như isometric; các bộ còn lại hiệu ứng riêng
    morph_themes = [k for k, t in MORPH_THEMES.items() if t["transition_code"] == 3954]
    assert morph_themes == ["member_intro"]


def test_video_analyzer_effect_signature_not_default_isometric():
    """Video cuộn dọc/mờ dần phải nhận diện đúng họ hiệu ứng, không mặc định isometric."""
    from backend.engine.video_analyzer import analyze_video_telemetry

    scroll = [{"t": i * 0.5, "energy": 0.10, "dx": 0.0, "dy": -0.09,
               "scale_delta": 0.0, "luma_delta": 0.0, "avg_color": [240, 180, 90]}
              for i in range(40)]
    result = analyze_video_telemetry("di-san.mp4", 20.0, scroll)
    sig = result["morph_plan"]["effect_signature"]
    assert sig["dominant_effect"] == "push_up", sig
    assert result["morph_plan"]["suggested_deck_id"] == "deck_morph_heritage"
    assert result["morph_plan"]["transition"] == "push_up"

    fade = [{"t": i * 0.5, "energy": 0.05, "dx": 0.0, "dy": 0.0,
             "scale_delta": 0.0, "luma_delta": 0.06, "avg_color": [150, 40, 40]}
            for i in range(40)]
    result2 = analyze_video_telemetry("triet-hoc.mp4", 20.0, fade)
    assert result2["morph_plan"]["effect_signature"]["dominant_effect"] == "fade_smooth"
    assert result2["morph_plan"]["suggested_deck_id"] == "deck_morph_philosophy"


def test_festival_deck_morph_continuity(isolated_client: TestClient):
    """Bộ lễ hội cúng bến nước: 13 slide Morph, đối tượng !! liên tục từng cặp."""
    from backend.engine import deck_composer as dc
    from backend.preset_store import PresetStore

    store = PresetStore(
        default_bank_path=ROOT / "backend" / "presets" / "default_bank.json",
        user_bank_dir_override=ROOT / "backend" / "presets",
    )
    preset_map = {p["id"]: p for p in store.list_presets()}
    slides_names, transitions = [], []
    fake_ppt = MagicMock(); fake_win = MagicMock(); fake_pres = MagicMock()
    fake_pres.PageSetup.SlideWidth = 960.0; fake_pres.PageSetup.SlideHeight = 540.0
    fake_pres.Slides.Count = 1
    counter = {"n": 1}

    def add_slide(pos, layout):
        counter["n"] += 1
        s = MagicMock(); s.SlideIndex = counter["n"]
        s.TimeLine.MainSequence.Count = 0
        eff = MagicMock(); eff.Behaviors.Count = 1
        s.TimeLine.MainSequence.AddEffect.return_value = eff
        names = []
        slides_names.append(names); transitions.append(s.SlideShowTransition)

        def shape(t, x, y, w, h):
            m = MagicMock(Id=10)
            type(m).Name = property(lambda self: getattr(self, "_name", ""),
                                    lambda self, v: (setattr(self, "_name", v), names.append(v)))
            return m

        s.Shapes.AddShape.side_effect = shape
        s.Shapes.AddTextbox.side_effect = lambda o, x, y, w, h: shape(0, x, y, w, h)
        s.Shapes.AddPicture.side_effect = lambda *a: shape(13, a[3], a[4], a[5], a[6])
        return s

    fake_pres.Slides.Add.side_effect = add_slide
    fake_ppt.ActivePresentation = fake_pres
    fake_win.View.Slide.SlideIndex = 1
    with patch("backend.engine.deck_composer.get_active_powerpoint",
               return_value=(fake_ppt, fake_win)):
        dc.generate_deck_system(preset_map, "deck_festival_water_morph")
    assert len(slides_names) == 13
    assert all(tr.EntryEffect == 3954 for tr in transitions)
    morph_sets = [{n for n in names if n.startswith("!!")} for names in slides_names]
    for i in range(len(morph_sets) - 1):
        shared = morph_sets[i] & morph_sets[i + 1]
        assert len(shared) >= 2, f"slide {i+1}->{i+2}: {shared}"
    assert "!!tho_cam" in morph_sets[0] and "!!gongs" in morph_sets[0]
