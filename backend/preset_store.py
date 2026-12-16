from __future__ import annotations

import copy
import json
import os
import sys
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from backend.version import APP_VERSION, DEFAULT_UPDATE_MANIFEST_URL


SCHEMA_VERSION = "1.0.0"


def get_resource_base_dir() -> Path:
    """Trả về thư mục gốc tài nguyên (hỗ trợ cả dev lẫn PyInstaller --onedir/--onefile)."""
    if getattr(sys, "frozen", False):
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            return Path(meipass)
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def get_default_bank_path() -> Path:
    base = get_resource_base_dir()
    candidate = base / "backend" / "presets" / "default_bank.json"
    if candidate.exists():
        return candidate
    return Path(__file__).resolve().parent / "presets" / "default_bank.json"


def get_default_user_bank_dir() -> Path:
    return Path.home() / "Documents" / "PPTMotionBank"


def get_config_path() -> Path:
    appdata = os.environ.get("APPDATA")
    if appdata:
        return Path(appdata) / "PPTMotionBank" / "config.json"
    return get_default_user_bank_dir() / "config.json"


class PresetStore:
    """
    Quản lý ngân hàng hiệu ứng gồm 2 lớp:
    - Default Bank (read-only): backend/presets/default_bank.json
    - User Bank (read/write, đồng bộ nhiều máy): <user_bank_dir>/custom_presets.json
    """

    def __init__(
        self,
        default_bank_path: Optional[Path] = None,
        config_path: Optional[Path] = None,
        user_bank_dir_override: Optional[Path] = None,
    ) -> None:
        self._default_bank_path = default_bank_path or get_default_bank_path()
        self._config_path = config_path or get_config_path()
        self._user_bank_dir_override = user_bank_dir_override

        self._settings: Dict[str, Any] = {}
        self._default_presets: List[Dict[str, Any]] = []
        self._custom_presets: List[Dict[str, Any]] = []
        self._bank_name: str = "PPT Motion Bank"

        self.reload()

    def _load_settings(self) -> Dict[str, Any]:
        default_dir = str(self._user_bank_dir_override or get_default_user_bank_dir())
        settings: Dict[str, Any] = {
            "user_bank_dir": default_dir,
            "always_on_top": True,
            "update_manifest_url": DEFAULT_UPDATE_MANIFEST_URL,
            "auto_check_updates": True,
        }
        if self._user_bank_dir_override is not None:
            return settings

        if self._config_path.exists():
            try:
                data = json.loads(self._config_path.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    if data.get("user_bank_dir"):
                        settings["user_bank_dir"] = str(data["user_bank_dir"])
                    if "always_on_top" in data:
                        settings["always_on_top"] = bool(data["always_on_top"])
                    if data.get("update_manifest_url"):
                        settings["update_manifest_url"] = str(data["update_manifest_url"])
                    if "auto_check_updates" in data:
                        settings["auto_check_updates"] = bool(data["auto_check_updates"])
            except Exception:
                pass
        return settings

    def _save_settings(self) -> None:
        if self._user_bank_dir_override is not None:
            return
        self._config_path.parent.mkdir(parents=True, exist_ok=True)
        self._config_path.write_text(
            json.dumps(self._settings, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    @property
    def user_bank_dir(self) -> Path:
        return Path(self._settings.get("user_bank_dir", str(get_default_user_bank_dir())))

    @property
    def custom_bank_path(self) -> Path:
        return self.user_bank_dir / "custom_presets.json"

    def reload(self) -> Dict[str, Any]:
        self._settings = self._load_settings()

        # Nạp Default Bank (read-only)
        self._default_presets = []
        if self._default_bank_path.exists():
            raw = json.loads(self._default_bank_path.read_text(encoding="utf-8"))
            self._bank_name = raw.get("bank_name", "PPT Motion Bank")
            for item in raw.get("presets", []):
                preset = copy.deepcopy(item)
                preset["is_custom"] = False
                self._default_presets.append(preset)

        # Nạp User Bank
        self._custom_presets = []
        if self.custom_bank_path.exists():
            try:
                raw_custom = json.loads(self.custom_bank_path.read_text(encoding="utf-8"))
                items = (
                    raw_custom.get("presets", [])
                    if isinstance(raw_custom, dict)
                    else raw_custom
                )
                for item in items:
                    if isinstance(item, dict) and item.get("id"):
                        preset = copy.deepcopy(item)
                        preset["is_custom"] = True
                        self._custom_presets.append(preset)
            except Exception:
                self._custom_presets = []

        return {
            "default_count": len(self._default_presets),
            "custom_count": len(self._custom_presets),
            "total_count": len(self._default_presets) + len(self._custom_presets),
            "user_bank_path": str(self.custom_bank_path),
        }

    def _persist_custom_bank(self) -> None:
        self.user_bank_dir.mkdir(parents=True, exist_ok=True)
        payload = {
            "schema_version": SCHEMA_VERSION,
            "bank_name": "PPT Motion Bank - User Custom Bank",
            "presets": [
                {k: v for k, v in p.items() if k != "is_custom"}
                for p in self._custom_presets
            ],
        }
        self.custom_bank_path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def list_presets(self) -> List[Dict[str, Any]]:
        return copy.deepcopy(self._default_presets + self._custom_presets)

    def get_preset(self, preset_id: str) -> Optional[Dict[str, Any]]:
        for preset in self._custom_presets:
            if preset.get("id") == preset_id:
                return copy.deepcopy(preset)
        for preset in self._default_presets:
            if preset.get("id") == preset_id:
                return copy.deepcopy(preset)
        return None

    def _is_default_id(self, preset_id: str) -> bool:
        return any(p.get("id") == preset_id for p in self._default_presets)

    def create_preset(self, data: Dict[str, Any]) -> Dict[str, Any]:
        preset = copy.deepcopy(data)
        raw_id = str(preset.get("id") or "").strip()
        if not raw_id or self._is_default_id(raw_id) or any(
            p.get("id") == raw_id for p in self._custom_presets
        ):
            prefix = "custom"
            if preset.get("engine_type") == "morph":
                prefix = "custom_morph"
            elif preset.get("engine_type") == "bundle":
                prefix = "custom_bundle"
            raw_id = f"{prefix}_{uuid.uuid4().hex[:8]}"

        preset["id"] = raw_id
        preset.setdefault("name", "Hiệu ứng tùy chỉnh")
        preset.setdefault("category", "custom")
        preset.setdefault("engine_type", "animation")
        preset.setdefault("tags", ["custom"])
        preset.setdefault("description", "")
        preset.setdefault(
            "preview",
            {
                "initial": {"opacity": 0, "y": 14},
                "animate": {"opacity": 1, "y": 0},
                "transition": {"duration": 0.6, "ease": "easeOut"},
            },
        )
        preset.setdefault("editable_params", [])
        preset["is_custom"] = True

        self._custom_presets.append(preset)
        self._persist_custom_bank()
        return copy.deepcopy(preset)

    def update_preset(self, preset_id: str, updates: Dict[str, Any]) -> Dict[str, Any]:
        if self._is_default_id(preset_id):
            raise PermissionError(
                "Không thể sửa trực tiếp Preset mặc định. Hãy dùng chức năng 'Lưu thành Preset mới'."
            )

        for idx, existing in enumerate(self._custom_presets):
            if existing.get("id") == preset_id:
                merged = copy.deepcopy(existing)
                for key, val in updates.items():
                    if key not in ("id", "is_custom"):
                        merged[key] = copy.deepcopy(val)
                merged["is_custom"] = True
                self._custom_presets[idx] = merged
                self._persist_custom_bank()
                return copy.deepcopy(merged)

        raise KeyError(f"Không tìm thấy preset tùy chỉnh có mã '{preset_id}'.")

    def delete_preset(self, preset_id: str) -> None:
        if self._is_default_id(preset_id):
            raise PermissionError("Không thể xóa Preset mặc định của hệ thống.")

        before = len(self._custom_presets)
        self._custom_presets = [
            p for p in self._custom_presets if p.get("id") != preset_id
        ]
        if len(self._custom_presets) == before:
            raise KeyError(f"Không tìm thấy preset tùy chỉnh có mã '{preset_id}'.")
        self._persist_custom_bank()

    def export_presets(self, include_defaults: bool = False) -> Dict[str, Any]:
        items = self._default_presets + self._custom_presets if include_defaults else self._custom_presets
        return {
            "schema_version": SCHEMA_VERSION,
            "bank_name": "PPT Motion Bank Export",
            "presets": [{k: v for k, v in p.items() if k != "is_custom"} for p in items],
        }

    def import_presets(self, payload: Dict[str, Any]) -> Tuple[int, List[Dict[str, Any]]]:
        raw_list = payload.get("presets", []) if isinstance(payload, dict) else []
        if not isinstance(raw_list, list):
            raise ValueError("Tệp JSON nhập vào phải có trường 'presets' dạng mảng.")

        created: List[Dict[str, Any]] = []
        for item in raw_list:
            if not isinstance(item, dict) or not item.get("name"):
                continue
            saved = self.create_preset(item)
            created.append(saved)
        return len(created), created

    def get_settings(self) -> Dict[str, Any]:
        return {
            "user_bank_dir": str(self.user_bank_dir),
            "custom_bank_path": str(self.custom_bank_path),
            "default_bank_path": str(self._default_bank_path),
            "always_on_top": bool(self._settings.get("always_on_top", True)),
            "update_manifest_url": str(
                self._settings.get("update_manifest_url", DEFAULT_UPDATE_MANIFEST_URL)
            ),
            "auto_check_updates": bool(self._settings.get("auto_check_updates", True)),
            "app_version": APP_VERSION,
        }

    def update_settings(self, updates: Dict[str, Any]) -> Dict[str, Any]:
        if "user_bank_dir" in updates and updates["user_bank_dir"]:
            new_dir = Path(str(updates["user_bank_dir"]).strip()).expanduser()
            new_dir.mkdir(parents=True, exist_ok=True)
            self._settings["user_bank_dir"] = str(new_dir)
        if "always_on_top" in updates:
            self._settings["always_on_top"] = bool(updates["always_on_top"])
        if "update_manifest_url" in updates and updates["update_manifest_url"] is not None:
            self._settings["update_manifest_url"] = str(updates["update_manifest_url"]).strip()
        if "auto_check_updates" in updates:
            self._settings["auto_check_updates"] = bool(updates["auto_check_updates"])
        self._save_settings()
        self.reload()
        return self.get_settings()
