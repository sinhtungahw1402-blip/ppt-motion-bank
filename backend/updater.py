from __future__ import annotations

import hashlib
import json
import os
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any, Dict, Optional, Tuple

from backend.version import APP_VERSION, DEFAULT_UPDATE_MANIFEST_URL


def parse_version(version_str: str) -> Tuple[int, ...]:
    """Chuyển chuỗi phiên bản kiểu 'v1.2.3' hoặc '1.2.3' thành tuple (1, 2, 3) để so sánh."""
    cleaned = str(version_str or "0.0.0").strip().lstrip("vV")
    parts = []
    for token in cleaned.split("."):
        digits = "".join(ch for ch in token if ch.isdigit())
        parts.append(int(digits) if digits else 0)
    while len(parts) < 3:
        parts.append(0)
    return tuple(parts)


def is_newer_version(remote_version: str, current_version: str = APP_VERSION) -> bool:
    return parse_version(remote_version) > parse_version(current_version)


def _normalize_manifest(raw: Dict[str, Any]) -> Dict[str, Any]:
    """
    Hỗ trợ cả 2 định dạng phản hồi:
    1) Tệp manifest latest.json chuẩn: {version, download_url, changelog, sha256, published_at}
    2) GitHub Releases API (/releases/latest): {tag_name, body, assets: [{name, browser_download_url}], published_at}
    """
    if "tag_name" in raw and "version" not in raw:
        version = str(raw.get("tag_name", "")).lstrip("vV")
        assets = raw.get("assets", []) or []
        expected_name = f"pptmotionbank_setup_{version}.exe"
        selected = None
        for asset in assets:
            if str(asset.get("name", "")).lower() == expected_name:
                selected = asset
                break
        if selected is None:
            for asset in assets:
                name = str(asset.get("name", "")).lower()
                if name.endswith(".exe") and ("setup" in name or "motionbank" in name):
                    selected = asset
                    break
        download_url = ""
        sha256 = None
        if selected is not None:
            download_url = str(selected.get("browser_download_url", ""))
            digest = str(selected.get("digest", "") or "").strip().lower()
            if digest.startswith("sha256:"):
                candidate = digest.removeprefix("sha256:")
                if len(candidate) == 64 and all(
                    ch in "0123456789abcdef" for ch in candidate
                ):
                    sha256 = candidate
        return {
            "version": version,
            "changelog": str(raw.get("body", "") or ""),
            "download_url": download_url,
            "sha256": sha256,
            "published_at": str(raw.get("published_at", "") or ""),
            "release_page": str(raw.get("html_url", "") or ""),
        }

    return {
        "version": str(raw.get("version", "")).lstrip("vV"),
        "changelog": str(raw.get("changelog", "") or ""),
        "download_url": str(raw.get("download_url", "") or ""),
        "sha256": raw.get("sha256"),
        "published_at": str(raw.get("published_at", "") or ""),
        "release_page": str(raw.get("release_page", "") or ""),
    }


def check_for_updates(
    manifest_url: Optional[str] = None,
    timeout: float = 6.0,
) -> Dict[str, Any]:
    """
    Kiểm tra bản cập nhật mới qua mạng (từ latest.json hoặc GitHub Releases API).
    Không bao giờ gây crash khi máy không có kết nối Internet.
    """
    url = (manifest_url or "").strip() or DEFAULT_UPDATE_MANIFEST_URL
    # Di trú cấu hình cũ: URL GitHub API hay bị rate limit trên IP dùng chung
    if "api.github.com" in url and url.rstrip("/").endswith("/releases/latest"):
        url = DEFAULT_UPDATE_MANIFEST_URL
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": f"PPTMotionBank/{APP_VERSION}",
            "Accept": "application/json",
        },
    )

    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw_bytes = resp.read()
            raw_json = json.loads(raw_bytes.decode("utf-8"))
    except urllib.error.URLError as exc:
        return {
            "status": "offline",
            "current_version": APP_VERSION,
            "update_available": False,
            "manifest_url": url,
            "message": f"Không thể kết nối máy chủ cập nhật (kiểm tra kết nối mạng hoặc URL manifest): {exc.reason}",
        }
    except Exception as exc:
        return {
            "status": "error",
            "current_version": APP_VERSION,
            "update_available": False,
            "manifest_url": url,
            "message": f"Không đọc được thông tin phiên bản mới: {exc}",
        }

    info = _normalize_manifest(raw_json)
    remote_ver = info.get("version") or APP_VERSION
    has_update = is_newer_version(remote_ver, APP_VERSION)

    return {
        "status": "ok",
        "current_version": APP_VERSION,
        "latest_version": remote_ver,
        "update_available": has_update,
        "changelog": info.get("changelog", ""),
        "download_url": info.get("download_url", ""),
        "sha256": info.get("sha256"),
        "published_at": info.get("published_at", ""),
        "release_page": info.get("release_page", ""),
        "manifest_url": url,
        "message": (
            f"Đã có phiên bản mới v{remote_ver} (hiện tại v{APP_VERSION})!"
            if has_update
            else f"Bạn đang sử dụng phiên bản mới nhất (v{APP_VERSION})."
        ),
    }


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest().lower()


def download_and_launch_update(
    download_url: str,
    expected_sha256: Optional[str] = None,
    silent: bool = True,
    launch_installer: bool = True,
) -> Dict[str, Any]:
    """
    Tải tệp cài đặt bản mới (.exe) về thư mục tạm, kiểm tra SHA-256 (nếu có),
    và khởi chạy bộ cài tự động nâng cấp ứng dụng + Add-in PowerPoint.
    """
    url = (download_url or "").strip()
    if not url or not (url.startswith("http://") or url.startswith("https://")):
        raise ValueError("Đường dẫn tải bản cập nhật (download_url) không hợp lệ.")

    update_dir = Path(tempfile.gettempdir()) / "PPTMotionBank_Update"
    update_dir.mkdir(parents=True, exist_ok=True)

    filename = url.split("?")[0].rstrip("/").rsplit("/", 1)[-1] or "PPTMotionBank_Update_Setup.exe"
    if not filename.lower().endswith(".exe"):
        filename += ".exe"
    installer_path = update_dir / filename

    req = urllib.request.Request(
        url,
        headers={"User-Agent": f"PPTMotionBank/{APP_VERSION}"},
    )
    with urllib.request.urlopen(req, timeout=60.0) as resp, installer_path.open("wb") as out:
        while True:
            chunk = resp.read(65536)
            if not chunk:
                break
            out.write(chunk)

    actual_hash = _sha256_file(installer_path)
    if expected_sha256 and actual_hash != expected_sha256.strip().lower():
        installer_path.unlink(missing_ok=True)
        raise ValueError(
            "Mã kiểm tra toàn vẹn SHA-256 của tệp cập nhật không khớp. Đã hủy cài đặt để đảm bảo an toàn."
        )

    launched = False
    if launch_installer:
        args = [str(installer_path)]
        if silent:
            args.extend(["/SILENT", "/CLOSEAPPLICATIONS", "/RESTARTAPPLICATIONS"])
        subprocess.Popen(
            args,
            creationflags=getattr(subprocess, "DETACHED_PROCESS", 0)
            | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0),
        )
        launched = True

    return {
        "status": "ok",
        "installer_path": str(installer_path),
        "sha256": actual_hash,
        "launched": launched,
        "message": (
            "Đã tải xong bản cập nhật và đang khởi chạy trình cài đặt nâng cấp tự động!"
            if launched
            else "Đã tải xong tệp cập nhật."
        ),
    }
