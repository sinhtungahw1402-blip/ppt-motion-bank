from __future__ import annotations

import argparse
import ctypes
import socket
import sys
import threading
import time
import urllib.request
from pathlib import Path
from typing import Optional

import uvicorn
import webview

# Đảm bảo import được package backend khi chạy trực tiếp hoặc qua PyInstaller
ROOT_DIR = Path(__file__).resolve().parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from backend.main import app, register_window_callbacks, store

APP_TITLE = "PPT Motion Bank"
HOST = "127.0.0.1"
PORT = 8765
SW_RESTORE = 9


def _is_port_open(host: str, port: int, timeout: float = 0.25) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.settimeout(timeout)
        return sock.connect_ex((host, port)) == 0


def _focus_existing_window_win32(title: str = APP_TITLE) -> bool:
    """Tìm cửa sổ 'PPT Motion Bank' đang chạy bằng Win32 API và đưa lên phía trước."""
    try:
        user32 = ctypes.windll.user32
        hwnd = user32.FindWindowW(None, title)
        if hwnd:
            if user32.IsIconic(hwnd):
                user32.ShowWindow(hwnd, SW_RESTORE)
            user32.SetForegroundWindow(hwnd)
            return True
    except Exception:
        pass
    return False


def _notify_existing_instance() -> None:
    """Gửi tín hiệu focus tới instance cũ đang nghe trên cổng 8765 rồi gọi Win32 focus."""
    try:
        req = urllib.request.Request(
            f"http://{HOST}:{PORT}/api/window/focus",
            method="POST",
            data=b"{}",
            headers={"Content-Type": "application/json"},
        )
        urllib.request.urlopen(req, timeout=1.0).read()
    except Exception:
        pass
    _focus_existing_window_win32(APP_TITLE)


def _start_backend_server() -> uvicorn.Server:
    config = uvicorn.Config(
        app=app,
        host=HOST,
        port=PORT,
        log_level="warning",
        access_log=False,
    )
    server = uvicorn.Server(config)
    thread = threading.Thread(target=server.run, daemon=True)
    thread.start()

    # Chờ server sẵn sàng (tối đa 8 giây)
    deadline = time.time() + 8.0
    while time.time() < deadline:
        if _is_port_open(HOST, PORT):
            break
        time.sleep(0.1)
    return server


def main() -> int:
    parser = argparse.ArgumentParser(description="PPT Motion Bank Desktop Sidebar")
    parser.add_argument(
        "--dev",
        action="store_true",
        help="Chạy chế độ phát triển, trỏ giao diện tới Vite dev server (http://127.0.0.1:5173)",
    )
    args = parser.parse_args()

    # Single Instance Guard: nếu cổng 8765 đã có ứng dụng chạy -> focus cửa sổ cũ và thoát
    if _is_port_open(HOST, PORT):
        _notify_existing_instance()
        return 0

    server = _start_backend_server()
    target_url = "http://127.0.0.1:5173" if args.dev else f"http://{HOST}:{PORT}"

    settings = store.get_settings()
    always_on_top = bool(settings.get("always_on_top", True))

    window_holder: dict[str, Optional[webview.Window]] = {"win": None}

    def on_focus() -> None:
        win = window_holder["win"]
        if win is not None:
            try:
                win.restore()
            except Exception:
                pass
        _focus_existing_window_win32(APP_TITLE)

    def on_topmost(enabled: bool) -> None:
        win = window_holder["win"]
        if win is not None:
            try:
                win.on_top = bool(enabled)
            except Exception:
                pass

    register_window_callbacks(on_focus=on_focus, on_topmost=on_topmost)

    win = webview.create_window(
        title=APP_TITLE,
        url=target_url,
        width=390,
        height=780,
        min_size=(360, 580),
        resizable=True,
        on_top=always_on_top,
        background_color="#090d16",
    )
    window_holder["win"] = win

    try:
        webview.start(debug=args.dev)
    finally:
        server.should_exit = True

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
