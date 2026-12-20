r"""
Trình cài đặt 1 tệp duy nhất (Standalone Windows Setup Wizard) cho PPT Motion Bank.
- Không yêu cầu quyền Administrator (cài vào %LOCALAPPDATA%\PPTMotionBank).
- Tự động đóng MotionBank.exe cũ (hỗ trợ nâng cấp trực tuyến /SILENT).
- Tự động cài đặt Add-in `MotionBank.ppam` vào PowerPoint và bật Registry AutoLoad.
- Tự tạo lối tắt Start Menu, Desktop và mục Gỡ cài đặt trong Windows Apps & Features.
"""
from __future__ import annotations

import hashlib
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import winreg
import zipfile
from pathlib import Path
from typing import Callable, Optional

APP_NAME = "PPT Motion Bank"
APP_PUBLISHER = "PPT Motion Bank Studio"
EXE_NAME = "MotionBank.exe"

INSTALL_DIR = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "PPTMotionBank"
ADDINS_DIR = Path(os.environ.get("APPDATA", str(Path.home()))) / "Microsoft" / "AddIns"
PPT_ADDIN_REG_KEY = r"Software\Microsoft\Office\16.0\PowerPoint\AddIns\MotionBank"
UNINSTALL_REG_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\PPTMotionBank"


def get_payload_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent)) / "payload"
    return Path(__file__).resolve().parent / "payload"


def _load_app_version() -> str:
    """Đọc phiên bản từ backend/version.py (nguồn duy nhất), kể cả khi đã đóng gói."""
    candidates = [
        get_payload_dir() / "version.py",
        Path(__file__).resolve().parent.parent / "backend" / "version.py",
    ]
    for candidate in candidates:
        try:
            match = re.search(
                r'APP_VERSION\s*=\s*"([^"]+)"',
                candidate.read_text(encoding="utf-8"),
            )
        except OSError:
            continue
        if match:
            return match.group(1)
    return "0.0.0"


APP_VERSION = _load_app_version()


def _stop_running_app() -> None:
    try:
        subprocess.run(
            ["taskkill", "/F", "/IM", EXE_NAME],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            check=False,
        )
        time.sleep(0.5)
    except Exception:
        pass


def _create_shortcut(target_exe: Path, shortcut_path: Path, description: str) -> None:
    shortcut_path.parent.mkdir(parents=True, exist_ok=True)
    ps_script = (
        f'$ws = New-Object -ComObject WScript.Shell; '
        f'$s = $ws.CreateShortcut("{shortcut_path}"); '
        f'$s.TargetPath = "{target_exe}"; '
        f'$s.WorkingDirectory = "{target_exe.parent}"; '
        f'$s.Description = "{description}"; '
        f'$s.Save()'
    )
    subprocess.run(
        ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps_script],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        check=False,
    )


def _write_uninstaller(install_dir: Path) -> Path:
    uninst_bat = install_dir / "Uninstall_MotionBank.bat"
    uninst_bat.write_text(
        "@echo off\n"
        "title Go cai dat PPT Motion Bank\n"
        f'taskkill /F /IM {EXE_NAME} >nul 2>&1\n'
        f'reg delete "HKCU\\{PPT_ADDIN_REG_KEY}" /f >nul 2>&1\n'
        f'reg delete "HKCU\\{UNINSTALL_REG_KEY}" /f >nul 2>&1\n'
        'del /F /Q "%APPDATA%\\Microsoft\\AddIns\\MotionBank.ppam" >nul 2>&1\n'
        'del /F /Q "%USERPROFILE%\\Desktop\\PPT Motion Bank.lnk" >nul 2>&1\n'
        'rmdir /S /Q "%APPDATA%\\Microsoft\\Windows\\Start Menu\\Programs\\PPT Motion Bank" >nul 2>&1\n'
        'echo Da go cai dat PPT Motion Bank thanh cong!\n'
        'start "" /b cmd /c "timeout /t 2 /nobreak >nul & rmdir /S /Q ""%~dp0"""\n',
        encoding="utf-8",
    )
    return uninst_bat


def _register_uninstall_entry(install_dir: Path, uninst_bat: Path) -> None:
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, UNINSTALL_REG_KEY) as key:
        winreg.SetValueEx(key, "DisplayName", 0, winreg.REG_SZ, APP_NAME)
        winreg.SetValueEx(key, "DisplayVersion", 0, winreg.REG_SZ, APP_VERSION)
        winreg.SetValueEx(key, "Publisher", 0, winreg.REG_SZ, APP_PUBLISHER)
        winreg.SetValueEx(key, "InstallLocation", 0, winreg.REG_SZ, str(install_dir))
        winreg.SetValueEx(key, "DisplayIcon", 0, winreg.REG_SZ, str(install_dir / EXE_NAME))
        winreg.SetValueEx(key, "UninstallString", 0, winreg.REG_SZ, f'"{uninst_bat}"')
        winreg.SetValueEx(key, "NoModify", 0, winreg.REG_DWORD, 1)
        winreg.SetValueEx(key, "NoRepair", 0, winreg.REG_DWORD, 1)


def _install_powerpoint_addin(payload_dir: Path, log: Callable[[str], None]) -> bool:
    ppam_src = payload_dir / "MotionBank.ppam"
    if not ppam_src.exists():
        log("Lưu ý: Gói cài đặt chưa kèm MotionBank.ppam (có thể chạy trực tiếp MotionBank.exe song song PowerPoint).")
        return False

    ADDINS_DIR.mkdir(parents=True, exist_ok=True)
    ppam_dst = ADDINS_DIR / "MotionBank.ppam"

    def _same_file(a: Path, b: Path) -> bool:
        try:
            return (
                a.exists() and b.exists()
                and hashlib.sha256(a.read_bytes()).hexdigest()
                == hashlib.sha256(b.read_bytes()).hexdigest()
            )
        except OSError:
            return False

    if _same_file(ppam_src, ppam_dst):
        log("Add-in PowerPoint đã là bản mới nhất, bỏ qua sao chép.")
    else:
        try:
            shutil.copy2(ppam_src, ppam_dst)
        except PermissionError:
            # PowerPoint đang mở và khóa file .ppam cũ (WinError 32):
            # cài bản mới dưới tên theo phiên bản và trỏ Registry sang đó,
            # không làm hỏng toàn bộ quá trình cài đặt/cập nhật.
            ppam_dst = ADDINS_DIR / f"MotionBank_v{APP_VERSION}.ppam"
            if not _same_file(ppam_src, ppam_dst):
                shutil.copy2(ppam_src, ppam_dst)
            log(
                "PowerPoint đang mở nên file Add-in cũ bị khóa; "
                f"đã cài Add-in mới tại {ppam_dst.name}. "
                "Đóng và mở lại PowerPoint để dùng nút Motion Bank bản mới."
            )

    # Kích hoạt tự động nạp Add-in trong PowerPoint (Office 2016/2019/2021/2024/Microsoft 365)
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, PPT_ADDIN_REG_KEY) as key:
        winreg.SetValueEx(key, "Path", 0, winreg.REG_SZ, str(ppam_dst))
        winreg.SetValueEx(key, "AutoLoad", 0, winreg.REG_DWORD, 1)

    log("Đã tích hợp tự động nút 'Motion Bank' vào PowerPoint (tab Home & Animations)!")
    return True


def perform_install(
    install_ppt_addin: bool = True,
    create_desktop_icon: bool = True,
    launch_after: bool = True,
    on_progress: Optional[Callable[[int, str], None]] = None,
) -> bool:
    def report(pct: int, msg: str) -> None:
        if on_progress:
            on_progress(pct, msg)

    payload_dir = get_payload_dir()
    archive_path = payload_dir / "MotionBank.zip"
    if not archive_path.exists():
        raise FileNotFoundError(f"Không tìm thấy dữ liệu ứng dụng: {archive_path}")

    report(10, "Đang dừng phiên bản cũ (nếu đang chạy)...")
    _stop_running_app()

    report(25, f"Đang giải nén ứng dụng vào {INSTALL_DIR}...")
    INSTALL_DIR.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(archive_path, "r") as zf:
        for member in zf.infolist():
            target = INSTALL_DIR / member.filename
            try:
                zf.extract(member, INSTALL_DIR)
            except PermissionError:
                # File cũ đang bị khóa: đổi tên sang .old rồi giải nén lại
                try:
                    target.rename(target.with_suffix(target.suffix + ".old"))
                except OSError:
                    pass
                zf.extract(member, INSTALL_DIR)

    exe_path = INSTALL_DIR / EXE_NAME
    if not exe_path.exists():
        raise FileNotFoundError(f"Giải nén thất bại: không thấy {exe_path}")

    if install_ppt_addin:
        report(65, "Đang tích hợp Add-in vào Microsoft PowerPoint...")
        try:
            _install_powerpoint_addin(payload_dir, lambda m: report(72, m))
        except Exception as exc:
            report(72, f"Lưu ý: chưa tích hợp được Add-in PowerPoint ({exc}). "
                       "Hãy đóng PowerPoint rồi chạy lại bộ cài để bổ sung.")

    report(82, "Đang tạo lối tắt Start Menu & Desktop...")
    start_menu_dir = (
        Path(os.environ.get("APPDATA", str(Path.home())))
        / "Microsoft"
        / "Windows"
        / "Start Menu"
        / "Programs"
        / APP_NAME
    )
    _create_shortcut(exe_path, start_menu_dir / f"{APP_NAME}.lnk", f"Mở {APP_NAME}")
    if create_desktop_icon:
        desktop_lnk = Path.home() / "Desktop" / f"{APP_NAME}.lnk"
        _create_shortcut(exe_path, desktop_lnk, f"Mở {APP_NAME}")

    report(92, "Đang đăng ký thông tin gỡ cài đặt...")
    uninst_bat = _write_uninstaller(INSTALL_DIR)
    _register_uninstall_entry(INSTALL_DIR, uninst_bat)

    report(100, f"Cài đặt hoàn tất {APP_NAME} v{APP_VERSION}!")

    if launch_after:
        subprocess.Popen(
            [str(exe_path)],
            cwd=str(INSTALL_DIR),
            creationflags=getattr(subprocess, "DETACHED_PROCESS", 0)
            | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0),
        )
    return True


def run_gui() -> int:
    import tkinter as tk
    from tkinter import messagebox, ttk

    root = tk.Tk()
    root.title(f"Cài đặt {APP_NAME} v{APP_VERSION}")
    root.geometry("460x340")
    root.resizable(False, False)
    root.configure(bg="#0f172a")

    style = ttk.Style()
    try:
        style.theme_use("clam")
    except Exception:
        pass
    style.configure("TProgressbar", troughcolor="#1e293b", background="#38bdf8", thickness=10)

    tk.Label(
        root,
        text=f"{APP_NAME} v{APP_VERSION}",
        font=("Segoe UI", 16, "bold"),
        fg="#f8fafc",
        bg="#0f172a",
    ).pack(anchor="w", padx=22, pady=(18, 2))

    tk.Label(
        root,
        text="Ngân hàng hiệu ứng Animation & Morph chuyên nghiệp cho PowerPoint",
        font=("Segoe UI", 9),
        fg="#94a3b8",
        bg="#0f172a",
    ).pack(anchor="w", padx=22, pady=(0, 12))

    info_frame = tk.Frame(root, bg="#1e293b", padx=12, pady=10)
    info_frame.pack(fill="x", padx=22, pady=(0, 10))
    tk.Label(
        info_frame,
        text=f"Thư mục cài đặt: {INSTALL_DIR}",
        font=("Segoe UI", 8),
        fg="#cbd5e1",
        bg="#1e293b",
        anchor="w",
    ).pack(fill="x")

    var_addin = tk.BooleanVar(value=True)
    var_desktop = tk.BooleanVar(value=True)
    var_launch = tk.BooleanVar(value=True)

    for text, var in (
        ("Tự động tích hợp nút 'Motion Bank' vào PowerPoint (Home & Animations)", var_addin),
        ("Tạo biểu tượng trên màn hình Desktop", var_desktop),
        ("Khởi chạy PPT Motion Bank ngay sau khi cài đặt", var_launch),
    ):
        tk.Checkbutton(
            root,
            text=text,
            variable=var,
            font=("Segoe UI", 9),
            fg="#e2e8f0",
            bg="#0f172a",
            activebackground="#0f172a",
            activeforeground="#ffffff",
            selectcolor="#1e293b",
        ).pack(anchor="w", padx=22, pady=2)

    status_var = tk.StringVar(value="Sẵn sàng cài đặt (không yêu cầu quyền Administrator).")
    tk.Label(
        root,
        textvariable=status_var,
        font=("Segoe UI", 9),
        fg="#38bdf8",
        bg="#0f172a",
        wraplength=415,
        justify="left",
    ).pack(anchor="w", padx=22, pady=(12, 4))

    progress = ttk.Progressbar(root, mode="determinate", maximum=100)
    progress.pack(fill="x", padx=22, pady=(0, 14))

    btn_frame = tk.Frame(root, bg="#0f172a")
    btn_frame.pack(fill="x", padx=22)

    install_btn = tk.Button(
        btn_frame,
        text="Cài đặt ngay",
        font=("Segoe UI", 10, "bold"),
        fg="#0f172a",
        bg="#38bdf8",
        activebackground="#7dd3fc",
        relief="flat",
        padx=18,
        pady=7,
        cursor="hand2",
    )
    install_btn.pack(side="right")

    cancel_btn = tk.Button(
        btn_frame,
        text="Đóng",
        font=("Segoe UI", 9),
        fg="#cbd5e1",
        bg="#1e293b",
        activebackground="#334155",
        relief="flat",
        padx=14,
        pady=7,
        command=root.destroy,
    )
    cancel_btn.pack(side="right", padx=(0, 8))

    def start_install() -> None:
        install_btn.config(state="disabled", text="Đang cài đặt...")
        cancel_btn.config(state="disabled")

        def worker() -> None:
            try:
                perform_install(
                    install_ppt_addin=var_addin.get(),
                    create_desktop_icon=var_desktop.get(),
                    launch_after=var_launch.get(),
                    on_progress=lambda p, m: root.after(
                        0, lambda: (progress.configure(value=p), status_var.set(m))
                    ),
                )
                root.after(
                    0,
                    lambda: (
                        messagebox.showinfo(
                            APP_NAME,
                            f"Đã cài đặt thành công {APP_NAME} v{APP_VERSION}!\n\n"
                            "Hãy mở (hoặc khởi động lại) Microsoft PowerPoint để sử dụng nút Motion Bank.",
                        ),
                        root.destroy(),
                    ),
                )
            except Exception as exc:
                root.after(
                    0,
                    lambda: (
                        messagebox.showerror("Lỗi cài đặt", str(exc)),
                        install_btn.config(state="normal", text="Thử lại"),
                        cancel_btn.config(state="normal"),
                    ),
                )

        threading.Thread(target=worker, daemon=True).start()

    install_btn.config(command=start_install)
    root.mainloop()
    return 0


def main() -> int:
    args_upper = {a.upper() for a in sys.argv[1:]}
    if "/SILENT" in args_upper or "/VERYSILENT" in args_upper or "--SILENT" in args_upper:
        restart = "/RESTARTAPPLICATIONS" in args_upper or "--RESTART" in args_upper
        perform_install(
            install_ppt_addin=True,
            create_desktop_icon=True,
            launch_after=restart,
        )
        return 0
    return run_gui()


if __name__ == "__main__":
    raise SystemExit(main())
