# -*- mode: python ; coding: utf-8 -*-
import re
from pathlib import Path

installer_dir = Path(SPECPATH).resolve()
project_root = installer_dir.parent
payload_dir = installer_dir / "payload"

ver_text = (project_root / "backend" / "version.py").read_text(encoding="utf-8")
m = re.search(r'APP_VERSION\s*=\s*"([^"]+)"', ver_text)
app_version = m.group(1) if m else "1.0.1"

datas = [
    (str(payload_dir / "MotionBank.zip"), "payload"),
    (str(project_root / "backend" / "version.py"), "payload"),
]
ppam_file = payload_dir / "MotionBank.ppam"
if ppam_file.exists():
    datas.append((str(ppam_file), "payload"))

a = Analysis(
    [str(installer_dir / "setup_wizard.py")],
    pathex=[str(installer_dir)],
    binaries=[],
    datas=datas,
    hiddenimports=["tkinter", "tkinter.ttk", "tkinter.messagebox"],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["pytest", "fastapi", "uvicorn", "webview"],
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name=f"PPTMotionBank_Setup_{app_version}",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
)
