# -*- mode: python ; coding: utf-8 -*-
from pathlib import Path

installer_dir = Path(SPECPATH).resolve()
payload_dir = installer_dir / "payload"

datas = [
    (str(payload_dir / "MotionBank.zip"), "payload"),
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
    name="PPTMotionBank_Setup_1.0.0",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
)
