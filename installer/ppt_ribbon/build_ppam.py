"""
Tự động tạo tệp Add-in PowerPoint `MotionBank.ppam` bằng PowerPoint COM + `inject_ribbon.py`.
Yêu cầu PowerPoint cho phép "Trust access to the VBA project object model" trong Trust Center.
"""
from __future__ import annotations

import sys
from pathlib import Path

import pythoncom
import pywintypes
import win32com.client

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from inject_ribbon import inject_custom_ui

PP_SAVE_AS_OPENXML_ADDIN = 30


def build_ppam() -> Path:
    bas_path = SCRIPT_DIR / "MotionBankLauncher.bas"
    xml_path = SCRIPT_DIR / "customUI14.xml"
    raw_ppam = SCRIPT_DIR / "MotionBank_raw.ppam"
    out_ppam = SCRIPT_DIR / "MotionBank.ppam"

    if not bas_path.exists():
        raise FileNotFoundError(f"Không tìm thấy {bas_path}")
    if not xml_path.exists():
        raise FileNotFoundError(f"Không tìm thấy {xml_path}")

    pythoncom.CoInitialize()
    ppt = None
    pres = None
    try:
        ppt = win32com.client.DispatchEx("PowerPoint.Application")
        pres = ppt.Presentations.Add(WithWindow=0)
        try:
            pres.VBProject.VBComponents.Import(str(bas_path))
        except pywintypes.com_error as exc:
            raise RuntimeError(
                "PowerPoint đang chặn truy cập VBA Project (Trust Center). "
                "Vui lòng bật 'Trust access to the VBA project object model' trong PowerPoint -> File -> Options -> Trust Center -> Macro Settings, "
                "hoặc làm theo hướng dẫn thủ công 2 phút trong BUILD_PPAM_GUIDE.md."
            ) from exc

        if raw_ppam.exists():
            raw_ppam.unlink()
        pres.SaveAs(str(raw_ppam), PP_SAVE_AS_OPENXML_ADDIN)
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if ppt is not None:
            try:
                ppt.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    inject_custom_ui(raw_ppam, out_ppam, xml_path)
    return out_ppam


if __name__ == "__main__":
    try:
        result = build_ppam()
        print(f"SUCCESS: {result}")
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)
