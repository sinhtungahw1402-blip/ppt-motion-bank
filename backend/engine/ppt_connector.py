from __future__ import annotations

from contextlib import contextmanager
from typing import Any, Dict, Iterator, List, Tuple

import pythoncom
import pywintypes
import win32com.client

PP_SELECTION_NONE = 0
PP_SELECTION_SLIDES = 1
PP_SELECTION_SHAPES = 2
PP_SELECTION_TEXT = 3

PP_VIEW_SLIDE = 1
PP_VIEW_NORMAL = 9

MSO_TRUE = -1

SHAPE_TYPE_NAMES: Dict[int, str] = {
    1: "AutoShape",
    6: "Group",
    7: "EmbeddedOLE",
    11: "LinkedPicture",
    13: "Picture",
    14: "Placeholder",
    17: "TextBox",
    19: "Table",
    3: "Chart",
    24: "SmartArt",
}


class PowerPointError(RuntimeError):
    """Lỗi nghiệp vụ COM có thông báo tiếng Việt thân thiện."""


@contextmanager
def com_session() -> Iterator[None]:
    """Đảm bảo khởi tạo & giải phóng COM an toàn cho mọi luồng FastAPI."""
    pythoncom.CoInitialize()
    try:
        yield
    finally:
        pythoncom.CoUninitialize()


def get_active_powerpoint() -> Tuple[Any, Any]:
    """
    Trả về (ppt_app, active_window) của phiên PowerPoint đang mở ở chế độ chỉnh sửa.
    Chặn an toàn khi chưa mở PowerPoint, chưa mở tệp .pptx hoặc đang trình chiếu.
    """
    try:
        ppt_app = win32com.client.GetActiveObject("PowerPoint.Application")
    except pywintypes.com_error as exc:
        raise PowerPointError(
            "Không tìm thấy Microsoft PowerPoint đang mở. Hãy mở một bài thuyết trình (.pptx) trước."
        ) from exc

    try:
        pres_count = int(ppt_app.Presentations.Count)
    except pywintypes.com_error as exc:
        raise PowerPointError(
            "Không thể truy cập danh sách bài thuyết trình PowerPoint. Hãy kiểm tra cửa sổ PowerPoint."
        ) from exc

    if pres_count == 0:
        raise PowerPointError("PowerPoint chưa mở tệp trình chiếu (.pptx) nào.")

    # Kiểm tra xem có đang ở chế độ trình chiếu (Slide Show View) không
    try:
        if int(ppt_app.SlideShowWindows.Count) > 0:
            try:
                active_win = ppt_app.ActiveWindow
                _ = active_win.Selection
            except pywintypes.com_error as exc:
                raise PowerPointError(
                    "PowerPoint đang ở chế độ trình chiếu (Slide Show). Hãy nhấn ESC để quay về chế độ chỉnh sửa."
                ) from exc
    except pywintypes.com_error:
        pass

    try:
        active_window = ppt_app.ActiveWindow
    except pywintypes.com_error as exc:
        raise PowerPointError(
            "Không thể thao tác khi PowerPoint đang ở chế độ trình chiếu hoặc chưa có cửa sổ hoạt động."
        ) from exc

    try:
        _ = active_window.View.Slide
    except pywintypes.com_error as exc:
        raise PowerPointError(
            "Không xác định được Slide hiện tại. Hãy chuyển sang chế độ Normal View và chọn 1 Slide."
        ) from exc

    return ppt_app, active_window


def extract_shape_info(shape: Any) -> Dict[str, Any]:
    """Trích xuất metadata an toàn từ một PowerPoint Shape."""
    shape_type_id = 0
    try:
        shape_type_id = int(shape.Type)
    except pywintypes.com_error:
        pass

    has_text = False
    text_preview = ""
    try:
        if shape.HasTextFrame == MSO_TRUE and shape.TextFrame.HasText == MSO_TRUE:
            has_text = True
            text_preview = str(shape.TextFrame.TextRange.Text or "").strip()[:60]
    except pywintypes.com_error:
        pass

    rotation = 0.0
    try:
        rotation = round(float(shape.Rotation), 2)
    except pywintypes.com_error:
        pass

    return {
        "id": int(shape.Id),
        "name": str(shape.Name),
        "type_id": shape_type_id,
        "type": SHAPE_TYPE_NAMES.get(shape_type_id, f"Shape({shape_type_id})"),
        "left": round(float(shape.Left), 2),
        "top": round(float(shape.Top), 2),
        "width": round(float(shape.Width), 2),
        "height": round(float(shape.Height), 2),
        "rotation": rotation,
        "has_text": has_text,
        "text_preview": text_preview,
    }


def get_selected_shapes(active_window: Any) -> List[Any]:
    """Lấy danh sách đối tượng Shape đang chọn (hỗ trợ cả chọn Shape lẫn bôi đen TextBox)."""
    try:
        selection = active_window.Selection
    except pywintypes.com_error as exc:
        raise PowerPointError(
            "Không đọc được vùng chọn trên Slide. Hãy kiểm tra PowerPoint có đang ở chế độ chỉnh sửa không."
        ) from exc

    if selection.Type not in (PP_SELECTION_SHAPES, PP_SELECTION_TEXT):
        raise PowerPointError(
            "Bạn chưa chọn đối tượng (Shape, Ảnh hoặc Ô chữ) nào trên Slide."
        )

    try:
        shape_range = selection.ShapeRange
        count = int(shape_range.Count)
    except pywintypes.com_error as exc:
        raise PowerPointError(
            "Không thể lấy danh sách đối tượng đang chọn trên Slide."
        ) from exc

    if count == 0:
        raise PowerPointError("Danh sách đối tượng đang chọn đang trống.")

    return [shape_range.Item(i) for i in range(1, count + 1)]


def get_ppt_status() -> Dict[str, Any]:
    """Kiểm tra trạng thái kết nối PowerPoint phục vụ polling GET /api/status."""
    with com_session():
        try:
            ppt_app, active_window = get_active_powerpoint()
            pres = ppt_app.ActivePresentation
            slide = active_window.View.Slide

            selected_shapes: List[Dict[str, Any]] = []
            try:
                selection = active_window.Selection
                if selection.Type in (PP_SELECTION_SHAPES, PP_SELECTION_TEXT):
                    shape_range = selection.ShapeRange
                    for i in range(1, int(shape_range.Count) + 1):
                        selected_shapes.append(extract_shape_info(shape_range.Item(i)))
            except pywintypes.com_error:
                selected_shapes = []

            return {
                "connected": True,
                "presentation_name": str(pres.Name),
                "slide_index": int(slide.SlideIndex),
                "slide_count": int(pres.Slides.Count),
                "slide_width": round(float(pres.PageSetup.SlideWidth), 2),
                "slide_height": round(float(pres.PageSetup.SlideHeight), 2),
                "selected_count": len(selected_shapes),
                "selected_shapes": selected_shapes,
                "error": None,
            }
        except PowerPointError as exc:
            return {
                "connected": False,
                "presentation_name": None,
                "slide_index": None,
                "slide_count": 0,
                "slide_width": 960.0,
                "slide_height": 540.0,
                "selected_count": 0,
                "selected_shapes": [],
                "error": str(exc),
            }
        except pywintypes.com_error as exc:
            return {
                "connected": False,
                "presentation_name": None,
                "slide_index": None,
                "slide_count": 0,
                "slide_width": 960.0,
                "slide_height": 540.0,
                "selected_count": 0,
                "selected_shapes": [],
                "error": f"Lỗi giao tiếp COM với PowerPoint: {exc}",
            }
