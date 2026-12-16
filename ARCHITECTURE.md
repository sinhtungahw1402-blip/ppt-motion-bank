# Kiến trúc kỹ thuật bắt buộc — PPT Motion Bank

## 1. Kiến trúc hệ thống (Local Bridge — KHÔNG dùng thuần Office.js)
Office.js hiện chưa hỗ trợ đầy đủ API điều khiển sâu Animation Timeline, Custom Motion Path và Morph Transition. Toàn bộ dự án bắt buộc dùng kiến trúc **Local Bridge** trên Windows:

- **Backend COM Engine:** Python 3.10+, FastAPI chạy cục bộ tại `http://127.0.0.1:8765`, điều khiển PowerPoint đang mở qua `pywin32` (`win32com.client.GetActiveObject("PowerPoint.Application")`).
- **Frontend trực quan:** React + Vite + Tailwind CSS + Framer Motion (tối ưu dạng Sidebar rộng 360px–420px).
- **Cửa sổ tích hợp:** `pywebview` tạo cửa sổ tiêu đề chính xác là `"PPT Motion Bank"` (để VBA `FindWindowW` nhận diện và focus lại nếu đang chạy), hỗ trợ chế độ **Always on Top** bám cạnh PowerPoint.
- **Tích hợp Ribbon PowerPoint:** Tệp `MotionBank.ppam` (tạo từ `installer/ppt_ribbon/`) gắn nút **Motion Bank** lên tab **Home** và **Animations**.

## 2. Quy tắc bắt buộc với PowerPoint COM Automation
1. **An toàn đa luồng:** Mọi hàm COM gọi từ FastAPI phải bọc `pythoncom.CoInitialize()` và `pythoncom.CoUninitialize()` trong khối `try...finally`.
2. **Hoàn tác 1 bước (`Ctrl+Z`):** Trước mọi thao tác Apply Animation hoặc Apply Morph, phải gọi `ppt_app.StartNewUndoEntry()`.
3. **Morph Transition:**
   - Dùng mã `EntryEffect`: `3954` (Object), `3955` (Word), `3956` (Character).
   - Tự động gắn tiền tố `!!` vào thuộc tính `.Name` của Shape được chọn trước khi gọi `Slide.Duplicate()`.
   - Bảo toàn `LockAspectRatio` khi thay đổi kích thước ảnh/nhóm trừ khi preset cho phép kéo giãn.
4. **Xử lý lỗi an toàn:** Không để crash server khi người dùng chưa mở PowerPoint, chưa mở `.pptx`, chưa chọn Shape nào hoặc đang ở chế độ trình chiếu (Slide Show View) — luôn trả lỗi HTTP 400 kèm thông báo tiếng Việt dễ hiểu.

## 3. Lưu trữ Ngân hàng hiệu ứng & Đồng bộ nhiều máy
- **Ngân hàng mặc định (Read-only):** `backend/presets/default_bank.json` (đã cung cấp sẵn 15 preset theo `schema_version: "1.0.0"`).
- **Ngân hàng tùy chỉnh (User Bank):** Lưu tách biệt tại `%USERPROFILE%\Documents\PPTMotionBank\custom_presets.json`.
- **Cài đặt đồng bộ nhiều máy:** Cho phép người dùng đổi đường dẫn thư mục User Bank sang thư mục **OneDrive / Google Drive / mạng LAN** trong mục Cài đặt và có nút **Reload Bank** trên UI.

## 4. Đóng gói & Cài đặt 1 chạm cho nhiều máy Windows
- Build Frontend (`npm run build` → `frontend/dist/`) và để FastAPI phục vụ file tĩnh trực tiếp khi chạy ở chế độ đóng gói (`sys._MEIPASS` hoặc thư mục cạnh `.exe`).
- Đóng gói bằng PyInstaller (`--onedir --noconsole --name MotionBank`) ra `release/MotionBank/MotionBank.exe`.
- Đảm bảo **Single Instance**: Nếu `MotionBank.exe` đã chạy trên cổng `8765`, tiến trình mới gửi tín hiệu focus cửa sổ hiện có rồi tự thoát.
- Đóng gói 1 file cài đặt duy nhất bằng Inno Setup (`installer/setup.iss`, không yêu cầu quyền Admin).
