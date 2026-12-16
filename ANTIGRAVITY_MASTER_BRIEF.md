# PPT Motion Bank — Kịch bản triển khai trọn gói cho Google Antigravity

## Cách sử dụng gói này trong Google Antigravity
1. Giải nén tệp `ppt-motion-bank-starter.zip` ra một thư mục (ví dụ `D:\Projects\ppt-motion-bank`).
2. Mở thư mục `ppt-motion-bank` này làm **Workspace** trong Google Antigravity.
3. Trong thư mục đã có sẵn các tài nguyên lõi:
   - `ARCHITECTURE.md` — Quy chuẩn kỹ thuật bắt buộc.
   - `backend/presets/default_bank.json` — Bộ 15 Preset Animation & Morph chuẩn JSON.
   - `backend/engine/morph_engine.py` — Lõi COM Morph Engine hoàn chỉnh.
   - `installer/ppt_ribbon/` — `customUI14.xml`, `MotionBankLauncher.bas`, `inject_ribbon.py`, `BUILD_PPAM_GUIDE.md`.
   - `installer/setup.iss` — Kịch bản Inno Setup cài đặt 1 file `.exe` cho nhiều máy.
4. Bắt đầu bằng cách dán **Lệnh Khởi động** bên dưới vào Antigravity, sau đó duyệt kế hoạch và chạy lần lượt các Phase 1 → 5.

---

## LỆNH KHỞI ĐỘNG (Dán đầu tiên vào Antigravity)

```text
Hãy đọc kỹ tệp `ARCHITECTURE.md` và kiểm tra các tệp đã được chuẩn bị sẵn trong workspace (`backend/presets/default_bank.json`, `backend/engine/morph_engine.py`, `installer/ppt_ribbon/*`, `installer/setup.iss`).

Yêu cầu bước chuẩn bị:
1. Kiểm tra môi trường máy hiện tại qua terminal: phiên bản Python, Node.js/npm, và khả năng cài đặt `fastapi`, `uvicorn`, `pywin32`, `pywebview`, `pyinstaller`.
2. Giữ nguyên cấu trúc schema v1.0.0 của `backend/presets/default_bank.json` và tái sử dụng trực tiếp `backend/engine/morph_engine.py` (chỉ tinh chỉnh thêm nếu phát hiện lỗi khi chạy test thực tế).
3. Lập kế hoạch triển khai chi tiết theo 5 Phase trong `ANTIGRAVITY_MASTER_BRIEF.md` và dừng lại chờ tôi xác nhận trước khi viết mã Phase 1.
```

---

## PHASE 1: Hoàn thiện Backend COM Engine & REST API

```text
Triển khai Phase 1: Backend COM Engine & FastAPI.

1. Tạo `backend/engine/ppt_connector.py`:
   - Kết nối an toàn tới PowerPoint đang mở (bọc `CoInitialize`/`CoUninitialize`).
   - Trả về trạng thái kết nối, tên tệp `.pptx`, chỉ số slide hiện tại, kích thước slide và danh sách các Shape đang chọn (id, name, type, left, top, width, height, rotation).
2. Tạo `backend/engine/animation_engine.py`:
   - Đọc cấu trúc `animation` trong `backend/presets/default_bank.json` (`clear_existing`, `stagger_delay`, mảng `layers`).
   - Gọi `ppt_app.StartNewUndoEntry()` trước khi áp dụng.
   - Áp dụng tuần tự từng layer qua `Slide.TimeLine.MainSequence.AddEffect(...)`:
     * Hỗ trợ Fade, Wipe (có direction), Zoom, Spin (`rotation_degrees`), GrowShrink (`scale_x`, `scale_y`), và `custom_motion_path` (gán đường dẫn VML qua `effect.Behaviors[1].MotionEffect.Path`, nhân theo `travel_distance` nếu có override).
     * Hỗ trợ đầy đủ `duration`, `delay`, `stagger_delay` (cộng dồn delay cho nhiều Shape đang chọn), `smooth_start`, `smooth_end`, `bounce_end`, `auto_reverse`, `repeat_count`.
3. Tạo `backend/preset_store.py`:
   - Nạp ngân hàng mặc định từ `backend/presets/default_bank.json` (read-only) gộp với ngân hàng tùy chỉnh tại `%USERPROFILE%/Documents/PPTMotionBank/custom_presets.json` (có thể đổi thư mục qua tệp `config.json` để đồng bộ OneDrive/Google Drive).
   - Hỗ trợ CRUD preset tùy chỉnh + Xuất/Nhập (Export/Import) JSON.
4. Tạo `backend/main.py` (FastAPI chạy cổng `8765`, bật CORS cho Vite dev):
   - `GET /api/status`
   - `GET /api/presets`, `POST /api/presets`, `PUT /api/presets/{id}`, `DELETE /api/presets/{id}`
   - `POST /api/presets/reload`, `GET /api/presets/export`, `POST /api/presets/import`
   - `POST /api/apply/{preset_id}` (điều hướng sang `animation_engine` hoặc `morph_engine.apply_morph_preset` kèm `overrides`)
   - `GET /api/settings`, `PUT /api/settings` (lưu đường dẫn thư mục User Bank đồng bộ nhiều máy).
5. Viết và chạy `backend/test_smoke.py` để kiểm tra schema 15 preset, CRUD API và xử lý ngoại lệ khi chưa mở PowerPoint. Báo kết quả.
```

---

## PHASE 2: Xây dựng Giao diện Ngân hàng hiệu ứng (React + Framer Motion)

```text
Triển khai Phase 2: Frontend UI trong thư mục `frontend/` (React + Vite + Tailwind CSS + Framer Motion), thiết kế tối ưu cho cửa sổ Sidebar dọc rộng 360px–420px.

Yêu cầu chức năng:
1. Header trạng thái (polling `/api/status` mỗi 1.5s):
   - Chấm xanh/đỏ báo kết nối PowerPoint, hiển thị "Slide #X — Đang chọn Y đối tượng".
   - Nút Cài đặt (đổi thư mục đồng bộ OneDrive/Google Drive) và nút Reload ngân hàng.
2. Khu vực duyệt Ngân hàng hiệu ứng:
   - Ô tìm kiếm + Tab lọc: Tất cả | Morph | Morph Chữ | Xuất hiện | Nhấn mạnh | Của tôi.
   - Mỗi thẻ Preset có khung **Live Mini Preview** đọc trực tiếp object `preview` (`initial`, `animate`, `transition`) từ JSON để chạy hoạt ảnh mẫu bằng Framer Motion khi rê chuột hoặc bấm chạy thử.
3. Bảng Quick Inspector khi chọn 1 Preset:
   - Đọc trực tiếp mảng `editable_params` của preset để tự động sinh thanh trượt (`slider`), danh sách chọn (`select`), công tắc (`toggle`).
   - Nút **"Áp dụng vào PowerPoint"** (gọi `POST /api/apply/{id}` với `overrides`, hiển thị toast thành công/lỗi rõ ràng bằng tiếng Việt).
   - Nút **"Lưu thành Preset mới"** (nhân bản với thông số vừa chỉnh vào User Bank).
4. Modal quản lý Preset (sửa tên/mô tả/xóa preset tùy chỉnh, Export/Import file `.json`).

Chạy dev server, mở kiểm tra trên trình duyệt tích hợp ở kích thước 380x800, sửa mọi lỗi console/layout và báo cáo.
```

---

## PHASE 3: Tính năng "Học hiệu ứng từ Slide" (Reverse-Capture) & Cửa sổ `pywebview`

```text
Triển khai Phase 3: Reverse-Capture & Cửa sổ Sidebar `launcher.py`.

1. Tạo `backend/engine/capture_engine.py` và endpoint `POST /api/capture`:
   - Chế độ **Capture Animation**: Đọc hiệu ứng `MainSequence` trên các Shape đang chọn (EffectType, Direction, Duration, Delay, SmoothStart, SmoothEnd, AutoReverse, MotionPath) và xuất thành 1 Preset JSON hợp lệ theo schema v1.0.0.
   - Chế độ **Capture Morph**: So sánh các Shape trùng tên (hoặc tiền tố `!!`) giữa Slide hiện tại (Slide N) và Slide kế tiếp (Slide N+1), tính tỷ lệ dịch chuyển (`delta_x_ratio`, `delta_y_ratio`), tỷ lệ phóng to/thu nhỏ (`scale_factor`), góc xoay (`rotation_delta`) và chế độ Morph (`3954/3955/3956`) để lưu thành Morph Preset tái sử dụng cho slide khác.
   - Gắn nút **"Học từ Slide"** trên giao diện React để lưu trực tiếp vào User Bank.
2. Tạo `launcher.py` ở thư mục gốc:
   - Tiêu đề cửa sổ bắt buộc đặt đúng là `"PPT Motion Bank"` (khớp với `APP_WINDOW_TITLE` trong `MotionBankLauncher.bas`).
   - Cơ chế **Single Instance**: kiểm tra cổng `8765` hoặc Win32 mutex; nếu ứng dụng đã mở thì gửi yêu cầu focus cửa sổ cũ rồi thoát ngay.
   - Khởi chạy FastAPI ở luồng nền, phục vụ thư mục `frontend/dist` khi ở chế độ production (hoặc trỏ Vite dev server khi chạy với cờ `--dev`).
   - Mở cửa sổ `pywebview` kích thước `390x780`, hỗ trợ bật/tắt ghim **Always on Top** từ giao diện.
```

---

## PHASE 4: Kiểm thử biên & Chống lỗi thực chiến

```text
Triển khai Phase 4: Kiểm thử biên và hoàn thiện độ ổn định.

Rà soát toàn bộ mã nguồn và kiểm thử các tình huống thực tế:
1. PowerPoint chưa mở, đang ở Slide Show View, hoặc chưa chọn đối tượng -> trả lỗi tiếng Việt rõ ràng, không crash backend.
2. Chọn nhiều loại đối tượng: Group Shape, Picture, Rounded Rectangle, TextBox nhiều dòng/nhiều cỡ chữ -> đảm bảo gắn tiền tố `!!`, giữ `LockAspectRatio` cho ảnh và không lỗi font.
3. Xác nhận `StartNewUndoEntry()` hoạt động đúng để 1 lần bấm `Ctrl+Z` hoàn tác trọn vẹn cả Animation lẫn Morph.
4. Tạo tệp `start_dev.bat` để chạy nhanh trong lúc phát triển.
```

---

## PHASE 5: Đóng gói 1 file cài đặt dùng cho nhiều máy Windows

```text
Triển khai Phase 5: Tự động hóa đóng gói phân phối nhiều máy.

1. Tạo `build_app.spec` cho PyInstaller (`--onedir --noconsole --name MotionBank`), nhúng đầy đủ `frontend/dist` và `backend/presets/default_bank.json`.
2. Tạo `scripts/build_release.ps1` thực hiện tuần tự:
   - `npm run build` trong `frontend/`
   - Chạy PyInstaller tạo `release/MotionBank/MotionBank.exe`
   - Kiểm tra sự tồn tại của `installer/ppt_ribbon/MotionBank.ppam` (nhắc hướng dẫn trong `BUILD_PPAM_GUIDE.md` nếu chưa tạo)
   - Nếu máy có Inno Setup (`ISCC.exe`), tự động biên dịch `installer/setup.iss` thành `dist_installer/PPTMotionBank_Setup_1.0.0.exe`.
3. Tạo thêm 2 script dự phòng cho chế độ Portable (chép USB / Google Drive không cần cài đặt):
   - `installer/Install_Portable.bat`: chép `MotionBank.ppam` vào `%APPDATA%\Microsoft\AddIns\` và bật khóa Registry `HKCU\Software\Microsoft\Office\16.0\PowerPoint\AddIns\MotionBank`.
   - `installer/Uninstall_Portable.bat`: gỡ khóa Registry và xóa `MotionBank.ppam`.
```
