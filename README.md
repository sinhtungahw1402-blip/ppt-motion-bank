# PPT Motion Bank

Ứng dụng Windows hỗ trợ ngân hàng hiệu ứng Animation & Morph cho Microsoft PowerPoint: backend Python (FastAPI) điều khiển PowerPoint qua COM, giao diện React chạy trong cửa sổ pywebview, kèm Add-in Ribbon `MotionBank.ppam`.

## Phát hành bản cập nhật (tự động qua GitHub)

Không cần tự build hay tự tải file `.exe` lên GitHub. Quy trình mỗi lần ra bản mới:

1. Sửa code như bình thường.
2. Tăng `APP_VERSION` trong `backend/version.py` (nguồn số phiên bản duy nhất) và cập nhật `RELEASE_NOTES.md`.
3. Đẩy code lên nhánh `main`.

GitHub Actions (`.github/workflows/release.yml`) sẽ tự chạy trên máy Windows: cài thư viện từ `requirements-build.txt`, chạy test, build giao diện, đóng gói `PPTMotionBank_Setup_<phiên bản>.exe`, tạo tag `v<phiên bản>` và GitHub Release kèm file Setup + `latest.json`.

Ứng dụng đã cài trên máy người dùng tự kiểm tra GitHub Release mới nhất khi mở, báo có bản mới, tải file Setup, kiểm tra mã SHA-256 rồi cài im lặng và khởi động lại. Preset tự tạo (thư mục Documents) và cấu hình (AppData) nằm ngoài thư mục cài đặt nên không bị ghi đè khi cập nhật.

Lưu ý:

- Chỉ khi số phiên bản chưa từng phát hành (chưa có tag tương ứng) thì Actions mới build và tạo Release; các lần đẩy code khác không tạo bản trùng.
- Đẩy tag `v<phiên bản>` thủ công cũng kích hoạt phát hành, với điều kiện tag khớp `APP_VERSION`.
- Muốn phát hành lại cùng một phiên bản, chạy workflow thủ công trong tab Actions và bật `force_release`.

## Build thủ công trên máy Windows

```powershell
pip install -r requirements-build.txt
cd frontend; npm ci; cd ..
powershell -ExecutionPolicy Bypass -File scripts\build_release.ps1 -StandaloneInstaller
```

File cài đặt và `latest.json` nằm trong `dist_installer\`.

## Lưu trữ bản cài đặt trên máy cá nhân

Thư mục dự án trên máy cá nhân (ví dụ `D:\ppt-motion-bank`) nên là bản sao làm việc đồng bộ với GitHub, còn `dist_installer\` là nơi lưu trữ các file Setup đã phát hành. Sau mỗi lần GitHub phát hành bản mới, chạy lệnh sau tại thư mục dự án để tự tải file Setup + `latest.json` mới nhất về đúng `dist_installer\` (có kiểm tra SHA-256, không ghi đè nếu file tải về lỗi):

```powershell
powershell -ExecutionPolicy Bypass -File scripts\sync_dist_installer.ps1
```

Các thư mục sinh ra khi build (`.venv`, `frontend\node_modules`, `frontend\dist`, `build`, `release`, `installer\payload`) không cần lưu trữ hay sao lưu vì tạo lại được từ mã nguồn.
