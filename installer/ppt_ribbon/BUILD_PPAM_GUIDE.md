# Hướng dẫn tạo tệp Add-in PowerPoint (`MotionBank.ppam`) trong 2 phút

Chỉ cần thực hiện **1 lần duy nhất** trên máy phát triển, sau đó đưa `MotionBank.ppam` vào bộ cài `setup.iss` để dùng chung cho tất cả các máy khác.

## Bước 1: Tạo tệp `.ppam` chứa Macro VBA
1. Mở Microsoft PowerPoint và tạo 1 bài thuyết trình trắng (**Blank Presentation**).
2. Bấm tổ hợp phím `Alt + F11` để mở cửa sổ **Microsoft Visual Basic for Applications (VBA)**.
3. Trên menu chọn **File → Import File...** và chọn tệp `MotionBankLauncher.bas`.
4. Đóng cửa sổ VBA, quay lại PowerPoint.
5. Chọn **File → Save As**, đổi định dạng **Save as type** thành **PowerPoint Add-in (*.ppam)**.
6. Lưu với tên `MotionBank_raw.ppam` ngay trong thư mục `installer/ppt_ribbon/`.
7. Đóng hoàn toàn PowerPoint.

## Bước 2: Tự động nhúng nút Ribbon (`customUI14.xml`)
Mở terminal tại thư mục `installer/ppt_ribbon/` và chạy lệnh:

```powershell
python inject_ribbon.py MotionBank_raw.ppam MotionBank.ppam
```

Tệp `MotionBank.ppam` đầu ra đã có đầy đủ cả nút **Motion Bank** trên tab **Home** & **Animations** lẫn mã VBA khởi chạy ứng dụng.

## Kiểm thử nhanh trên máy phát triển
1. Chép `MotionBank.ppam` vào `%APPDATA%\Microsoft\AddIns\`.
2. Mở PowerPoint → **File → Options → Add-ins → Manage: PowerPoint Add-ins → Go... → Add New...** → chọn `MotionBank.ppam`.
3. Xác nhận nút **Motion Bank** xuất hiện trên tab **Home** và tab **Animations**.
   *(Ghi chú: Nếu phiên bản Office cũ không hiển thị biểu tượng `AnimationGallery`, có thể đổi thuộc tính `imageMso` trong `customUI14.xml` sang `Macros` rồi chạy lại bước 2).*
