## PPT Motion Bank v1.7.0

- Sửa lại toàn bộ 20 bộ slide mẫu: bỏ hẳn khuôn thẻ KPI/lưới 2x2 dùng chung khiến bộ nào cũng có slide mấy ô giống nhau.
- Thêm thư viện scene trình bày mới (`backend/engine/deck_scenes.py`): biểu đồ cột, vòng tròn tiến độ, thanh tiến độ, thẻ ảnh, cột chữ tạp chí, checklist, phễu chuyển đổi, kim tự tháp, bục podium, dải số liệu, gallery ảnh, trích dẫn lớn, bảng dữ liệu, chu trình quỹ đạo, ma trận SWOT, đường lộ trình, hàng đáp án A-D, cột biểu tượng, mosaic, quạt thẻ mục lục, ruy băng chevron, số khổng lồ, mục lục chia đôi ảnh, bậc thang, cán cân so sánh, thanh trượt trước/sau.
- Mỗi bộ trong 20 bộ có một tổ hợp scene riêng cho mục lục, số liệu, lưới nội dung và so sánh; số liệu hiển thị lớn rõ ràng thay vì nhỏ như trước.
- Test tự động khẳng định cả 20 bộ khác nhau về chữ ký hình học.

## PPT Motion Bank v1.6.2

- Sửa lỗi bộ cài báo WinError 32 khi PowerPoint đang mở và khóa file Add-in `MotionBank.ppam`: bộ cài nay bỏ qua nếu Add-in đã mới, hoặc cài Add-in bản mới dưới tên theo phiên bản và trỏ Registry sang đó; lỗi Add-in không còn làm hỏng toàn bộ quá trình cập nhật. File ứng dụng bị khóa khi giải nén cũng được đổi tên sang `.old` rồi giải nén lại.

## PPT Motion Bank v1.6.1

- Sửa lỗi kiểm tra cập nhật bị GitHub API giới hạn lượt gọi (rate limit) trên mạng dùng chung: app nay tải thẳng `latest.json` từ Release mới nhất, không qua API; cấu hình URL cũ được tự chuyển đổi.

## PPT Motion Bank v1.6.0 — Ngân hàng slide mẫu thiết kế lại

- Mỗi bộ trong 20 bộ slide mẫu nay có **họ bố cục riêng** (sân khấu đối xứng, biên tập học thuật, bảng điều khiển dữ liệu, lớp học sinh động, bánh xe quỹ đạo, ảnh tràn viền, hành trình bước, cuộn di sản, bảo tàng khung tranh, khối isometric, chia chéo tăng tốc, tài chính cột đá, chuông vàng, trích dẫn hoa sen, dòng thời gian trống đồng, trưng bày sản phẩm, mosaic truyền thông, thiên nhiên tràn viền, ruy băng đại hội, mosaic portfolio) thay vì dùng chung một khuôn thẻ.
- Thêm **20 tranh minh họa gốc** riêng cho từng bộ (vẽ bằng hình học, không dùng hình của bên thứ ba), chèn vào bìa, slide nội dung và trang kết; giao diện hiển thị ảnh xem trước + tên bố cục của từng bộ.
- Thêm scene **dòng thời gian trục mốc so le**, **hub trung tâm tỏa nhánh**, **số liệu khổng lồ**, **mosaic bất đối xứng**, **thẻ xoay nhẹ**, **so sánh chia chéo**; chrome nhận diện đổi theo họ (cột dọc, dải header, chấm trang, chevron).
- Sửa lỗi hồ sơ hiệu ứng của từng bộ không được truyền tới các slide dựng riêng.
- Thêm test khẳng định 20 bộ khác nhau về họ bố cục, ảnh bìa và chữ ký hình học.
