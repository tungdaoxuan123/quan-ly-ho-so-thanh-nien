# Kết quả kiểm thử Windows — 24–25/11/2026

## Kết quả

- Kiểm thử nghiệp vụ/hồi quy: **84/84 đạt**, 25,195 giây.
- Kiểm thử HTTP trên EXE thật: **36 nhóm chức năng đã có bằng chứng đạt**. Vòng đầy đủ chạy 36 nhóm trong 126,564 giây: 35 đạt và 1 bỏ qua vì COM của Microsoft Word không khởi động được trong sandbox. Nhóm Word → PDF được chạy riêng ngoài sandbox bằng Word thật: **1/1 đạt**, 5,560 giây.
- Bản ZIP offline vừa đóng gói lại: **8 nhóm kiểm tra đạt**, gồm kiểm tra không có DB/uploads/khóa riêng và xuất DOCX thực từ mẫu đóng gói.
- Kiểm thử trực quan: hộp chọn Excel và nạp đường dẫn có khoảng trắng; tìm không dấu; lọc năm sinh; menu thao tác; sửa và lưu Excel có backup; biểu mẫu xem trước; mở/hủy hộp nhập CA và xuất theo Diện.
- EXE đã kiểm thử được cập nhật vào thư mục Windows Offline đang sử dụng. Ứng dụng được đưa về tệp ban đầu; hash SHA-256 của Excel gốc khớp trước và sau kiểm thử.
- Dữ liệu cho các ca ghi được tạo riêng; kiểm thử HTTP EXE chạy trên bản sao gói sạch, cổng riêng, tài khoản và hồ sơ thử. Không thay đổi dữ liệu hồ sơ thật để kiểm thử.

Kế hoạch và ma trận trước khi chạy: [TEST_PLAN.md](TEST_PLAN.md).

## Phạm vi đã kiểm tra

| Nhóm | Nội dung |
|---|---|
| Tài khoản | Đăng nhập/đăng xuất, sai mật khẩu, CSRF, khóa thử sai, đổi/reset mật khẩu, buộc đổi, tạo/sửa/xóa tài khoản thử, bảo vệ admin |
| Phân quyền | Đọc/in, tạo, sửa, xóa, xuất độc lập; POST trực tiếp vượt quyền; chỉ admin được đổi nguồn Excel; tạo không được sửa hồ sơ qua nhập CA |
| Excel | Choose Windows thực, upload Unicode, trùng tên không ghi đè, sai đuôi/tệp hỏng/không chọn tệp/CSRF/tệp quá 20 MB, .xlsm chỉ đọc, giữ cấu hình và phiên sau restart |
| Đồng bộ | Sửa Excel ngoài ứng dụng, refresh/status, cache còn đọc được khi Excel hỏng, khôi phục sau lỗi, chống lưu form cũ và Excel đang có lock file |
| Tìm kiếm/lọc | Không dấu, hoa/thường, nhiều giá trị, ngày thay đổi, phân trang danh sách lớn |
| Hồ sơ | Thêm/sửa và kiểm tra nội dung Excel thật; backup khớp dữ liệu trước sửa; thiếu tên, CCCD sai/trùng, năm sinh âm; xóa mềm/khôi phục không xóa hàng Excel; Diện/Khu phố và sửa hàng loạt |
| Nhập CA | Preview chưa ghi, hủy, thêm/cập nhật, chỉ thêm, bỏ qua CCCD sai/trùng, ô trống không xóa dữ liệu; chặn preview cũ/sai nguồn; hai phiên nhập/hủy độc lập |
| Duyệt thay đổi | Khách gửi yêu cầu, chống spam, chặn đổi thông tin định danh, duyệt/từ chối, xung đột sửa đồng thời, đổi STT, đổi thứ tự cột, sai nguồn Excel |
| Nhật ký | Ghi lịch sử thao tác, lọc người dùng/hành động/ngày, tìm kiếm, phân trang |
| Khách | Tra cứu, tự khai mới, chặn CCCD trùng/sai, giữ CCCD theo phiên tra cứu khi POST bị sửa, khóa định danh khi gửi cập nhật, CSRF và giới hạn tần suất |
| Tài liệu | Upload ảnh/PDF, tải lại byte khớp bản gửi, thumbnail JPEG tối đa 360 px, download và cache header, xóa tệp thử; từ chối ảnh/PDF hỏng/tệp rỗng/đuôi không hỗ trợ; Word → PDF bằng Microsoft Word thật ngoài sandbox |
| Xuất | DOCX đơn/gộp, đọc được cấu trúc DOCX và nội dung; Excel lô; xuất lần lượt đủ **16 mẫu Diện** và kiểm tra tên người trong mỗi file; ZIP hai Diện; danh sách rỗng, STT sai, thiếu mẫu và URL tải không tồn tại |
| LAN/HTTPS | Sinh/gia hạn chứng chỉ, giữ CA, SAN IP/hostname; EXE vào nhánh LAN bằng địa chỉ loopback thứ hai, xác minh CA và SAN localhost qua TLS; tải CA; máy khách TLS im lặng không chặn yêu cầu khác |
| Đồng thời | Hai yêu cầu lưu form cùng snapshot: ca HTTP thực xác nhận một lưu và một bị từ chối do form cũ; không thay thế kiểm thử tải hoặc bảo đảm đầy đủ mọi lịch thực thi |
| Gói offline | ZIP nguyên vẹn, đủ mẫu và thư viện, không chứa DB/uploads/khóa riêng, khởi động EXE từ thư mục làm việc khác |
| HTTP bản EXE | 36 nhóm trong `tests/check_live_features.py`; gửi HTTP thật đến tiến trình EXE, kiểm tra phản hồi và Excel/tài liệu/cấu hình thực trên đĩa |

## Điều chỉnh sau kiểm thử

1. Thay cơ chế relaunch EXE/Tkinter bằng hộp chọn Windows `GetOpenFileNameW`; không cần stdout của EXE để nhận đường dẫn.
2. Hiển thị đường tải bản sao Excel khi đang mở dữ liệu; thêm CSRF và tránh ghi đè tệp trùng tên. Lưu đường dẫn giữ lại khóa phiên Flask trong settings.
3. Chặn tài khoản thường đổi nguồn Excel chung tại cả route và giao diện.
4. Nhập CA dạng nhiều dòng bỏ qua CCCD sai như nhánh danh sách phẳng.
5. Khách tự khai không thể thay cột CCCD sang số khác với số đang tra cứu bằng cách sửa POST.
6. API chưa đăng nhập trả HTTP 401 JSON thay vì chuyển hướng HTML; tài khoản buộc đổi mật khẩu nhận 403 JSON khi gọi API.
7. Bản xem trước/kết quả CA được tách theo phiên trình duyệt. Không áp dụng nếu nguồn Excel/sheet/signature đổi sau preview; tài khoản chỉ tạo chỉ được thêm mới, không cập nhật hồ sơ đã có.
8. Bổ sung các ca hồi quy và suite HTTP EXE có thể chạy lại; tạo lại và xác minh gói Windows offline.

## Giới hạn

Chưa thao tác trực quan từng nút trên mọi màn hình/kích thước; chưa thử Windows sạch hoặc máy/điện thoại khác qua LAN, tường lửa thực, cài chứng chỉ trên iPhone/Android, in máy in, hoặc tunnel Internet thật. HTTPS được xác minh trên loopback bằng CA do ứng dụng tạo, không bỏ qua xác minh chứng chỉ. Chưa ngắt kết nối mạng vật lý, kiểm toán ACL Windows hoặc kiểm thử tải dài hạn/nhiều người. Ca hai lượt lưu đồng thời đã đạt trong lần chạy này; ứng dụng vẫn chưa có khóa giao dịch xuyên suốt mọi route hoặc khóa liên tiến trình để khẳng định an toàn với mọi lịch thực thi đồng thời. Word → PDF đã chạy được bằng Word thật ngoài sandbox; trong sandbox COM trả `Server execution failed` và ứng dụng hiển thị hướng dẫn tải PDF.

## Chạy lại

```powershell
$env:PYTHONUTF8='1'
.\.venv\Scripts\python.exe -m unittest discover -s tests -t . -v
.\.venv\Scripts\python.exe tests\check_live_features.py dist\native-picker\QuanLyHoSoThanhNien
.\.venv\Scripts\python.exe tests\check_offline_package.py
```

Nhật ký cục bộ: `build/test-full-20261125.log`, `build/test-live-final-20261125.log`, `build/test-live-word-20261125.log`, `build/test-offline-20261125.log`, `build/live-features/server.log` và `http-paths.json`. Không đưa nhật ký và dữ liệu thử sinh ra vào Git. Muốn kiểm tra Word thực, chạy nhóm tương ứng ngoài sandbox; có thể truyền tên test sau đường dẫn package.
