# Kế hoạch kiểm thử toàn bộ chức năng — 24/11/2026

## Môi trường và thứ tự

1. Kiểm kê route, giao diện và các bài test hiện có; liên kết từng nhóm chức năng với bằng chứng kiểm thử.
2. Chạy toàn bộ kiểm thử nghiệp vụ, phân quyền, xung đột và hồi quy.
3. Chạy bản EXE thực trong thư mục riêng, cổng riêng, dùng Excel và tài khoản giả lập. Gửi HTTP thật; kiểm tra cả nội dung phản hồi và dữ liệu/tệp thực trên đĩa.
4. Kiểm tra trực quan những luồng cần desktop: hộp chọn tệp, tìm kiếm/lọc, biểu mẫu, xem trước, tải tệp. Nếu công cụ điều khiển desktop bị chặn, ghi rõ phạm vi chưa xác nhận.
5. Kiểm tra gói ZIP, khởi động lại, lưu cấu hình, HTTPS; sửa lỗi phát hiện và chạy lại phần bị ảnh hưởng.
6. Khôi phục tệp đang chọn ở ứng dụng thật; xác minh hash tệp gốc; cập nhật báo cáo với kết quả và giới hạn thực tế.

## Ma trận

| Nhóm | Trường hợp đúng | Trường hợp lỗi/biên |
|---|---|---|
| Khởi động/gói offline | EXE độc lập, thư mục làm việc khác, đủ mẫu, khởi động lại | ZIP không kèm DB, khóa riêng hoặc dữ liệu; thiếu phụ thuộc |
| Đăng nhập/phiên | Admin, người dùng, đăng xuất, giữ phiên sau restart | Sai mật khẩu, CSRF, khóa thử sai, URL chuyển hướng ngoài |
| Quản trị tài khoản | Tạo, sửa quyền, reset, xóa tài khoản thử, đổi mật khẩu | Tên trùng/sai, bảo vệ admin, người thường gọi route admin |
| Phân quyền | Xem/in, tạo, sửa, xóa, xuất độc lập | Gửi POST trực tiếp vượt quyền, đổi nguồn Excel, tải tệp xuất qua URL |
| Nguồn Excel | Choose, upload, đổi tệp, ghi nhớ đường dẫn | Hủy, Unicode, trùng tên, tệp hỏng/sai định dạng, CSRF, .xlsm chỉ đọc |
| Danh sách | Tìm không dấu/hoa thường/CCCD/STT, nhiều bộ lọc, phân trang | Không có kết quả, trang âm/không phải số/quá lớn, dữ liệu lớn |
| Hồ sơ | Thêm, sửa, xem trước, ghi Excel, sao lưu, Diện/Khu phố | Thiếu tên, CCCD sai/trùng, định danh đổi, STT mất, Diện sai |
| Đồng bộ/xung đột | Sửa Excel ngoài ứng dụng, refresh, status | Form cũ, Excel đang mở/khóa, tệp hỏng khi đồng bộ; giữ cache |
| Hàng loạt | Diện, Khu phố, xóa mềm, khôi phục | Danh sách rỗng, STT không có, quyền thiếu; Excel gốc không bị xóa hàng |
| Nhập CA | Xem trước, thêm/cập nhật, chỉ thêm, hủy, sao lưu | CCCD hỏng/trùng, ô trống, tệp hỏng, thay Excel sau preview |
| Khách tự khai | Tra cứu, tạo mới, gửi cập nhật | CCCD sai/đã có, thiếu dữ liệu, CSRF, giả mạo trường định danh, spam |
| Duyệt yêu cầu | Duyệt/từ chối, mở khóa, diff, nhật ký | Duyệt lại, xung đột, sai Excel/sheet, cột đổi, STT đổi/tái sử dụng |
| Tài liệu | Ảnh/PDF, thumbnail, tải lại, tên trùng, Word → PDF nếu có Word | Tệp rỗng/hỏng/không hỗ trợ, đường dẫn lạ, thiếu quyền; xóa tệp thử |
| Xuất | DOCX đơn, gộp/booklet, Excel lô, từng Diện, ZIP nhiều Diện | Không chọn người/Diện, STT sai, thiếu quyền, tệp tải không có |
| Nhật ký | Tạo/sửa/xóa/khôi phục/nhập/xuất/duyệt, lọc và phân trang | Người không có quyền; dữ liệu cũ/mới đúng; không mất lịch sử |
| LAN/HTTPS | Sinh chứng chỉ, SAN IP/hostname, CA download, HTTP qua TLS | Máy khách im lặng, thay IP, đổi chứng chỉ; điện thoại/máy khác ghi riêng nếu chưa thử |

## Tiêu chí kết thúc

- Mỗi nhóm có kết quả và nguồn bằng chứng; tách kiểm thử nghiệp vụ, HTTP EXE và thao tác trực quan.
- Không gọi một nhóm là đã kiểm tra trực quan nếu chỉ chạy HTTP hoặc mock.
- Lỗi phát hiện có ca hồi quy và kết quả kiểm tra lại, hoặc ghi rõ còn tồn tại.
- Không tuyên bố đã thử mọi khả năng vô hạn; liệt kê các biên và môi trường thực sự đã chạy.
