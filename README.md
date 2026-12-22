# Quản lý hồ sơ thanh niên

Ứng dụng chạy cục bộ để quản lý hồ sơ thanh niên từ tệp Excel. Excel là nguồn dữ liệu chính. Ứng dụng đồng bộ dữ liệu sang SQLite để tìm kiếm, lọc và phân trang mà không cần giữ toàn bộ hồ sơ trong RAM. Ứng dụng hỗ trợ thêm/sửa hồ sơ và tạo tệp Word cho từng người.

## Chạy từ mã nguồn trên Windows

Mở PowerShell trong thư mục dự án. Cài Python cho Windows, rồi tạo môi trường ảo và cài thư viện.

```powershell
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

Chạy `bash scripts/run.sh` hoặc chạy lệnh sau:

```powershell
.\.venv\Scripts\python.exe run.py
```

Chạy từ mã nguồn mở `http://127.0.0.1:3000`. Để thử HTTPS trong LAN, đặt `$env:QLHS_HOST = '0.0.0.0'` trước khi chạy. Bản cài mặc định dùng HTTPS trong LAN và yêu cầu đặt mật khẩu quản trị mới trong cửa sổ ứng dụng ở lần chạy đầu.

## Tài khoản, phân quyền và dùng chung trong mạng nội bộ (LAN)

Ứng dụng yêu cầu đăng nhập và **không sử dụng tệp `.env`**. Các cấu hình cốt lõi (`0.0.0.0:3000`, Waitress, `FLASK_DEBUG=False`, thời hạn phiên `7` ngày, `data/users.db`, mật khẩu mặc định người dùng `123456`) được thiết lập sẵn trong mã nguồn. Lần đầu chạy, ứng dụng tự động sinh `SECRET_KEY` lưu vào `data/settings.json` và tự động tạo `data/users.db` với tài khoản quản trị `admin` (mật khẩu mặc định `admin123`), bắt buộc đổi mật khẩu ngay khi đăng nhập lần đầu; các lần chạy sau đọc trực tiếp từ `data/users.db` và `data/settings.json`. Quản trị viên tạo người dùng tại **Quản trị**, chọn nhanh mẫu quyền hoặc tích từng quyền:

- **Toàn quyền:** tạo, xem, sửa, xóa, xuất file.
- **Chỉ xem và in:** chỉ quyền *Xem* — xem hồ sơ, xem trước, tạo Word (in); không xuất Excel, không sửa.
- **Cập nhật:** *Tạo + Xem + Sửa*. Quyền *Xuất file* (Excel hàng loạt, Excel theo diện) và *Xóa* tích riêng.

**Nhập file CA** (nút *Nhập file CA*): đọc các tệp khu phố của bộ CA và cho xem trước, chưa ghi gì. Khi xác nhận, theo CCCD: người chưa có được thêm mới; người đã có được cập nhật các ô mà file CA có dữ liệu và khác hiện tại (ô trống trong file CA không xóa dữ liệu đang có, Khu phố lấy từ cột *Khu phố mới*). Tất cả ghi một lần và có nhật ký từng người (giá trị cũ → mới). Để giữ bản Excel trước khi nhập, quản trị viên bấm **Sao lưu Excel** trước khi xác nhận.

Bản xem trước CA thuộc phiên trình duyệt đã tải tệp lên. Nếu đổi tệp Excel hoặc dữ liệu tổng thay đổi sau khi xem trước, hãy chọn lại file CA. Cập nhật hồ sơ đã có cần quyền *Sửa*; tài khoản chỉ có quyền *Tạo* có thể chọn *Chỉ thêm mới*.

Mọi thao tác ghi (sửa, thêm, xóa/khôi phục, sửa hàng loạt, nhập file CA, tải tài liệu, xuất Excel) được ghi vào nhật ký theo người dùng; quản trị viên xem tại **Nhật ký**. Quyền được nạp lúc đăng nhập: sau khi đổi quyền, người đó cần đăng nhập lại.

Khách (không cần tài khoản) vào `/tra-cuu`, nhập số CCCD: nếu chưa có thì điền biểu mẫu tạo hồ sơ mới; nếu đã có thì xem thông tin và có thể gửi yêu cầu cập nhật các trường thông tin chung (các trường định danh được khóa). Yêu cầu chỉnh sửa của khách nằm tại mục **Duyệt yêu cầu** (`/admin/approvals`) để quản trị viên hoặc tài khoản có quyền *Sửa* xem so sánh thay đổi (Diff View) và phê duyệt hoặc từ chối.

Mở ứng dụng, rồi nhập địa chỉ dạng `https://192.168.x.x:3000` hiện trong cửa sổ ứng dụng trên máy còn lại. Nếu Windows hỏi quyền qua tường lửa, chọn *Private networks*. Để thiết bị tin cậy chứng chỉ LAN, tải chứng chỉ CA tại đường dẫn `/chung-chi` trên máy chủ của bạn và cài bằng chức năng quản lý chứng chỉ của thiết bị.

Ở chế độ LAN, ứng dụng chỉ nhận kết nối từ địa chỉ mạng nội bộ/riêng (`192.168.x.x`, `10.x.x.x`, `172.16–31.x.x`), không nhận từ Internet.

### Cài đặt trên Windows

Chép `QuanLyHoSoThanhNien-Setup-<version>.exe` sang máy Windows. Bộ cài chứa ứng dụng, thư viện và các mẫu.

1. Nếu đang dùng bản portable, lưu công việc và đóng bản cũ. Giữ lại thư mục portable.
2. Mở bộ cài. Nếu cần lấy dữ liệu của bản portable, chọn thư mục gốc của bản đó ở bước chuyển dữ liệu.
3. Mở **Quản lý hồ sơ thanh niên** từ Start Menu hoặc Desktop bằng tài khoản Windows sử dụng ứng dụng. Với bản cài mới, đặt mật khẩu quản trị khi ứng dụng yêu cầu. Sau khi chuyển dữ liệu, kiểm tra Excel đang chọn và đăng nhập bằng tài khoản cũ.

**Giữ địa chỉ IP cố định** để không phải báo địa chỉ mới cho mọi người: vào trang quản trị router (thường `http://192.168.1.1`) → *DHCP Reservation / Static Lease / IP tĩnh* → gán cố định một IP cho máy Windows.

### Điện thoại Android: Chrome không vào được (trình duyệt khác vào được)

Khi Chrome báo *không thể truy cập trang web* thì điện thoại đang chặn Chrome hoặc tự chuyển sang dữ liệu di động. Thử nhanh: mở `http://192.168.1.1` (trang router) bằng Chrome — nếu cũng không vào được thì làm lần lượt:

1. **Wifi không có internet:** Android thấy wifi không có mạng sẽ tự gửi dữ liệu qua 4G, nên không tới được máy trong wifi. Khi điện thoại báo *Wi-Fi không có kết nối Internet*, bấm vào → *Vẫn kết nối* / *Không hỏi lại*. Tắt *Tự động chuyển sang dữ liệu di động* (Samsung: *Cài đặt → Kết nối → Wi-Fi → ⋮ → Intelligent Wi-Fi*; máy khác: *Wi-Fi → Nâng cao*). Cách đơn giản nhất: **tắt dữ liệu di động** khi dùng ứng dụng.
2. **Quyền mạng cục bộ của Chrome:** *Cài đặt → Ứng dụng → Chrome → Quyền* → cho phép *Thiết bị ở gần* / *Mạng cục bộ* (nếu có). Khi Chrome hỏi có cho truy cập thiết bị trong mạng cục bộ không, chọn *Cho phép*.
3. **Chặn mạng theo ứng dụng** (Xiaomi, Oppo, Realme, Vivo…): *Cài đặt → Ứng dụng → Chrome → Dữ liệu di động & Wi-Fi* → cho phép Wi-Fi. Tắt VPN, trình chặn quảng cáo, và *Cài đặt → Mạng → DNS riêng tư* đặt về *Tắt/Tự động*.

### Đưa ra Internet

Nếu cần mở từ ngoài mạng nội bộ, có thể dùng `cloudflared` (cài bằng `winget install Cloudflare.cloudflared`) kết hợp với biến môi trường `QLHS_ONLINE=1` và `QLHS_HOST=127.0.0.1` để mở đường hầm tới `http://127.0.0.1:3000`.

Chế độ online (`QLHS_ONLINE=1`) tắt giới hạn mạng nội bộ nên bảo vệ bằng: bắt buộc đăng nhập, khóa 15 phút sau 5 lần sai mật khẩu, giới hạn 30 lượt tra cứu CCCD/10 phút và 5 hồ sơ khách tạo/giờ cho mỗi địa chỉ, cookie phiên chỉ gửi qua https.

Mọi người dùng chung một tệp Excel và một cơ sở dữ liệu trên máy chạy ứng dụng. Nếu hồ sơ đã đổi trong lúc đang sửa, mở lại hồ sơ trước khi lưu. Các nút "Mở bằng Excel" và "Đổi tệp Excel" tác động lên máy chạy ứng dụng.

Chỉ Quản trị viên được chọn hoặc tải lên tệp Excel để đổi nguồn dữ liệu chung.

Nếu đang truy cập từ máy khác hoặc hộp chọn tệp không mở, tại trang danh sách chọn **Hoặc đổi bằng cách tải lên bản sao Excel**, chọn tệp rồi bấm **Dùng bản sao đã tải lên**. Ứng dụng sẽ sử dụng bản sao trên máy chạy ứng dụng; các thay đổi trong ứng dụng được ghi vào bản sao này. Tệp cùng tên đã tải lên trước đó không bị ghi đè.

## Đóng gói trên Windows (EXE & Bộ cài NSIS)

### 1. Bộ cài đặt Windows (NSIS Setup `.exe` — Khuyên dùng cho máy triển khai)

Cài [NSIS 3.12 trở lên](https://nsis.sourceforge.io/Download/) (hoặc `winget install NSIS.NSIS`), rồi chạy từ PowerShell:

```powershell
.\scripts\build_installer.ps1
```

Script sẽ tự động dựng `dist\QuanLyHoSoThanhNien\QuanLyHoSoThanhNien.exe` bằng PyInstaller và biên dịch bộ cài `dist\QuanLyHoSoThanhNien-Setup-<version>.exe` từ `packaging\installer.nsi`.

- **Cài đặt mới.** Bộ cài tạo lối tắt, đặt chương trình trong `Program Files` và lưu dữ liệu trong `%PROGRAMDATA%\QuanLyHoSoThanhNien`. Quy tắc tường lửa cho phép ứng dụng phục vụ mạng con cục bộ trên hồ sơ mạng Private hoặc Domain.
- **Chuyển bản portable.** Bản gốc được giữ lại. Bộ cài kiểm tra dữ liệu đích và dừng nếu ở đó đã có dữ liệu. Khi cài im lặng từ môi trường có quyền quản trị, dùng `Setup.exe /S /LEGACY="C:\duong-dan\ban-portable"` để chỉ định nguồn.
- **Nâng cấp bản đã cài.** Bộ cài sao lưu dữ liệu vào thư mục `backups` trong `ProgramData` rồi cập nhật chương trình. Nếu mở một bản cũ mà bộ cài chưa thể dừng an toàn, đóng ứng dụng trước khi thử lại. Sau khi cài, mở phiên bản mới từ lối tắt. Gỡ cài đặt giữ lại dữ liệu và bản sao lưu.

### 2. Chỉ dựng thư mục EXE / gói ZIP offline

Chạy `.\scripts\build_installer.ps1 -SkipNsis` hoặc `bash scripts/build_windows.sh` để tạo `dist\QuanLyHoSoThanhNien`. Để tạo và kiểm tra bản ZIP offline:

```powershell
.\.venv\Scripts\python.exe -m zipfile -c .\dist\QuanLyHoSo-Windows-Offline.zip .\dist\QuanLyHoSoThanhNien
.\.venv\Scripts\python.exe tests\check_offline_package.py .\dist\QuanLyHoSo-Windows-Offline.zip
```

## Cách sử dụng hằng ngày

1. Chọn tệp Excel gốc. Ứng dụng sẽ ghi nhớ đường dẫn và tạo cache SQLite trên máy đang dùng. Lần mở sau sẽ dùng lại cache nếu Excel chưa thay đổi.
2. Dùng ô tìm kiếm để tra cứu theo họ tên, STT, CCCD hoặc nội dung hồ sơ. Mở `Bộ lọc nâng cao` khi cần lọc theo năm sinh, nghề nghiệp, học vấn, dân tộc, tôn giáo hoặc địa chỉ.
3. Chọn `Sửa` để cập nhật hồ sơ, hoặc `Thêm hồ sơ` để tạo người mới. Hồ sơ mới được cấp STT kế tiếp.
4. Lưu và đóng Excel trước khi bấm `Lưu vào Excel` trong ứng dụng. Khi cần sao lưu, quản trị viên bấm **Sao lưu Excel** trên trang danh sách. Ứng dụng tạo tệp `.backup-YYYYMMDD-HHMMSS.xlsx` cạnh file đang dùng trên máy chủ. Mỗi lần bấm lưu một bản của dữ liệu tại thời điểm đó, còn các thao tác cập nhật hồ sơ không tự tạo bản sao.
5. Chọn `Tạo Word`. Tệp được tải về trình duyệt và lưu tại thư mục `Hồ sơ thanh niên đã tạo` cạnh tệp Excel, với tên `STT - Họ tên.docx`.

Nếu một người khác đã lưu thay đổi trong Excel, bấm `Làm mới`. Ứng dụng cũng tự phát hiện tệp đã thay đổi và đồng bộ lại SQLite. Khi tệp thay đổi trong lúc đang sửa hồ sơ, ứng dụng sẽ yêu cầu mở lại hồ sơ để tránh ghi đè dữ liệu mới.

Khi chạy bản đóng gói (`QuanLyHoSoThanhNien.exe`), toàn bộ dữ liệu phát sinh (`data\cache.sqlite3`, `data\audit.sqlite3`, `data\users.db`, `data\settings.json`, `uploads\`, `Tài liệu liên quan\`) được lưu bền vững tại `%PROGRAMDATA%\QuanLyHoSoThanhNien` (dự phòng `%LOCALAPPDATA%\QuanLyHoSoThanhNien`) để không bị xóa khi nâng cấp ứng dụng. Khi chạy từ mã nguồn (`run.py`), dữ liệu vẫn nằm ngay trong thư mục dự án (`data/`, `uploads/`, `Tài liệu liên quan/`). Hãy sao lưu thư mục dữ liệu cùng tệp Excel để giữ **Diện, Khu phố, tài khoản và nhật ký**. Ứng dụng có thể dựng lại danh sách hồ sơ từ Excel.

## Lưu ý về tệp Excel

- Trang tính đang dùng phải có cột `STT` và `TÊN THƯỜNG DÙNG` ở hàng 1. Dữ liệu hồ sơ bắt đầu từ hàng 3, theo tệp mẫu hiện tại.
- Tệp `.xlsx` hỗ trợ lưu trực tiếp từ ứng dụng. Tệp `.xlsm` chỉ hỗ trợ xem và tạo Word; hãy dùng Excel để chỉnh sửa để tránh ảnh hưởng nội dung VBA.
- Ứng dụng giữ nguyên các trang tính khác, định dạng ô và các cột không chỉnh sửa. Ứng dụng không xóa hồ sơ.
- Không dùng Excel và ứng dụng để lưu cùng lúc. Thay đổi trong Excel chưa lưu sẽ không thể hiển thị trong ứng dụng.
- Tìm kiếm, lọc và phân trang dùng SQLite nên chỉ nạp trang hiện tại vào RAM. Khi lưu thay đổi, thư viện Excel vẫn cần mở toàn bộ workbook; tệp Excel rất lớn có thể dùng nhiều RAM trong lúc lưu.

## Dành cho lập trình viên

Mã nguồn nằm trong `src/quan_ly_ho_so/` (src-layout theo chuẩn Flask): `__init__.py` (application factory `create_app()`), `app.py` (điểm khởi chạy CLI dùng Waitress), `config.py`/`state.py`/`errors.py` (cấu hình cố định và trạng thái dùng chung), `blueprints/` (các Flask Blueprint: `main`, `auth`, `admin`, `records`, `exports`, `guest`), `services/` (nghiệp vụ `approvals`, `attachments`, `audit`, `documents`, `security`, `throttle`), `auth/` (xác thực, phân quyền và quản lý `users.db`/`SECRET_KEY`), `workbook/` (đọc/ghi Excel, nhập file CA, xuất Excel và cache SQLite), `forms/` (định nghĩa và kiểm tra biểu mẫu), `word/` (tạo tệp Word), `utils/` (log dòng lệnh có màu `console_log` và chuẩn hóa văn bản `text`), `templates/` (Jinja2 HTML với thanh điều hướng dùng chung), và `static/` (CSS, JS, favicon). Các tệp mẫu Office nằm trong `resources/` và các script khởi chạy/đóng gói nằm trong `scripts/`. `run.py` thêm `src/` vào đường dẫn và khởi động ứng dụng.

Chạy bộ kiểm thử:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -t . -v
```
