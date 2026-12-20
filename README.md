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

Trình duyệt sẽ mở tại `http://127.0.0.1:3000`.

## Tài khoản, phân quyền và dùng chung trong mạng nội bộ (LAN)

Ứng dụng yêu cầu đăng nhập. Lần đầu chạy tạo tài khoản quản trị `admin` (mật khẩu mặc định `admin123` — **hãy đổi ngay**; xem `.env.example`). Quản trị viên tạo người dùng tại **Quản trị**, chọn nhanh mẫu quyền hoặc tích từng quyền:

- **Toàn quyền:** tạo, xem, sửa, xóa, xuất file.
- **Chỉ xem và in:** chỉ quyền *Xem* — xem hồ sơ, xem trước, tạo Word (in); không xuất Excel, không sửa.
- **Cập nhật:** *Tạo + Xem + Sửa*. Quyền *Xuất file* (Excel hàng loạt, Excel theo diện) và *Xóa* tích riêng.

**Nhập file CA** (nút *Nhập file CA*): đọc các tệp khu phố của bộ CA và cho xem trước, chưa ghi gì. Khi xác nhận, theo CCCD: người chưa có được thêm mới; người đã có được cập nhật các ô mà file CA có dữ liệu và khác hiện tại (ô trống trong file CA không xóa dữ liệu đang có, Khu phố lấy từ cột *Khu phố mới*). Tất cả ghi một lần và có nhật ký từng người (giá trị cũ → mới). Để giữ bản Excel trước khi nhập, quản trị viên bấm **Sao lưu Excel** trước khi xác nhận.

Bản xem trước CA thuộc phiên trình duyệt đã tải tệp lên. Nếu đổi tệp Excel hoặc dữ liệu tổng thay đổi sau khi xem trước, hãy chọn lại file CA. Cập nhật hồ sơ đã có cần quyền *Sửa*; tài khoản chỉ có quyền *Tạo* có thể chọn *Chỉ thêm mới*.

Mọi thao tác ghi (sửa, thêm, xóa/khôi phục, sửa hàng loạt, nhập file CA, tải tài liệu, xuất Excel) được ghi vào nhật ký theo người dùng; quản trị viên xem tại **Nhật ký**. Quyền được nạp lúc đăng nhập: sau khi đổi quyền, người đó cần đăng nhập lại.

Khách (không cần tài khoản) vào `/tra-cuu`, nhập số CCCD: nếu chưa có thì điền form tạo hồ sơ mới, nếu đã có thì chỉ được xem — khách không sửa được.

Bản `.exe` Windows mặc định lắng nghe trên `0.0.0.0` để các máy trong cùng mạng truy cập qua HTTPS. Mở `QuanLyHoSoThanhNien.exe`, rồi nhập địa chỉ dạng `https://192.168.x.x:3000` hiện trong cửa sổ ứng dụng trên máy còn lại. Trong thư mục mã nguồn, chạy `bash scripts/run_lan.sh` để bật chế độ LAN. Nếu Windows hỏi quyền qua tường lửa, chọn *Private networks* → *Allow access*.

Nếu tài khoản quản trị vẫn dùng mật khẩu mặc định, ứng dụng sẽ hỏi đặt mật khẩu mới (ít nhất 8 ký tự) ngay trong cửa sổ dòng lệnh trước khi mở cho người khác. Ở chế độ LAN, ứng dụng chỉ nhận kết nối từ địa chỉ mạng nội bộ/riêng (`192.168.x.x`, `10.x.x.x`, `172.16–31.x.x`), không nhận từ Internet.

**Địa chỉ theo tên máy** có dạng `https://ten-may.local:3000`. Thiết bị nào không phân giải được tên `.local` thì dùng địa chỉ IP hiện ngay bên dưới.

**HTTPS trong LAN:** chế độ LAN chạy `https://` (Chrome trên điện thoại hay tự chuyển sang https và không mở được http). Lần chạy đầu ứng dụng tự tạo chứng chỉ trong thư mục `HTTPS/` (không đưa lên git; `ca-key.pem` và `key.pem` là khóa bí mật, không gửi cho ai). Lần đầu mỗi thiết bị sẽ báo *kết nối không riêng tư*: bấm *Nâng cao* → *Tiếp tục*. Muốn hết hẳn cảnh báo, cài chứng chỉ một lần trên từng thiết bị — tải tại `https://192.168.x.x:3000/chung-chi`:

- **iPhone:** mở địa chỉ trên bằng **Safari** → *Cho phép* tải hồ sơ → *Cài đặt* → *Đã tải về hồ sơ* → *Cài đặt*; rồi *Cài đặt* → *Cài đặt chung* → *Giới thiệu* → *Cài đặt tin cậy chứng nhận* → bật *Quan Ly Ho So - CA noi bo*. Chrome trên iPhone còn cần bật *Cài đặt* → *Chrome* → *Mạng cục bộ*.
- **Android:** tải tệp `QuanLyHoSo-CA.crt`, rồi *Cài đặt* → *Bảo mật* → *Mã hóa và thông tin xác thực* → *Cài đặt chứng chỉ* → *Chứng chỉ CA* → chọn tệp vừa tải.

Chứng chỉ này chỉ có hiệu lực cho địa chỉ mạng nội bộ, không dùng được để giả mạo trang web khác. Đổi địa chỉ IP thì ứng dụng tự cấp lại, không cần cài lại. Xóa thư mục `HTTPS/` thì phải cài lại trên mọi thiết bị.

### Máy Windows không có mạng (một nút bấm)

Chép `QuanLyHoSo-Windows-Offline.zip` sang máy Windows 10/11. Gói này có sẵn ứng dụng, thư viện và các mẫu. Máy nhận có thể chạy trực tiếp từ thư mục giải nén.

1. Bấm chuột phải tệp ZIP → *Extract All*. Chép file Excel tổng vào máy.
2. Mở thư mục `QuanLyHoSoThanhNien` đã giải nén và nhấp đúp `QuanLyHoSoThanhNien.exe`. Lần đầu ứng dụng hỏi đặt mật khẩu quản trị mới.
3. Để mở từ điện thoại trong cùng mạng Wi-Fi, dùng địa chỉ IP mà cửa sổ ứng dụng hiển thị, ví dụ `https://192.168.x.x:3000`. Nếu cần mở cổng trên mạng *Public*, chạy `bash scripts/open_firewall.sh` với quyền quản trị.

**Giữ địa chỉ IP cố định** để không phải báo địa chỉ mới cho mọi người — chọn một trong hai:

- **Qua script:** chạy `bash scripts/set_static_ip.sh` (với quyền quản trị). Máy giữ luôn IP đang có và hiện địa chỉ cho điện thoại. Muốn bỏ (ví dụ mang máy sang wifi khác): chạy `bash scripts/reset_dhcp_ip.sh`. Lưu ý: router không biết IP này đã có chủ, nên hiếm khi có thể cấp trùng cho thiết bị khác; nếu bị trùng, dùng cách dưới.
- **Giữ IP trên router (chắc chắn nhất):** vào trang quản trị router (thường `http://192.168.1.1`) → *DHCP Reservation / Static Lease / IP tĩnh* → gán cố định một IP cho máy Windows.

Tên máy (`https://<tên-máy>.local:3000`, hiện trong cửa sổ ứng dụng) không đổi khi IP đổi và dùng được trên iPhone, máy tính; Chrome trên Android thường không tìm được tên `.local`, nên điện thoại Android dùng địa chỉ IP.

### Điện thoại Android: Chrome không vào được (trình duyệt khác vào được)

Ứng dụng đã chạy https; khi Chrome báo *không thể truy cập trang web* thì điện thoại đang chặn Chrome, không phải do máy chủ. Thử nhanh: mở `http://192.168.1.1` (trang router) bằng Chrome — nếu cũng không vào được thì làm lần lượt:

1. **Wifi không có internet:** Android thấy wifi không có mạng sẽ tự gửi dữ liệu qua 4G, nên không tới được máy trong wifi. Khi điện thoại báo *Wi-Fi không có kết nối Internet*, bấm vào → *Vẫn kết nối* / *Không hỏi lại*. Tắt *Tự động chuyển sang dữ liệu di động* (Samsung: *Cài đặt → Kết nối → Wi-Fi → ⋮ → Intelligent Wi-Fi*; máy khác: *Wi-Fi → Nâng cao*). Cách đơn giản nhất: **tắt dữ liệu di động** khi dùng ứng dụng.
2. **Quyền mạng cục bộ của Chrome:** *Cài đặt → Ứng dụng → Chrome → Quyền* → cho phép *Thiết bị ở gần* / *Mạng cục bộ* (nếu có). Khi Chrome hỏi có cho truy cập thiết bị trong mạng cục bộ không, chọn *Cho phép*.
3. **Chặn mạng theo ứng dụng** (Xiaomi, Oppo, Realme, Vivo…): *Cài đặt → Ứng dụng → Chrome → Dữ liệu di động & Wi-Fi* → cho phép Wi-Fi. Tắt VPN, trình chặn quảng cáo, và *Cài đặt → Mạng → DNS riêng tư* đặt về *Tắt/Tự động*.
4. Mở được rồi mà Chrome báo *kết nối không riêng tư*: bấm *Nâng cao → Tiếp tục*, hoặc cài chứng chỉ tại `https://<địa chỉ máy>:3000/chung-chi` để hết cảnh báo.

### Đưa ra Internet (một nút)

Wifi công ty thường chặn các máy nói chuyện với nhau, hoặc người dùng ở ngoài mạng. Khi đó chạy `bash scripts/run_online.sh` trong thư mục mã nguồn. Cài `cloudflared` một lần bằng `winget install Cloudflare.cloudflared`.

File này sẽ: hỏi đặt mật khẩu admin mới nếu còn mật khẩu mặc định, bật ứng dụng (chỉ nghe ở `127.0.0.1`), rồi mở đường hầm Cloudflare và in địa chỉ `https://….trycloudflare.com` để gửi cho mọi người (khách tra cứu thêm `/tra-cuu`). Địa chỉ đổi mỗi lần bật; đóng cửa sổ là tắt truy cập từ ngoài. Máy phải đang mở.

Chế độ online (`QLHS_ONLINE=1`) tắt giới hạn mạng nội bộ nên bảo vệ bằng: bắt buộc đăng nhập, khóa 15 phút sau 5 lần sai mật khẩu, giới hạn 30 lượt tra cứu CCCD/10 phút và 5 hồ sơ khách tạo/giờ cho mỗi địa chỉ, cookie phiên chỉ gửi qua https.

Lưu ý: mọi người dùng chung một tệp Excel và một cơ sở dữ liệu trên máy chạy ứng dụng; chưa có cơ chế khóa khi nhiều người lưu cùng lúc. Các nút "Mở bằng Excel" / "Đổi tệp Excel" tác động lên máy chạy ứng dụng.

Chỉ Quản trị viên được chọn hoặc tải lên tệp Excel để đổi nguồn dữ liệu chung.

Nếu đang truy cập từ máy khác hoặc hộp chọn tệp không mở, tại trang danh sách chọn **Hoặc đổi bằng cách tải lên bản sao Excel**, chọn tệp rồi bấm **Dùng bản sao đã tải lên**. Ứng dụng sẽ sử dụng bản sao trên máy chạy ứng dụng; các thay đổi trong ứng dụng được ghi vào bản sao này. Tệp cùng tên đã tải lên trước đó không bị ghi đè.

## Đóng gói trên Windows

Chạy `bash scripts/build_windows.sh` trên máy Windows có Python và kết nối mạng. PyInstaller tạo ứng dụng và thư viện trong `dist\QuanLyHoSoThanhNien`. Sao lưu dữ liệu nếu trước đó đã chạy ứng dụng từ thư mục đích, vì PyInstaller thay thế thư mục này khi đóng gói lại.

Để tạo bản ZIP offline, nén thư mục vừa dựng trước khi chạy EXE lần đầu. Từ thư mục mã nguồn, dùng PowerShell.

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

Cơ sở dữ liệu SQLite `cache.sqlite3` và `settings.json` nằm trong thư mục của ứng dụng, cạnh `run.py` hoặc `QuanLyHoSoThanhNien.exe`. Nếu thư mục đó không ghi được, ứng dụng thử `%LOCALAPPDATA%\Quan_Ly_Ho_So_Thanh_Nien`, rồi đến thư mục tạm. Hãy sao lưu `cache.sqlite3` cùng tệp Excel để giữ **Diện, Khu phố và thông tin tài liệu liên quan**. Ứng dụng có thể dựng lại danh sách hồ sơ từ Excel.

## Lưu ý về tệp Excel

- Trang tính đang dùng phải có cột `STT` và `TÊN THƯỜNG DÙNG` ở hàng 1. Dữ liệu hồ sơ bắt đầu từ hàng 3, theo tệp mẫu hiện tại.
- Tệp `.xlsx` hỗ trợ lưu trực tiếp từ ứng dụng. Tệp `.xlsm` chỉ hỗ trợ xem và tạo Word; hãy dùng Excel để chỉnh sửa để tránh ảnh hưởng nội dung VBA.
- Ứng dụng giữ nguyên các trang tính khác, định dạng ô và các cột không chỉnh sửa. Ứng dụng không xóa hồ sơ.
- Không dùng Excel và ứng dụng để lưu cùng lúc. Thay đổi trong Excel chưa lưu sẽ không thể hiển thị trong ứng dụng.
- Tìm kiếm, lọc và phân trang dùng SQLite nên chỉ nạp trang hiện tại vào RAM. Khi lưu thay đổi, thư viện Excel vẫn cần mở toàn bộ workbook; tệp Excel rất lớn có thể dùng nhiều RAM trong lúc lưu.

## Dành cho lập trình viên

Mã nguồn nằm trong `src/quan_ly_ho_so/` (src-layout theo chuẩn Flask): `__init__.py` (application factory `create_app()`), `app.py` (điểm khởi chạy CLI), `config.py`/`state.py`/`errors.py` (cấu hình và trạng thái dùng chung), `blueprints/` (các Flask Blueprint: `main`, `auth`, `admin`, `records`, `exports`, `guest`), `services/` (nghiệp vụ `approvals`, `attachments`, `audit`, `documents`, `security`, `throttle`, `tls`), `auth/` (xác thực & phân quyền), `workbook/` (đọc/ghi Excel và cache SQLite), `forms/` (định nghĩa và kiểm tra biểu mẫu), `word/` (tạo tệp Word), `templates/` (Jinja2 HTML), và `static/` (CSS). Các tệp mẫu Office nằm trong `resources/` và các script khởi chạy/đóng gói nằm trong `scripts/`. `run.py` thêm `src/` vào đường dẫn và khởi động ứng dụng.

Chạy bộ kiểm thử:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -t . -v
```
