# Webadmin · Tin Học Cần Thơ

Web PHP quản lý tài khoản học viên cho MOS Trainer. Một tài khoản có thể được cấp bất kỳ tổ hợp nào trong năm quyền CNTT cơ bản, CNTT nâng cao, MOS Word, MOS Excel và MOS PowerPoint. Mỗi quyền áp dụng cho các bài ôn và bài thi thử của phần tương ứng. Số lần làm bài không giới hạn.

## Chạy trên máy này

1. Mở `Start-Webadmin.cmd`. Script dùng PHP có sẵn trong PATH hoặc PHP của XAMPP ở ổ C/D. Giữ cửa sổ mở trong lúc sử dụng.
2. Mở [Webadmin](http://127.0.0.1:8765/). Lần đầu, nhập mã thiết lập in trong cửa sổ rồi đặt tên và mật khẩu quản trị. Mã có hiệu lực 30 phút và chỉ dùng một lần.
3. Chọn **Tạo tài khoản**, nhập tên, mật khẩu và đánh dấu các quyền muốn cấp. Dùng **Chỉnh sửa** để đổi quyền, đặt lại mật khẩu hoặc khóa tài khoản.
4. Mở bản MOS Trainer mới. Đăng nhập bằng tài khoản học viên và giữ địa chỉ `http://127.0.0.1:8765/` trên cùng máy. Nếu dùng máy chủ khác, nhập địa chỉ HTTPS của Webadmin.

Chạy thủ công trong thư mục này bằng `php setup.php` rồi `php -S 127.0.0.1:8765 -t public`. Có thể bỏ lệnh thiết lập khi đã có quản trị viên. PHP cần có `pdo_sqlite` và `mbstring`.

## Máy học viên khác

Cấu hình máy chủ PHP với HTTPS và đặt thư mục gốc web trỏ vào `Webadmin/public`. Chuyển header `Authorization` cho PHP nếu máy chủ dùng FastCGI. Tệp `api.php` phục vụ ứng dụng Windows cùng địa chỉ với Webadmin. Đặt `MOS_DATA_DIR` thành đường dẫn lưu trữ riêng mà tài khoản chạy PHP có quyền ghi, hoặc dùng thư mục `Webadmin/storage` mặc định. Sao lưu `accounts.sqlite` định kỳ.

MOS Trainer kiểm tra quyền trước khi xem đề, bắt đầu hoặc mở lại bài. Quyền vừa thay đổi được áp dụng ở lần kiểm tra tiếp theo. Khóa tài khoản và đặt lại mật khẩu sẽ thu hồi phiên đăng nhập. Mỗi phiên học viên có thời hạn 12 giờ. Bài lưu và bảng điểm trên máy Windows nằm theo từng tài khoản trong `%LOCALAPPDATA%\MosTrainer\Accounts`. Quyền quản lý việc mở phần thi trong MOS Trainer. Tệp Office đã được lưu riêng trên máy có thể được mở trực tiếp theo quyền của Windows.
