# Webadmin · Tin Học Cần Thơ

Web PHP quản lý tài khoản học viên cho MOS Trainer. Một tài khoản có thể được cấp bất kỳ tổ hợp nào trong năm quyền CNTT cơ bản, CNTT nâng cao, MOS Word, MOS Excel và MOS PowerPoint. Mỗi quyền áp dụng cho các bài ôn và bài thi thử của phần tương ứng. Số lần làm bài không giới hạn.

Gói phát hành `Webadmin.zip` chứa mã quản trị và dịch vụ đăng nhập. Giữ riêng cơ sở dữ liệu và thông tin đăng nhập khi nâng cấp. Chỉ phát `MosTrainer_HocVien.zip` cho học viên.

## Chạy trên máy này

1. Mở `Start-Webadmin.cmd`. Script dùng PHP có sẵn trong PATH hoặc PHP của XAMPP ở ổ C/D. Giữ cửa sổ mở trong lúc sử dụng.
2. Mở [Webadmin](http://127.0.0.1:8765/). Lần đầu, đăng nhập bằng tên tài khoản và mật khẩu in trong cửa sổ. Mật khẩu chỉ hiển thị khi tạo tài khoản.
3. Chọn **Tạo tài khoản**, nhập tên, mật khẩu và đánh dấu các quyền muốn cấp. Dùng **Chỉnh sửa** để đổi quyền, đặt lại mật khẩu hoặc khóa tài khoản.
4. Mở MOS Trainer trên cùng máy và đăng nhập bằng tên tài khoản, mật khẩu học viên. Ứng dụng tự kết nối dịch vụ tài khoản.

Chạy thủ công trong thư mục này bằng `php setup.php` rồi `php -S 127.0.0.1:8765 -t public`. Lệnh đầu tạo tài khoản quản trị với mật khẩu ngẫu nhiên và in thông tin đăng nhập. Nếu đã có quản trị viên, lệnh giữ tài khoản đó. PHP cần có `pdo_sqlite` và `mbstring`.

## Dùng gói quản trị viên tạo sẵn trên hosting

Giải nén gói cấp riêng vào thư mục `Webadmin` đang chạy. Gói cập nhật trang đăng nhập và cung cấp tệp khởi tạo tài khoản có mật khẩu đã băm. Nếu hosting đặt `MOS_DATA_DIR` riêng, đặt `first-admin.json` vào thư mục dữ liệu đó. Giữ nguyên cơ sở dữ liệu `accounts.sqlite`.

Mở `Webadmin/public/` để khởi tạo quản trị viên và đăng nhập bằng thông tin bàn giao riêng. Gói chỉ tạo quản trị viên đầu tiên, giữ nguyên tài khoản hiện có và tự dọn tệp khởi tạo sau khi dùng. Tệp `first-admin.json` phải nằm trong thư mục dữ liệu được bảo vệ.

## Máy học viên khác

Dùng hai địa chỉ cho máy chủ PHP. Địa chỉ quản trị trỏ vào `Webadmin/public` và dành cho quản trị viên. Địa chỉ dịch vụ học viên dùng HTTPS và trỏ vào `Webadmin/student-api`, thư mục chỉ chứa điểm kết nối `api.php`. Cả hai cần cùng trỏ `MOS_DATA_DIR` về một thư mục dữ liệu có quyền ghi. Nếu dùng FastCGI, chuyển header `Authorization` cho PHP.

Trước khi phát bản học viên, quản trị viên tạo tệp `account-api.txt` cạnh `MosTrainer.exe`. Tệp chứa một dòng là URL đầy đủ của **dịch vụ đăng nhập học viên**, ví dụ `https://dangnhap.example.edu/api.php`. Có thể đóng gói bản học viên kèm cấu hình bằng `python tools/package_legacy.py --student-only --account-api https://dangnhap.example.edu/api.php` từ thư mục mã nguồn. Địa chỉ trong ví dụ cần được thay bằng địa chỉ dịch vụ đang vận hành. Phát thư mục hoặc ZIP `MosTrainer_HocVien` đã cấu hình cho lớp.

Trên cùng máy, ứng dụng mặc định dùng dịch vụ do `Start-Webadmin.cmd` mở. Bản nâng cấp cũng nhận cấu hình kết nối đã lưu từ phiên bản cũ khi chưa có `account-api.txt`. Học viên chỉ nhìn thấy tên đăng nhập và mật khẩu.

MOS Trainer kiểm tra quyền trước khi xem đề, bắt đầu hoặc mở lại bài. Quyền vừa thay đổi được áp dụng ở lần kiểm tra tiếp theo. Khóa tài khoản và đặt lại mật khẩu sẽ thu hồi phiên đăng nhập. Mỗi phiên học viên có thời hạn 12 giờ. Bài lưu và bảng điểm trên máy Windows nằm theo từng tài khoản trong `%LOCALAPPDATA%\MosTrainer\Accounts`. Quyền quản lý việc mở phần thi trong MOS Trainer. Tệp Office đã được lưu riêng trên máy có thể được mở trực tiếp theo quyền của Windows.

## Bảng điểm học viên

- Đăng nhập quản trị rồi mở **Bảng điểm** (`?scores=1`). Từ trang **Tài khoản**, chọn **Xem điểm** để xem riêng một học viên. Có thể tìm theo tên, tài khoản, tên bài và lọc theo môn hoặc kết quả. Trên điện thoại, mở **Tìm kiếm và lọc điểm**. Chọn **Làm mới** để xem lượt nộp mới.
- Triển khai bản Webadmin có cả `app/scores.php`, `app/scoreboard.php`, `public/api.php`, `public/index.php` và CSS cùng phiên bản trước khi cập nhật phần mềm học viên. Nếu tách hosting của API và trang quản trị, cập nhật cả hai và dùng chung thư mục dữ liệu. Giữ nguyên `accounts.sqlite` và cấu hình `MOS_DATA_DIR`. Bảng `exam_scores` được tạo khi ứng dụng mở cơ sở dữ liệu.
- Ứng dụng Windows gửi kết quả sau khi nộp và chấm xong. Việc lưu nháp, xem mẫu, chấm riêng câu hoặc xem thử điểm project không tạo lượt nộp. Lịch sử CSV từ các bản cũ không được tải lên. Điểm chưa gửi được giữ tại thư mục `PendingScores` của tài khoản trên máy làm bài và được thử lại khi đăng nhập hoặc gửi bài tiếp theo.
- Điểm và ngưỡng đạt 70% được tính từ trạng thái từng câu do máy học viên báo về. Máy chủ không nhận tài liệu Office để chấm lại. Giờ nộp lấy theo đồng hồ máy học viên và hiển thị theo giờ Việt Nam. Đây là bảng theo dõi luyện tập, dữ liệu đầu vào chưa được xác minh độc lập trên máy chủ.
