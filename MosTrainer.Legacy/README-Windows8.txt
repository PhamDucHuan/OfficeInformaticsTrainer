MOS TRAINER — BẢN DÀNH CHO WINDOWS 8 / WINDOWS 8.1

CÁCH CHẠY
1. Giải nén toàn bộ bộ chạy vào một thư mục, ví dụ C:\MosTrainer.
2. Giữ MosTrainer.exe, MosTrainer.exe.config, các DLL và thư mục Exams cùng nhau.
3. Máy quản trị mở Webadmin\Start-Webadmin.cmd và xem Webadmin\README.md.
4. Quản trị viên tạo tài khoản học viên và cấp quyền cho từng phần thi.
5. Mở MosTrainer.exe và đăng nhập bằng tên tài khoản, mật khẩu được cấp.
   Quản trị viên cấu hình sẵn điểm kết nối nếu dùng máy chủ riêng. Xem Webadmin\README.md.

YÊU CẦU
- Windows 8: cài .NET Framework 4.6.1.
- Windows 8.1: cài .NET Framework 4.6.1 trở lên; có thể dùng 4.8.
- Bản chạy là AnyCPU, dành cho Windows 32-bit và 64-bit.
- Các phần thực hành trực tiếp cần Microsoft Word, Excel, PowerPoint bản desktop
  đã cài và hoạt động trên hệ điều hành đó.

PHẠM VI OFFICE
Việc chuyển app sang .NET Framework không thay đổi yêu cầu của Microsoft Office.
Microsoft Office 2019 yêu cầu Windows 10/11; bản app này không giúp cài Office 2019
trên Windows 8/8.1. Khi dùng một bản Office khác, các tính năng chỉ có trong Office
2019 có thể chưa thực hiện/chấm được và cần đối chiếu thêm.

CHỨC NĂNG
Giữ các nhóm CNTT và MOS, câu hỏi/đề gốc, logo, chuyển project trong bài thi thử,
lưu/mở lại bài, reset, chấm câu và Hoàn thành.
Project ôn luyện chấm trên 100 điểm, đạt 70; bài thi thử trên 1.000 điểm, đạt 700.
Phần chưa xác minh được vẫn được ghi Cần đối chiếu.

KIỂM CHỨNG
Bản này biên dịch theo API .NET Framework 4.6.1. Đã thử CLR .NET Framework thật
trên máy phát triển với giao diện, lưu/mở lại, reset, tính điểm và Office thật.
Chưa có lượt kiểm thử trực tiếp trên hệ điều hành Windows 8 hoặc Windows 8.1.
Thư mục Exams giữ hiện trạng dữ liệu: các project thiếu file thực hành gốc vẫn
cần được bổ sung; bản tương thích không tạo dữ liệu mẫu thay cho file gốc.

TÀI LIỆU MICROSOFT
.NET Framework theo từng Windows:
https://learn.microsoft.com/en-us/dotnet/framework/install/on-windows-and-server
Office 2019 và hệ điều hành:
https://learn.microsoft.com/en-us/office/2019/overview

BUILD TỪ MÃ NGUỒN (TRÊN MÁY PHÁT TRIỂN)
dotnet build MosTrainer.Legacy/MosTrainer.Legacy.csproj -c Release
python tools/package_legacy.py

Bản .NET 8 hiện có vẫn được build từ MosTrainer/MosTrainer.csproj.
