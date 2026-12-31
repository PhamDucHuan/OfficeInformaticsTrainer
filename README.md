# MOS Trainer – phần mềm luyện thi MOS (Word · Excel · PowerPoint)

Ứng dụng Windows hoạt động theo cách của GMetrix: mở **Office thật** cho học viên làm bài,
thanh đề bài gắn ở đáy màn hình. Bấm **Hoàn thành** để chấm và xem kết quả trong app:
project ôn luyện trên 100 điểm (đạt từ 70), bài thi thử trên 1.000 điểm (đạt từ 700).

## Cách chấm điểm

```
File mẫu ──copy──▶ thư mục tạm ──mở bằng Word/Excel/PowerPoint (COM)──▶ học viên làm bài
                                                                          │
exam.json (tiêu chí) ──▶ Grader đọc Document/Workbook/Presentation ◀──────┘
                          (style, công thức, bảng, biểu đồ, hiệu ứng…) ──▶ điểm + nhận xét
```

- Chấm **kết quả cuối cùng**, không phụ thuộc học viên làm bằng chuột, ribbon hay phím tắt.
- Dùng late-binding (`dynamic`) nên chạy được với Office 2016, 2019, 2021 và Microsoft 365, bản tiếng Anh lẫn tiếng Việt.
- Style trong Word được so theo style dựng sẵn (Heading 1 = "Đầu đề 1"), công thức Excel được so theo tên hàm tiếng Anh.

## Yêu cầu

- Windows 10/11, **Microsoft Office bản desktop** đã kích hoạt
- [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0) để build (máy học viên chỉ cần .NET 8 Desktop Runtime, hoặc dùng bản self-contained)

### Bản tương thích Windows 8 / 8.1

`MosTrainer.Legacy/MosTrainer.Legacy.csproj` dùng chung mã nguồn và build thành
ứng dụng .NET Framework 4.6.1 AnyCPU. Windows 8 cần Framework 4.6.1; Windows 8.1
có thể dùng 4.6.1 hoặc 4.8. Bộ chạy nằm trong `dist/releases/<version>/MosTrainer_HocVien.zip`.
Giải nén cả bộ và mở `MosTrainer.exe`, giữ các DLL/config và thư mục Exams đi kèm.
Máy học viên chạy bản này không cần .NET 8.

Build riêng bằng `dotnet build MosTrainer.Legacy/MosTrainer.Legacy.csproj -c Release`.
Xem quy trình phát hành bên dưới. Kiểm thử CLR Framework và .NET hiện
tại dùng `tools/LegacyCompatibilityTests`; chưa có lượt chạy trực tiếp trên OS 8/8.1.

Đây là tương thích của app. Microsoft Office 2019 vẫn cần Windows 10/11; trên máy cũ
cần bản Office desktop chạy được trên hệ điều hành đó. Xem hướng dẫn trong bộ chạy.

## Build & chạy

```powershell
cd MosTrainer
dotnet run                       # chạy thử
dotnet publish -c Release -r win-x64 --self-contained true -o ..\publish
```

Copy thư mục `publish` sang máy phòng lab rồi chạy `MosTrainer.exe`. Thư mục `Exams` đi kèm.
Lịch sử điểm được lưu ở `Documents\MOS Trainer\ket-qua.csv`.

### Build và kiểm thử

Chạy điểm nhập thống nhất từ thư mục gốc:

```powershell
.\build.ps1
.\test.ps1
.\test.ps1 -Office
python tools/validate_exams.py
```

`build.ps1` kiểm tra toàn bộ `exam.json`, sau đó build cả bản .NET 8 và bản
.NET Framework legacy. `test.ps1` chạy bộ test nền không mở Office; `test.ps1 -Office`
bổ sung test Office cho MOS 2016 và MOS 2019. Gói phát hành tự kiểm tra không chứa
`accounts.sqlite` hoặc `first-admin.json`. Test phát hành dùng Python 3.11 trở lên.

### Phát hành Windows và quay lại phiên bản cũ

Chạy ở thư mục gốc của bản Git trên Windows với Python 3.11+, .NET 8 SDK và
Windows PowerShell 5.1. Thay phiên bản và địa chỉ dịch vụ trong ví dụ trước khi dùng.

```powershell
python -B tools/release.py check
python -B tools/release.py build --version 1.2.0 --account-api https://dangnhap.example.edu/api.php
python -B tools/release.py verify --version 1.2.0
python -B tools/release.py rollback --version 1.1.0
```

- `check` kiểm tra tệp Git, xác thực toàn bộ đề, build sạch .NET 8 và Legacy,
  chạy test desktop, thi thử, tiêu chí và phát hành. Log in thời gian build hai bản.
  `build` tự chạy lại các bước này trước khi đóng gói. Chỉ cần một lệnh `build`.
- Mỗi lượt dùng thư mục riêng trong `dist/.build-*`. Khi kết thúc hoặc có lỗi,
  script dọn đầu ra biên dịch, báo cáo và tệp tạm của lượt đó. Các phiên bản
  đã phát hành và báo cáo phát triển trước đây được giữ lại. Mỗi phiên bản chỉ ghi một lần.
- `dist/releases/<version>/MosTrainer_HocVien.zip` chứa ứng dụng Legacy AnyCPU,
  thư viện và đề thi. Đưa tài nguyên mới vào Git trước khi phát hành.
  Bỏ `--account-api` để dùng thiết lập của ứng dụng. Script chỉ tạo `account-api.txt`
  từ tham số rõ ràng, chấp nhận HTTPS hoặc HTTP nội bộ trên localhost.
- `Webadmin.zip` chỉ dành cho quản trị viên. Giải nén và làm theo
  [hướng dẫn Webadmin](Webadmin/README.md). Gói chỉ chứa mã và tài nguyên theo danh sách cho phép.
  Tệp Access trong đề CNTT nâng cao số 13 là dữ liệu thực hành được phép.
- `manifest.json` ghi phiên bản, thời gian UTC, người ký nếu có, tên, số byte
  và SHA-256 của mỗi ZIP cùng từng tệp bên trong. `verify` đọc lại toàn bộ hai ZIP
  và đối chiếu manifest. Với bản chưa ký, cần lấy manifest từ nguồn tin cậy.
- `dist/current.json` chỉ tới thư mục đang được phát hành. Khi phân phối, đọc
  trường `directory` theo đường dẫn tương đối từ `dist`. `rollback` kiểm tra
  phiên bản đích rồi thay tệp chỉ dẫn trong một thao tác. Nếu kiểm tra lỗi,
  phiên bản hiện tại được giữ nguyên. Các máy đã cài, bài làm và cơ sở dữ liệu
  không bị thay đổi. Phát lại ZIP đã chọn cho máy cần hạ phiên bản.
- Lệnh cũ `python tools/package_legacy.py` cũng chạy luồng phát hành mới.
  Thêm `--student-only` để tạo riêng bản thử tại `dist/previews/<version>`,
  giữ nguyên `current.json`. Có thể dùng `--destination` với thư mục mới trong `dist`.

**CI và chữ ký.** [Workflow Windows](.github/workflows/windows.yml) chạy kiểm tra
trên mỗi push nhánh và pull request. Tag dạng `v1.2.0` hoặc chạy thủ công trên
nhánh mặc định sẽ tạo hai artifact riêng, lưu 30 ngày. Chỉ chuyển ZIP học viên
cho lớp. Muốn khôi phục từ CI, tải cả hai artifact và ghép nội dung cùng phiên bản
vào `dist/releases/<version>` trước khi chạy `rollback`. Lưu bản cần giữ lâu hơn ở kho riêng.

- Cấu hình GitHub Actions variable `MOS_ACCOUNT_API` nếu dùng dịch vụ từ xa.
  Giới hạn quyền tạo tag phát hành. Đặt PFX dạng Base64 và mật khẩu trong
  Actions secrets `MOS_SIGN_PFX_BASE64`, `MOS_SIGN_PASSWORD`. Có thể ghim chứng thư
  bằng variable `MOS_SIGN_THUMBPRINT` và đặt `MOS_SIGN_TIMESTAMP_URL` cho EXE.
- Trên máy cá nhân, đặt `$env:MOS_SIGN_THUMBPRINT` bằng thumbprint 40 ký tự
  của chứng thư ký mã có khóa riêng trong `Cert:\CurrentUser\My`, hoặc dùng cặp
  biến môi trường PFX và mật khẩu. EXE dùng Authenticode SHA-256. Mỗi ZIP và
  manifest có chữ ký CMS tách rời `.p7s`. Giữ chữ ký cạnh tệp gốc.
- Thiếu cấu hình ký sẽ tạo bản chưa ký. Đặt thumbprint để bắt buộc ký và
  kiểm tra đúng người ký. Ký hoặc kiểm tra thất bại sẽ dừng phát hành.
  CI dùng chứng thư tạm để kiểm thử việc từ chối chữ ký chưa được tin cậy.

### Độ ổn định desktop

Luồng mở bài, preview và xử lý bài nộp được tách khỏi phần dựng form trong các
partial `MainForm.Exams.cs` và `MainForm.Submissions.cs`. `OfficeSession.State`
cho biết session đang `Created`, `Starting`, `Ready`, `Busy`, `Faulted` hay
`Disposed`. Các lời gọi COM bị Office từ chối vì đang bận được retry tối đa 3
giây; thao tác COM đã bắt đầu nhưng bị treo bên trong Office không thể bị hủy an
toàn từ cùng tiến trình.

Bộ chấm đo thời gian theo từng loại tiêu chí. Dùng `Grader.TimingSnapshot()` để
đọc số lần chạy, tổng thời gian, thời gian lớn nhất và số lần vượt ngưỡng 250 ms;
tiêu chí chậm cũng phát `Trace` warning. `test.ps1` chạy các test ranh giới COM
giả lập và kiểm tra worker chấm bài trên STA.

### Dung lượng khi phát triển

Hai bản ứng dụng .NET 8 và Legacy vẫn đóng gói đầy đủ `Exams`. Các công cụ trong
`tools` đọc chung `MosTrainer/Exams` từ thư mục gốc dự án. Khi chạy kiểm thử từ
thư mục gốc, truyền `.` theo các ví dụ bên dưới. Khi thêm công cụ, hãy truyền
đường dẫn này cho `ExamLoader` hoặc `MainForm` vì `tools/Directory.Build.props`
đã tắt sao chép nội dung của dự án tham chiếu vào từng thư mục kiểm thử.

Các thư mục `bin` và `obj` là đầu ra có thể tạo lại bằng `dotnet build`.
Quy trình phát hành luôn tự build lại từ mã nguồn.

### Thi CNTT cơ bản, CNTT nâng cao và MOS

Menu trái có ba mục độc lập **Thi CNTT cơ bản**, **Thi CNTT nâng cao** và **Thi MOS**. Bộ lọc Word,
Excel, PowerPoint chỉ tìm trong mục đang chọn. Tên học viên được giữ khi chuyển mục.
Danh sách **Cấu trúc bộ đề** của CNTT dùng cùng kiểu hàng W · Microsoft Word,
E · Microsoft Excel, P · PowerPoint như **Ứng dụng** của MOS; cơ bản có thêm Windows.

Phân nhóm đề bằng trường `program` trong `exam.json`:

- `"program": "mos"`: các dự án MOS; đây cũng là mặc định của đề cũ chưa khai báo.
- `"program": "cntt-basic"`: bộ đề gồm Windows, Word, Excel và PowerPoint.
- `"program": "cntt-advanced"`: bộ đề gồm Word, Excel và PowerPoint; không có Windows.

Ba đề mẫu ban đầu thuộc MOS Office 365. Bộ đề CNTT được quản lý theo toàn bộ đề,
không dùng bộ lọc từng ứng dụng như MOS. **Hoàn thành** lưu/đóng các file của phiên
làm bài, chấm phần có tiêu chí và hiện kết quả trong cửa sổ chính. Câu thiếu tiêu chí
hoặc chưa xác minh được được ghi **Cần đối chiếu**.

Lịch sử ba mục được lưu riêng trong `Documents\MOS Trainer`:
`ket-qua.csv` cho MOS, `ket-qua-cntt-co-ban.csv` cho CNTT cơ bản,
`ket-qua-cntt-nang-cao.csv` cho CNTT nâng cao.
Nút **Kết quả đã làm** hiển thị lịch sử của mục đang chọn ngay trong cửa sổ chính.
Kết quả sau khi nộp bài có chấm điểm cũng xuất hiện tại đây, không mở cửa sổ kết quả
riêng. **Về danh sách bài thi** hoặc menu môn học đưa trở lại danh sách; phiên bản,
bộ lọc và tên học viên được giữ lại.

Bấm thẻ đề chỉ chọn đề và cập nhật thông tin ở phần dưới, không tự mở bài.
Các nút **Mở bài mẫu** và **Làm bài** luôn ở dưới danh sách khi cuộn:
**Mở bài mẫu** xem câu hỏi, đề gốc và hình mẫu trong app, không mở Office hay
tạo tệp làm bài; **Làm bài** mới bắt đầu thực hành đề đang chọn.

Tất cả luồng làm bài MOS, CNTT cơ bản và CNTT nâng cao đều đặt cửa sổ thực hành
phía trên, thanh đề phía dưới. Phần Windows dùng Explorer; Word, Excel và PowerPoint
dùng ứng dụng Office tương ứng. **Mở bài mẫu** vẫn xem nội dung trong app.

Chọn câu bằng các tab; đã bỏ hai nút Câu trước/Câu tiếp. **Chấm câu này** hiện
kết quả ngay dưới nội dung và đọc tài liệu Office đang mở, kể cả thay đổi chưa lưu.
Trong thanh đề MOS 2019 và CNTT, nút chấm nằm trên thanh trên cùng, ngay sau **Lưu project**. Vào **Luyện tập → Làm bài** mở sẵn câu đầu
và bật nút chấm ngay; nút không nằm trong cửa sổ chỉ xem bài mẫu.
Nút có trong cả Luyện tập và Thi thử; gợi ý vẫn tuân theo chế độ. Câu chưa có tiêu chí
được báo chưa hỗ trợ, không đánh dấu đúng/sai.

**Hoàn thành** có ở cả luyện tập và thi thử. Điểm chia đều theo toàn bộ số câu của
project ôn hoặc cả bài thi thử, kể cả project chưa mở làm. Câu đã xác nhận đúng mới
được cộng điểm; phần cần đối chiếu chưa được cộng và được nêu rõ ở kết quả. Mốc đạt
là 70% theo tỷ lệ thực, không nâng kết quả dưới 70% thành đạt vì làm tròn điểm.
Bài nộp được chấm từ các file đã lưu bằng một luồng Office riêng, không lưu các
thay đổi phát sinh khi đọc/chấm. Lịch sử ghi rõ điểm và thang điểm của từng lượt làm.

Thanh làm bài không có menu tệp. Bài thi thử MOS có danh sách chuyển project trên
thanh trên cùng; phần ôn luyện giữ nguyên cách chọn bài. **Lưu project** thay
cho nút về danh sách: lưu cả thay đổi chưa bấm Ctrl+S vào thư mục tạm Windows
`%TEMP%\MosTrainer\SavedProjects`, đóng các file của phiên làm bài rồi trở về
danh sách. Khi project có bản lưu, phần bên dưới hiện **Mở lại bài cũ** để tiếp tục
đúng tệp đã lưu và **Làm bài mới** để tạo bản từ file mẫu. Bài mới giữ nguyên bản
đã lưu trước đó; lựa chọn mở lại vẫn có sau khi khởi động lại app. Các bản
cũ đang mở sau Reset cũng được lưu vào `PreviousVersions` trước khi đóng. Tệp đi
kèm và thư mục con được giữ cùng bài làm; CNTT lưu chung các phần của cùng bộ đề.
Nếu lưu lỗi, cửa sổ đề vẫn mở để thử lại. Câu hỏi chỉ hiện sau khi file mở thành
công; mở lỗi có **Thử mở lại**.

**Reset project** nằm trên thanh tiêu đề MOS, cạnh **Thu gọn**. Với MOS 2019, nút này
mở một bản làm mới từ dữ liệu gốc, về câu đầu, xóa dấu hoàn thành và kết quả kiểm tra
của riêng project đang chọn. Bản làm trước và thay đổi chưa lưu vẫn được giữ trong
Office. Nếu mở bản mới lỗi, tiến độ và bản làm trước chưa bị thay thế. Project thiếu
file đầu vào được mở bằng một file trắng mới. Với bài MOS Office 365 có chấm điểm,
reset có xác nhận bỏ thay đổi trong file hiện tại và khởi động lại thời gian làm bài.

Nút và thẻ đề có hiệu ứng đổi màu nhẹ khi rê chuột/chọn đề; thanh tiến trình báo lúc
đang mở file. Các vùng danh sách dùng bộ đệm vẽ để giảm nhấp nháy. Hiệu ứng đổi màu
tắt khi Windows tắt hiệu ứng menu hoặc bật tương phản cao.

Thẻ CNTT ghi rõ **Cơ bản** hoặc **Nâng cao**, dùng logo Tin Học Cần Thơ thay
ô số phần. Logo vuông này cũng là biểu tượng cửa sổ và tệp `MosTrainer.exe`;
các kích thước icon Windows được đóng gói trong `Assets/tin-hoc-can-tho.ico`.

### Bộ đề CNTT kết hợp

Theo cấu trúc người dùng yêu cầu:

- **CNTT cơ bản**: 5 bộ đề; mỗi bộ có Windows, Word, Excel, PowerPoint theo thứ tự này.
- **CNTT nâng cao**: 24 bộ đề thực hành; mỗi bộ có Word, Excel, PowerPoint; không thi Windows.

Bấm thẻ bộ đề rồi bấm **Làm bài** để mở thanh đề ở dưới màn hình, cùng bố cục MOS.
Các tab Windows/Word/Excel/PowerPoint chuyển phần của cùng bộ đề và giữ dấu đã làm.
Ứng dụng hoặc Explorer được đặt phía trên thanh đề. **Tổng quan / Yêu cầu đề gốc**
đổi cách xem nội dung; **Phóng to đề / Cỡ thường** tăng vùng đọc ảnh PDF;
**Thu gọn / Hiện đề** dành thêm chỗ cho phần mềm thực hành.
Nguồn cơ bản là 5 thư mục trong `Giao bài hệ thống/Luyện đề`; nguồn nâng cao là
24 PDF thực hành cùng dữ liệu trong `BO DE THI UNG DUNG CNTT NANG CAO`.
Tám PDF trắc nghiệm dạng quét được giữ tại `Exams/cntt-advanced/tai-lieu-trac-nghiem`
để tham khảo, không tự ghép chúng thành đề thực hành ba phần.

Giữ PDF gốc và dữ liệu đi kèm trong `Resources` của từng bộ. Tab **Mẫu đề gốc**
hiển thị ảnh trích đúng phần, hỗ trợ chọn trang/hình và phóng to; các hình mẫu,
bảng biểu, sơ đồ trong PDF không bị mất khi trích văn bản. Hai đề cơ bản nguồn
dạng ảnh được giữ bằng hình phần đề, không lấy các chú thích chấm điểm làm câu hỏi.
Các yêu cầu trong cùng phần được trình bày thành một mục nội dung đầy đủ; số mục
không được báo là số câu hỏi gốc. Bản PDF gốc trong tài nguyên không bị chỉnh sửa.

Đề thi thử cơ bản thứ 5 không có yêu cầu Windows trong nguồn: mục Windows vẫn có
trong khung bộ đề và báo chưa có nội dung, ba phần Office còn lại đọc/làm được.
Không tự tạo câu Windows hay ghép Windows vào bộ nâng cao.
Các bộ này chấm phần đã có tiêu chí; phần còn thiếu được ghi **Cần đối chiếu** trong
kết quả. Điểm và thang điểm được ghi vào lịch sử khi bấm **Hoàn thành**.

Sau khi bấm **Làm bài**, app tự mở ứng dụng của phần đầu tiên có nội dung. Phần Windows
mở thư mục làm bài trong Explorer, dùng lại đúng cửa sổ khi mở lại; các phần Word, Excel, PowerPoint mở trực tiếp Microsoft Office
đã cài trên máy. Khi chuyển phần, ứng dụng tương ứng cũng tự mở. Có tệp mẫu thì
mở bản sao riêng; không có tệp mẫu thì tự tạo và lưu tệp trắng đúng định dạng.

Tất cả các phần dùng chung một thư mục bài làm trong
`Documents\MOS Trainer\Bai-luyen-CNTT-co-ban` hoặc `Bai-luyen-CNTT-nang-cao`.
Chuyển tab ứng dụng kích hoạt đúng tệp đang làm, giữ cả thay đổi chưa lưu. **Lưu project**
lưu bài vào thư mục tạm và đóng các file của phiên làm bài; tệp nguồn giữ nguyên.

Cấu trúc `exam.json` dùng `app: "combined"`, `studyOnly: true` và mảng `sections`.
Mỗi phần có `app`, `template`, `resourcesFolder`, `tasks`; mỗi mục yêu cầu có thể
có `images` trỏ tới hình đề gốc. Loader bắt buộc đủ bốn phần với cơ bản, ba phần
với nâng cao, không trùng phần. Đề CNTT cũ một ứng dụng được bọc vào đúng phần
trong cấu trúc kết hợp, giữ câu hỏi và liên kết dữ liệu cũ.

Kiểm tra cấu trúc, dữ liệu nguồn và luồng chuyển phần:

```powershell
dotnet run --project tools/CnttCombinedTests/CnttCombinedTests.csproj -- .
dotnet run --project tools/StudyLaunchTests/StudyLaunchTests.csproj -- .
# Kiểm tra reset MOS, trạng thái mở lỗi/thử lại và hiệu ứng giao diện:
dotnet run --project tools/ProjectResetTests/ProjectResetTests.csproj -- .
dotnet run --project tools/ProjectResetTests/ProjectResetTests.csproj -- . --office
# Kiểm thử mở Office thật, cần Microsoft Word, Excel và PowerPoint desktop:
dotnet run --project tools/StudyLaunchTests/StudyLaunchTests.csproj -- . --office
dotnet run --project tools/StudyLaunchTests/StudyLaunchTests.csproj -- . --cntt-office
# Kiểm tra bố cục ba bài MOS Office 365 có chấm điểm (không nộp điểm thử):
dotnet run --project tools/StudyLaunchTests/StudyLaunchTests.csproj -- . --graded-office
```

Chi tiết nhập đề ở `artifacts/cntt-import`; kiểm thử tự mở ứng dụng ở
`artifacts/study-launch-tests`.

Trên **Trang chủ MOS**, chọn trực tiếp thẻ môn trong nhóm **Microsoft 365 Apps**,
**Microsoft Office 2019** hoặc **Microsoft Office 2016**. Mỗi thẻ hiển thị số bài ôn
và số bài thi thử hiện có. Chọn **Nhóm theo → Môn học** để xem các phiên bản cạnh nhau.
Ô tìm kiếm trên trang chủ tìm theo môn, phiên bản hoặc bài thi. Khi đã mở một môn,
ô tìm kiếm lọc các bài trong danh sách hiện tại. Bài làm mở bằng Office đã cài trên máy.

Để bổ sung đề, đặt thư mục đề mới (gồm `exam.json` và file mẫu) bên trong `Exams`.
Ví dụ metadata cho đề Word 2019:

```json
{
  "id": "word-2019-01",
  "program": "mos",
  "officeVersion": "2019",
  "app": "word"
}
```

Giữ các trường `title`, `template`, `timeMinutes` và `tasks` như cấu trúc đề hiện có.
`officeVersion` nhận `365`, `2019` hoặc `2016`; đề cũ chưa khai báo mặc định là `365`.
Thêm đề 2016/2019 không làm chúng xuất hiện trong Office 365 hoặc hai nhóm CNTT.

### Bộ ôn luyện MOS 2016 tiếng Việt

Vào **Thi MOS → Office 2016**, chọn môn và tìm theo tuần, “Tại lớp”, “Về nhà” hoặc “CLC”.
Mỗi lượt MOS 2016 có một thư mục làm bài riêng trong `Documents\OfficeTrainer`.
Chọn **Tài nguyên** để mở đúng thư mục, lưu bản sao và tệp xuất ở đây. Nếu đề yêu cầu
tạo thư mục con, hãy tạo trong thư mục của lượt hiện tại. Ví dụ, PowerPoint bài 3
yêu cầu lưu `MyPDF.pdf` vào thư mục `T2_HOTEN_MSSV` của câu 1.
Trong **Cài đặt → Chọn thư mục**, chọn thư mục cha rồi bấm **Lưu cài đặt**.
Ứng dụng tạo `OfficeTrainer` bên trong thư mục đó từ lần mở bài tiếp theo.
**Lưu project** giữ bài để làm tiếp. Sau khi chấm xong, ứng dụng dọn thư mục tạm
của lượt đã nộp, giữ thư mục gốc, bản lưu riêng và bảng điểm. Nếu tệp vẫn đang
được Office sử dụng, ứng dụng thông báo đường dẫn còn lại.
Trong chế độ đào tạo, dùng **Chấm câu này** để kiểm tra từng bước và **Chấm project** để xem điểm tạm.
Với bước chỉ tồn tại khi Office đang mở hoặc sẽ bị thay đổi ở câu kế tiếp, hãy chấm ngay sau khi làm.
Riêng Excel Project 2 câu 5, 7 và Project 3 câu 6, lưu sổ tính thứ hai cùng thư mục
với bài làm. Trong Project 4, mở Calendar.xltx rồi lưu thành CalendarVer2016.xlsx
trong thư mục bài làm. Giữ cả hai sổ mở trong cùng phiên Excel và chấm ngay trước khi đóng.
Một số bài về Ribbon cần xuất tùy chỉnh sang Word.exportedUI hoặc Excel.exportedUI
trong **Tài nguyên**. Phần mềm chỉ đọc tệp xuất. Hãy lưu riêng cấu hình cá nhân trước
khi thực hành để có thể khôi phục sau bài.
Nếu đề yêu cầu lưu, nhấn Ctrl+S trước khi chấm. Mỗi lần lưu chỉ ghi nhận cho một câu trong phiên.
Làm lại project sẽ xóa những kết quả trung gian đã ghi nhận.

Chọn **Tổng hợp → Kết thúc bài** để lưu và xem điểm. Như MOS 2019, điểm luyện tập bằng số câu
đạt trọn vẹn chia tổng số câu rồi nhân 100. Tỉ lệ thực tế từ 70% là đạt. Câu sai tiêu chí bắt buộc
được tính sai. Câu còn cần đối chiếu chưa được cộng điểm. Khi số câu chờ có thể thay đổi kết luận,
phần mềm hiện **Cần đối chiếu**. Với bài có nhiều câu như vậy, điểm hiển thị chỉ là phần được xác nhận.

| Môn | Có tiêu chí tự động cho cả câu | Kiểm tra một phần | Cần đối chiếu toàn bộ |
| --- | ---: | ---: | ---: |
| Word | 612 | 0 | 0 |
| Excel | 830 | 0 | 0 |
| PowerPoint | 33 | 0 | 0 |

Trong Word Project 12 câu 1 và Project 14 câu 8, 10, bấm **Chấm câu này** hai lần
trong cùng phiên, lần lượt sau mỗi trạng thái yêu cầu. Lần đầu ghi nhận bước đầu tiên.
Lần sau mới tính điểm. Với những câu có **Phần chấm bổ sung**, làm theo hướng dẫn
đó để bộ chấm nhận diện đúng kết quả. Ví dụ, thao tác tùy chỉnh thanh công cụ được
kiểm tra qua tệp cấu hình xuất từ Office. Các mẫu trang trí được kiểm tra qua nội dung,
vị trí, trường và thành phần đồ họa mà Office lưu lại. Hai mẫu khác nhau có thể cùng
thỏa mãn các tiêu chí này.

Các bài Word đối chiếu cả trang với PDF dùng số trang, tỉ lệ khổ giấy và so sánh bố cục theo
vùng. Kết quả gần ngưỡng cần kiểm tra bằng mắt vì phông chữ hoặc phiên bản Word có thể làm lệch dòng.

| Môn | Bài | Câu và yêu cầu | Cách làm |
| --- | ---: | ---: | --- |
| Word | 67 | 612 | Mở văn bản tương ứng và so với PDF hoặc tài liệu mẫu đi kèm. |
| Excel | 40 | 830 | Làm trên bản sao của sổ tính, giữ nguyên dữ liệu, trang yêu cầu và hình minh họa. |
| PowerPoint | 3 | 33 | Bắt đầu từ tệp trắng. Hai bài đầu có thẻ hình mẫu. Bài 3 dùng dàn bài Word. |

Word tuần 1 tách riêng hai câu soạn thảo. Các thao tác Windows vẫn nằm trong PDF tham khảo.
Word Project 64–67 có 130 câu dựa trên 22 văn bản bị thiếu. Mỗi tuần có một tài liệu
**Mô phỏng** dùng chung cho các câu và có thể dùng ảnh khác với đề đầu tiên.
Các bảng Excel chứa đề gốc vẫn nằm trong Tài nguyên. Những câu có nhãn
**Thực hành tương đương** chấm theo yêu cầu thay thế đang hiển thị. Ví dụ, thay cho
việc quan sát hộp thoại in, học viên đặt trang in và nhập thứ tự trang theo cách in yêu cầu.
Các bài theo hình mẫu kiểm tra những thuộc tính cụ thể của đối tượng, không so từng điểm ảnh.
Excel Project 34 và 36 mở bản luyện riêng đã bỏ ba thiết lập có sẵn đáp án trong sổ gốc.

Dữ liệu nằm trong `MosTrainer/Exams/mos-2016`. Công cụ `tools/Mos2016Import/import.py`
dùng PyMuPDF khi nhập lại từ nguồn. Phần mềm học viên không cần Python.
Sau khi nhập vào thư mục mới, chạy `python tools/Mos2016Import/starters.py --bank THU_MUC_MOS_2016`
(cần python-docx) rồi chạy `python tools/Mos2016Import/criteria.py --bank THU_MUC_MOS_2016` để gắn tiêu chí.
Chạy `python tools/Mos2016Import/criteria.py --check` để kiểm tra dữ liệu trong dự án mà không ghi tệp.
Để kiểm thử trực tiếp, đóng Word, Excel và PowerPoint rồi chạy
`dotnet run --project tools/Mos2016GradingTests -c Release -- . --office`.
Công cụ chấm bản sao chưa làm, thử công thức tham chiếu, kết quả dán tĩnh, công thức sai
và một số bài làm đúng/sai theo từng môn. Báo cáo bài chưa làm ở
`artifacts/mos2016-audit/baseline.jsonl`. Thêm `excel`, `word` hoặc `powerpoint`
ở cuối lệnh để chạy riêng một môn. Lượt chạy riêng ghi vào `subset.jsonl`.
Nếu đổi đề gốc, cần đối chiếu lại giá trị Excel trong `values.json` và chạy lại `layout.py` cho các PDF mẫu.
Kiểm thử bằng `dotnet run --project tools/StudyLaunchTests -- . --mos-2016` và
`dotnet run --project tools/CompletionTests -- .`.

### Bộ câu hỏi giáo trình MOS 2019

Đã nhập nguyên đề và hướng dẫn từ `Giao_trinh_MOS_2019.docx`, mục W7/W8,
E7/E8 và P6/P7. Mỗi môn Word, Excel và PowerPoint có:

- **Ôn luyện**: 8 project, mỗi project 8 câu (64 câu).
- **Bài thi thử 1**: 7 project, mỗi project 5 câu (35 câu).
- **Bài thi thử 2**: 7 project, mỗi project 5 câu (35 câu).

Tổng cộng **66 project, 402 câu**. Các câu hỏi tổng hợp và lý thuyết ở những mục
khác của giáo trình không thuộc 402 câu này. Không tự thêm nội dung, địa chỉ URL,
số liệu hay thời lượng mà đề gốc chưa quy định.

Vào **Thi MOS → Office 2019**, bấm một trong ba nút **Ôn luyện**, **Bài thi thử 1**,
**Bài thi thử 2**, chọn môn, chọn thẻ bài rồi bấm **Làm bài**. Mỗi môn có một thẻ cho
mỗi bài thi thử, gồm 7 project và 35 câu. Bộ lọc cập nhật ngay danh sách,
tiêu đề nhóm và số bài. Thẻ ôn luyện được đánh số **Bài ôn 1–8**; thẻ thi thử
ghi rõ **Bài thi thử 1/2**, tổng số project và câu hỏi.
Sau khi bấm **Làm bài**, Word, Excel hoặc PowerPoint thật tự mở với bản sao của
project đang chọn. Office nằm phía trên; thanh đề ở dưới có **Tổng quan**,
các tab **Câu 1–8** (hoặc 1–5 trong bài thi thử), kiểm tra câu, đánh dấu và hướng dẫn.
Chuyển câu giữ nguyên tài liệu đang làm. Trong bài thi thử, dùng danh sách trên
thanh đề để chuyển giữa 7 project; mỗi project có thư mục riêng,
quay lại dùng đúng tài liệu và giữ cả thay đổi chưa lưu. **Thu gọn / Hiện đề**
đổi diện tích dành cho Office; **Lưu project** lưu tất cả project đã làm của bài thi,
đóng file và trở về danh sách. **Mở lại bài cũ** trở lại project đang làm khi lưu,
đồng thời giữ cả các project đã lưu mà chưa mở trong phiên tiếp tục. **Làm bài mới**
tạo một lượt thi mới cho toàn bộ project và giữ các bản lưu cũ.
Ôn luyện cho xem hướng dẫn; trong bài thi thử, xem hướng dẫn từng câu tại kết quả
sau khi **Hoàn thành**. Điểm đã chấm và các câu cần đối chiếu được hiển thị riêng,
lưu vào lịch sử của nhóm thi tương ứng. Ba đề Office 365 dùng tiêu chí hiện có.

Kiểm tra bộ lọc bằng thao tác bấm nút, đánh số bài và luồng kết quả trong cùng cửa sổ:

```powershell
dotnet run --project tools/CatalogNavigationTests/CatalogNavigationTests.csproj -- .
```

Kết quả tại `artifacts/catalog-navigation-tests/results.json`. Màn hình kết quả có
thanh cuộn khi cửa sổ nhỏ để không mất danh sách câu; lịch sử ưu tiên các cột học viên,
dự án, điểm và kết quả khi chiều rộng không đủ.

Thư mục dữ liệu người dùng cung cấp có file chính cho 22/24 project ôn:
Word đủ 8, Excel đủ 8, PowerPoint có 6 (thiếu file chính Project 1 và Project 8).
Các file phụ như `Instructor.csv`, `Glasses.obj`, `Logistics Services.pptx`,
`Lecturers.docx`, ảnh và các workbook đi kèm được giữ đúng nội dung/thư mục.
Chưa có file chính cho 42 project của các bài thi thử trong thư mục được cung cấp.
Các project thiếu file vẫn có đủ đề/hướng dẫn; **Làm bài** mở tài liệu trắng đúng
ứng dụng và thông báo chưa có file đầu vào. Tài liệu trắng không thay thế dữ liệu
mẫu cần có để thực hiện các câu phụ thuộc nội dung sẵn.

**Làm bài** tự tạo bản sao cùng tài nguyên trong
`Documents\MOS Trainer\Bai-luyen-2019`, rồi mở bằng Office đã cài trên máy.
Trong menu **Tệp bài làm**, **Mở lại Word/Excel/PowerPoint** đưa bài đang làm lên trước.
**Thư mục bài làm** mở nơi lưu bản sao này. Cửa sổ đề không đóng tài liệu Office
khi kết thúc đọc đề; lưu bài trong Office như bình thường. Tệp nguồn được giữ nguyên.
Để bổ sung file còn thiếu vào bộ cài, đặt file dưới thư mục `Resources` của đúng
project và cập nhật trường `template` tương ứng trong `exam.json`.

Luồng này đối chiếu video `gmetrix.mp4`: vùng thực hành Office phía trên,
Overview/Task ở dưới và chuyển câu trên cùng tài liệu. Kiểm tra MOS với Office thật:

```powershell
dotnet run --project tools/StudyLaunchTests/StudyLaunchTests.csproj -- . --mos-office
dotnet run --project tools/StudyLaunchTests/StudyLaunchTests.csproj -- . --question-check-office
```

Kết quả: `artifacts/study-launch-tests/mos-office-results.json`.

Nhập lại bộ đề bằng công cụ có kiểm tra đủ 402 câu trước khi ghi:

```powershell
dotnet run --project tools/Mos2019Import/Mos2019Import.csproj -- "<giáo-trình.docx>" "<thư-mục-dữ-liệu>" .
dotnet run --project tools/Mos2019Tests/Mos2019Tests.csproj -- . "<giáo-trình.docx>" "<thư-mục-dữ-liệu>"
```

Dữ liệu nằm trong `MosTrainer/Exams/mos-2019/<môn>/<practice|mock-1|mock-2>/project-XX`.
`studyOnly: true` xác định bộ tự luyện; `category`, `projectNumber` và
`sourceReference` giữ đúng nhóm và vị trí trong giáo trình. Chỉ bật chấm tự động
khi đã xây dựng và kiểm thử đủ tiêu chí trên file thực hành của project.

Kiểm tra phân nhóm, tính tương thích đề cũ và tách dữ liệu kết quả:

```powershell
dotnet run --project tools/ProgramSplitTests/ProgramSplitTests.csproj -- .
```

### Chỉnh giao diện dùng chung

Đổi màu và phông chữ trong [Webadmin/public/theme.css](Webadmin/public/theme.css). Ví dụ, đổi giá trị `--brand` một lần để cập nhật màu chính trên Windows và Webadmin. Giữ tên biến, dùng mã màu `#RRGGBB` và kết thúc mỗi khai báo bằng dấu chấm phẩy. Biến `--font` nhận một tên phông Windows trong dấu ngoặc kép.

| Cần chỉnh | Nơi sửa |
|---|---|
| Màu, phông chữ | [theme.css](Webadmin/public/theme.css) |
| Kiểu nút, chữ, điều hướng và cửa sổ Windows | [Theme.cs](MosTrainer/UI/Theme.cs) |
| Đồng hồ, thanh câu hỏi, vùng đề và nút thao tác MOS/CNTT | [ExamToolbar.cs](MosTrainer/UI/ExamToolbar.cs) |
| Tìm kiếm, danh sách, chi tiết và nút cuối trang kết quả | [ReviewUi.cs](MosTrainer/UI/ReviewUi.cs) |
| Bố cục trình duyệt và điện thoại | [admin.css](Webadmin/public/admin.css) |

Hai dự án Windows nhúng cùng tệp CSS vào ứng dụng khi build. Sau khi sửa giao diện, build lại và cập nhật bản học viên. Máy học viên không cần cài Webadmin. Khi cập nhật trang quản trị, đưa cả `theme.css` và `admin.css` vào thư mục `public` của cùng bản web.

Chạy `dotnet run --project tools/ReviewUiTests -c Release -- .` để kiểm tra giao diện kết quả và đối chiếu tệp nhúng. Chạy `dotnet run --project tools/MosVideoUiTests -c Release -- .` và `dotnet run --project tools/QuestionLayoutTests -c Release -- .` để kiểm tra thanh câu hỏi.

### Giao diện theo bố cục GMetrix SMS

- Màn hình chọn bài có menu bên trái, bộ lọc Word/Excel/PowerPoint và thẻ dự án.
- Chọn chế độ Luyện tập (Training) hoặc Thi thử (Testing), nhập họ tên rồi bắt đầu.
- Thanh đề nằm dưới Office: đồng hồ, Tổng quan, các tab câu hỏi, kiểm tra câu, hoàn thành,
  xem lại, menu Tệp bài làm và nộp bài. Gợi ý mở ngay trong nội dung và tăng chiều cao thanh đề.
- Dấu hoàn thành chỉ ghi nhận tiến độ tự đánh dấu; điểm vẫn do bộ chấm đọc bài Office.
- Lịch sử có tìm kiếm trong ứng dụng và nút mở tệp CSV. Bảng kết quả có điểm, mức đạt,
  thời gian và chi tiết đầy đủ khi chọn từng câu.
- Bố cục tham khảo [màn hình GMetrix trên IIG Elearning](https://elearning.iigvietnam.com/cong-cu/de-thi-thu-mos)
  và [Home View của GMetrix](https://support.gmetrix.net/support/solutions/articles/67000736982-home-view).

Kiểm thử bố cục ở nhiều kích thước cửa sổ và đọc lịch sử CSV mẫu, không cần Office:

```powershell
dotnet run --project tools/UiSmokeTests/UiSmokeTests.csproj -- .
```

Kết quả: `artifacts/ui-redesign/layout-results.json`. Có thể xem riêng bảng điểm mẫu
bằng cờ `--preview-result`, hoặc lịch sử mẫu bằng `--preview-history` (đặt sau đường dẫn gốc).
Các chế độ xem mẫu không ghi vào lịch sử học viên.

### Kiểm thử Word trên Office thật

Chạy từ thư mục gốc dự án trên Windows có Word desktop; đóng MOS Trainer trước khi build lại:

```powershell
dotnet run --project tools/OfficeSmokeTests/OfficeSmokeTests.csproj -- . --word-only
```

Bộ kiểm thử dùng bản sao file mẫu, kiểm tra cả trường hợp đúng/sai và các điều kiện tùy chọn
trong đề; không ghi vào lịch sử điểm học viên. Báo cáo được lưu trong `artifacts/word-fix-tests/`.

### Kiểm thử Excel trên Office thật

```powershell
dotnet run --project tools/OfficeSmokeTests/OfficeSmokeTests.csproj -- . --excel-only
```

Báo cáo được lưu trong `artifacts/excel-fix-tests/`. Bộ kiểm thử kiểm tra file chưa làm,
bài hoàn thành đủ 7 câu, các trường hợp sai và tính tương thích với tiêu chí ít ràng buộc hơn.

## Chế độ làm bài

| | Luyện tập | Thi thử |
|---|---|---|
| Đồng hồ | đếm thời gian đã làm | đếm ngược, hết giờ tự nộp |
| Kiểm tra từng câu | có (✔/✘ và lý do sai) | không |
| Gợi ý | có | không |
| Làm lại dự án, đánh dấu câu | có | có |

## Cấu trúc mã nguồn

```
MosTrainer/
├─ Models/Exam.cs            đề, câu, đọc exam.json
├─ Office/OfficeSession.cs   mở/đóng Word, Excel, PowerPoint qua COM
├─ Office/Com.cs             tiện ích COM (Item, True, IsBusy…)
├─ Grading/Grader.cs         chạy tiêu chí, tính điểm
├─ Grading/WordChecks.cs     tiêu chí Word
├─ Grading/ExcelChecks.cs    tiêu chí Excel
├─ Grading/PowerPointChecks.cs  tiêu chí PowerPoint
├─ Grading/ResultStore.cs    lưu lịch sử CSV
├─ UI/MainForm.cs            màn hình chọn đề
├─ UI/TaskBarForm.cs         thanh đề bài dưới đáy màn hình
├─ UI/ResultForm.cs          bảng điểm
└─ Exams/<mã đề>/exam.json + file mẫu
tools/make_templates.py      sinh file mẫu cho 3 đề có sẵn
```

## Thêm đề mới (không cần sửa code)

1. Tạo thư mục `MosTrainer/Exams/<mã-đề>/`, đặt file mẫu (.docx/.xlsx/.pptx) vào.
2. Tạo `exam.json`:

```json
{
  "id": "word-02",
  "app": "word",
  "title": "Dự án 2 – Thư mời",
  "template": "ThuMoi.docx",
  "timeMinutes": 30,
  "tasks": [
    {
      "title": "Áp dụng Heading 1",
      "text": "Áp dụng style Heading 1 cho đoạn \"Thời gian\".",
      "hint": "Home › Styles › Heading 1",
      "checks": [
        { "type": "word.paragraph_style", "text": "Thời gian", "style": "Heading1" }
      ]
    }
  ]
}
```

Một câu có thể có nhiều `checks`, **tất cả phải đạt** thì câu mới đạt.

### Danh sách tiêu chí

**Word**

| type | Tham số |
|---|---|
| `word.paragraph_style` | `text`, `style` (Normal, Heading1–3, Title, Subtitle, ListParagraph, Quote… hoặc tên style tùy chỉnh) |
| `word.text_format` | `text`, `bold`, `italic`, `underline`, `size`, `font` |
| `word.paragraph_alignment` | `text`, `alignment` (left/center/right/justify) |
| `word.margins` | `top`, `bottom`, `left`, `right` (cm), `tolerance`, `section` (bỏ trống = tất cả section) |
| `word.orientation` | `value` (landscape/portrait), `section` (bỏ trống = tất cả section) |
| `word.page_number` | `part` (header/footer, bỏ trống = một trong hai), `alignment` (left/center/right/justify, tùy chọn), `plain` (true = dòng chỉ có trường PAGE, tùy chọn) |
| `word.header_footer_text` | `part`, `text` |
| `word.table` | `min_count`, `rows`, `cols` |
| `word.toc` | — |
| `word.columns` | `count` |
| `word.doc_property` | `name` (Title, Author, Subject, Keywords…), `value` |
| `word.text_exists` / `word.text_not_exists` | `text` |
| `word.hyperlink` | `text`, `address` |

Với yêu cầu số trang **Plain Number 2** ở chân trang, khai báo:

```json
{ "type": "word.page_number", "part": "footer", "alignment": "center", "plain": true }
```

Bộ chấm kiểm tra kết quả cuối cùng: trường PAGE thật, đoạn căn giữa và không có chữ/ký hiệu/hình
bổ sung trên dòng số trang. Không phụ thuộc lịch sử chọn mẫu trong gallery Word. Chỉ khi đề khai báo
`alignment` hoặc `plain` thì điều kiện tương ứng mới được kiểm tra; tiêu chí chỉ có `part` vẫn cho phép
các cách căn lề và nội dung khác. Textbox chỉ được tính cho header/footer chứa điểm neo của nó.

**Excel** (`sheet` là số thứ tự hoặc tên worksheet, mặc định 1; `cell` nhận một ô, vùng hoặc mảng địa chỉ.
Riêng Table/Chart tìm trên mọi worksheet khi không khai báo `sheet`; Chart còn tìm trên chart sheet riêng.)

| type | Tham số |
|---|---|
| `excel.cell_value` | `cell`, `value` (số hoặc chuỗi), `tolerance` |
| `excel.has_formula` | `range` |
| `excel.formula_contains` | `cell`, `text` (chuỗi hoặc mảng, vd `["SUM(", "SUBTOTAL("]`); dạng `SUM(` yêu cầu gọi đúng hàm SUM |
| `excel.number_format` | `cell`, `contains` (tùy chọn), `category` (`number`, tùy chọn), `decimal_places` (0–30, tùy chọn), `thousands_separator` (bool, tùy chọn) |
| `excel.font` | `cell`, `bold`, `italic`, `size` |
| `excel.merged` | `range`, `center` |
| `excel.table` | `min_count` (số Table cùng thỏa điều kiện), `style` (vd `TableStyleMedium4`), `range` (tùy chọn), `headers` (bool, tùy chọn) |
| `excel.chart` | `chart_type` (51 cột, 57 thanh ngang, 4 đường, 5 tròn…), `title_contains`, `title` (chính xác, tùy chọn), `categories` / `values` (vùng dữ liệu, tùy chọn), `series_count` (tùy chọn) |
| `excel.sheet_name` | `index`, `name` |
| `excel.freeze_panes` | `rows`, `cols` |
| `excel.conditional_format` | `range`, `min` |

Ví dụ yêu cầu vùng D4:E12 có dấu phân cách hàng nghìn, không có chữ số thập phân:

```json
{ "type": "excel.number_format", "cell": "D4:E12", "category": "number", "decimal_places": 0, "thousands_separator": true }
```

Các thuộc tính chi tiết chỉ được kiểm tra khi có trong JSON. `contains` vẫn là điều kiện chứa mã
định dạng; không tự áp thêm yêu cầu số chữ số thập phân. Với biểu đồ, `categories` và `values`
được so với dữ liệu của cùng một series, theo thứ tự; chấp nhận cả tham chiếu vùng và mảng giá trị
có nội dung tương đương. `series_count` giới hạn số series khi đề yêu cầu.

**PowerPoint** (chọn slide bằng `slide_title` (khuyên dùng) hoặc `slide` (số thứ tự))

| type | Tham số |
|---|---|
| `ppt.slide_count` | `count` hoặc `min` |
| `ppt.slide_at` | `index`, `title`, `layout` (11 = Title Only, 12 = Blank…), `layout_names` |
| `ppt.transition` | `all: true` hoặc chọn slide |
| `ppt.animation` | chọn slide, `min`, tùy chọn `category`, `target`, `shape_name` |
| `ppt.hidden` | chọn slide, `value` |
| `ppt.notes` | chọn slide, `text` |
| `ppt.table` | chọn slide, `rows`, `cols` |
| `ppt.picture` | chọn slide, `min` |
| `ppt.text_on_slide` | chọn slide, `text` |

`ppt.animation` chỉ kiểm tra nhóm và đối tượng khi đề khai báo: `category` nhận
`entrance`, `exit`, `emphasis`, `motion_path`; `target` nhận `content` (placeholder
nội dung) hoặc `title`; `shape_name` giới hạn theo tên đối tượng. Tất cả điều kiện
phải đúng trên cùng một hiệu ứng. `min` chỉ đếm các hiệu ứng thỏa điều kiện, kể cả
hiệu ứng dùng Trigger. Ví dụ câu 2 của đề PowerPoint khai báo
`"category": "entrance", "target": "content"` đúng theo yêu cầu đề.
Nhóm hiệu ứng được đọc trực tiếp từ `EffectType` và `Exit` qua COM, bao gồm cả
thay đổi chưa lưu. Bảng phân loại đã đối chiếu với `presetClass` trong PPTX thật
cho 149 mã `MsoAnimEffect`; Shimmer (52) thuộc Emphasis dù nằm giữa các mã Entrance.
Không cần lưu bài hoặc tạo bản sao trong lúc chấm.
Không suy nhóm Entrance chỉ từ thuộc tính `Exit=false` vì Emphasis và Motion Path
cũng có giá trị này. Xem [Effect.Exit](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.effect.exit).

Khi tìm slide, ưu tiên tiêu đề khớp hoàn toàn; chỉ dùng khớp một phần nếu xác định
duy nhất một slide. `ppt.notes` kiểm tra vùng ghi chú người trình bày (body placeholder)
trên Notes Page, tránh nhận chữ ở header/footer hoặc hộp chữ ngoài vùng ghi chú.

Chạy kiểm thử tích hợp riêng PowerPoint (cần cài PowerPoint trên Windows):
`dotnet run --project tools/OfficeSmokeTests -- D:\UNITY\APPMOSTrainer --ppt-only`.
Kết quả ghi tại `artifacts/ppt-fix-tests/ket-qua-kiem-thu.txt`.

### Mẹo viết tiêu chí cho chắc

- Tìm đoạn/slide theo **nội dung** thay vì số thứ tự, vì học viên có thể chèn thêm.
- Excel: kết hợp `has_formula` + `cell_value` thay vì so nguyên chuỗi công thức
  (học viên có thể viết `=C4*D4`, `=D4*C4` hay `=[@[Số học viên]]*[@[Học phí]]`).
- Làm thử đề trên Office thật ở chế độ **Luyện tập** và bấm "Chấm câu này" để xem tiêu chí có bắt đúng không.

## Lưu ý khi dùng

Word 2019, Project 5 – Purpose dùng bản luyện tập riêng trong `Starter/Word - Project 05.docx`;
tệp nhập gốc trong `Resources` được giữ nguyên. Hai cột danh sách Categories ban đầu đều là
1, 2, 3; tiêu đề Founder Information tắt Keep with next; dòng Signature by: để trống điểm chèn.
Cả tám câu đều chưa đạt khi mở bài mới hoặc reset. Reset tạo bản làm bài mới, không ghi đè bài đã làm.

Câu 3 chấm đúng bốn đoạn từ Welcome đến The website contains, hai cột cách nhau 0.4 inch,
và kiểm tra phần bên ngoài vẫn một cột. Câu 5 yêu cầu citation placeholder thật tên Signature1,
ngay sau Signature by:, không nhận chữ gõ tay hoặc nguồn đã điền thông tin.
Câu 7 tự động chấm loại Horizontal Scroll, đúng chữ Congratulation!, Wrap Text Square,
điểm neo trang 2 và vị trí hình nằm dưới phần văn bản cuối cùng, gọn trong trang 2.
Không quy định kích thước hình hay khoảng cách chính xác đến mép trang. Cả tám câu có thể đạt
trực tiếp khi chấm, không còn yêu cầu đối chiếu thủ công cho câu 7.

Kiểm thử tích hợp Project 5 trên máy có Word:
`dotnet run --project tools/WordProject5StarterTests -- D:\UNITY\APPMOSTrainer`.
Bộ kiểm thử kiểm tra trạng thái ban đầu, thao tác đúng/sai, lưu, reset và tính nguyên vẹn của nguồn;
kết quả nằm trong `artifacts/word-project5-starter/<lần chạy>/results.json`.

- Nếu học viên đang mở hộp thoại hoặc đang gõ trong ô Excel, Office sẽ từ chối lệnh;
  phần mềm sẽ nhắc đóng hộp thoại / nhấn Enter rồi thử lại.
- Nếu học viên lỡ tay đóng Office, bấm **Làm lại dự án** để mở lại file mẫu.
- Bài nộp qua **Hoàn thành** của luồng project được giữ trong `%TEMP%\MosTrainer\SavedProjects`; lịch sử ghi điểm, thang điểm và kết quả.


Word 2019 Project 6: câu 2 chấm đủ bốn cạnh Box 3 pt và màu Accent 1 trong theme;
câu 6 dùng URL https://www.facebook.com/profile.php?id=61582683428787&locale=vi_VN trên logo Picture 1;
câu 7 kiểm tra đã xóa định dạng trực tiếp, cho phép chữ nghiêng kế thừa từ Normal.
Câu 8 lưu Cert.dotx không hỗ trợ macro vào Documents\MOSTrainer. Nút “Thư mục lưu…”
trong câu 8 mở hộp chọn đường dẫn, ghi nhớ lựa chọn cho các lần chạy sau và hiển thị đường dẫn
đang dùng ngay dưới đề. Bộ chấm dùng đúng thư mục được chọn.
Kiểm thử: `dotnet run --project tools/CertificateTests -- D:\UNITY\APPMOSTrainer`.


Trên trang chủ MOS, chọn thẻ môn tương ứng với phiên bản,
rồi chọn bài và mở thiết lập Đào tạo/Kiểm tra. Logo Tin Học Cần Thơ thay cho thương hiệu của mẫu.
Thanh đề đặt dưới Office gồm đồng hồ, Tổng hợp, Làm lại project, Lưu bài, Chấm project,
tab Tổng quan/câu hỏi và các nút Câu trước, Hoàn thành, Xem lại, Câu tiếp. Trong chế độ Đào tạo
có hướng dẫn và chấm từng câu. Tổng hợp có tìm kiếm, trạng thái đã xem/xem lại/hoàn thành,
chọn câu ở bất kỳ project nào để chuyển đến, lưu hoặc kết thúc bài thi.
Chế độ Kiểm tra đếm ngược theo thời gian của đề (mặc định 50 phút nếu đề chưa khai báo);
Đào tạo đếm lên. Bộ chấm, file nguồn và checkpoint bài làm sử dụng luồng hiện có.
Kiểm thử UI: `dotnet run --project tools/MosVideoUiTests -- D:\UNITY\APPMOSTrainer`;
thêm `--office` để kiểm tra chấm/lưu một bản sao trên Word thật.
