MOS 2019 — Kết quả bổ sung tiêu chí chấm

Đã gắn tiêu chí cho 402 câu trong 66 project, gồm 134 câu Word,
134 câu Excel và 134 câu PowerPoint. Giữ nguyên câu hỏi, hướng dẫn,
tài nguyên gốc và 20 câu Office 365 hiện có.

Phân loại cấu hình tiêu chí:
                 Tự động    Một phần    Cần đối chiếu
Word                  76          43              15
Excel                 71          49              14
PowerPoint            73          46              15
Tổng                 220         138              44

“Một phần” nghĩa là bộ chấm kiểm tra được những yêu cầu xác định rõ;
các phần còn lại được ghi cụ thể trong kết quả câu hỏi. Không chuyển
những phần chưa kiểm chứng thành kết quả Đúng. Nếu phát hiện lỗi ở
phần đã kiểm tra, câu vẫn được báo Chưa đúng.

Những giới hạn còn lại có trong từng câu tại coverage.json: thiếu URL,
thiếu dữ liệu/vị trí đích, preset chưa có phép đối chiếu đủ chính xác,
nguồn ảnh/video, hoặc lịch sử thao tác không thể suy ra chỉ từ tài liệu.
Hiện có 22 file đầu vào cho 24 project ôn; PowerPoint 1 và 8 và toàn bộ
42 project trong hai bài thi thử chưa có file đầu vào tương ứng.
Các câu cần dữ liệu sẵn phải được bổ sung đúng file gốc trước khi làm.

Cách dùng: MOS → Office 2019 → chọn bài → Làm bài → Chấm câu này.
Bộ chấm đọc bài đang mở trong Word/Excel/PowerPoint, bao gồm thay đổi
chưa lưu. Kết quả hiện ngay trong thanh câu hỏi, không mở cửa sổ mới.
Câu chấm một phần cần đối chiếu tiếp, nên chưa tạo điểm tổng /1000
cho toàn bộ ngân hàng 2019.

Kiểm chứng đã chạy:
- Bộ tiêu chí mới: 279 quan sát, 0 lỗi; gồm các ca đúng/sai trên Office
  và chạy qua 176 câu trên 22 bản sao file đầu vào. Không có lỗi đọc API.
- Sau khi siết tham chiếu bảng Excel: 108 quan sát, 0 lỗi; bao gồm trường
  hợp tham chiếu nhầm bảng nhưng giá trị tình cờ giống nhau.
- Hồi quy bộ chấm Office 365: 150 quan sát, 0 sai lệch, 0 lỗi hạ tầng.
- Giao diện/làm bài: 242 kiểm tra đạt.
- Nút chấm qua màn hình làm bài và tài liệu Office thật: 36 kiểm tra đạt,
  đọc được thay đổi chưa lưu, giữ kết quả khi chuyển câu và không sửa file gốc.
- Ngân hàng MOS 2019 và tài nguyên: 86 kiểm tra đạt; 402 câu và hướng dẫn
  khớp giáo trình, các tài nguyên vẫn khớp bản gốc.
- Thử nhập lại giáo trình vào thư mục kiểm thử: đủ 66 project/402 câu,
  giữ tiêu chí khi dấu vân tay nội dung câu hỏi khớp.
- Biên dịch ứng dụng: 0 cảnh báo, 0 lỗi.

Các số kiểm thử bao gồm kiểm tra lặp sau sửa; không phải số câu đã được
kiểm chứng bằng một bài đáp án hoàn chỉnh. Những bài thiếu đầu vào chưa
thể kiểm thử toàn bộ yêu cầu trên bài làm hoàn chỉnh.

Tệp chi tiết: coverage.json, tests.json, excel-tests.json.
Nguồn cấu hình: tools/MosCriteria/criteria_specs.py.
Áp dụng lại cấu hình: python tools/MosCriteria/generate.py
Kiểm tra đồng bộ: python tools/MosCriteria/generate.py --check
