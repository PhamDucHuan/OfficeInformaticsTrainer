Sửa lỗi chấm Word sau phản hồi của người học

Đã tái hiện trên chính bài đang mở:
MOS 2019 / Word / Bài ôn 1 – Flower / Câu 6.
Ảnh Rosa đã có Pencil Sketch nhưng bộ chấm báo không tìm thấy ảnh.

Nguyên nhân và sửa đổi:
1. Word có thể xuất ảnh nội tuyến thành VML khi đọc Range.WordOpenXML,
   không còn thuộc tính docPr/name. Bộ chấm cũ vì thế bỏ sót Picture 9.
   Bản sửa đối chiếu tên ảnh từ gói XML của tài liệu đang mở, kết hợp
   thứ tự ảnh nội tuyến trong nội dung chính. Không đoán khi cấu trúc
   không thể đối chiếu duy nhất. Cách này cũng sửa nhận diện ảnh trong
   các bài ôn Word 4 và 6.
2. Range.Information(PageNumber) trên cả section lấy trang ở CUỐI vùng,
   khiến một section dài hai trang bị hiểu là bắt đầu ở trang 2.
   Đã đọc số trang tại đầu một bản sao range. Sửa kiểm tra Header,
   vị trí bảng/ảnh/bình luận và Section Break tương ứng.
3. Sắp xếp cột Date dùng ngày/tháng/năm của đề, tránh hiểu nhầm thành
   tháng/ngày/năm.
4. Bổ sung kiểm tra thực tế bộ kiểu Lines (Stylish)/Lines (Simple)
   từ mẫu Quick Styles của bản Word đang dùng.
5. Kiểm tra thiết kế Integral bằng cấu trúc bảng, màu theme và định dạng;
   hỗ trợ cả lớp content control như khi chèn qua gallery. Chỉ ẩn trang
   đầu tài liệu; không bắt mọi section phía sau phải ẩn trang đầu riêng.
6. Bỏ điều kiện đối chiếu khoảng cách treo ngoài yêu cầu câu bullet;
   giữ kiểm tra đủ năm mục và bullet ở lề trái. Bảng câu 7 được nhận diện
   theo thứ tự trong đề gốc, tránh phụ thuộc trang bị dồn lại khi định dạng.
7. Khi mở lại bản app cập nhật, có thể nối lại đúng file Word đang mở,
   bao gồm thay đổi chưa lưu, thay vì chấm một bản sao mới chưa làm bài.

Kết quả kiểm thử cuối:
- 21 ca trên bản sao đề Word gốc: đạt, gồm ca đúng và ca cố ý làm sai.
- 5 kiểm tra trực tiếp trên bài đang mở và giao diện: đạt.
  Bấm Chấm câu này ở câu 6 cho kết quả “Câu này đã làm đúng”.
- 47 ca hồi quy Word: 0 sai lệch, 0 lỗi hạ tầng.
- 242 kiểm tra giao diện/luồng làm bài: đạt.
- 402 câu hỏi và hướng dẫn vẫn khớp dữ liệu gốc.

Các kiểm thử này không chứng minh mọi câu trong 134 câu Word đã có một
bài đáp án hoàn chỉnh để kiểm chứng. Các câu còn thiếu dữ liệu xác định
đối tượng hoặc phép kiểm chứng vẫn báo “Cần đối chiếu thêm”. Ví dụ câu 8
của bài ôn 1 chưa xác định duy nhất ảnh trong Contact Us từ nguồn đề.

Bài Word của người học vẫn đang mở và giữ trạng thái chưa lưu.
Không lưu, thay đáp án, đóng hay ghi đè bài này trong quá trình kiểm tra.

Chi tiết: word-tests.json, word-live-ui-tests.json, live-question-6.png.
