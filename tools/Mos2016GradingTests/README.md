# Kiểm thử bộ chấm MOS 2016

Chạy từ thư mục gốc của dự án trên Windows với .NET 8, Python 3 và Office desktop. Đóng Word và PowerPoint trước khi chạy. Bộ thử dùng một phiên Excel riêng, mở bản sao tạm của đề và không lưu đè lên tệp gốc. Một số tình huống dùng tên kiểu và bố cục tiếng Anh của Office.

## Kiểm tra cả ba môn và xuất báo cáo

```powershell
dotnet run --project tools/Mos2016GradingTests -c Release -- . --office
if ($LASTEXITCODE -eq 0) { python -B tools/Mos2016GradingTests/report.py }
```

Chỉ dùng báo cáo khi lượt chạy đầy đủ đã kết thúc với 0 lỗi. Chạy thiếu `--office` chỉ kiểm tra cấu hình đề và các ví dụ về định dạng tệp.

## Chạy lại một nhóm nhỏ

```powershell
dotnet run --project tools/Mos2016GradingTests -c Release -- . --office excel --project=28 --project=32
dotnet run --project tools/Mos2016GradingTests -c Release -- . --office --extended word --project=46
```

Tham số `--extended` chỉ chạy các tình huống mở rộng. Các lần chạy có bộ lọc ghi vào `subset*.jsonl` riêng. Chúng không thay kết quả của lần chạy đầy đủ.

## Đọc kết quả trong artifacts/mos2016-audit

- `kiem-thu-mos-2016.csv` liệt kê từng câu, tiêu chí, kết quả khi chưa làm, bài thử đạt và các phép thử sai.
- `tu-cham-284-cau.csv` và `tu-cham-259-cau.csv` theo dõi hai nhóm từng thiếu tiêu chí theo mã môn, Project và số câu trong `focus.json`. Cập nhật danh sách này nếu đánh lại số câu.
- `chua-thu-bai-dung.csv` và hai tệp `can-thu-them-*.csv` liệt kê những câu chưa có ví dụ được bộ chấm cho điểm trọn câu.
- `can-doi-chieu.csv` gồm cả những câu so khớp bố cục với PDF có thể cần đối chiếu nếu kết quả nằm gần ngưỡng.

Một câu được đánh dấu đã thử đạt khi bộ chấm chấp nhận tất cả tiêu chí trên cùng một bài. Với bài công thức, việc thử đúng riêng một vùng chưa đủ để xác nhận cả câu có nhiều tiêu chí. Phép thử sai bổ sung có thể chỉ thay đổi một điều kiện. Các thử nghiệm không xác nhận mọi cách làm tương đương, từng chi tiết của hình minh họa hoặc mọi phiên bản Office.
