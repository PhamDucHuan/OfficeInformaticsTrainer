"""Tạo các file mẫu (.docx / .xlsx / .pptx) cho 3 đề trong MosTrainer/Exams.

Chạy:  python3 tools/make_templates.py
Cần:   pip install python-docx openpyxl python-pptx
"""
from pathlib import Path

from docx import Document
from docx.shared import Pt
from openpyxl import Workbook
from openpyxl.styles import Font
from pptx import Presentation
from pptx.util import Inches

EXAMS = Path(__file__).resolve().parent.parent / "MosTrainer" / "Exams"


def make_word(path: Path) -> None:
    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(12)
    for text in [
        "TRUNG TÂM TIN HỌC CẦN THƠ",
        "Bản tin khóa học tháng 11/2026",
        "Giới thiệu",
        "Chứng chỉ Microsoft Office Specialist (MOS) là chứng chỉ quốc tế xác nhận kỹ năng sử dụng "
        "Word, Excel và PowerPoint. Khóa học giúp học viên luyện tập theo đúng dạng đề thi thật, "
        "làm quen với giao diện và cách tính điểm.",
        "Mỗi lớp tối đa 20 học viên, học trên máy tính cài sẵn Microsoft 365, có giảng viên hướng dẫn "
        "trực tiếp và bài thi thử sau mỗi chương.",
        "Lịch khai giảng",
        "Khóa học\tNgày khai giảng\tHọc phí",
        "MOS Word\t04/11/2026\t1.200.000",
        "MOS Excel\t11/11/2026\t1.500.000",
        "MOS PowerPoint\t18/11/2026\t1.200.000",
        "Liên hệ",
        "Học viên đăng ký trực tiếp tại văn phòng trung tâm hoặc qua trang web của trung tâm.",
    ]:
        doc.add_paragraph(text)
    doc.core_properties.title = ""
    doc.save(path)


def make_excel(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "DoanhThu"
    ws["A1"] = "BÁO CÁO DOANH THU KHÓA HỌC THÁNG 11/2026"
    ws["A1"].font = Font(bold=True, size=14)
    headers = ["STT", "Khóa học", "Số học viên", "Học phí", "Doanh thu"]
    for col, h in enumerate(headers, start=1):
        ws.cell(row=3, column=col, value=h).font = Font(bold=True)
    data = [
        ("MOS Word", 25, 1_200_000),
        ("MOS Excel", 30, 1_500_000),
        ("MOS PowerPoint", 18, 1_200_000),
        ("Tin học văn phòng cơ bản", 40, 900_000),
        ("IC3 GS6", 15, 1_800_000),
        ("Photoshop", 12, 2_000_000),
        ("Lập trình Python", 20, 2_500_000),
        ("Thiết kế Web", 10, 2_800_000),
    ]
    for i, (name, students, fee) in enumerate(data, start=1):
        r = 3 + i
        ws.cell(row=r, column=1, value=i)
        ws.cell(row=r, column=2, value=name)
        ws.cell(row=r, column=3, value=students)
        ws.cell(row=r, column=4, value=fee)
    ws["D12"] = "Tổng cộng"
    ws["D12"].font = Font(bold=True)
    for col, width in zip("ABCDE", (6, 28, 14, 14, 18)):
        ws.column_dimensions[col].width = width
    wb.save(path)


def make_ppt(path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    title_layout, content_layout = prs.slide_layouts[0], prs.slide_layouts[1]

    s = prs.slides.add_slide(title_layout)
    s.shapes.title.text = "KHÓA HỌC MOS 2026"
    s.placeholders[1].text = "Trung tâm Tin học Cần Thơ"

    for title, bullets in [
        ("Nội dung khóa học", ["MOS Word – soạn thảo và định dạng tài liệu",
                               "MOS Excel – tính toán, bảng và biểu đồ",
                               "MOS PowerPoint – thiết kế bài trình chiếu"]),
        ("Lịch học", ["Tối thứ 2 – 4 – 6: 18h00 – 20h00",
                      "Sáng thứ 7: 8h00 – 11h00"]),
        ("Liên hệ", ["Đăng ký tại văn phòng trung tâm",
                     "Hoặc qua trang web của trung tâm"]),
    ]:
        s = prs.slides.add_slide(content_layout)
        s.shapes.title.text = title
        body = s.placeholders[1].text_frame
        body.text = bullets[0]
        for b in bullets[1:]:
            body.add_paragraph().text = b
    prs.save(path)


if __name__ == "__main__":
    make_word(EXAMS / "word-01" / "BanTin.docx")
    make_excel(EXAMS / "excel-01" / "DoanhThu.xlsx")
    make_ppt(EXAMS / "ppt-01" / "GioiThieu.pptx")
    print("Đã tạo file mẫu trong", EXAMS)
