"""Build separate practice copies. Requires python-docx for the four Word simulations."""
from pathlib import Path
from zipfile import ZipFile
from shutil import copyfile
import sys
from docx import Document
from docx.enum.section import WD_SECTION
from docx.shared import Pt, Inches, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

base=Path(sys.argv[sys.argv.index('--bank')+1]) if '--bank' in sys.argv else Path(__file__).resolve().parents[2]/'MosTrainer/Exams/mos-2016'
def resources(n,app='word'):
    return base/app/'practice'/f'project-{n:02}'/'Resources'

def clean(n,filename,remove):
    root=resources(n,'excel')
    with ZipFile(root/filename) as src, ZipFile(root/f'Thuc-hanh-{n}.xlsx','w') as dest:
        for item in src.infolist():
            data=src.read(item)
            if item.filename in remove:
                value=remove.pop(item.filename).encode()
                assert data.count(value)==1
                data=data.replace(value,b'')
            dest.writestr(item,data)
        assert not remove

clean(34,'Bai tap Tai lop Tuan 12.xlsx',{
    'xl/workbook.xml':"""<definedName name="_xlnm.Print_Area" localSheetId="3">'Bai 2'!$A$2:$M$52</definedName>""",
    'docProps/core.xml':'<dc:title>Bài tập tại lớp tuần 12</dc:title>'})
clean(36,'CLC_BTTL_Excel_Tuan12.xlsx',{
    'xl/workbook.xml':"""<definedName name="_xlnm.Print_Titles" localSheetId="5">'Score Report'!$1:$4</definedName>"""})

def start(n,title):
    global doc,root
    root=resources(n)
    doc=Document()
    s=doc.sections[0]
    s.page_height=Inches(11.69)
    s.page_width=Inches(8.27)
    s.left_margin=s.right_margin=Inches(.85)
    s.top_margin=s.bottom_margin=Inches(.9)
    for name,size,color in [('Normal',11,'203448'),('Heading 1',21,'153D55'),('Heading 2',14,'006F72')]:
        st=doc.styles[name]
        st.font.name='Calibri'
        st.font.size=Pt(size)
        st.font.color.rgb=RGBColor.from_string(color)
        st.paragraph_format.space_after=Pt(5)
        st.paragraph_format.space_before=Pt(9 if name!='Normal' else 0)
        st.paragraph_format.line_spacing=1.1
    s.header.paragraphs[0].add_run(f'TIN HỌC CẦN THƠ      /      WORD 2016      /      TUẦN {n-52}').bold=True
    s.footer.paragraphs[0].add_run(f'Bài thực hành mô phỏng      •      Project {n}').italic=True
    doc.core_properties.author='Tin Học Cần Thơ'
    doc.add_heading(title,1)

def heading(text):doc.add_heading(text,2)
def lines(*texts):
    for t in texts:doc.add_paragraph(t)
def table(*rows):
    tb=doc.add_table(rows=0,cols=len(rows[0]))
    tb.style='Table Grid'
    for i,row in enumerate(rows):
        for cell,value in zip(tb.add_row().cells,row):
            cell.text=value
            if not i:
                cell.paragraphs[0].runs[0].bold=True
                sh=OxmlElement('w:shd')
                sh.set(qn('w:fill'),'D7ECEB')
                cell._tc.get_or_add_tcPr().append(sh)
    return tb
def picture():doc.add_picture(str(resources(25)/'iphone.jpg'),width=Inches(1.35))
def save(n):
    copyfile(resources(25)/'Maze.jpg',root/'Maze.jpg')
    doc.save(root/f'Mo-phong-{n}.docx')

start(64,'13 SEP DOC.U.MENT COFFEE BAR')
lines('Start your morning with a friend','TAGS: Third Wave Coffee.')
heading('Work uniform')
lines('Other companies provide you with a uniform.','Check the dress code before your first shift.')
heading('Related information')
lines('Ask your manager about the weekly schedule.')
heading('Expected hours')
lines('Restaurant manager ($45,000/year)','Medical clinic manager ($70,000/year)')
heading('Training')
lines('Customer care','Cash management')
heading('Daily checklist')
lines('Check supplies','Prepare orders')
heading('May sales report')
table(('Order','Freight'),('THOJU','38'),('AMBER','12'),('KONA','25'))
picture()
doc.add_page_break()
heading('HOUSEWARE')
lines('Kettle','Coffee press')
heading('TABLEWARE')
lines('Cup','Saucer','Category\tQuantity','music\t12','ceramics\t18')
heading('TABLE 2')
lines('Educational level\tWomen\tMen\tTotal','College\t41\t59\t100.00')
heading('TABLE 3')
table(('Program','Seats'),('Barista','25'),('Service','18'))
save(64)

start(65,'Cam kết phục vụ')
lines('Hành trình trên đảo Jeju bắt đầu từ bến cảng.','Gỏi củ hũ ăn kèm bánh phồng tôm giòn béo.')
tb=table(('Mission','Service','Price'),('Jeju','Lunch','120'),('Busan','Dinner','150'),('Total','',''))
tb.autofit=False
for col,w in zip(tb.columns,[1.7,3.45,1.4]):
    col.width=Inches(w)
    for cell in col.cells:cell.width=Inches(w)
heading('8 Outstanding Coffee')
picture()
heading('Controlled Observation')
lines('This approach was used to study adult fantasy books.','Compared with controlled studies, we observe readers in their natural habitat.')
doc.add_section(WD_SECTION.NEW_PAGE)
heading('Tips for Cooking with Pressure Cooker')
lines('INFORMATION ABOUT:', 'Choose cookware with a thick base. Wash the cookware after use.','Along with fresh ingredients, preparation can be so demanding.')
(root/'Research.txt').write_text('Observation starts in the field.',encoding='ascii')
(root/'5CamKet.rtf').write_bytes(br'{\rtf1\ansi Service\par Quality\par Trust}')
save(65)

start(66,'Giá bán lẻ xăng dầu Petrolimex')
lines('Sản phẩm\tVùng 1\tVùng 2','A95\t18,000\t19,000','E5\t15,000\t16,560','Ghi chú: Đơn giá tính bằng đồng.')
heading('Lên danh sách những việc phải làm')
lines('Tập trung vào một mục tiêu duy nhất tại một thời điểm.')
heading('Di sản')
lines('Starbucks','Sứ mệnh của chúng tôi','Tái bút','Câu chuyện về Shakespeare','Cafe Verona','Decaf Sumatra')
picture()
doc.add_page_break()
heading('Lợi ích')
lines('Hạt cà phê được chọn kỹ.','Hương vị là điều quan trọng.','Tại sao chúng tôi chọn hạt nguyên chất?','Bạn sẽ cảm nhận sự khác biệt khi đến với Starbucks.','Cafeine')
heading('Đồ uống tại Starbucks')
lines('Thức uống Espresso','Trà pha')
heading('Bảng giá điện thoại')
table(('Thiết bị','Giá'),('iPhone X','24 triệu'),('iPhone X','25 triệu'))
lines('Nhiều người có thể tham khảo bảng giá trước khi đưa ra nhận định của mình.','Nhà viết kịch người Anh.')
copyfile(resources(17)/'LuckyStar.png',root/'LuckyStar.png')
aux=Document()
aux.add_paragraph('Espresso, latte and tea')
aux.save(root/'Drinks.docx')
save(66)

start(67,'Microsoft Office')
lines('Bill Gates và IBM','Word','Excel','PowerPoint')
heading('Honda')
table(('Mẫu xe','Giá bán'),('Vision','30 triệu'),('Lead','38 triệu'),('Tổng',''))
picture()
heading('Giới thiệu PepsiCo')
lines('PepsiCo hoạt động trong ngành thực phẩm và đồ uống.')
heading('Lịch sử công ty')
lines('Doanh nghiệp mở rộng thị trường qua nhiều giai đoạn.')
doc.add_section(WD_SECTION.NEW_PAGE)
heading('Đồ uống tại Starbucks')
lines('Thực đơn theo mùa.','Đoạn giới thiệu cũ cần loại bỏ.')
heading('Bảng giá iPhone chính hãng')
lines('Hãy so sánh các dòng máy mới biết được câu trả lời.')
heading('Du lịch Đà Lạt')
lines('Combo 3N2Đ được thiết kế cho người có ý định đi Đà Lạt.','Hành trình 3N2Đ','Vé máy bay khứ hồi','Khách sạn trung tâm','Phụ thu vé máy bay cuối tuần')
p=doc.add_paragraph()
mark=OxmlElement('w:bookmarkStart')
mark.set(qn('w:id'),'12')
mark.set(qn('w:name'),'MT')
p._p.append(mark)
p.add_run('Thông tin khuyến mại đã hết hạn.')
end=OxmlElement('w:bookmarkEnd')
end.set(qn('w:id'),'12')
p._p.append(end)
copyfile(resources(17)/'LuckyStar.png',root/'LuckyStar.png')
aux=Document()
aux.add_paragraph('iPhone 8 | 18 triệu')
aux.save(root/'Price.docx')
save(67)
