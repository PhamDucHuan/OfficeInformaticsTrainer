"""Reviewed requirement specifications. No answer file is synthesized from guesses.

Values are Office object-model constants (points for geometry). A manual.review
check is an explicit remaining requirement and prevents an automatic pass.
"""
import json
from pathlib import Path
SPECS = {}

# Clarify the displayed instructions while retaining the textbook text and its
# fingerprint for re-import/source verification.
QUESTION_PROMPTS = {
 'mos-2019-word-practice-08': {
  1: 'Trong đoạn đầu dưới Overview, chèn chú thích chân trang “Free resources” ngay sau từ sources.',
  3: 'Chạy Check Accessibility và dùng đề xuất đầu tiên để đặt hàng đầu bảng No. / Categories / Quantity / Viewed / Responses làm hàng tiêu đề.',
  8: 'Chấp nhận tất cả thay đổi chèn và xóa trong tài liệu, rồi từ chối các thay đổi định dạng và bố trí đang được theo dõi.',
 },
 'mos-2019-word-practice-07': {
  2: 'Áp dụng Text Effect “Fill: Blue, Accent 1; Shadow” cho chữ CONFIDENTIAL trên trang bìa.',
  4: 'Đặt Bookmark tên Ico ở đầu đoạn “Internal use – refers to items for use in a project.” gần cuối tài liệu.',
  6: 'Dùng Replace All để thay toàn bộ TinHocCanTho bằng THCT.',
  8: 'Lưu bản sao dưới dạng Word Template không hỗ trợ macro tên Notes.dotx vào thư mục MOSTrainer trong Documents. Bấm Thư mục lưu… để đổi đường dẫn.',
 },
 'mos-2019-word-practice-06': {6: 'Thêm Hyperlink vào logo góc trên bên phải đến https://www.facebook.com/profile.php?id=61582683428787&locale=vi_VN', 8: 'Lưu bản sao Word Template không hỗ trợ Macro tên Cert.dotx vào thư mục MOSTrainer trong Documents. Đổi đường dẫn bằng nút Thư mục lưu….'},
 'mos-2019-word-practice-01': {8: 'Trong phần Contact Us, đổi Wrap Text của ảnh hoa hướng dương lớn bên phải từ Top and Bottom sang Square.'},
 'mos-2019-word-practice-02': {5: 'Trong phần Contact Us, thêm nội dung "Anytime Account Access." vào Text Box màu xanh đậm có sẵn. Nhập cả dấu chấm cuối, không nhập dấu ngoặc kép.'},
 'mos-2019-word-practice-03': {1: 'Kiểm tra Accessibility và sửa lỗi Missing table header của cả 5 bảng bằng hành động đầu tiên "Use first row as header" (dùng hàng đầu làm tiêu đề).'},
 'mos-2019-word-practice-05': {2: 'Trong phần Categories, tiếp tục đánh số cột thứ hai thành 4, 5, 6 để toàn bộ danh sách liên tiếp từ 1 đến 6.'},
}
QUESTION_HINTS = {
 'mos-2019-word-practice-08': {
  1: '1. Tìm tiêu đề OVERVIEW và đến đoạn “With the vision of sharing our knowledge…”.\n2. Ở cuối đoạn, đặt con trỏ giữa chữ s của sources và dấu chấm. Vào References → Insert Footnote.\n3. Ở cuối trang, gõ Free resources sau số chú thích do Word tạo. Bản ghi Free resource theo đề cũ cũng được chấp nhận. Lưu bằng Ctrl+S rồi chấm lại.',
  2: 'Layout → Margins → Custom Margins. Nhập Top và Bottom bằng 0.75" (1.9 cm), Left và Right bằng 0.5" (1.27 cm). Chọn Apply to: Whole document rồi bấm OK.',
  3: '1. Vào Review → Check Accessibility. Trong bảng kết quả, mở Missing table header của bảng có hàng No. / Categories / Quantity / Viewed / Responses.\n2. Chọn đề xuất Use first row as header. Nếu Word đã báo Good to go hoặc không hiện đề xuất, bấm trong bảng đó và bật Table Design → Header Row. Bạn cũng có thể chọn hàng đầu rồi bấm Table Layout → Repeat Header Rows. Lưu và chấm lại.',
  4: '1. Tắt Review → Track Changes nếu đang bật. Vào Home và bấm ¶ để hiện dấu kết thúc đoạn.\n2. Trong MOS INTRODUCE, chọn từ chữ M của “MOS is the only justification” đến hết dấu ¶ sau “Microsoft Corporation”.\n3. Vào Home → Font → Clear All Formatting (biểu tượng chữ A và cục tẩy). Lưu và chấm lại. Nếu Word đã ghi thay đổi định dạng cho đoạn này khi bật Track Changes, hãy xử lý câu 8 rồi lặp lại bước 2–3 khi Track Changes đã tắt.',
  5: 'Bấm vào bảng có cột No. và Categories → Table Layout → Properties → thẻ Table → Options. Bật Allow spacing between cells và nhập 0.02" (0.05 cm). Bấm OK ở cả hai hộp thoại.',
  8: '1. Vào Review, tắt Track Changes nếu đang bật và chọn All Markup. Mở Reviewing Pane để thấy các thay đổi còn chờ.\n2. Ở Show Markup, bật Insertions and Deletions, tắt Formatting. Mở mũi tên Accept → Accept All Changes Shown. Nếu lệnh này không hiện, dùng Accept and Move to Next cho từng thay đổi chèn/xóa.\n3. Bật Formatting và ẩn Insertions and Deletions. Nếu còn thay đổi định dạng/bố trí, mở mũi tên Reject → Reject All Changes Shown hoặc Reject and Move to Next cho từng mục.\n4. Bật lại cả hai bộ lọc, kiểm tra Reviewing Pane đã hết thay đổi đang chờ, sau đó Ctrl+S và chấm. Trong kết quả, tiêu đề là Project 8:, phần giới thiệu và dòng fan page dùng blogdaytinhoc.com, dòng trước bảng có “inspection results”.',
 },
 'mos-2019-word-practice-07': {
  2: 'Trên trang bìa, chọn chữ CONFIDENTIAL trong hộp văn bản → Home → Text Effects and Typography → Fill: Blue, Accent 1; Shadow. Áp dụng hiệu ứng lên chữ.',
  4: 'Tìm “Internal use” ở gần cuối tài liệu. Đặt con trỏ ngay trước chữ I của đoạn bắt đầu “Internal use – refers…” → Insert → Bookmark → nhập Ico → Add.',
  6: 'Ctrl+H → Find what: TinHocCanTho → Replace with: THCT → Replace All.',
  7: 'References → mở hộp thoại Footnote and Endnote → Convert → Convert all footnotes to endnotes → OK. Giữ cả hai dấu tham chiếu. Nếu đã làm câu 6, chữ THCT trong liên kết YouTube của chú thích thứ hai được chấp nhận.',
  8: 'F12 → chọn Word Template (*.dotx) trước. Word có thể chuyển sang Custom Office Templates khi đổi loại tệp. Sau đó dán đường dẫn hiển thị dưới đề vào thanh địa chỉ, nhấn Enter, đặt tên Notes rồi bấm Save. Thư mục mặc định là Documents\\MOSTrainer. Bấm Thư mục lưu… để đổi đường dẫn.',
 },
 'mos-2019-word-practice-06': {6: 'Chọn logo góc trên bên phải → Ctrl+K → Address: https://www.facebook.com/profile.php?id=61582683428787&locale=vi_VN → OK.', 7: 'Chọn awarded to → Home → Clear All Formatting. Bộ chấm dùng định dạng mặc định của style tại đoạn; style Normal của file này có thể vẫn nghiêng.', 8: 'F12 → Word Template (*.dotx) → tên Cert.dotx → lưu vào đường dẫn hiện dưới đề, mặc định thư mục MOSTrainer bên Documents. Bấm Thư mục lưu… để đổi đường dẫn.'},
 'mos-2019-word-practice-05': {
  2: 'File luyện tập có hai cột đều đang đánh số 1, 2, 3. Nhấp phải số 1 trước Multimedia ở cột thứ hai → Continue Numbering. Nếu Word chưa nối đúng qua ô bảng, chọn Set Numbering Value → đặt giá trị bắt đầu là 4. Giữ cột đầu là 1, 2, 3; cột thứ hai phải thành 4, 5, 6. Không gõ số bằng tay vào nội dung.',
  3: 'Chọn đủ bốn đoạn từ Welcome to website đến hết đoạn The website contains, trước hình logo; không chọn tiêu đề hoặc hình. Layout → Columns → More Columns → Two → Spacing: 0.4 inch (1.016 cm) → Apply to: Selected text. Chỉ bốn đoạn này dùng hai cột, tiêu đề, hình ảnh và phần còn lại giữ một cột.',
  4: 'Đặt con trỏ trong tiêu đề Founder Information → Paragraph → Line and Page Breaks → bật Keep with next. File luyện tập đã tắt thuộc tính này riêng tại tiêu đề. Chỉ đưa tiêu đề và đoạn sau về cùng trang bằng dòng trống hay ngắt trang chưa đáp ứng yêu cầu.',
  5: 'Đặt con trỏ ngay sau Signature by: → References → Insert Citation → Add New Placeholder → nhập Signature1. Không gõ (Signature1) bằng tay và không dùng Add New Source có thông tin tác giả/tiêu đề.',
  7: 'Ở phần trống sau nội dung Bibliography trên trang 2, Insert → Shapes → Scroll: Horizontal → vẽ hình và nhập đúng Congratulation!. Chọn Shape → Shape Format → Wrap Text → Square. Đưa toàn bộ hình vào trang 2, dưới nội dung văn bản. Bộ chấm tự động kiểm tra loại Shape, chữ, Square và vị trí; không yêu cầu kích thước hoặc khoảng cách đến mép trang chính xác.',
 },
 'mos-2019-word-practice-03': {
  1: 'Review → Check Accessibility → trong mục Missing table header, chọn Use first row as header cho từng bảng được liệt kê (file mẫu có 5 bảng). Chuyển sang lỗi tiếp theo đến khi không còn Missing table header. Nếu cần, chọn hàng đầu của bảng → Table Layout → Repeat Header Rows. Không chọn Use first column as header; chỉ in đậm hoặc tô màu hàng đầu chưa đủ.',
  4: 'Trong Microsoft Office Specialist, đặt con trỏ sau dấu chấm cuối đoạn văn thứ hai, ngay trước dấu ¶ → References → Insert Citation → Add New Placeholder → nhập MOS. Không chèn ở cuối đoạn đầu hoặc tạo nguồn Add New Source đã có tác giả/tiêu đề.',
  5: 'Chọn khung ngoài SmartArt → SmartArt Design → tắt Right to Left để hiển thị từ trái sang phải. Thứ tự đọc: Office 2007 → Office 2010 → Office 2013 ở hàng đầu; Office 2016 → Office 2019 → Microsoft 365 Apps ở hàng sau. Giữ đầy đủ sáu phiên bản.',
 },
 'mos-2019-word-practice-04': {
  1: 'Chọn bảng MOS 2019 → Table Layout → Sort → Header row → Sort by Date, Type Date, Ascending → Then by Score, Type Number, Ascending. Giữ đủ các hàng và giá trị gốc. Bộ chấm chấp nhận thứ tự ngày/tháng của dữ liệu Việt Nam và kết quả Date sort của Word dùng tháng/ngày; Score vẫn phải tăng dần trong mỗi nhóm cùng ngày.',
  3: 'Insert → 3D Models → From a File → mở 3D Objects/Glasses.obj trong thư mục dữ liệu của project. Chọn mô hình → Wrap Text → In Line with Text. Bộ chấm nhận diện hình học mô hình Glasses, không dựa vào tên file hay kích thước hiển thị.',
 },
}

def C(check_type, **kw): return {'type': check_type, 'mosRequirement': True, **kw}
def M(reason): return C('manual.review', reason=reason)
def T(kind, **kw): return {'kind': kind, **kw}
def P(target, *tests, **kw): return C('office.properties', target=target, **{'assert': list(tests)}, **kw)
def E(path, value, **kw): return {'path': path, 'equals': value, **kw}
def W(text=None, **kw): return T('word.range', **({'text':text} if text else {}), **kw)
def WS(**kw): return T('word.shape', **kw)
def WT(**kw): return T('word.table', **kw)
def X(sheet, address): return T('excel.range', sheet=sheet, range=address)
def XC(sheet, column): return T('excel.column', sheet=sheet, column=column)
def XT(sheet=None, **kw): return T('excel.table', **({'sheet':sheet} if sheet else {}), **kw)
def PS(slide=None, **kw): return T('ppt.shape', **({'slide':slide} if slide else {}), **kw)
def SL(slide=None, **kw): return T('ppt.slide', **({'slide':slide} if slide else {}), **kw)
def ROOT(path=None): return T('root', **({'path':path} if path else {}))
def XML(query, message): return C('word.xml', query=query, message=message)
def TABLE(target, **kw): return C('word.table_rule',target=target,**kw)
def LIST(**kw): return C('word.list_rule',**kw)
def NOTE(**kw): return C('word.note_rule',**kw)
def COMMENT(**kw): return C('word.comment_rule',**kw)
def FIELD(field, **kw): return C('word.field_rule',field=field,**kw)
def PROP(name,value): return C('word.doc_property', name=name, value=value)
def YES(text,**kw): return C('word.text_exists',text=text,**kw)
def NO(text): return C('word.text_not_exists',text=text)
def ART(effect, **kw): return C('word.artistic_rule',effect=effect,target=WS(shape='picture',**kw))
def set_project(app, group, number, *questions):
    SPECS[f'mos-2019-{app}-{group}-{number:02d}'] = [[*q] if isinstance(q,(list,tuple)) else [q] for q in questions]

# Word: practice projects. Scope follows the heading or supplied starter shape.
set_project('word','practice',1,
 C('word.style_set',preset='linesstylish',label='Lines (Stylish)'),
 LIST(after='Rosa',text='Banksianae',count=5,list='bullet',indent=0),
 NOTE(anchor='Contact Us',text='includes Address'),
 C('word.header_rule',part='header',preset='Integral',exclude_first=True),
 C('word.symbol_rule',before='With the vision of sharing our knowledge',font='Webdings',character=126),
 ART('artisticPencilSketch',name='Picture 9'),
 TABLE(WT(index=1),first_row_merged=True),
 P(WS(shape='picture',name='Picture 7'),E('WrapFormat.Type',0,message='Ảnh hoa hướng dương lớn bên phải chưa ở chế độ Square.')))
set_project('word','practice',2,
 NO('automatic'), [NO('Informatics Technology'),YES('Basic Informatics',contexts=['Responses {text} 17 129 92'])],
 TABLE(WT(near='Lecturers'),cols=2),
 C('word.toc_rule',preset='Automatic Table 1',after_title='Project 2',upper=1,lower=3),
 P(WS(shape='textbox',id=216),E('TextFrame.TextRange.Text','Anytime Account Access.',message='Nội dung trong Text Box xanh đậm phải là "Anytime Account Access." (có dấu chấm cuối).'),E('Fill.ForeColor.RGB',6299648,message='Text Box có sẵn phải giữ nền xanh đậm.')),
 COMMENT(action='absent',anchor='proud'),
 P(W(after='Overview',count=2),E('ParagraphFormat.LineSpacingRule',4),E('ParagraphFormat.LineSpacing',14)),
 P(W(after='Lecturers',count=1),E('Style.NameLocal','Intense Emphasis')))
set_project('word','practice',3,
 TABLE(WT(),all=True,expected_tables=5,header_row=True),
 C('word.page_orientation_rule',page=3,orientation=1,other_orientation=0),
 TABLE(WT(near='Introduce'),column_width=1.57*72),
 C('word.citation_rule',tag='MOS',after='Microsoft Office Specialist',paragraph=2,placeholder=True),
 C('word.smartart_rule',target=WS(shape='smartart',name='Diagram 27'),reading_order=['Office 2007','Office 2010','Office 2013','Office 2016','Office 2019','Microsoft 365 Apps']),
 P(WS(shape='smartart',name='Diagram 27'),E('AlternativeText','Process flow')),
 PROP('Category','tinhoccantho.vn'),
 C('word.format_match',source={'after':'Microsoft Office Specialist','count':1},destination={'after':'Microsoft Office Specialist','skip':1,'count':1}))
set_project('word','practice',4,
 TABLE(WT(near='MOS 2019'),sort=['Date','Score'],date_orders=['dmy','mdy'],preserve_rows=True),
 LIST(text='Internet Computing Core Certification - Global Standard 5',level=3),
 C('word.model_rule',mesh_profile=json.loads(Path(__file__).with_name('glasses-profile.json').read_text('utf-8'))['mesh_profile']),
 ART('artisticPencilSketch',name='Picture 7'),
 C('word.section_rule',before='MOS 2019'),
 TABLE(WT(near='MOS 2019'),repeat_header=True),
 C('word.smartart_rule',target=WS(shape='smartart',near='MOS Level'),bevel=7),
 P(WS(shape='picture',name='Picture 5'),E('WrapFormat.Type',0)))
set_project('word','practice',5,
 P(W(),E('ParagraphFormat.LineSpacingRule',5,message='Chọn toàn bộ nội dung thân tài liệu → Paragraph → Line spacing: Multiple → At: 1.4.'),E('ParagraphFormat.LineSpacing',16.8,tolerance=.1,message='Line Spacing của toàn bộ nội dung thân tài liệu phải là 1.4 lines.')),
 LIST(text='Informatics Technology',count=6,list='number',start=1),
 C('word.columns_rule',scope={'text':'Welcome to website','through':'The website contains'},paragraph_starts=['Welcome to website','Moreover, students','With the vision','The website contains'],count=2,spacing=28.8,exclusive=True),
 P(W('Founder Information',paragraph=True),E('ParagraphFormat.KeepWithNext',True,message='Tiêu đề Founder Information chưa bật Keep with next trong Paragraph → Line and Page Breaks.')),
 C('word.citation_rule',tag='Signature1',anchor='Signature by:',placeholder=True),
 COMMENT(action='resolved',after='Founder Information',until='Signature by:'),
 [P(WS(contains='Congratulation!',page=2),E('AutoShapeType',102,message='Hãy chèn đúng Shape Horizontal Scroll (Scroll: Horizontal).'),E('TextFrame.TextRange.Text','Congratulation!',message='Nội dung Shape phải là Congratulation!.'),E('WrapFormat.Type',0,message='Wrap Text của Shape chưa là Square. Chọn Shape → Shape Format → Wrap Text → Square.'),label='Shape chứa Congratulation! có điểm neo trên trang 2'),C('word.shape_placement_rule',target=WS(contains='Congratulation!',page=2),page=2)],
 C('word.header_rule',absent=True))
set_project('word','practice',6,
 ART('artisticPencilSketch',name='Picture 1'),
 C('word.border_rule',width=24,theme_color=5,color_name='Red, Accent 1'),
 LIST(text='Update knowledge for free',count=3,list='bullet',character=0x25B8,bullet_font='Segoe UI Emoji'),
 PROP('Category','bikes'),[NO('community'),YES('connectivity',contexts=['dedication, {text}, and sharing'])],
 C('word.logo_link_rule',target=WS(shape='picture',name='Picture 1'),address='https://www.facebook.com/profile.php?id=61582683428787&locale=vi_VN'),
 C('word.clear_format_rule',text='awarded to'),
 C('office.export',filename='Cert.dotx',folder='MOSTrainer'))
set_project('word','practice',7,
 P(ROOT(),{'path':'CompatibilityMode','min':15}),
 C('word.title_text_effect',text='CONFIDENTIAL'),
 P(WS(shape='picture',near='Author'),E('WrapFormat.Type',0)),
 C('word.bookmark_rule',name='Ico',at_start='Internal use refers to items for use in a project'),
 C('word.toc_rule',upper=1,lower=1),
 [NO('TinHocCanTho'),YES('THCT',contexts=['Trungtam{text}@gmail.com','https://{text}.vn','facebook.com/daotao{text}'])],
 [NOTE(note='endnote',convert_all=True,expected_count=2),
  NOTE(note='endnote',anchor='Microsoft Word (Office 2019)',text='https://learn.microsoft.com/en-us/certifications/exams/mo-100/'),
  NOTE(note='endnote',anchor='https://www.youtube.com/@giaiphaptinhoc',
       text=['https://www.youtube.com/@trungtamtinhoccantho', 'https://www.youtube.com/@trungtamTHCT'])],
 C('office.export',filename='Notes.dotx',folder='MOSTrainer'))
set_project('word','practice',8,
 NOTE(anchor='sources',paragraph_after='Overview',text=['Free resources','Free resource']),
 C('word.margins',top=1.905,bottom=1.905,left=1.27,right=1.27),
 TABLE(WT(contains='Categories'),header_row=True),
 C('word.clear_format_rule',text='MOS is the only justification',whole_paragraph=True),
 TABLE(WT(index=1),spacing=1.44),
 COMMENT(action='resolved',after='MOS Version'),
 P(WS(shape='picture',name='Picture 4'),E('Line.ForeColor.ObjectThemeColor',5),E('Line.ForeColor.Brightness',-.25)),
 C('word.revisions_rule',
   accepted=['Project 8:', 'Welcome to website https://blogdaytinhoc.com/',
             'we create website Information Communications and Technologies',
             'The following table shows the inspection results – update Oct 2023:',
             'For more information, please visit fan page: https://blogdaytinhoc.com/'],
   removed=['HOCICT – Information and Communication Technologies', 'http://www.hocict.edu.vn',
            'we create website HOCICT-', 'The following table shows the results of article statistics',
            'https://www.facebook.com/hocict.edu.vn']))

# Word: mock 1 (seven projects of five questions).
set_project('word','mock-1',1,
 [C('word.convert_table_rule',near='Weekly Rental',separator='tabs'),M('Thiếu file đầu vào: cần đối chiếu giữ nguyên mọi ô dữ liệu và định dạng sau chuyển bảng thành văn bản.')],
 C('word.hyperlink',text='log cabin',address='https://en.wikipedia.org/wiki/Log_cabin'),
 C('word.section_rule',before='Affordable Pricing',page=2),
 [LIST(text='Living area',list='bullet'),M('Đối chiếu Picture Bullet Trees.png cho toàn bộ danh sách Living area đến dryer; cần ảnh nguồn và tài liệu gốc.')],
 M('Đối chiếu đúng sơ đồ mặt bằng ở trang 1 và preset Simple Frame, Black; chưa có file nguồn để xác định ảnh và các thuộc tính của preset.'))
set_project('word','mock-1',2,
 [P(WS(shape='textbox',contains='Note:'),{'path':'TextFrame.TextRange.Text','contains':'Note:'}),M('Đối chiếu toàn bộ đoạn Note được di chuyển vào textbox ở cuối trang và không còn bản sao ngoài textbox.')],
 C('word.margins',top=2.54,bottom=2.54,left=3.81,right=3.81),
 C('word.style_set',preset='linessimple',label='Lines (Simple)'),
 [C('word.border_rule',width=12),M('Đối chiếu màu Light Blue với bảng màu của theme tài liệu gốc.')],
 [P(WS(shape='picture'),E('WrapFormat.Type',1)),M('Đối chiếu đúng ảnh Apps.jpg được chèn giữa tiêu đề và đoạn đầu; thiếu file đầu vào và ảnh nguồn.')])
set_project('word','mock-1',3,
 TABLE(WT(page=1),sort=['Flavor']),
 LIST(text='The Party People',through='I Scream, U Scream',list='bullet'),
 [P(WS(shape='textbox',contains='We love the unique'),{'path':'TextFrame.TextRange.Text','contains':'Salt Lake City'}),M('Đối chiếu preset Austin Quote và vị trí ngay trước câu trích dẫn.')],
 ART('artisticPaintBrush',page=1),
 M('Đối chiếu đúng hình Ice Cream và 3-D Rotation Parallel, Off Axis 1: Right; thiếu file gốc để nhận diện ảnh.'))
set_project('word','mock-1',4,
 C('word.bookmark_rule',name='Resorts',text='WORLD-CLASS SKI RESORTS'),
 [FIELD('TOC',code_contains='Caption,4,Heading 1,2,Heading 2,3,Title,1'),M('Đối chiếu định dạng Formal và vị trí dưới TABLE OF CONTENTS.')],
 [TABLE(WT(contains='Resort Name'),cols=5,style='Grid Table 5 Dark - Accent 1'),M('Đối chiếu toàn bộ văn bản Resort Name đến cuối tài liệu được chuyển thành bảng theo Tabs, cột Auto.')],
 [LIST(text='SKI RESORTS',list='bullet',character=0x25A0),M('Đối chiếu danh sách trong sidebar trang 3 và dấu vuông đậm khớp các danh sách khác.')],
 COMMENT(action='resolved',page=-1))
set_project('word','mock-1',5,
 C('word.columns_rule',after='1.1 SEEK TRUTH AND REPORT IT',count=2),
 NOTE(note='endnote',anchor='Improving and protecting journalism since 1909',text='http://www.spj.org/index.asp',number_style=0),
 M('Đối chiếu SmartArt ở trang 2 có Colorful Range - Accent Colors 5 to 6; cần theme và đồ họa nguồn.'),
 C('word.smartart_rule',target=WS(shape='smartart',last=True),count=4,text=['Be Accountable and Transparent']),
 [P(WS(shape='smartart',page=1),{'path':'Type','min':1}),M('Đối chiếu đúng SmartArt đã di chuyển từ trang 2, nằm giữa tiêu đề và 1 Code of Ethics.')])
set_project('word','mock-1',6,
 P(ROOT('ActiveWindow.View'),E('ShowParagraphs',True)),
 [C('word.header_rule',absent=True),M('Đối chiếu các thuộc tính ẩn khác được giữ nguyên so với bản gốc.')],
 COMMENT(action='reply',text='Green'),
 C('word.paragraph_style',text='Preventing Fleas and Ticks',style='Heading2'),
 [P(WT(),E('AllowAutoFit',True)),M('Đối chiếu bảng dùng AutoFit Contents, không phải AutoFit Window; cần dữ liệu bảng gốc.')])
set_project('word','mock-1',7,
 PROP('Content status','Draft'),YES('Registered®'),
 [*[P(W(t),E('Font.SmallCaps',True)) for t in ['Trademark','Registered','Copyright']]],
 [P(ROOT(),E('TrackRevisions',True)),M('Đối chiếu Track Changes được khóa bằng mật khẩu Legal; không thử thay đổi bảo vệ trong lúc chấm.')],
 COMMENT(action='add',anchor='Fair Use Law',text='Should we explain Fair Use Law?'))
set_project('word','mock-2',1,
 [C('word.page_number',part='footer'),M('Đối chiếu mẫu Accent Bar 4 trên mọi trang; chỉ có trường PAGE chưa đủ xác nhận preset.')],
 PROP('Keywords','Course'),P(ROOT('ActiveWindow.View'),E('ShowParagraphs',True)),
 COMMENT(action='absent'),TABLE(WT(near='GRADING',before='COURSE LENGTH'),rows=6,cols=2))
set_project('word','mock-2',2,
 P(ROOT(),E('TrackRevisions',True)),
 [C('word.convert_table_rule',separator='paragraphs'),M('Đối chiếu dữ liệu và định dạng font được giữ nguyên so với bảng nguồn.')],
 LIST(after='What is Regular Maintenance?',count=5,list='number',start=1),
 [P(WS(),E('AutoShapeType',21),E('Fill.ForeColor.RGB',16711680)),M('Đối chiếu Heart nằm dưới dòng cuối tài liệu; thiếu tài liệu nguồn.')],
 M('Cần tài liệu gốc để xác định ảnh đầu tiên và vị trí căn theo lề trái, ngang câu Does your computer...'))
set_project('word','mock-2',3,
 [P(WS(shape='model3d',page=2),E('WrapFormat.Type',0)),M('Đối chiếu Visor.glb ở ô xám trang 2, Middle Center; thiếu mô hình và tài liệu nguồn.')],
 YES('Game Over™'),TABLE(WT(contains='More of Our Most Popular Games!'),all_merged=True),
 [LIST(after='More of Our Most Popular Games!',list='number'),M('Đối chiếu số bắt đầu nối tiếp danh sách trang 1; thiếu tài liệu nguồn.')],
 M('Đối chiếu Remove Background đúng hình các nhân vật góc dưới phải trang 1 và vùng giữ/xóa của ảnh nguồn.'))
set_project('word','mock-2',4,
 FIELD('BIBLIOGRAPHY',anchor='Bibliography'),[NO('Where to find'),M('Thiếu tài liệu gốc để đối chiếu đã xóa đủ cả tiêu đề và đoạn tại bookmark sites.')],
 [C('word.header_rule',part='footer',text='Ancient Cultures',exclude_first=True),M('Đối chiếu preset Blank; không chỉ có chữ chân trang.')],
 [FIELD('CITATION',anchor='created rock art.'),M('Đối chiếu nguồn Citation David Greywolfe trên trang 3 với danh mục nguồn gốc.')],
 [FIELD('TOC'),NO('<Insert Table of Contents Here>'),M('Đối chiếu preset Automatic Table 2 và vị trí ở trang đánh số 1.')])
set_project('word','mock-2',5,
 M('Thiếu tài liệu gốc để nhận diện chính xác văn bản ngày ở góc đối diện Vol 5 Issue 1 và so toàn bộ định dạng.'),
 [P(WS(shape='picture',index=1),E('AlternativeText','New Logo')),M('Đối chiếu đúng ảnh đầu tiên thiếu Alt Text theo kết quả Accessibility, không mặc định là ảnh đầu tài liệu.')],
 TABLE(WT(contains='Month'),column_width=72),
 [P(WS(shape='picture',near="Don't Forget Your Permit"),E('WrapFormat.Type',4),E('Height',108,tolerance=1)),M('Đối chiếu đúng Hiker.png nằm phía trên tiêu đề; thiếu ảnh nguồn.')],
 [P(WS(shape='smartart'),E('Width',432,tolerance=1),E('Height',36,tolerance=1)),C('word.smartart_rule',target=WS(shape='smartart'),layout='Basic Process'),M('Đối chiếu vị trí trên For more information và Colored Fill - Accent 5.')])
set_project('word','mock-2',6,
 M('Cần ảnh/tài liệu Project để đối chiếu đúng vùng Screen Clipping dưới Landscaping Made Easy.'),
 [NOTE(note='endnote',anchor='Designing Your Yard'),M('Đối chiếu giữ đúng nội dung Footnote nguồn khi chuyển sang Endnote.')],
 C('word.columns_rule',text='General Appearance',through='height of the tree.',count=2,width=223.2,line=True),
 XML("boolean(//w:p[contains(.,'The bigger the root ball, the better.')]/preceding-sibling::w:p[1]//w:br[@w:type='column'] | //w:p[contains(.,'The bigger the root ball, the better.')]//w:br[@w:type='column'])",'Chưa có Column Break ngay trước mục cuối trong Trunk.'),
 TABLE(WT(),title='Office Hours'))
set_project('word','mock-2',7,
 [YES('Hey, Teachers!'),YES('Workshop'),YES('Saturday'),NO('Friday'),P(ROOT('Revisions'),E('Count',0)),M('Đối chiếu ba sửa đổi với bản gốc để xác nhận đúng phần Camp → Workshop và Saturday giữ nguyên.')],
 M('Thiếu tài liệu gốc để xác định danh sách cần đặt Single Line Spacing 1.0.'),
 M('Thiếu tài liệu gốc để xác định toàn bộ danh sách cần tăng lên Level 2.'),
 C('word.smartart_rule',target=WS(shape='smartart'),count=3,bevel=2),
 [C('office.export',filename='MSWorkshop.pdf'),M('Không thể xác nhận thao tác không mở PDF từ trạng thái tài liệu; đối chiếu thêm nếu cần lịch sử thao tác.')])

def F(sheet,column,operation,**kw): return C('excel.formula_rule',target=XC(sheet,column),operation=operation,**kw)
def FC(sheet,cell,operation,**kw): return C('excel.formula_rule',target=X(sheet,cell),operation=operation,**kw)
def CH(sheet=None,**kw): return C('excel.chart_rule',target=T('excel.chart',**({'sheet':sheet} if sheet else {}),**kw.pop('select',{})),**kw)
def CF(target,**kw): return C('excel.conditional_rule',target=target,**kw)
def SORT(sheet,*keys,**kw): return C('excel.sort_rule',target=XT(sheet,**kw),keys=[{'column':k[0],'descending':k[1]} if isinstance(k,tuple) else {'column':k} for k in keys])
def VIEW(sheet,**kw): return C('excel.view_rule',sheet=sheet,**kw)
def IMPORT(filename,**kw): return C('excel.import_rule',filename=filename,**kw)
def XP(name,value): return P(ROOT(),E(f"BuiltinDocumentProperties['{name}'].Value",value))
def UNLOCATED(detail): return M('Đề chưa chỉ rõ '+detail+'; cần xác định từ đề/tệp đầy đủ để tránh chấm nhầm đối tượng.')

set_project('excel','practice',1,
 P(T('excel.sheet',sheet='Exam Bookings'),E('PageSetup.PrintArea','$A$7:$I$46')),
 C('excel.filter_rule',target=XC('Weekly Summary','Certiport ID'),value=90039921),
 F('Suppliers','Discount','if',function='IF',sources=['Quantity in Stock'],threshold=6000,operator='>',**{'true':'Yes','false':'No'}),
 SORT('Suppliers','Toy Category','Supplier Name'),
 F('Customers','Email Address','concat',sources=['First Name'],suffix='@tinhoccantho.vn'),
 [P(XT(),E('ShowTableStyleRowStripes',True),match='any'),UNLOCATED('tên table cần tô xen kẽ dòng')],
 CH(select={'chart_sheet':'Fee Chart'},chart_sheet='Fee Chart',source_sheet='Exam Bookings'),
 CF(X('Suppliers','A:XFD'),absent=True))
set_project('excel','practice',2,
 IMPORT('Instructor.csv',sheet='Instructors',cell='A1',table=True),
 UNLOCATED('worksheet của độ rộng B:G = 12'),
 C('excel.sparkline_rule',target=X('Enrollment','E3:E6'),spark_type=2,source_columns='B:D'),
 UNLOCATED('worksheet cần Freeze hai hàng đầu'),
 FC('Figure','L10','sum_names',function='SUM',names=['Total1','Total2','Total3']),
 [P(T('excel.chart'),E('Parent.ShapeRange.AlternativeText','Yearly Revenue'),match='any'),UNLOCATED('biểu đồ cần đặt Alt Text Yearly Revenue')],
 CF(XC('Car Inventory','Price'),icon_set=4,exact_range=True),
 [P(XT(),E('TableStyle.Name','TableStyleMedium1'),match='any'),UNLOCATED('tên table cần áp dụng Medium 1')])
set_project('excel','practice',3,
 C('excel.named_range_rule',name='Convertible',sheet='Used Car Sales',areas=['A18:J19'],empty=True,allowed_fill={'I18':'=G18*H18','I19':'=G19*H19'}),
 UNLOCATED('worksheet của vùng F2:G11 cần hiển thị hai chữ số thập phân'),
 [C('excel.data_rule',target=XC('Informatics Exam','Exam'),not_contains='IELTS'),M('Đối chiếu dữ liệu ngoài table giữ nguyên; không xóa cả hàng worksheet.')],
 F('GMetrix Account','Monthly Average','average',function='AVERAGE',sources=['January','February','March','April'],per_row=True),
 [CH(axis_title='Account'),UNLOCATED('biểu đồ cần đổi tên trục đứng')],
 UNLOCATED('worksheet chứa ô A2 cần căn trái'),
 C('excel.fill_rule',target=XC('Used Car Sales','Total'),seed='I6',baseline=True,cleared_range='A18:J19'),
 [FC('Suppliers','L2','max',function='MAX',sources=['Stock Value']),M('Ô kết quả MAX được suy ra từ nhãn Maximum Stock Value tại K2 trong file mẫu; đối chiếu đề đầy đủ nếu yêu cầu vị trí khác.')])
set_project('excel','practice',4,
 [CH('Demographics',select={'title':'Toys Category'},plot_by=1,series_count=5),M('Đối chiếu Switch Row/Column và toàn bộ nguồn dữ liệu của Toys Category với mẫu gốc.')],
 C('excel.format_match',source=X('Used Car Sales','A1:A2'),destination=X('New Car Sales','A1:A2')),
 CH(select={'chart_sheet':'Informatics Exam'},chart_sheet='Informatics Exam',legend=False,values_only=True),
 [C('excel.data_rule',target=X('New Car Sales','A4:J30'),table_absent=True),M('Đối chiếu giữ nguyên toàn bộ định dạng sau Convert to Range.')],
 [CH(chart_type=51,series=['Quantity'],only_series=True),UNLOCATED('biểu đồ và vùng tháng/Quantity cần tạo')],
 [F('Demographics','TCC','left',function='LEFT',sources=['Category'],characters=2),M('Đề ghi TTC nhưng file mẫu ghi TCC. Đang kiểm tra cột TCC theo cùng yêu cầu lấy hai ký tự đầu Category.')],
 UNLOCATED('worksheet và hai ô nguồn Lastname/Firstname cho công thức B10'),
 [P(T('excel.sheet'),{'path':'PageSetup.CenterFooter','regex':r'(?i)^Page\s+&P\s+of\s+&N$'},match='any'),UNLOCATED('worksheet cần chân trang Page 1 of tổng số trang')])
set_project('excel','practice',5,
 M('Đề không cung cấp URL đích của QR Image. Cần URL chính xác để chấm đúng ảnh và địa chỉ.'),
 P(XT('Informatics'),E('Name','Informatics')),
 CH('Figure',series=['2017','2018','2019'],data_table=True,legend_keys=False),
 UNLOCATED('table cần Convert to Range, vì workbook có nhiều table và các câu sau vẫn cần table khác'),
 F('Informatics','Total','multiply',sources=['Quantity'],names=['Fee']),
 [P(XT(),E('ShowTableStyleRowStripes',True),match='any'),UNLOCATED('table cần Banded Rows sau khi chuyển một table khác thành range')],
 [*[C('excel.merged',sheet='Figure',range=area) for area in ['K3:L3','K11:L11','K19:L19']],M('Đối chiếu đúng worksheet Figure theo file mẫu; đề tóm tắt không nêu tên worksheet.')],
 [*[P(X('Figure',cell),E('Style.Name','Heading 4')) for cell in ['K3','K11','K19']],*[P(X('Figure',cell),E('Style.Name','Explanatory Text')) for cell in ['K4','L4','K12','L12','K20','L20']],M('Đối chiếu worksheet Figure theo file mẫu.')])
set_project('excel','practice',6,
 [CH(color=2),UNLOCATED('biểu đồ cần Colorful Palette 2')],
 [C('excel.aggregate_find_rule',sheet='Key Applications',column='PowerPoint',source_range='F2:F30',operation='countblank',function='COUNTBLANK'),UNLOCATED('ô đích chứa hàm đếm sinh viên thiếu kết quả PowerPoint')],
 [C('excel.format_match',source=X('Key Applications','A32'),destination=X('Key Applications','A35:A37')),C('excel.data_rule',target=X('Key Applications','A35:A37'),cells=[{'sheet':'Key Applications','cell':cell,'value':v} for cell,v in [('A35','Average'),('A36','Min'),('A37','Max')]]),UNLOCATED('worksheet của vùng A32 và A35:A37')],
 P(ROOT(),{'path':"BuiltinDocumentProperties['Title'].Value",'contains':'Version 20230328'}),
 [C('excel.table',sheet='Living Online',range='A1:G30',headers=True,style='TableStyleMedium7'),M('Đề không chỉ rõ worksheet; Living Online là vùng A1:G30 tương ứng trong file mẫu. Đối chiếu worksheet và màu Orange theo theme.')],
 UNLOCATED('worksheet cần độ rộng B:J = 15.22'),
 P(X('Computing Fundamentals','E2:E30'),E('WrapText',True)),
 CH(select={'chart_sheet':'Living Online Chart'},chart_sheet='Living Online Chart',source_sheet='Living Online'))
set_project('excel','practice',7,
 VIEW('Sales by Exam',formulas=True),
 [C('excel.shift_rule',sheet='Subcribe Results',source='E8:F23',destination='E7:F22',baseline=True),UNLOCATED('worksheet của thao tác xóa E7:F7 dịch lên')],
 [CH(style=7,monochromatic=True),UNLOCATED('biểu đồ cần Style 7 và palette Monochromatic')],
 [C('office.personal_info_rule'),M('Đối chiếu giữ nguyên những thuộc tính ẩn và nội dung khác không thuộc Document Properties/Personal Information.')],
 [CH('Next Period',chart_type=51,series=['Average cost per student'],only_series=True),M('Đối chiếu nhãn nhóm Course và toàn bộ số liệu với bảng nguồn Next Period.')],
 [C('excel.table',sheet='Subcribe Results',range='A7:F11',headers=True,style='TableStyleLight14'),UNLOCATED('worksheet cần table A7:F11 và màu Green theo theme')],
 [F('Exam History','Total Notice','if',function='IF',sources=['Total Level %'],threshold=.15,operator='<',**{'true':'Low','false':''}),M('Đề ghi Total Level nhưng dùng ngưỡng 15%; file mẫu có cả Total Level và Total Level %. Cần xác nhận cột phần trăm là cột đích của yêu cầu.')],
 [C('excel.named_range_rule',name='Registration',areas=['A3:B7']),UNLOCATED('worksheet của named range Registration')])
set_project('excel','practice',8,
 F('Forecast','Quarter 2','multiply',sources=['Quarter 1'],names=['Q2_Increase']),
 [C('excel.data_rule',target=XC('Top Toys Category','Toys'),not_contains='Wooden Toys'),M('Đối chiếu giữ nguyên dữ liệu ngoài table khi xóa Table Row.')],
 P(XC('First half of the year','Test site'),E('HorizontalAlignment',-4131),E('IndentLevel',1)),
 C('excel.sparkline_rule',target=XC('First half of the year','Trend'),spark_type=3,source_columns='B:G'),
 C('excel.total_rule',sheet='First half of the year',table='Q1_Sales',columns=['January','February','March','April','May','June','Total'],calculation=1),
 F('First half of the year','Inactive','countzero',function='COUNTIF',sources=['January','February','March','April','May','June'],per_row=True),
 SORT('Top Toys Category','Toys',('Total Sales',True)),
 M('Quick Layout 3 cần đối chiếu cấu trúc biểu đồ với preset và đúng biểu đồ đích; đề không chỉ rõ biểu đồ.'))

set_project('excel','mock-1',1,
 [IMPORT('Accessories.csv',new_sheet=True,table=True,data_model=True),M('Cần Accessories.csv để đối chiếu toàn bộ dữ liệu nhập, delimiter và việc thêm vào Data Model.')],
 [P(X('Rental Rates','A4:D4'),E('Style','Normal')),M('Đối chiếu Clear Formats toàn bộ font, border, fill và number format với mặc định; giữ dữ liệu.')],
 P(XT(),E('Name','Rates')),
 P(T('excel.sheet',sheet='Rental Rates'),E('PageSetup.Orientation',2)),
 M('Cần đối chiếu báo cáo Compatibility Checker trên worksheet mới với workbook nguồn; chỉ có sheet mới không chứng minh đã kiểm tra.'))
set_project('excel','mock-1',2,
 [C('excel.merged',sheet='Fishing',range='A1:E1'),M('Đối chiếu alignment được giữ nguyên so với file gốc.')],
 C('excel.hyperlink_rule',target=X('Tents','B13'),sub_address='Fishing!A4'),
 CF(XC('Tents','Inventory'),icon_set=3,exact_range=True),
 [CH('Tents',category_contains='Giant Truck Bed Tent'),M('Đối chiếu nguồn biểu đồ mở rộng bao gồm ô B7 và giữ các dữ liệu khác.')],
 CH('Tents',style=4))
set_project('excel','mock-1',3,
 [C('excel.replace_rule',old='Choco',new='Chocolate'),M('Cần workbook gốc để kiểm tra số lần thay thế và dữ liệu khác giữ nguyên.')],
 [P(T('excel.sheet',sheet='Costs'),{'path':'PageSetup.PrintTitleRows','regex':r'^\$1:\$[1-9][0-9]*$'}),M('Cần workbook gốc để xác định hàng logo và column headings phải lặp lại.')],
 C('excel.number_format',sheet='Costs',range='B:E',category='number'),
 [CH('Profits',series=['Expense','Income'],only_series=True),M('Đối chiếu Flavors làm nhãn trục ngang và nguồn dữ liệu gốc.')],
 CH('Profits',legend_position=-4160))
set_project('excel','mock-1',4,
 C('excel.named_range_rule',name='Prices',areas=['D5:D15','D18:D26']),
 FC('Price List','H5','sum_names',names=['Price_10G','Install_10G','Support_10G']),
 [CF(T('excel.sheet'),absent=True),UNLOCATED('worksheet cần xóa toàn bộ Conditional Formatting')],
 [C('excel.header_rotation_rule',sheet='Price List',headers=['Port Size','Band Size','Price','Install','Support'],orientation=45),M('Đối chiếu đủ hai bảng trong file gốc.')],
 SORT('Price List','Wired Equipment','Port Size',column='Wired Equipment'))
set_project('excel','mock-1',5,
 VIEW('Catalog',freeze_rows=3,freeze_cols=0),XP('Content status','Draft'),
 P(T('excel.sheet',sheet='Q1 Sales'),E('PageSetup.PrintArea','$A$1:$F$17')),
 FC('Q1 Sales','B19','sum',function='SUM',sources=['Total']),
 [FC('Q1 Sales','B4','concat',sources=['Description','Style'],source_sheet='Catalog',separator=' - '),M('Cần workbook gốc để xác định hàng Description/Style thuộc sản phẩm tương ứng trên Catalog.')])
set_project('excel','mock-1',6,
 C('excel.total_rule',sheet='Qtr 1',column='Total Entries',calculation=1),
 [C('excel.aggregate_find_rule',sheet='Qtr 1',column='Total Entries',function='MAX',operation='max',result_column=5),M('Đối chiếu ô kết quả ở hàng Maximum với file nguồn.')],
 [CH('Qtr 1',chart_type=5,series=['Total'],only_series=True),M('Đối chiếu Entries là nhãn nhóm, dữ liệu chỉ Entries và Total, biểu đồ nằm dưới bảng.')],
 C('excel.table',sheet='Qtr 2',range='A2:E10',headers=True,style='TableStyleLight14'),
 M('Đối chiếu Quick Layout 2 trên đúng biểu đồ thanh Qtr 1; preset layout không được lưu dưới dạng số layout.'))
set_project('excel','mock-1',7,
 [C('excel.fill_rule',target=X('Employee Bonuses','F4:F11'),seed='F4',mixed=True),M('Cần workbook gốc để xác định công thức Commission và tỷ lệ phải cố định; không chỉ kiểm tra có dấu $.')],
 [C('excel.fill_rule',target=XC('Employee Bonuses','Total Compensation'),seed='G4'),M('Đối chiếu công thức G4 ban đầu với file nguồn để tránh sao chép một công thức sai.')],
 [C('excel.data_rule',target=XC('Parts','Salesperson'),not_contains='Allen'),M('Đối chiếu Allen đã xóa đúng hàng và dữ liệu khác giữ nguyên.')],
 P(XT('Parts'),E('TableStyle','TableStyleMedium1')),
 C('excel.sparkline_rule',target=X('Parts','F4'),spark_type=1,source_columns='C:E'))
set_project('excel','mock-2',1,
 [C('excel.named_range_rule',name='AppHeading2',empty=True),M('Cần workbook gốc để xác nhận named range vẫn trỏ đúng ô và định dạng giữ nguyên.')],
 P(X('Downloads','27:27'),E('RowHeight',78)),
 P(X('Downloads','A27'),E('Style','40% - Accent2')),
 C('excel.table',sheet='Downloads',range='A3:B24',headers=True,style='TableStyleLight10'),
 [P(T('excel.sheet',sheet='Downloads'),{'path':'PageSetup.RightFooter','contains':'&D'}),VIEW('Downloads',view=1)])
set_project('excel','mock-2',2,
 [IMPORT('PetFoods.txt',new_sheet=True,table=True),M('Cần PetFoods.txt để đối chiếu toàn bộ dữ liệu và dòng header nhập vào sheet mới.')],
 [C('excel.hyperlink_rule',target=X('Feed Inventory','C27'),absent=True),M('Cần workbook gốc để đối chiếu văn bản C27 được giữ nguyên.')],
 CF(XC('Feed Inventory','Inventory'),absent=True),
 C('excel.table',sheet='Organic Feed',range='A3:F10',headers=True,style='TableStyleMedium7'),
 CH('Feed Inventory',style=11))
set_project('excel','mock-2',3,
 [VIEW('Costs',view=3),C('excel.page_break_rule',sheet='Costs',row=21)],
 C('excel.format_match',source=X('Profits','A2:G2'),destination=X('Costs','A2:G2')),
 FC('Profits','A29','average',function='AVERAGE',sources=['Cost']),
 CH('Profits',select={'title':'Flavor Expenses, Income and Profit'},series=['Total Profit']),
 C('excel.filter_rule',target=XC('Profits','Cost'),mode='above_average'))
set_project('excel','mock-2',4,
 M('Quick Access Toolbar là thiết lập giao diện theo tài khoản Office; cần kiểm tra nút Open trong giao diện, không suy ra từ workbook.'),
 XP('Title','New Rates'),
 [P(T('excel.sheet',sheet='Rooms'),E('PageSetup.PrintArea','$A$1:$F$10')),UNLOCATED('worksheet cần vùng in A1:F10')],
 [C('office.export',filename='Rent_Prices.htm'),M('Đối chiếu nội dung trang web đúng worksheet Rooms và định dạng HTML, không chỉ tên file.')],
 P(X('Rooms','2:2'),E('WrapText',True)))
set_project('excel','mock-2',5,
 [C('excel.data_rule',target=X('Sold','A:A'),empty=True),M('Cần workbook gốc để kiểm tra dữ liệu cột A cũ đã dịch sang B, không chỉ có cột trống.')],
 VIEW('Sold',split_row=6,split_column=0,frozen=False),
 VIEW('Vehicles',freeze_rows=3,freeze_cols=0),
 P(XT('Sold'),E('ShowTableStyleRowStripes',True)),
 FC('Vehicles','B4','left',function='LEFT',source_cell='D4',characters=2))
set_project('excel','mock-2',6,
 [C('excel.sparkline_rule',target=X('Qtr 2','F10:F14'),spark_type=2,source_columns='C:E'),M('Đối chiếu nguồn Apr–Jun và Gold, Sparkline Style Accent 2, Darker 25% với file gốc.')],
 CH(select={'chart_sheet':'Qtr 2 Chart'},chart_sheet='Qtr 2 Chart',chart_type=5),
 C('excel.number_format',sheet='Qtr 1',range='B:E',category='accounting',decimal_places=2,contains='$'),
 [CH('Qtr 1',select={'title':'Qtr 1 Location Revenue'}),M('Đối chiếu các months trên trục x, revenue trên trục y và đúng toàn bộ dữ liệu từ file gốc.')],
 VIEW('Qtr 2',formulas=True))
set_project('excel','mock-2',7,
 [C('excel.sparkline_rule',target=XC('Average Call Time','Trend')),M('Cần workbook gốc để đối chiếu loại sparkline và nguồn dữ liệu từng hàng khi sao chép.')],
 C('excel.total_rule',sheet='Employee Hours',column='Total Hours',calculation=1),
 FC('Employee Hours','H4','if',function='IF',source_cell='J4',threshold=40,operator='>',**{'true':'Yes','false':'No'}),
 FC('Employee Hours','I4','upper',function='UPPER',source_cell='A4'),
 [CH('Average Call Time',chart_type=54,color=4,series=['Friday'],only_series=True),M('Đối chiếu Salesperson là nhãn nhóm, số liệu Friday đúng nguồn và biểu đồ nằm bên phải bảng.')])

def TRANS(**kw): return C('ppt.transition_rule',**kw)
def ANIM(target,**kw): return C('ppt.animation_rule',target=target,**kw)
def SMART(target,layout=None,**kw):
    if 'text' in kw and 'order' not in kw and 'count' not in kw: kw['count']=len(kw['text'])
    return C('ppt.smartart_rule',target=target,**({'layout':layout} if layout else {}),**kw)
def PC(slide=None,**kw): return T('ppt.chart',**({'slide':slide} if slide else {}),**kw)
def GEO(target,**kw): return C('ppt.geometry_rule',target=target,**kw)
def PTABLE(**kw): return C('ppt.table_rule',**kw)
def PP(name,value): return P(ROOT(),E(f"BuiltInDocumentProperties['{name}'].Value",value))
def FOOT(text=None): return C('ppt.footer_rule',exclude_title=True,number=True,**({'text':text} if text else {}))
def PPRINT(copies,**kw): return P(ROOT('PrintOptions'),E('OutputType',5),E('NumberOfCopies',copies),*[E(k,v) for k,v in kw.items()])

set_project('powerpoint','practice',1,
 [P(PS(6,shape='picture',position='top_right'),E('AlternativeText','Tin Hoc Sao Viet')),M('Thiếu file đầu vào Project 1 để xác định đúng ảnh góc trên phải khi có nhiều ảnh.')],
 SMART(PS(5,shape='smartart'),'Vertical Box List',text=['Good Knowledge','Strong Skills','Professional Attitude']),
 C('ppt.zoom_rule',slide=1,kind='slide',destinations=['Instructors']),
 [GEO(PS(3,shape='picture'),min=2,equal=['Top']),M('Cần file gốc để đối chiếu tọa độ ngang của từng ảnh không bị thay đổi.')],
 P(PC(8),E('HasDataTable',True),E('DataTable.ShowLegendKey',True)),
 GEO(PS(6,shape='group'),count=1,group_pictures=4),
 [GEO(PS(shape='star'),min=2,equal=['Width','Height']),UNLOCATED('slide và các ngôi sao cần so kích thước')],
 [P(PS(5,shape='model3d'),E('Height',374.4,tolerance=1)),M('Đối chiếu 3D Model View Above Front Right; cần thông số camera của model nguồn.')])
set_project('powerpoint','practice',2,
 C('ppt.section_rule',name='Office 2019',first=12,count=3),
 ANIM(PS(4,shape='star'),effect=94),
 PTABLE(slide_title='Exams lengths',slide=11,not_contains='Note',cols=4),
 P(SL(7),E('SlideShowTransition.Hidden',True)),
 [SMART(PS(shape='smartart'),'Basic Block List'),UNLOCATED('slide chứa danh sách cần chuyển thành Basic Block List')],
 [C('ppt.artistic_rule',target=PS(8,shape='picture'),effect='artisticPaintStrokes'),M('Đối chiếu Picture Style Bevel Perspective, không chỉ Artistic Effect.')],
 [P(PS(3,arrows=True),E('Shadow.Visible',True),E('Shadow.Style',1),E('Shadow.OffsetX',-4.2426,tolerance=.2),E('Shadow.OffsetY',4.2426,tolerance=.2),match='all'),GEO(PS(3,arrows=True),count=2)],
 [P(PS(auto_shape=179),E('LockAspectRatio',True)),C('ppt.baseline_geometry_rule',target=PS(auto_shape=179),height_factor=2)])
set_project('powerpoint','practice',3,
 ANIM(PS(8,name='Content Placeholder 3'),direction=4,duration=1.5,entrance=True),
 [GEO(PS(9,shape='video'),count=1),M('Đối chiếu video Office đúng tệp nguồn và vị trí bên phải hình ảnh.')],
 [P(PC(18),E('ChartType',65)),C('ppt.chart_source_rule',slide=18)],
 [C('ppt.artistic_rule',target=PS(slide_title='MOSWC 2023',shape='picture'),effect='artisticPaintBrush'),M('Đối chiếu Picture Style Bevel Perspective Left, White.')],
 [C('ppt.zoom_rule',slide=2,kind='section',count=3),UNLOCATED('tên ba section đích của Section Zoom')],
 M('Đề thiếu vùng cần highlight. Cần đối chiếu nét mực Draw Highlighter Yellow 6 mm đúng nội dung, không suy ra từ một hình màu vàng.'),
 P(PC(14),E('ChartType',57)),TRANS(effect=3911))
set_project('powerpoint','practice',4,
 C('ppt.import_slides_rule',filename='Logistics Services',append=True),
 # Original slide 3 moves when the Summary Zoom slide is inserted. It already contains a 3D model.
 P(PS(slide_id=258,shape='model3d'),E('Height',119.52,tolerance=1),E('Width',201.6,tolerance=1),match='any'),
 FOOT('LAIP-Draft'),
 [C('ppt.zoom_rule',after_title='Logistics Services',kind='summary',count=4),UNLOCATED('bốn slide đích cần liên kết trong Summary Zoom')],
 [P(PS(2,arrows=True),E('Shadow.Visible',True),E('Shadow.Style',1),E('Shadow.OffsetX',-2.1213,tolerance=.2),E('Shadow.OffsetY',-2.1213,tolerance=.2),match='all'),GEO(PS(2,arrows=True),count=4)],
 [C('ppt.hyperlink_rule',slide=1,text='Contact Us',address='https://www.longanport.com'),M('File gốc hiển thị www.longanport.com, chưa chỉ rõ giao thức http/https; đối chiếu địa chỉ đích nguyên bản trước khi xác nhận đúng.')],
 PPRINT(3,Collate=False),
 [C('office.personal_info_rule'),M('Đối chiếu nội dung và các thuộc tính ẩn khác được giữ nguyên.')])
set_project('powerpoint','practice',5,
 [PPRINT(5),P(ROOT('PageSetup'),E('NotesOrientation',1))],
 [GEO(PS(1,name='Picture 2'),right_slide_edge=True),M('Đối chiếu crop và Scale của ảnh xe không đổi so với file mẫu.')],
 P(PS(3,name='Content Placeholder 2'),E('TextFrame2.Column.Number',2)),
 SMART(PS(4,shape='smartart'),'Vertical Curved List',text=['Person','Travel']),
 [FOOT(),M('Đề không cung cấp nội dung website chân trang. Cần website chính xác để kiểm tra cả nội dung.')],
 ANIM(PS(3,name='Car Picture'),effect=19,entrance=True),
 [P(PS(1,shape='model3d'),E('Height',324,tolerance=1)),M('Đối chiếu 3D Model View Above Front Right và camera của model.')],
 TRANS(duration=2))
set_project('powerpoint','practice',6,
 M('Đề chưa có nội dung Header/Footer bên trái Handout Master. Cần chuỗi chính xác để chấm nội dung và vị trí.'),
 [P(SL(slide_title='good learning environment'),E('FollowMasterBackground',False),E('Background.Fill.Transparency',.75,tolerance=.01)),M('Đối chiếu ảnh nền Shaking Hands đúng tệp nguồn.')],
 C('ppt.import_slides_rule',filename='Lecturers',after_title='LECTURERs',outline=True),
 [P(PS(1,shape='audio'),E('MediaFormat.FadeInDuration',2000),E('AnimationSettings.PlaySettings.PlayOnEntry',True),E('AnimationSettings.PlaySettings.PauseAnimation',False),{'path':'AnimationSettings.PlaySettings.StopAfterSlides','min':2},E('AnimationSettings.PlaySettings.LoopUntilStopped',False))],
 C('ppt.text_format_rule',text='Facebook',theme_color=5),
 C('ppt.master_rule',layout_name='Pictures with Text'),
 [C('ppt.artistic_rule',target=PS(slide_title='OVERVIEW',shape='picture'),effect='artisticPaintBrush'),M('Đối chiếu Picture Style Bevel Perspective Left, White.')],
 TRANS(effect=3918))
set_project('powerpoint','practice',7,
 ANIM(PS(2,name='Picture 15'),effect=2,direction=12,duration=2,entrance=True),
 P(PS(3,name='Content Placeholder 2'),E('TextFrame2.Column.Number',2)),
 SMART(PS(1,shape='smartart'),'Vertical Curved List',text=['For Windows','For MacOS']),
 PP('Subject','Office 2019'),
 ANIM(PS(8,auto_shape=21),effect=19,entrance=True),
 [PTABLE(slide=4,rows=5),UNLOCATED('nội dung dữ liệu cần nhập vào hàng mới của bảng')],
 SMART(PS(slide_title='Microsoft powerpoint 2019',shape='smartart'),'Segmented Cycle',text=['Manage Presentations','Manage Slides','Insert and Format Text, Shapes, and Images','Insert Tables, Charts, SmartArt, 3D Models, and Media','Apply Transitions and Animations']),
 TRANS(effect=3856))
set_project('powerpoint','practice',8,
 M('Cần file Slide Master và ảnh CheckBox nguồn để đối chiếu đúng Picture Bullet cho Level 1.'),
 C('ppt.import_slides_rule',filename='Achievements',append=True),
 [C('ppt.zorder_rule',slide=7,order=['Orange','Green','Blue']),M('Thiếu file Project 8 để nhận diện các shape Orange/Green/Blue khi tên đối tượng chưa đặt theo màu.')],
 ANIM(PS(3,text_body=True),direction=4,duration=1.5,entrance=True),
 [P(PC(slide_title='Our Team'),E('ChartType',54)),C('ppt.chart_source_rule',slide_title='Our Team')],
 P(ROOT('SlideShowSettings'),E('AdvanceMode',1)),
 [GEO(PS(3,shape='model3d'),count=1),M('Đối chiếu Jump and Turn của đúng mô hình 3D; hiệu ứng 3D mới không có enum ổn định trong Office 2019 interop.')],
 ANIM(PS(7,auto_shape=16),effect=127))

set_project('powerpoint','mock-1',1,
 M('Đối chiếu theme colors Blue của Slide Master; cần bảng theme nguồn để không nhầm tên theme với chỉ một màu xanh.'),
 [C('ppt.picture_bullet_rule',slide=2,text='Leading',filename='TomoLogo.png'),M('Cần TomoLogo.png gốc để đối chiếu ảnh bullet trên toàn bộ đoạn Leading…recognition.')],
 [C('ppt.slide_at',index=3,title='Board of Directors'),M('Cần FT_Draft.pptx để đối chiếu đúng nội dung slide được tái sử dụng, không chỉ trùng tiêu đề.')],
 [GEO(PS(slide_title='FusionTomo',shape='video'),count=1),M('Đối chiếu FusionTomo.mp4 đúng tệp và nằm trong ngăn phải của title slide.')],
 [C('office.personal_info_rule'),M('Đối chiếu giữ nguyên các nhóm khác ngoài Document Properties and Personal Information.')])
set_project('powerpoint','mock-1',2,
 TRANS(advance_min=1),
 P(PS(3,shape='video'),E('AnimationSettings.PlaySettings.PlayOnEntry',True),E('AnimationSettings.PlaySettings.RewindMovie',True)),
 P(PC(4),E('ChartStyle',9)),
 [P(T('ppt.table',slide=5),{'path':'Style.Name','contains':'Medium Style 4'}),M('Đối chiếu Accent 6 đúng theme của bảng, không chỉ số style.')],
 M('Đối chiếu Colored Fill - Accent 6 trên đúng SmartArt slide 6 với theme nguồn.'))
set_project('powerpoint','mock-1',3,
 [C('ppt.slides_rule',title='Most Popular',count=2),M('Đối chiếu bản duplicate giữ nguyên nội dung và thiết kế của slide nguồn.')],
 P(SL(slide_title='Other Activities'),E('SlideShowTransition.Hidden',False)),
 [P(ROOT('HandoutMaster.HeadersFooters.DateAndTime'),E('Visible',True)),M('Đối chiếu vị trí Date ở góc trên bên phải Handout Master.')],
 C('ppt.slide_at',index=3,title='Adventurous Trails'),
 P(ROOT('PrintOptions'),E('OutputType',3)))
set_project('powerpoint','mock-1',4,
 [P(PS(1,auto_shape=9),E('Height',144,tolerance=1),E('Width',252,tolerance=1)),M('Đối chiếu Colored Outline - Purple, Accent 6 và Oval nằm sau ảnh người đi xe đạp.')],
 [GEO(PS(4,shape='model3d'),count=1),M('Đối chiếu 3D Model View Above Front Left trên model của slide 4.')],
 [PTABLE(slide=3,rows=6,cols=3),M('Đối chiếu bảng nằm trong placeholder bên phải, dùng style mặc định.')],
 C('ppt.custom_show_rule',name='Discounted Bikes',slides=[1,2,4,6]),
 [P(ROOT('SlideShowSettings'),E('ShowWithNarration',False),E('AdvanceMode',1)),P(ROOT(),E('SlideShowSettings.ShowMediaControls',False))])
set_project('powerpoint','mock-1',5,
 PP('Subject','Summer Success'),
 [C('ppt.text_format_rule',slide=2,text=['10%','12%','60%'],rgb=65535,equalize=True),M('Cần file gốc để xác nhận các văn bản khác giữ nguyên.')],
 P(PS(2,auto_shape=23),E('Shadow.Type',38)),
 P(PS(5,shape='picture'),E('AutoShapeType',9)),
 [SMART(PS(last=True,shape='smartart'),'Basic Process'),M('Thiếu presentation nguồn để đối chiếu toàn bộ nội dung danh sách được chuyển thành SmartArt.')])
set_project('powerpoint','mock-1',6,
 M('Alignment guides là trạng thái giao diện PowerPoint; cần kiểm tra guides dọc/ngang ở tâm slide, không suy ra từ presentation.'),
 P(PC(3),E('ChartType',57)),
 [P(PS(last=True,contains='Quality Ingredients'),{'path':'TextFrame.TextRange.Text','contains':'Quality Ingredients'}),M('Đối chiếu sơ đồ ở slide cuối có thứ tự và mũi tên Quality Ingredients + Exciting Flavors → Amazing Ice Cream; thiếu file nguồn.')],
 TRANS(duration=1.5),
 [P(ROOT(),E('EmbedTrueTypeFonts',True)),M('Đối chiếu chỉ nhúng font characters used và bài đã lưu; không chỉ bật Embed fonts.')])
set_project('powerpoint','mock-1',7,
 TRANS(effects=[3867,3868,3869,3870,3871]),
 ANIM(PS(2,text_body=True),direction=14,entrance=True,all_effects=True),
 [C('ppt.comment_rule',slide=3,text='Update the fee to $90.'),M('Đối chiếu comment nằm cạnh Pay $75, không chỉ đúng slide.')],
 [C('ppt.animation_order_rule',slide=5,text=['Theory','Skills','Ocean Dive']),M('Đối chiếu từng mục danh sách theo đúng thứ tự và giữ các hiệu ứng khác.')],
 [ANIM(PS(5,shape='model3d'),trigger=3),M('Đối chiếu hiệu ứng 3D Turntable trên đúng model; enum Office 2019 interop không mô tả ổn định hiệu ứng 3D này.')])
set_project('powerpoint','mock-2',1,
 P(PS(4,shape='picture'),E('AutoShapeType',9),E('Height',252,tolerance=1),E('Width',324,tolerance=1)),
 [GEO(PS(5,shape='group'),count=1),M('Đối chiếu các hình dấu = đã Align Center theo hình trên cùng và được nhóm đúng các thành phần.')],
 P(PC(6),E('HasLegend',True),E('Legend.Position',-4160)),
 [SMART(PS(7,shape='smartart'),'Target List'),M('Thiếu presentation nguồn để đối chiếu toàn bộ văn bản được chuyển thành Target List.')],
 C('ppt.comment_rule',author='Thor Christensen',text='Should we show price ranges?',absent=True))
set_project('powerpoint','mock-2',2,
 C('ppt.import_slides_rule',filename='Marketing.rtf',after_slide=1,expected_slides=2,outline=True),
 [GEO(PS(slide_title='Summary',shape='video'),count=1),M('Cần video nguồn và đối chiếu Screen Recording: vùng không viền đen, tắt Audio/Record Pointer, bắt đầu 00:06:30–00:07:00 và kết thúc 00:13:00–00:14:50. Không suy ra lịch sử ghi từ sự tồn tại của video.')],
 PTABLE(slide_title='Generating Income',not_contains='Word of Mouth'),
 P(PS(slide_title='Investing in Internet Technologies',shape='video'),E('MediaFormat.EndPoint',14000,tolerance=10)),
 P(PS(slide_title='Investing in Internet Technologies',shape='video'),E('Height',338.4,tolerance=1),E('LockAspectRatio',True)))
set_project('powerpoint','mock-2',3,
 C('ppt.section_rule',name='Intro',absent_name='Untitled Section'),
 M('Đối chiếu Picture Style Bevel Rectangle đúng ảnh trên Backpacking Trips; cần các thuộc tính preset từ ảnh nguồn.'),
 [C('ppt.middle_picture_rule',slide_title='Our Rock Crawling adventures',align_middle=True,front=True),M('Đối chiếu đúng ảnh giữa theo vị trí gốc; thiếu presentation nguồn.')],
 C('ppt.zoom_rule',slide=2,kind='summary',all_except_title=True),
 [C('office.export',filename='Backcountry.pdf'),M('Không thể xác nhận thao tác không mở PDF từ trạng thái bài; đối chiếu nội dung PDF với presentation.')])
set_project('powerpoint','mock-2',4,
 M('Cần ảnh Badge.png gốc để đối chiếu đúng ảnh trên Slide Master ở góc dưới bên phải.'),
 M('Tên chuyển tiếp Smoothly chưa xác định duy nhất hiệu ứng/biến thể trong Office 2019. Cần mẫu hoặc tên tiếng Anh chính xác để tránh gán sai hiệu ứng.'),
 ANIM(PS(last=True,text_body=True),effect=2,entrance=True,all_effects=True),
 TRANS(duration=.75),P(ROOT(),E('Final',True)))
set_project('powerpoint','mock-2',5,
 C('ppt.print_range_rule',slides=[1,3,4],output=1),
 P(ROOT('PrintOptions'),E('PrintColorType',2)),
 P(PS(4,text_body=True),E('TextFrame2.Column.Number',2),E('TextFrame2.Column.Spacing',36,tolerance=.5)),
 SMART(PS(5,shape='smartart'),order=['Invite Students from Course','Enroll Students','Get Accepted to Camp'],text=['Enroll Students']),
 ANIM(PS(last=True,contains='MOS Certificate'),effect=92))
set_project('powerpoint','mock-2',6,
 P(ROOT('NotesMaster.HeadersFooters'),E('Header.Visible',False),E('Footer.Visible',False)),
 [C('ppt.aspect_rule',ratio=16/9),M('Đối chiếu Ensure Fit với nội dung nguồn; chỉ tỷ lệ 16:9 chưa xác nhận nội dung được co vừa.')],
 P(ROOT('PrintOptions'),E('OutputType',5)),
 [P(PC(5),E('ChartType',122)),M('Đối chiếu dữ liệu và thiết lập biểu đồ mặc định, không chỉ loại Pareto.')],
 SMART(PS(last=True,shape='smartart'),'Upward Arrow Process'))
set_project('powerpoint','mock-2',7,
 P(PS(2,shape='smartart'),E('AlternativeText','Sick Computer')),
 C('ppt.hyperlink_rule',last=True,text='computerstore.gmetrix.com',address='http://www.computerstore.gmetrix.com'),
 [P(PS(last=True,contains='Questions? Feel free to contact us.'),E('Width',180,tolerance=1)),M('Đối chiếu Text Box ở góc dưới bên phải slide cuối.')],
 [C('ppt.slide_at',index=3,layout_names=['Two Content']),M('Đối chiếu Intense Effect - Blue-Gray, Accent 1 trên đúng shape; thiếu file nguồn để xác định đối tượng.')],
 P(SL(2),E('FollowMasterBackground',False),E('Background.Fill.Type',1),E('Background.Fill.ForeColor.RGB',16711680)))
