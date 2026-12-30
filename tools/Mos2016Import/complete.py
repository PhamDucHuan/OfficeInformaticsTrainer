"""Measurable criteria for the 2016 tasks with outstanding review items."""
def install(g,practice):
    pending={key for key,checks in g.spec.items() if any(c['type']=='manual.review' for c in checks)}
    addressed=set()
    def start(a,n):
        g.project(a,n)
    def finish(q,detail=None,replace=False,live=False):
        key=g.app,g.i,q
        assert key in pending and key not in addressed,key
        addressed.add(key)
        checks=g.spec[key]
        checks[:]=[] if replace else [x for x in checks if x['type']!='manual.review']
        if live:
            for check in checks:g.live(check)
        if detail:
            practice.notes[key]='Phần chấm bổ sung · '+detail
    def check(q,mode,**kw):
        return g.add(q,'2016.detail',mode=mode,**kw)
    def excel(q,s,mode,**kw):return check(q,mode,sheet=g.sheet(s),**kw)
    def workbook(n):start('x',n)
    def sheet(q):return g.spec[g.app,g.i,q][0].get('sheet')
    def pdf(q,name,pages=0,**kw):
        finish(q,'Lưu '+name+' trong Tài nguyên và chấm ngay trước khi thay đổi bố cục.',replace=True)
        g.live(check(q,'pdf',name=name,pages=pages,**kw))
    workbook(1)
    for q,s,h,b in [(7,1,'A3:H3','A3:H8'),(14,2,'A5:K5','A5:K10'),(21,3,'A3:J3','A3:J8')]:
        finish(q,'Căn giữa, in đậm tiêu đề các cột và kẻ viền tất cả ô của bảng.')
        g.r(q,s,h,HorizontalAlignment=-4108)
        g.add(q,'2016.practice',mode='borders',sheet=g.sheet(s),range=b)
    workbook(2)
    finish(12,'Giữ hai sổ mở. Sổ BT2 phải có Bai 3 ngay sau Sheet1 như bước sao chép trước đó.')
    g.live(g.op(12,'Bai 3','after',workbook='BT2.xlsx',other='Sheet1'))
    g.live(check(12,'twoSaved',file='BT2.xlsx'))
    pdf(25,'trang tinh hien hanh.pdf',sheet='Yeu cau',scope='sheet')
    pdf(26,'ToanBo.pdf',scope='workbook')
    workbook(3)
    for q in (9,10):
        finish(q,'Giữ vùng yêu cầu được chọn lúc chấm. Đặt Title của ảnh chụp là '+('phieu' if q==9 else 'Last Cell')+'.')
        g.shape(q,'HINH',title='phieu' if q==9 else 'Last Cell')
    workbook(4)
    pdf(26,'CalendarVer2016.pdf',sheet='Calendar',scope='sheet',book='CalendarVer2016.xlsx')
    workbook(5)
    pdf(14,g.path('x',5).parent.joinpath(g.d['template']).stem+'.pdf',scope='workbook')
    for n,q,s,cols in [(6,24,4,'F'),(6,33,5,'EFGHI'),(7,17,4,'J'),(8,14,5,'I')]:
        workbook(n)
        finish(q,'Chọn Sum trên dòng tổng cho cột '+', '.join(cols)+'.',live=True)
        g.live(excel(q,s,'totals',cols=cols))
    workbook(6)
    finish(32,'Căn giữa, in đậm và xuống dòng trong cả ba ô A6:C6.')
    g.r(32,5,'A6:C6',HorizontalAlignment=-4108,Font__Bold=True)
    finish(35)
    check(35,'gradient',sheet=g.sheet(5),style='Good',range='A14:B15',vertical=True)
    finish(40,'Gộp và căn giữa C4:F4, in đậm tiêu đề BẢNG ĐƠN GIÁ PHÒNG.')
    g.merge(40,6,'C4:F4')
    g.r(40,6,'C4',Font__Bold=True,HorizontalAlignment=-4108,Value2='BẢNG ĐƠN GIÁ PHÒNG')
    for n,q,s,area in [(6,39,6,'C5:F8'),(7,18,4,'B12:J21'),(8,19,6,'A4:K42'),(9,17,5,'A4:I10')]:
        workbook(n)
        finish(q,'Kiểm tra vùng còn dữ liệu, kiểu tiêu đề và định dạng của bảng sau khi chuyển thành ô thường.',live=True)
        excel(q,s,'unlisted',range=area)
        if n==7:g.r(q,s,'J21',Value2=142)
    workbook(8)
    finish(5,'Dùng đường chéo mảnh đi xuống (Thin Down).')
    g.spec['x',8,5][0]['assert'][0]['equals']=13
    finish(6,replace=True)
    excel(6,4,'styleLike',style='MyStyle',source='E14',range='I8:I11')
    workbook(9)
    finish(3)
    excel(3,4,'gradient',range='A4:M6',theme=7)
    finish(10)
    excel(10,3,'styleLike',style='NewTitle',source='D2')
    for n,q,src,dst in [(10,5,'C5:H9','J5:O9'),(11,1,'C5:H9','J5:O9'),(12,5,'C13:E17','B5:D9'),(13,6,'A4:I4','A4:I4')]:
        workbook(n)
        s=sheet(q)
        finish(q,replace=True)
        g.live(excel(q,s,'copyAll',source=src,range=dst,sourceSheet='Canadian' if n==13 else s,skipBorders=n==12))
    workbook(12)
    finish(22)
    excel(22,4,'keepFormats',range='B6:B29')
    workbook(17)
    finish(2,'Tính trung bình cộng của ba môn Toán, Lý, Hóa, mỗi môn hệ số 1.')
    g.spec['x',17,2][0]['pattern']=r'(?i)(?:AVERAGE|SUM)\(\$?A\$?[67]:\$?C\$?[67]\)|(?=.*A\$?[67])(?=.*B\$?[67])(?=.*C\$?[67])'
    workbook(26)
    finish(1,'Chấm biểu đồ cột đầu tiên với tiêu đề THÀNH TIỀN, lấy tên sản phẩm ở B4:B6 và giá trị tại C4:C6.',live=True)
    g.spec['x',26,1][0].update(range='B4:B6,C4:C6',count=1,title='THÀNH TIỀN')
    finish(5,live=True)
    excel(5,4,'chartValues',rows=[5,7],kind=51,source='C',title='THÀNH TIỀN')
    finish(23,'Chèn ảnh ở bai 2 theo Hình 11, đặt góc trái trên trong A3. Đặt Alt Text ở câu sau trên chính ảnh này.',replace=True)
    g.shape(23,4,range='A3')
    g.spec['x',26,24][0]['sheet']=g.sheet(4)
    for q in (25,26):
        finish(q,'Nhập năm mục Bai 1 đến Bai 5.'+(' Dùng hai bố cục khác nhau.' if q==26 else ''),live=True)
        excel(q,7,'smart',labels=['Bai '+str(i) for i in range(1,6)],count=q-24)
    finish(27)
    excel(27,4,'shapeText',text='BẢNG THỐNG KÊ NĂM 2016',shape=34,fill=255,font=16777215)
    workbook(27)
    for q,rg in [(15,'C33:F33'),(16,'I5:I8')]:
        finish(q)
        excel(q,'bai 4','sparkDetails',range=rg,markers=q==15)
    workbook(28)
    for q,lo,hi in [(1,6,9),(2,10,15)]:
        finish(q,'Dùng tên hàng cột B và tổng doanh số cột F trên Qtr1. Hiện nhãn dữ liệu phần trăm.')
        g.spec['x',28,q][0].update(sheet='Qtr1',range=f'B{lo}:B{hi},F{lo}:F{hi}',count=1,percent=True)
    finish(3)
    g.spec['x',28,3][0]['axisFont']=13
    finish(8)
    g.spec['x',28,8][0]['orange']=True
    finish(16)
    excel(16,6,'alignedPictures')
    finish(19,replace=True)
    excel(19,5,'smart',title='Coffee Items',layout='Horizontal Multi-Level Hierarchy',labels=[g.source(28,3)[i]['B'] for i in range(6,16)])
    workbook(29)
    finish(12)
    excel(12,5,'shapeText',text='Rainfall',shape=179,size=20,within='H1:K2',theme=5)
    finish(13,replace=True)
    excel(13,4,'smart',layout='Pyramid List',labels=[g.source(29,4)[i]['A'] for i in range(5,9)],accent=3)
    for n,q in [(30,8),(30,21),(31,8),(33,12)]:
        workbook(n)
        finish(q)
        g.spec['x',n,q][0]['green']=True
    for n,q,formula in [(30,10,'G6<180'),(32,21,'D2<6')]:
        workbook(n)
        finish(q)
        g.spec['x',n,q][-1]['condition']=formula
    for n,q,key,first in [(30,28,4,6),(30,29,8,6),(32,14,5,2),(32,15,5,2),(33,9,2,2),(38,8,5,4),(40,26,1,7),(40,27,1,7),(40,28,9,7)]:
        workbook(n)
        finish(q)
        rule=g.spec['x',n,q][0]
        rule.update(groupBy=key,first=first,records={30:30,32:126,33:57,38:94,40:72}[n])
    workbook(32)
    for q,col in [(1,'A'),(2,'F'),(3,'K')]:
        finish(q)
        excel(q,'Sort','copyHeader',sourceSheet='Grades',source='A1:D1',range=f'{col}1:{chr(ord(col)+3)}1')
    for n,q,cols in [(34,5,5),(35,3,7)]:
        workbook(n)
        finish(q,'Chấm ngay ở Page Break Preview trước khi đặt lại ngắt trang. Giữ ảnh chụp trong KETQUA.')
        g.live(excel(q,3,'pageBreakView',cols=cols))
        g.shape(q,'KETQUA')
    workbook(36)
    for q,name,s,pages in [(1,'JanFeb1',5,2),(2,'JanFeb2',5,0),(7,'JanFeb3',5,4),(12,'Score Report 1',6,0)]:
        pdf(q,name+'.pdf',pages,sheet=g.sheet(s),scope='sheet')
    g.page(1,5,Orientation=2,PaperSize=1)
    g.page(2,5,Zoom=88,PaperSize=9,**g.margins(1,1))
    finish(6)
    g.live(excel(6,5,'pages',pages=4))
    g.page(7,5,PrintGridlines=True)
    g.page(12,6,PrintHeadings=True)
    pdf(14,'Menu Items1.pdf',1,sheet=g.sheet(7),scope='sheet')
    g.page(14,7,LeftHeader='',CenterHeader='',RightHeader='',LeftFooter='',CenterFooter='',RightFooter='',**g.fit)
    workbook(37)
    finish(2)
    excel(2,3,'pages',pages=2)
    pdf(4,'HomeWork_W12.pdf',scope='workbook')
    workbook(39)
    finish(8)
    excel(8,3,'regions')
    finish(18)
    excel(18,6,'rightPie')
    finish(19)
    g.spec['x',39,19][0]['palette']=15
    workbook(40)
    finish(1,'Dùng Alt+Enter để xuống dòng một lần trong mỗi ô, giữ nguyên nội dung.',live=True)
    g.live(excel(1,2,'twoLines',texts=[g.source(40,2)[i]['A'] for i in range(2,7)]))
    start('p',1)
    finish(1,'Ghi “Họ tên” và “Tổ” trên hai dòng, mỗi nhãn theo sau bằng dấu hai chấm và thông tin của bạn.')
    check(1,'student')
    start('p',2)
    finish(1,'Chấm tiêu đề, câu hỏi và phương án trên từng slide theo mẫu.')
    check(1,'quiz')
    pdf(4,'Handout.pdf',2,scope='handout')
    start('p',3)
    for q,mode in [(3,'bevel'),(13,'entrance'),(19,'circles'),(20,'handout')]:
        finish(q)
        check(q,mode)
    import word_details
    word_details.install(g,finish,check)
    assert addressed==pending,sorted(pending-addressed)
    for key in addressed:
        assert g.spec[key] and all(t['type']!='manual.review' for t in g.spec[key]),key
