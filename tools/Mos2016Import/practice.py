"""Additional rules for questions that used to require a manual review."""
from datetime import date, timedelta

notes = {}
variants = {}

def prepare(a,n,d):
    if a=='x' and n in (34,36):
        d['template']=f'Resources/Thuc-hanh-{n}.xlsx'
    if a=='w' and n>=64:
        d['template']=f'Resources/Mo-phong-{n}.docx'
        d['title']=f'Tuần {n-52} · Ôn tập Word (mô phỏng)'
        d['description']='Tài liệu mô phỏng chung cho cả tuần vì thiếu tệp đầu vào. Đề gốc nằm trong bảng Excel ở thư mục Tài nguyên.'
    for q,t in enumerate(d['tasks'],1):
        key=a,n,q
        t['text']=t['text'].split('\nPhần chấm bổ sung · ')[0]
        if key in variants:
            original=t.setdefault('originalText',t['text'])
            if key in notes:t['originalText']=original.removesuffix('\n'+notes[key])
            t['text']=variants[key]
            t['title']=t['text'][:82]
        if key in notes and notes[key] not in t['text']:
            t['text']+='\n'+notes[key]
        if key in variants or t.get('gradingStatus')=='review':
            t['hint']='Xem yêu cầu và kiểm tra kết quả trong tệp bài làm.'

def install(g):
    project, live = g.project, g.live
    def rule(q, mode, **args):
        return g.add(q, '2016.practice', mode=mode, **args)

    def note(q, message):
        notes[g.app,g.i,q]=message

    def excel(q, s, mode, **args):
        return rule(q, mode, sheet=g.sheet(s), **args)

    def choose(q, s, address, needle):
        live(excel(q,s,'selection',range=address,needle=needle))
        note(q,'Sau khi tìm, giữ ô chứa kết quả được chọn và chấm ngay.')

    project('x',2)
    choose(22,1,'A1:Z100','thiết')
    note(24,'Giữ bản Excel 2003 (.xls) đã tạo ở câu 23 trong thư mục Tài nguyên rồi lưu lại sổ đang làm dưới dạng .xlsx.')
    g.out(24,'*.xls')
    live(rule(24,'saveAs',format=51,extension='.xlsx',original=g.hashlib.sha256((g.path('x',2).parent/g.d['template']).read_bytes()).hexdigest()))
    project('x',3)
    g.out(8,'BAITAP2.xlsx')
    live(rule(8,'closed',file='BAITAP2.xlsx'))
    project('x',4)
    for q in (4,5,6,7,8,9,10,11,12,13,14,15,19,20):
        live(rule(q,'calendar',step=q))
        note(q,'Lưu sổ mới với tên CalendarVer2016.xlsx cùng thư mục bài làm. Chấm khi cả hai sổ còn mở.')
    project('x',6)
    excel(8,3,'examTable',row=5)
    excel(11,4,'delivery')
    excel(41,6,'borders',range='C5:F8',diagonal='C5')
    project('x',7)
    excel(7,3,'borders',range='A5:H13',theme=6,tint=0.4)
    project('x',8)
    g.merge(1,3,'A1:F1')
    g.r(1,3,'A1',Value2='Travel Expenses', Font__Bold=True, Font__Underline=2)
    g.block(1,3,'A3:B4',[['From',g.serial(2011,1,1)],['To',g.serial(2011,1,31)]])
    g.merge(1,3,'A7:A8');g.merge(1,3,'B7:F7')
    g.r(1,3,'A7',Value2='Date');g.r(1,3,'B7',Value2='Expenses')
    g.literal(1,3,'B8:F8',['Account','Hotel','Transport','Meals','Entertain.'])
    g.block(1,3,'A9:F11',[[g.serial(2011,1,4),'The Herb House',247,1537,194,85],
                         [g.serial(2011,1,15),'The Shark Club',105,2614,123,67],
                         [g.serial(2011,1,19),'The Tree Farm',98,4316,107,32]])
    g.r(1,3,'A7:F8',Font__Bold=True)
    g.r(22,7,'A1',Font__Bold=True,HorizontalAlignment=-4108)
    g.r(22,7,'A3:J4',Font__Bold=True)
    g.r(22,7,'D3',Orientation=90)
    g.r(22,7,'F5:F13',NumberFormat=g.rx('(?i)VNĐ'))
    project('x',10)
    g.merge(1,3,'A1:D1')
    g.r(1,3,'A1',Value2='BÁO CÁO BÁN HÀNG',Font__Bold=True,HorizontalAlignment=-4108)
    g.literal(1,3,'A2:D2',['MÃ MH','ĐƠN GIÁ','NGÀY BÁN','SỐ LƯỢNG'])
    g.r(1,3,'A2:D2',Font__Bold=True,WrapText=True)
    g.block(1,3,'A3:D4',[['HD1',49,g.serial(2014,5,10),150],['FD1',2.5,g.serial(2014,5,22),20]])
    g.r(2,3,'C:C',ColumnWidth=g.near(15,.2))
    g.literal(2,3,'C3:C4',[g.serial(2014,5,10),g.serial(2014,5,22)])
    g.r(2,3,'C3:C4',NumberFormat=g.rx('(?i)(?=.*d)(?=.*m)(?=.*y)'))
    workday=date(2015,2,26)
    data=[]
    for i in range(25):
        data.append([1+2*i,2**i,42060,g.serial(2015+(i+1)//12,(i+1)%12+1,25),
                     g.serial(workday.year,workday.month,workday.day),42062 if i==0 else None,
                     'Monday Tuesday Wednesday Thursday Friday Saturday Sunday'.split()[i%7],f'A{i+1}'])
        workday+=timedelta(days=1)
        while workday.weekday()>4:workday+=timedelta(days=1)
    g.block(19,6,'G2:N26',data)
    g.r(19,6,'I2:L26',Interior__Color=65535)
    days=['Thứ hai','Thứ ba','Thứ tư','Thứ năm','Thứ sáu','Thứ bảy','Chủ nhật']
    live(rule(20,'customDays',days=days))
    g.literal(21,6,'O2:O26',[days[i%7] for i in range(25)])
    choose(23,7,'D4:D33','X');choose(24,7,'I4:I33','máy')
    project('x',11)
    g.r(13,5,'C2',Value2='January')
    g.op(13,5,'empty',range='C3:C26')
    g.op(13,5,'copyFormat',source='C2',range='C3:C26')
    g.r(13,5,'C2:C26',Interior__Color=65535,Font__Color=255)
    project('x',12)
    names=['Mai','Lan','Cúc','Trúc','Sen','Đào']
    g.block(25,6,'B4:K9',[[names[(i+j)%6] for j in range(10)] for i in range(6)])
    g.literal(25,6,'B2:K2',[g.serial(2019,9,d) for d in (16,17,18,19,20,23,24,25,26,27)])
    g.literal(25,6,'A4:A9',['Bữa sáng','Bữa trưa','Bữa tối','Rửa bát','Giặt đồ','Gom rác'])
    project('x',13)
    note(13,'Gõ A, B, C hoặc D lần lượt vào các ô A55:A59 trên trang Multiple-choice, mỗi ô một đáp án.')
    g.literal(13,5,'A55:A59',list('CBCAC'))
    project('x',19)
    excel(1,3,'examTable',row=3)
    project('x',26)
    live(excel(8,4,'lineSeries',source='D5:D7'))
    for row in (5,14,24):g.spark(16,5,'I'+str(row),f'C{row}:H{row}',2)
    g.spark(17,5,'C33','C5:E32',1)
    g.spark(20,6,'I5:I8','E5:H8',2)
    g.spark(21,6,'E33','E29:H32',2)
    project('x',28)
    for q,kind,loc,marks in [(14,1,'P8:P17',['Highpoint','Lowpoint']),(15,2,'C19:N19',['Firstpoint','Lastpoint'])]:
        g.spark(q,5,loc,'C8:N17',kind)
        excel(q,5,'points',range=loc,marks=marks)
    excel(17,6,'behind')
    project('x',29)
    excel(7,4,'pieLabels')
    project('x',32)
    excel(16,6,'outlineTotals')
    project('x',33)
    g.cf(13,3,'J10:J59',12,above=0,fill=13551615,font=393372)
    note(13,'Áp dụng cho vùng J10:J59 của câu trước.')
    project('x',36)
    g.out(15,'Menu Items2.pdf')
    project('x',38)
    imported=g.spec['x',38,14][0]['values']
    source=g.rows(5,5,22)+[dict(zip('ABCDEFGHI',imported[i:i+9])) for i in range(0,len(imported),11)]
    g.records(16,5,source,'ABCDEFGHI','A5:I32',sort=[8,7,-9],order=['TX','NY','WA'])
    project('p',3)
    rule(1,'folder')
    note(1,'Tạo thư mục con trong thư mục Tài nguyên của bài làm. Thay HOTEN và MSSV bằng họ tên và mã số của bạn.')
    live(rule(6,'normalView'))
    project('w',21)
    rule(6,'tabs')
    project('w',38)
    rule(4,'columns')
    project('w',39)
    rule(7,'vertical')
    project('w',42)
    g.doc(1,**{'BuiltInDocumentProperties[Title]__Value':'Giờ Trái Đất','BuiltInDocumentProperties[Author]__Value':'Wikipedia'})
    g.xml(1,'//w:sdt[w:sdtPr/w:docPartObj/w:docPartGallery[@w:val="Cover Pages"] and contains(.,"Earth Hour") and not(.//w:alias[@w:val="Abstract"])]')
    project('w',46)
    rule(7,'tocLevels')
    project('w',49)
    rule(1,'footnote',anchor='DNN',text='Deep Neural Network')
    rule(4,'removeNote',anchor='Convolutional Neural Network')
    for n,q,author,year in [(49,10,'Shafiee',2017),(51,15,'Đặng Quốc Bảo',2014)]:
        project('w',n)
        rule(q,'citation',author=author,year=year)
    project('w',51)
    rule(7,'outlineNumbers')
    import simulations
    simulations.install(g,variants)

    def variant(q,msg):
        variants[g.app,g.i,q]='Thực hành tương đương · '+msg
    project('x',4)
    variant(9,'Di chuyển Calendar từ sổ gốc đến cuối sổ mới. Chấm trước khi đóng sổ gốc.')
    variant(23,'Tùy chỉnh thanh Quick Access Toolbar bằng cách thêm lệnh New và Open.')
    for q,mode in [(22,'developer'),(23,'quick')]:
        live(rule(q,mode))
        note(q,'Sau khi chỉnh, xuất toàn bộ tùy chỉnh Ribbon thành Excel.exportedUI vào thư mục Tài nguyên và chấm ngay.')
    # Measured against copies of the supplied worksheets in desktop Excel.
    for n,q,s,cols in [(6,4,3,{'D':12.44}),(7,13,4,{'C':14.78}),(8,7,4,{'A':58,'B':17.67,'C':9.67}),(9,5,4,{'D':10.33}),(12,12,3,{'F':20.22})]:
        project('x',n)
        for col,size in cols.items():
            live(g.r(q,s,f'{col}:{col}',ColumnWidth=g.near(size,max(.65,size*.085))))
        if n==8:g.r(q,s,'D:I',ColumnWidth=g.near(12,.15))
    project('x',12)
    note(16,'Để thấy kết quả dịch ô, trước khi xóa hãy nhập 2016 và 2017 lần lượt vào L5 và M5.')
    g.literal(16,3,'J5:K5',[2016,2017])
    g.op(16,3,'empty',range='L5:M5')
    project('x',26)
    variant(3,'Trang bai 1, tạo hai biểu đồ Pie từ Bảng thống kê, một cho THÀNH TIỀN và một cho SỐ LƯỢNG. Dùng tên sản phẩm làm nhãn.')
    for col in 'CD':g.plot(3,3,style=5,range=f'B4:B6,{col}4:{col}6',count=1)
    project('x',28)
    excel(9,4,'shadow')
    g.plot(12,4,index=2,palette=13)
    project('x',29)
    g.plot(6,4,index=1,palette=16)
    project('x',34)
    variant(22,'Trên Bai 5 đặt hướng ngang, khổ A4, lề Narrow. Trong KETQUA, nhập vào A1:D1 tên máy in XPS, trang đầu 3, trang cuối 10, số bản 3. Ô E1 nhập thứ tự sáu trang in đầu khi in không sắp bộ, cách nhau bằng dấu phẩy.')
    live(g.page(22,7,Orientation=2,PaperSize=9,**g.narrow))
    g.literal(22,8,'A1:E1',['Microsoft XPS Document Writer',3,10,3,'3,3,3,4,4,4'])
    project('x',35)
    note(4,'Giữ ảnh chụp ở KETQUA của câu 3 và vùng in đã đặt tại câu 2.')
    g.page(4,3,PrintArea='$A$2:$G$20')
    g.shape(4,6)
    excel(4,3,'noBreaks')
    project('x',40)
    variant(12,'Đặt trang Employees vừa một trang in. Trong RESULT, ô A1 nhập số bản in là 3, ô B1 nhập thứ tự sáu trang in đầu nếu in ba bản không sắp bộ của tài liệu nhiều trang, ngăn cách bằng dấu phẩy.')
    g.page(12,3,**g.fit)
    g.literal(12,7,'A1:B1',[3,'1,1,1,2,2,2'])

    xml,wr,doc=g.xml,g.wr,g.doc
    for n in (2,4,5):
        project('w',n)
        q=2 if n==5 else 1
        title='Chức năng hay' if n==5 else 'Thường dùng'
        groups=['Chèn nội dung','Chèn nội dung khác','Xem văn bản'] if n==5 else ['Các lệnh','Các đoạn','Đối tượng']
        variant(q,'Tạo thẻ Ribbon “'+title+'” với ba nhóm '+', '.join(groups)+', mỗi nhóm có ít nhất một lệnh. Xuất toàn bộ tùy chỉnh thành Word.exportedUI trong Tài nguyên.')
        live(rule(q,'customTab',title=title,groups=groups))
    for n in (3,5):
        project('w',n)
        for q,anchor in [(1,'iPhone' if n==3 else 'TDTU'),(3,'Nội dung')]:
            note(q,'Chọn đúng cụm “'+anchor+'” trong tài liệu và chấm ngay ở trạng thái cuối.')
            live(rule(q,'ribbon',folded=q==3,anchor=anchor))
        variant(11,'Tạo bản sao định dạng Word 97–2003 để dùng được với Word 2007 và 2010. Lưu dưới tên TuongThich.doc trong Tài nguyên, giữ mở để chấm.')
        live(rule(11,'otherDoc',file='TuongThich.doc',format=0,texts=['iPhone' if n==3 else 'TDTU','Nội dung']))
    project('w',4)
    variant(2,'Đặt Save, Undo và Redo trên thanh Quick Access, thêm Print Preview and Print. Xuất toàn bộ tùy chỉnh vào Word.exportedUI trong Tài nguyên.')
    live(rule(2,'qat'))
    variant(3,'Tạo lý lịch có ba mục Học vấn, Kinh nghiệm, Kỹ năng. Áp dụng Heading 1 cho từng mục. Lưu Resume.docx vào Tài nguyên và giữ mở để chấm.')
    live(rule(3,'otherDoc',file='Resume.docx',texts=['Học vấn','Kinh nghiệm','Kỹ năng'],headings=True))
    variant(11,'Tạo DienGia.docx trong Tài nguyên. Nhập tiêu đề “THE EUROPEAN UNION IN THE WORLD TODAY” in đậm, căn giữa. Thêm các mục MỤC ĐÍCH, Thời gian, Địa điểm và Thành phần tham dự như mẫu. Giữ mở để chấm.')
    live(rule(11,'otherDoc',file='DienGia.docx',texts=['THE EUROPEAN UNION IN THE WORLD TODAY','MỤC ĐÍCH','Thời gian','Địa điểm','Thành phần tham dự'],center=True))
    project('w',12)
    g.add(3,'word.style_set',preset='linessimple')
    xml(3,'//a:clrScheme[contains(@name,"Red Orange") or contains(@name,"Red-Orange")] and //a:fontScheme[a:majorFont/a:latin[@typeface="Calibri Light"] and a:minorFont/a:latin[@typeface="Constantia"]]')
    project('w',14)
    for text in ['giữa','và']:
        import unicodedata
        forms=[text,unicodedata.normalize('NFC',text)]
        match=' or '.join(f'translate(normalize-space(.),"GIƯÃỮAVÀ","giưãữavà")="{form}"' for form in forms)
        xml(5,f'//w:p[{match}]//w:rPr[w:i[not(@w:val="0")] and w14:textOutline//w14:schemeClr[@w14:val="accent2"] and (w:color[@w:themeColor="accent2"] or w14:textFill//w14:schemeClr[@w14:val="accent2"])]')
    note(12,'Mở hai cửa sổ của bài làm rồi dùng Arrange All và chấm ngay khi hai cửa sổ không che nhau.')
    live(rule(12,'arrange'))
    variant(14,'Mở cửa sổ thứ hai cho chính bài làm bằng New Window. Chuyển qua lại và kết thúc ở cửa sổ thứ hai, chọn cụm “Biên bản ghi nhớ”.')
    live(rule(14,'switchWindow'))
    project('w',16)
    for text in ['Với mức giá hấp dẫn','Được mệnh danh','Nằm trên con đường']:
        wr(4,text,ParagraphFormat__SpaceAfter=12)
    rule(13,'list',texts=['Combo bao gồm'],kind=2,labels=[])
    rule(13,'list',texts=['Xe ghế nằm cao cấp','02 đêm nghỉ','Ăn sáng hàng ngày','Miễn phí sử dụng các tiện ích tại khách sạn'],kind=6,labels=[])
    project('w',17)
    variant(1,'Đặt khoảng cách After 12 pt cho toàn bộ các đoạn trong tài liệu.')
    live(doc(1,Content__ParagraphFormat__SpaceAfter=12))
    variant(3,'Ở phần ký tên, tạo hai tab căn giữa tại 1,6 và 4,8 inch trên dòng có hai chữ “Ngày”.')
    xml(3,'//w:p[contains(substring-after(.,"Ngày"),"Ngày") and .//w:tab[@w:val="center" and @w:pos>=2290 and @w:pos<=2320] and .//w:tab[@w:val="center" and @w:pos>=6900 and @w:pos<=6925]]')
    project('w',22)
    live(xml(2,'//w:drawing[.//a:blip and .//a:xfrm[@rot!=0] and .//a:ln] and //w:drawing[.//a:blip and .//a:scene3d/a:camera[starts-with(@prst,"perspective")]]'))
    live(xml(3,'//a:blip//a:satMod[@val="400000"] or //a:blip//a14:saturation[@sat="400000"]'))
    xml(6,'//wp:anchor[.//a:blip and wp:positionV/wp:align[.="bottom"]]')
    project('w',25)
    xml(10,'//w:drawing[.//a:blip and .//a:ln/a:noFill]')
    project('w',27)
    xml(4,'//w:drawing[contains(.,"Hợp tác") and .//a:prstGeom[@prst="plus"] and .//wp:extent[@cx>1084500 and @cx<1110000 and @cy>810200 and @cy<835700] and .//w:sz[@w:val="28"] and .//w:jc[@w:val="center"] and .//w:color[@w:val="FFFFFF" or @w:themeColor="background1"]]')
    project('w',29)
    xml(6,'//wp:anchor[.//a:softEdge[@rad="317500"] and .//a:solidFill/a:schemeClr[@val="accent1"] and wp:positionH/wp:align[.="center"]]')
    for text in ['ĐẶT NGAY','TƯ VẤN THÊM']:
        xml(10,f'//w:drawing[contains(.,"{text}") and .//a:prstGeom[@prst="roundRect"] and .//a:solidFill and .//w:jc[@w:val="center"] and .//w:b and .//w:color[@w:val="FFFFFF" or @w:themeColor="background1"]]')
    project('w',30)
    variant(4,'Tạo hai Text Box có nền lần lượt là đỏ đậm #C00000 và cam #ED7D31, bỏ viền cả hai.')
    for color in ['C00000','ED7D31']:
        xml(4,f'//w:drawing[.//w:txbxContent and .//a:solidFill/a:srgbClr[@val="{color}"] and .//a:ln/a:noFill]')
    variant(5,'Đặt bullet cho ba dòng bắt đầu bằng Vé máy bay khứ hồi, Xe đưa đón sân bay và 2 đêm nghỉ.')
    rule(5,'list',texts=['Vé máy bay khứ hồi','Xe đưa đón sân bay','2 đêm nghỉ'],kind=2,labels=[])
    variant(6,'Đặt tiêu đề Combo 3N2Đ là Calibri 18 pt in đậm và dòng Vé máy bay khứ hồi là Calibri 12 pt.')
    wr(6,'Combo 3N2Đ',Font__Name='Calibri',Font__Bold=True,Font__Size=18)
    wr(6,'Vé máy bay khứ hồi, bao gồm',Font__Name='Calibri',Font__Size=12)
    project('w',33)
    xml(1,'//w:drawing[contains(.,"BẢN TIN") and contains(.,"TÔN ĐỨC THẮNG") and .//a:schemeClr[@val="accent5"] and .//w14:bevelT and (.//w:color[@w:themeColor="accent3"] or .//w14:schemeClr[@w14:val="accent3"])]')
    note(2,'Đặt Alt Text Title là TDT cho ảnh cắt để xác định đúng ảnh khi chấm.')
    xml(2,'//wp:anchor[.//a:blip and wp:wrapSquare and wp:docPr[@title="TDT"]]')
    xml(3,'//wp:anchor[contains(.,"Cách thức tham gia") and wp:wrapSquare and .//a:prstTxWarp[@prst="textCanDown"] and wp:extent[@cx>6388100 and @cx<6413500 and @cy>1358900 and @cy<1384300] and .//w14:textOutline//w14:schemeClr[@w14:val="accent2"]]')
    for n,anchor in [(33,'Điền thông tin'),(34,'Khoá học')]:
        project('w',n)
        variant(5,'Tạo SmartArt thứ hai có mục “'+anchor+'”. Áp dụng viền đỏ #FF0000, nét 3 pt cho khung SmartArt vừa tạo.')
        rule(5,'diagramFrame',anchor=anchor)
    project('w',33)
    for label in ['SmartArt 1','SmartArt 2']:
        xml(6,f'//w:drawing[contains(.,"{label}") and .//*[@vert="wordArtVert" or @vert="vert"] and .//w:color[@w:val="FF0000"] and .//w:sz[@w:val="40"] and .//w:jc[@w:val="center"]]')
    project('w',34)
    xml(1,'//w:drawing[contains(.,"GIỚI THIỆU PHÒNG QUAY") and .//w14:textOutline//w14:schemeClr[@w14:val="accent2"] and .//w14:shadow and .//a:solidFill/a:schemeClr[@val="accent3"] and .//a:ln//a:schemeClr[@val="accent6"]]')
    rule(2,'list',texts=['Trả lời câu hỏi'],kind=3,labels=['a.'])
    xml(3,'//wp:anchor[contains(.,"Một vài hoạt động") and wp:positionH/wp:align[.="center"] and wp:extent[@cx>6388100 and @cx<6413500 and @cy>901700 and @cy<927100] and .//w14:reflection and .//w14:bevelT]')
    xml(6,'//w:drawing[contains(.,"Chuyển đổi của các hoạt động") and .//*[@vert="vert270"] and .//w:color[@w:val="FF0000"] and .//w:sz[@w:val="40"]]')
    project('w',35)
    for q,key in [(1,'Vision 2018'),(6,'Winner 150')]:
        xml(q,f'//w:tbl[contains(.,"{key}") and (w:tblPr/w:tblStyle[contains(@w:val,"Accent1")] or w:tr[1]//w:shd[@w:themeFill="accent1" or @w:fill="5B9BD5"])]')
    project('w',36)
    for text in ['Home','Pro']:wr(2,text,Font__Name='Calibri',Font__Bold=True,Font__Color=16777215)
    wr(2,'Continuum cho Điện thoại',Font__Name='Calibri',Font__Size=10)
    xml(3,'//w:tbl[.//w:tc[contains(.,"Home") and w:tcPr/w:shd[@w:fill="0070C0"]] and .//w:tc[contains(.,"Pro") and w:tcPr/w:shd[@w:fill="0070C0"]] and (.//w:tblBorders or .//w:tcBorders)]')
    g.wtable(4,**{side+'Padding':g.near(5.67,.5) for side in ['Top','Left','Bottom','Right']})
    for n,q,widths in [(36,5,[94,452,50,51]),(39,4,[38,87,50,49])]:
        project('w',n)
        tests=' and '.join(f'w:gridCol[{j}][@w:w>{round(w*20-65)} and @w:w<{round(w*20+65)}]' for j,w in enumerate(widths,1))
        xml(q,'//w:tblGrid['+tests+']')
    wr(4,'Mã HS',ParagraphFormat__Alignment=1)
    project('w',38)
    for side in ['top','bottom','left','right']:
        xml(2,f'(//w:body//w:tbl)[1]//w:tblBorders/w:{side}[@w:val="double" and @w:sz="4" and (@w:themeColor="accent3" or @w:color="4F6228")]')
    xml(8,'//w:body/w:p[contains(.,"Bảng 3")]/following-sibling::w:p[count(.//w:r/w:tab)>=4 and contains(.,",000")]')
    for label,b in [('nhỏ','BangDGN'),('lớn','BangDGL')]:
        g.wd(12,'link',text='Bảng giá có đơn giá '+label,bookmark=b)
    project('w',46)
    doc(4,Footnotes__Count=2)
    for anchor,text in [('Hiệu ứng nhà kính','Hiện tượng nghẽn nhiệt trong bầu khí quyển của Trái Đất'),('El Niño','Hiện tượng nước biển nóng lên')]:
        rule(4,'footnote',anchor=anchor,text=text)
    doc(5,Endnotes__Count=4,Endnotes__NumberStyle=3,Endnotes__StartingNumber=3)
    titles=['Biểu trưng chính thức','Mục đích','Giờ Trái Đất qua các năm','Những tổ chức ủng hộ','Xem thêm','Tham khảo']
    g.wd(8,'tocEntries',texts=titles,level=1)
    xml(8,'not(//w:p[w:pPr/w:pStyle[starts-with(@w:val,"TOC")] and contains(.,"Giờ Trái Đất 200")])')
    project('w',50)
    xml(4,'//w:body/w:p[contains(.,"NỘI DUNG CHƯƠNG TRÌNH") and .//w:jc[@w:val="center"] and .//w:b and .//w:sz[@w:val>=36]]')
