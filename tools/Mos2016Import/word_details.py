"""Word 2016: validate the target of a change as well as its existence."""
def install(g,finish,check):
    def project(n):g.project('w',n)
    xml,wr,doc,live=g.xml,g.wr,g.doc,g.live
    def first(q):return g.spec['w',g.i,q][0]
    def lines():return g.paragraphs(g.path('w',g.i).parent/g.d['template'])
    def xpath(q,expr,note=None,**kwargs):
        finish(q,note,**kwargs)
        return xml(q,expr)
    def detail(q,mode,note=None,replace=False,now=False,**kwargs):
        finish(q,note,replace=replace,live=now)
        result=check(q,mode,**kwargs)
        return live(result) if now else result
    def drawing(q,text,test,**kwargs):
        xpath(q,f'//w:drawing[contains(.,"{text}") and {test}]',**kwargs)
    def style(q,number,font,accent):
        xml(q,f'//w:style[@w:styleId="Heading{number}"][w:rPr/w:rFonts[@w:ascii="{font}" or @w:hAnsi="{font}"] and w:pPr/w:shd[@w:themeFill="accent{accent}"'+(' and (@w:themeFillTint="33" or @w:themeFillTint="32")' if number==2 else '')+']]')
    def stops(q,anchors,positions,remove=False):
        for anchor in anchors:
            tests=[f'w:tab[@w:val="{kind}" and @w:pos>={x-12} and @w:pos<={x+12}'+(f' and @w:leader="{leader}"' if leader else '')+']' for x,kind,leader in positions]
            if remove:tests.append('not(w:tab[@w:val="left" and @w:pos="2160"])')
            xml(q,'//w:body//w:p[contains(.,"'+anchor+'")]/w:pPr/w:tabs['+' and '.join(tests)+']')
    project(1)
    for q in (1,2):
        content=g.tasks[q-1]['text'].splitlines()[-4:]
        detail(q,'poem',now=True,texts=content,encoded=legacy(content,q),file='Baitho.docx' if q==1 else 'ThoThuphap.docx')
    for n,q,after in [(2,3,'Giới thiệu iPhone'),(3,4,'Lịch sử ra đời iPhone'),(4,4,'Giới thiệu về trường')]:
        project(n)
        text=first(q)['texts']
        detail(q,'insertion',after=after,first=text[0][:35],last=text[-1][-32:],before='Bảng giá iPhone chính hãng' if n==3 else None)
        if n==4:xml(q,'//w:body/w:p[contains(.,"TDTU®")]')
    for n in (2,3):
        project(n)
        finish(2,'Ngoài ảnh trong Cau2.docx, xuất tùy chỉnh vào Word.exportedUI. Chấm các nút Save, Undo và Redo trên Quick Access.')
        live(g.add(2,'2016.practice',mode='qat',basic=True))
    project(2)
    finish(10,'Sau khi đặt 10 phút, chọn “iPhone” để ghi nhận.',live=True)
    live(doc(10,Application__Selection__Text='iPhone'))
    project(4)
    detail(8,'recovery',now=True)
    project(5)
    xpath(4,'//w:body/w:p[contains(.,"Một số hình ảnh về trường") and count(following-sibling::w:p//a:blip)>=4]')
    project(6)
    detail(4,'columnBlock',start='Combo 3N2Đ',end='Điều kiện sử dụng',outside='Hướng dẫn cách đặt')
    fonts='//a:fontScheme[a:majorFont/a:latin[@typeface="Calibri Light"] and a:minorFont/a:latin[@typeface="Constantia"]]'
    xpath(5,fonts+' and //a:clrScheme[@name="Violet II"]')
    xpath(6,'//w:background[@w:themeTint="33" or @w:themeTint="32"] and //w:pgBorders[count(*)>=4]')
    detail(7,'watermarkDetail',font='Cambria',color=192,diagonal=True)
    project(7)
    detail(5,'columnBlock',start='Được mệnh danh',end='nước ấm quanh năm',widths=[288,417.6])
    xpath(9,'//w:pgBorders[count(*[@w:themeColor="accent1" and (@w:themeTint="99" or @w:themeTint="98") and @w:sz="24"])=4 and *[@w:shadow="1" or @w:shadow="true"]]')
    xpath(10,'//w:background[.//v:fill[(@angle="45" or @angle="-135") and (contains(@color2,"white") or contains(@color2,"#fff") or contains(@color2,"#FFF"))]]')
    detail(11,'watermarkDetail',font='Times New Roman',diagonal=False)
    for n in [9,10]:
        project(n)
        xpath(8,'//w:background[@w:themeTint="33" or @w:themeTint="32"]')
    project(9)
    xpath(11,'//a:fontScheme[a:majorFont/a:latin[@typeface="Georgia"] and a:minorFont/a:latin[@typeface="Georgia"]]')
    g.out(11,'MyTheme.thmx')
    xpath(12,'//w:sdt[.//w:docPartGallery[@w:val="Cover Pages"] and .//w:drawing and .//w:sdtContent//w:t]','Chấm cấu trúc bìa có hình và trường văn bản.')
    project(10)
    detail(5,'columnBlock',start='Combo 3N2Đ',end='Điều kiện sử dụng',widths=[360,288])
    xml(5,'//w:p[contains(.,"Điều kiện sử dụng") and (.//w:br[@w:type="column"] or preceding-sibling::w:p[1]//w:br[@w:type="column"])]')
    xpath(6,fonts)
    xpath(7,'(//w:sectPr)[1]/w:pgBorders[count(*[@w:val="threeDEmboss" or @w:val="threeDEngrave" or @w:frame="1" or @w:frame="true"])=4]')
    detail(9,'watermarkDetail',diagonal=True)
    for n,accent,font in [(11,6,'Tahoma'),(16,1,'Tw Cen MT'),(29,1,'Tw Cen MT')]:
        project(n)
        q=3 if n==29 else 2
        finish(q)
        for level in ([2] if n==29 else [1,2]):style(q,level,font,accent)
        if n!=29:
            xpath(3,'//w:p[contains(.,"Du lịch Đà Lạt")]//w:rPr[w14:shadow//w14:schemeClr[@w14:val="accent1"] and w14:textOutline//w14:schemeClr[@w14:val="bg1" or @w14:val="lt1"] and (w14:textFill//w14:schemeClr[@w14:val="accent1"] or w:color[@w:themeColor="accent1"])]',replace=True)
            wr(3,'Du lịch Đà Lạt',Font__Size=36 if n==11 else 48)
    project(11)
    xpath(4,'//w:p[w:pPr/w:framePr[@w:dropCap="drop"] and following-sibling::w:p[1][contains(.,"mức giá hấp dẫn")]]')
    detail(9,'insertion',after='Đặt online',first='CÁC TOUR KHÁC',last='Da Lat 3N4Đ')
    for n,q,kind,begin,end in [(12,1,'view',7,3),(14,8,'ruler',1,0),(14,10,'zoom',200,100)]:
        project(n)
        detail(q,'transition','Bấm Chấm câu này ở cả hai trạng thái theo đúng thứ tự.',replace=True,now=True,setting=kind,begin=begin,end=end)
    project(12)
    finish(4)
    for key in ['Du lịch Đà Lạt','Thông tin thêm']:
        xml(4,f'//w:p[contains(.,"{key}")]//w:rPr[.//w14:bevelT and (.//w14:schemeClr[@w14:val="accent3"] or w:color[@w:themeColor="accent3"])]')
    project(14)
    xpath(6,'//w:p[w:pPr/w:framePr[@w:dropCap="drop"] and following-sibling::w:p[1][contains(.,"tăng cường năng lực")]]',live=True)
    xpath(20,'//w:p[contains(.,"tăng cường năng lực") and contains(.,"kinh doanh") and not(contains(.,"buôn bán"))] and //w:p[contains(.,"Cả hai bên") and contains(.,"buôn bán")]')
    project(15)
    xpath(3,'//w:p[.//w14:bevelT and (.//w14:schemeClr[@w14:val="accent4"] or .//w:color[@w:themeColor="accent4"]) and (contains(.,"ÂM NHẠC DÂN TỘC") or (.//w:caps and contains(.,"Âm nhạc dân tộc")))]')
    xpath(5,'//w:style[@w:styleId="Heading2"]/w:rPr[w:i[not(@w:val="0")] and w:smallCaps[not(@w:val="0")]]')
    xpath(6,'//w:style[@w:styleId="Normal"]/w:pPr/w:jc[@w:val="both"]')
    xpath(8,'//w:p[contains(.,"Mục tiêu")]/following-sibling::w:p[1][contains(.,"Đại học")] and //w:p[contains(.,"ĐH")]',live=True)
    live(doc(8,ActiveWindow__DocumentMap=True))
    project(16)
    phones=['1900 1870','1900 2045','27308668']
    for q,leader in [(9,''),(10,'dot')]:
        finish(q,'Đặt tab trái tại 0,5″, 1,5″ và 3,5″ cho cả ba dòng điện thoại.',live=True)
        stops(q,phones,[(720,'left',''),(2160,'left',leader),(5040,'left',leader)])
    for n in (16,18):
        project(n)
        paragraphs=lines()
        if n==16:paragraphs=paragraphs[1:]
        q=11 if n==16 else 8
        finish(q,live=True)
        check(q,'paragraphList',texts=[p[:30] for p in paragraphs[11:16]],kind='bullet',picture=n==18,after=12 if n==16 else None)
        finish(q+1,live=True)
        check(q+1,'paragraphList',texts=[p[:30] for p in paragraphs[17:23]],kind='numbers',start=1 if n==16 else 3,after=12 if n==16 else None)
    project(17)
    finish(2,'Đặt tab trái tại 1,5″ cho năm dòng từ Tới đến Về.')
    stops(2,['Nguyenthanhnhan','Tranthaihoa','Giamdoc','15/05/2017','Về:'],[(2160,'left','')])
    detail(4,'paragraphList',texts=[p[:26]for p in lines()[18:25]],kind='numbers',start=1)
    detail(5,'insertion',after='Các sản phẩm bên A',first='Tên sản phẩm',last='Phần mềm/email server',before='Các sản phẩm bên B')
    project(18)
    for q in (6,7):
        finish(q)
        stops(q,phones,([(2160,'left','')] if q==6 else [])+[(3600,'left','dot'),(6480,'right','dot')],remove=q==7)
    project(20)
    finish(4)
    stops(4,['Hoàng Phi','Lê Đăng Khoa','Huỳnh Văn Kha'],[(3600,'center','dot'),(6480,'right','hyphen')])
    detail(5,'paragraphList',kind='numbers',texts=['Đăng ký.','Tham gia.'],start=4)
    project(21)
    detail(2,'headingNumbers')
    detail(5,'paragraphList',kind='letters',texts=[p[:33] for p in lines()[11:18]],start=13)
    project(22)
    xpath(1,'count(//wp:anchor[wp:wrapSquare and .//a:blip])>=2',live=True)
    xpath(4,'(//w:body//w:drawing[.//a:blip])[1]//a14:artisticLightScreen',live=True)
    xpath(5,'(//w:body//w:drawing[.//a:blip])[1][.//wp:docPr[@title="LamVienSquare"] and .//wp:extent[@cx>2456100 and @cx<2481600 and @cy>1816100 and @cy<1841600]]','Đặt Title của hình thay thế là LamVienSquare.')
    xpath(7,'//w:drawing[.//a:prstGeom[contains(@prst,"Arrow")]]',live=True)
    for q,txt in [(8,'NHẤC ALO LÊN VÀ ĐI'),(9,'ĐẶT ONLINE GIẢM 5%')]:
        drawing(q,txt,'.//a:prstGeom[@prst="pentagon" or @prst="leftArrow" or @prst="homePlate"]',live=True)
    project(23)
    finish(1,live=True)
    g.pic(1,width=6.5,height=3.25,wrap=4)
    xml(1,'//w:drawing[.//a:blip and .//a:reflection and .//a:prstGeom[@prst="roundRect"]]')
    xpath(2,'count(//wp:anchor[.//a:prstGeom and not(.//a:blip) and wp:extent[@cx>0 and @cy>0]])>=3 and //w:txbxContent[contains(.,"iPhone")]',live=True)
    project(25)
    finish(1,live=True)
    first(1)['locked']=True
    xpath(5,'//w:drawing[.//a:prstGeom[@prst="round2DiagRect"] and .//a:ln/a:solidFill/*[@val="FFFFFF" or @val="lt1" or @val="bg1"]]',live=True)
    xpath(12,'//w:drawing[.//a:prstGeom[@prst="irregularSeal2"] and .//w:jc[@w:val="center"] and .//a:scene3d and .//a:sp3d]')
    project(27)
    xpath(1,'//wp:anchor[wp:wrapSquare and wp:extent[@cx>2044700 and @cx<2070200 and @cy>1358900 and @cy<1384300] and .//a:prstGeom[@prst="heart"] and .//a:softEdge[@rad="63500"] and .//a:ln/a:solidFill]',live=True)
    xpath(2,'//wp:anchor[wp:wrapSquare and wp:extent[@cx>1816100 and @cx<1841600 and @cy>993100 and @cy<1018600] and .//a:prstGeom[@prst="ellipse"] and .//a:ln[@w="38100"] and .//a14:artisticPhotocopy]',live=True)
    xpath(3,'count(//w:drawing[.//w:txbxContent[.//w:i and .//w:jc[@w:val="center"] and .//w:t]])>=2',live=True)
    xpath(5,'//wp:anchor[@behindDoc="1" and .//a14:backgroundRemoval and wp:extent[@cx>0 and @cy>0]]',live=True)
    xpath(6,'//*[local-name()="wgp"][count(.//a:blip)>=3 and count(.//w:txbxContent)>=3 and .//a:prstGeom[@prst="plus"]]')
    project(28)
    xpath(1,'//wp:anchor[wp:wrapSquare and wp:extent[@cy>1358900 and @cy<1384300] and .//a:prstGeom[@prst="ellipse"] and .//a:ln[@w="76200"]//a:schemeClr[@val="accent6"] and .//a14:artisticGlowDiffused]',live=True)
    drawing(2,'Hoạt động tại Trung tâm','.//a:prstGeom[@prst="heart"] and .//w:sz[@w:val="32"] and .//a:prstTxWarp[@prst="textChevronInverted"] and .//w:jc[@w:val="center"]',live=True,replace=True)
    xpath(3,'//*[local-name()="wgp"][.//a:blip and .//a:prstGeom[@prst="heart"] and contains(.,"Hoạt động tại Trung tâm")]')
    project(29)
    for q,label in [(4,'Du lịch Đà Lạt'),(7,'Thông tin thêm')]:
        drawing(q,label,'.//w14:shadow and .//w14:textOutline//w14:schemeClr[@w14:val="accent2"]'+(' and .//wp:wrapSquare' if q==4 else ''),live=True,replace=True)
    detail(8,'overlap',now=True)
    xpath(9,'//w:txbxContent[contains(.,"ĐẶT NGAY") and contains(.,"1900")] and //w:txbxContent[contains(.,"TƯ VẤN THÊM") and contains(.,"1900")]',live=True)
    project(30)
    xpath(1,'(//w:body/w:p)[position()<=3]//wp:anchor[.//a:blip and (wp:wrapSquare or wp:wrapTopAndBottom or wp:wrapNone)]',live=True)
    drawing(2,'2.999 triệu/khách','contains(.,"3N2Đ") and .//w:txbxContent',live=True)
    xpath(3,'count(//w:drawing[.//w:txbxContent[.//w:t]])>=2 and //w:txbxContent[contains(.,"Combo bao gồm")] and //w:txbxContent[contains(.,"Vé máy bay khứ hồi")]',live=True)
    project(31)
    drawing(2,'Du lịch Đà Lạt','.//wp:positionH/wp:align[.="center"]')
    xpath(3,'//w:drawing[contains(.,"Du lịch Đà Lạt") and (.//a:reflection[@dist="50800" and @endPos<=50000] or .//w14:reflection[@w14:dist="50800" and @w14:endPos<=50000])]')
    drawing(4,'Du lịch Đà Lạt','.//a:prstTxWarp[@prst="textCanDown"]')
    xpath(6,'//w:txbxContent//w:drawing[.//a:blip and .//wp:extent[@cx>1998900 and @cx<2024400]]',live=True)
    for q,tag,value in [(9,'spPr','80000'),(10,'ln','40000')]:
        xpath(q,f'//w:drawing[.//w:txbxContent and .//*[local-name()="{tag}"]/a:solidFill/a:schemeClr[@val="accent1"]/*[(@val="{value}" and (local-name()="lumOff" or local-name()="tint"))]]')
    for n,layout,style,color in [(33,'Continuous Block Process','Inset','4 to 5'),(34,None,'Cartoon','2 to 3')]:
        project(n)
        detail(4,'wordSmart',replace=True,now=True,layout=layout,style=style,color=color)

    project(35)
    def prices(rows):
        return ' and '.join(f'w:tr[contains(w:tc[1],"{item}") and normalize-space(w:tc[2])="{base}.000" and normalize-space(w:tc[3])="{price}.000"]' for item,base,price in rows)
    winner=prices([('Winner 2018 bản thể thao','45.490','48.800'),('Winner 2018 bản cao cấp','45.990','49.300')])
    msx=prices([('MSX 125 2018 (Màu Đỏ)','49.990','66.400'),('MSX 125 2018 (Màu Xanh','49.990','66.000')])
    rebel=prices([('Rebel 300 Màu '+color,'125.000',price) for color,price in [('Đen','151.500'),('Đỏ','151.000'),('Bạc','151.000')]])
    blue='(w:tblPr/w:tblStyle[contains(@w:val,"Accent1")] or .//w:shd[@w:themeFill="accent1" or @w:fill="5B9BD5"])'
    xpath(5,f'//w:tbl[preceding-sibling::w:p[contains(.,"Bảng giá xe côn tay Honda 2018")] and {winner} and {msx} and count(w:tr[count(w:tc)=1])=2]',live=True)
    xpath(7,f'//w:tbl[{winner} and {blue} and not(contains(.,"MSX")) and following-sibling::w:tbl[{msx} and {blue}]]')
    xpath(8,f'//w:tbl[w:tr[1][count(w:tc)=3 and contains(.,"Rebel")] and {rebel} and {blue}]')
    finish(9)
    finish(10)
    for name,text in [('Vision','Vision 2018 bản thời trang'),('Airblade','Air Blade 2018 bản Cao cấp'),('Lead','Lead 2018 bản tiêu chuẩn'),('Shmode','SH Mode 2018 bản cá tính'),('Pcx','PCX 2018 phiên bản 150cc'),('Sh','SH 125 phanh CBS'),('Winner','Winner 2018 bản thể thao'),('Msx','MSX 125 2018'),('Rebel','Rebel 300 Màu Đen')]:
        g.wd(9,'mark',name=name,text=text)
        g.wd(10,'link',bookmark=name,text={'Airblade':'Air Blade','Shmode':'SH Mode'}.get(name,name))
    check(10,'headingLinks',texts=['Xe tay ga','Xe tay côn','Xe mô tô'])
    finish(11)
    first(11)['tip']='Bảng giá xe 2 bánh'
    project(36)
    xpath(1,'//w:tbl[not(w:tr[not(w:tc[1]/w:tcPr/w:vMerge)])]/w:tr[1]/w:tc[1][contains(.,"So sánh các phiên bản Windows 10") and w:tcPr/w:textDirection and w:tcPr/w:shd[@w:fill="0070C0"] and .//w:rPr[w:b and w:sz[@w:val="68"] and w:color[@w:val="FFFFFF"]]]')
    symbol='.//w:r[w:rPr/w:color[@w:val="0070C0"] and w:rPr/w:sz[@w:val="20"] and (w:sym[@w:font="Wingdings" and @w:char="F06C"] or w:t[contains(.,"")])]'
    pro='position()>2 and position()!=10 and position()!=18 and position()!=24 and position()!=34'
    home='((position()<24 and position()!=15) or position()=26)'
    xpath(6,f'count(//w:tbl/w:tr[{pro}]/w:tc[last()][{symbol}])=33 and count(//w:tbl/w:tr[{pro} and {home}]/w:tc[last()-1][{symbol}])=19 and count(//w:tbl//w:tc[{symbol}])=52',replace=True)
    project(37)
    xpath(4,'//w:tbl/w:tr[1]/w:tc[last()][contains(.,"Bảo hành")]')
    xpath(5,'//w:tbl[w:tr[1]/w:tc[last()][contains(.,"Bảo hành")] and w:tr[2]/w:tc[last()][contains(.,"12 tháng") and w:tcPr/w:vMerge[@w:val="restart"]] and not(w:tr[position()>2]/w:tc[last()][not(w:tcPr/w:vMerge) or w:tcPr/w:vMerge/@w:val="restart"])]')
    detail(12,'headingLinks',texts=['Giới thiệu iPhone','Bảng giá iPhone chính hãng'])
    finish(13)
    first(13)['tip']='Xem giá bán'
    finish(14)
    first(14)['image']=True
    project(38)
    xpath(3,'(//w:tbl)[1]/w:tr[1][count(w:tc)=5 and not(w:tc[not(.//w:jc[@w:val="center"])])]')
    xpath(5,'(//w:tbl)[1][w:tr[2][count(w:tc)=1 and contains(.,"Giấy") and contains(.,"Nhãn các loại")] and w:tr[count(w:tc)=1 and contains(.,"II. Note") and contains(.,"Giấy than") and following-sibling::w:tr[1]/w:tc[1][normalize-space(.)="24"]]]')
    detail(6,'copyTable',replace=True,now=True)
    detail(7,'splitTable',now=True)
    finish(11,replace=True)
    for name,t in [('BangDGN','Bảng 2'),('BangDGL','Bảng 3')]:g.wd(11,'mark',name=name,text=t)
    project(39)
    rows=first(5)['rows']
    detail(1,'tableData',rows=rows,now=True)
    xpath(3,'//w:tr[contains(.,"Mã HS") and count(w:tc)=8 and not(w:tc[not(.//w:color[@w:val="FFFFFF"])])]',live=True)
    xpath(6,'//w:tbl[w:tr[1]/w:tc[last()][w:tcPr/w:gridSpan[@w:val="3"] and contains(.,"ĐIỂM")] and w:tr[2][contains(.,"Toán") and contains(.,"Hoá")] and contains(.,"Mã HS")]',replace=True)
    xpath(9,'//w:tbl[w:tr[contains(.,"2000") and w:tc[translate(.,", ",".")=">6.0"]] and w:tr[contains(.,"1999") and w:tc[translate(.,", ",".")=">7.0"]] and not(contains(.,"Mã HS"))]')
    finish(10)
    first(10).update(text='2000',also='1999',table=True)
    project(40)
    cover='//w:sdt[w:sdtPr//w:docPartGallery[@w:val="Cover Pages"]'
    xpath(1,cover+' and .//w:sdtContent//w:sdt and (.//w:drawing or .//w:tbl or .//w:pict)]')
    xpath(2,cover+' and contains(.,"GIỜ TRÁI ĐẤT") and contains(.,"Wikipedia") and contains(.,"Wikimedia Foundation, Inc.") and not(.//w:alias[contains(@w:val,"Company Address")])]') 
    xpath(3,'//wp:anchor[.//a:blip and wp:wrapSquare and wp:positionH[wp:align="left" or wp:posOffset<914400]]')
    def margin(q,section=1,footer=False,**kwargs):
        check(q,'margin',section=section,footer=footer,**kwargs)
    for q,title in [(5,'Giờ Trái Đất là gì'),(6,'Giờ Trái Đất qua các năm')]:
        finish(q)
        margin(q,q-4,title=title,date=True,skipFirst=q==5)
    finish(7)
    margin(7,footer=True,title='Trang',pages=True,skipFirst=True)
    project(42)
    decor='Chấm phần đầu hoặc chân trang theo vị trí, thành phần đồ họa và trường nội dung của mẫu.'
    for q in [6,7]:
        finish(q,decor)
        margin(q,even=q==7,decor=True,page=True)
    xpath(8,' and '.join(f'(//w:body//w:sectPr)[{i}]/w:pgNumType[@w:start="{v}"]' for i,v in enumerate([1,2,6],1)),replace=True)
    finish(9,decor)
    margin(9,footer=True,decor=True)
    for n,title in [(43,'BẢNG BÁO GIÁ'),(45,'Tôn Đức Thắng')]:
        project(n)
        xpath(1,cover+f' and contains(.,"{title}") and (.//w:tbl or .//w:drawing)'+(' and contains(.,"DTH")' if n==43 else '')+']')
    project(43)
    finish(2,decor)
    margin(2,skipFirst=True,decor=True,title='BÁO GIÁ VĂN PHÒNG PHẨM')
    xpath(3,'//w:ftr[.//a:blip and not(.//w:alias[@w:val="Author"]) and .//w:instrText[contains(.,"PAGE")]] and (//w:body//w:sectPr)[1]/w:pgNumType[@w:start="0"]')
    xpath(4,'//w:body/w:p[w:pPr/w:sectPr and following-sibling::w:p[normalize-space(.)!=""][1][contains(.,"Bảng 2")]]')
    for q in [5,6]:
        finish(q,decor)
        margin(q,2,footer=q==6,decor=True,unlink=True,continuation=q==6,skipFirst=False)
    project(44)
    for q,name in enumerate(['Giới thiệu','Nội dung','Kết luận'],1):
        finish(q)
        margin(q,q,title='Phần '+name,orange=True,skipFirst=q==1)
    finish(4)
    for i in range(1,4):
        for even in [True,False]:margin(4,i,footer=True,even=even,page=True,alignment=2 if even else 0,skipFirst=i==1)
    project(45)
    finish(2,decor)
    for even in [True,False]:margin(2,even=even,decor=True,page=True,skipFirst=True)
    finish(3,decor)
    margin(3,footer=True,even=True,title='Điểm trúng tuyển',decor=True,onlyEven=True)
    xpath(4,'count(//w:body//w:drawing[.//a:blip and not(following::w:tbl)])>=4')

    def notes(q,pairs,end=False):
        for prefix,value in pairs:
            rule=g.add(q,'2016.practice',mode='endnote' if end else 'footnote',anchor=prefix,text=value)
            if prefix=='Hiệu ứng nhà kính':rule['after']='Ngày Môi trường Thế giới'
            if prefix in ('CO2','MW','Giờ Trái Đất'):rule['first']=True
    el=('El Niño','Hiện tượng nước biển nóng lên')
    greenhouse=('Hiệu ứng nhà kính','Hiện tượng nghẽn nhiệt trong bầu khí quyển của Trái Đất')
    carbon=('CO2','Khí Carbon dioxide')
    unesco=('UNESCO','Tổ chức Giáo dục, Khoa học và Văn hóa Liên Hiệp Quốc')
    groups=[('HSBC','Tập đoàn tài chính HSBC'),('FIFA','Liên đoàn bóng đá thế giới'),('UEFA','Liên đoàn bóng đá châu Âu')]
    project(46)
    finish(1)
    notes(1,[greenhouse,el])
    xpath(2,'not(//w:body//w:p[contains(.,"chức Giáo dục, Khoa học và Văn hóa Liên Hiệp Quốc")])')
    notes(2,[unesco],True)
    finish(3)
    notes(3,groups,True)
    project(47)
    finish(2)
    notes(2,[greenhouse,el,carbon,('MW','Megawatt')])
    notes(2,[unesco]+groups,True)
    project(48)
    for q in (2,3):
        finish(q,replace=True,live=q==2)
        size=doc(q,Footnotes__Count=4 if q==2 else 3)
        if q==2:live(size)
        notes(q,[('Giờ Trái Đất','Tiếng Anh là Earth Hour'),carbon,el])
    g.add(3,'2016.practice',mode='removeNote',anchor='Ô nhiễm ánh sáng')
    finish(5)
    notes(5,[unesco]+groups,True)
    for n,q,anchor,text in [(49,2,'Hill','Tên viết tắt của tác giả S. L. Hill'),(49,3,'Học sâu','Deep Learning'),(51,8,'Đánh giá','Là một khái niệm trong lĩnh vực giáo dục'),(51,9,'Kiểm tra','Là một khái niệm trong lĩnh vực giáo dục'),(51,10,'Objective test)','Cần xây dựng ngân hàng câu hỏi'),(56,3,'About TDTU','Ton Duc Thang University')]:
        project(n)
        finish(q)
        notes(q,[(anchor,text)],(n,q) in [(49,3),(51,10)])
    project(49)
    doc(3,Endnotes__NumberStyle=4,Endnotes__StartingNumber=2)
    for n,q in [(46,6),(47,1),(48,6)]:
        project(n)
        detail(q,'contents',title='Mục lục',levels=2 if n==48 else None,leader=0 if n==48 else None,now=n==46)
    for n,q,page,levels in [(49,5,3,3),(49,6,2,2),(51,11,2,3)]:
        project(n)
        detail(q,'contents',page=page,levels=levels,leader=None if q==5 else 2,replace=True,now=True)
    project(56)
    detail(2,'contents',title='Table of contents',levels=3)
    xml(2,'not(//w:body//w:p[contains(.,"Insert Table of content here")])')
    for n,q,title in [(46,10,'Tham khảo'),(47,3,'Tham khảo'),(48,10,'Tham khảo'),(49,11,'TÀI LIỆU THAM KHẢO'),(51,16,None)]:
        project(n)
        detail(q,'references',title=title,size=9 if n==48 else None)
    for n,q,authors in [(46,9,['Thủy Tiên','Quốc Minh']),(47,4,['Aveling','Anh Khoa','Thùy Tiên','Timeline']),(48,9,['Tim13']),(49,9,['Ian Goodfellow']),(51,14,['Dương Thiệu Tống'])]:
        project(n)
        detail(q,'citations',texts=authors,anchor={46:'đạp xe tuyên truyền',48:'National Hockey League',49:'đối tượng',51:'hệ thống câu hỏi trắc nghiệm'}.get(n),ieee=n in [46,47,48],anchors=['35 quốc gia năm 2008','gần 1 tỷ','đạp xe tuyên truyền','National Hockey League'] if n==47 else [])
    for n,q,books in [(49,8,[['Ian Goodfellow','Deep Learning','2016','MIT Press'],['Shafiee','StochasticNet','2016','IEEE','1-10']]),(51,13,[['Đặng Quốc Bảo Nguyễn Đắc Hưng','Giáo dục Việt Nam hướng tới tương lai','2004','Chính trị Quốc gia'],['Dương Thiệu Tống','Trắc nghiệm và đo lường thành quả học tập','2015','Khoa học xã hội']])]:
        project(n)
        detail(q,'sources',rows=books,now=True)
    project(50)
    for q,color in enumerate(['yellow','green','magenta'],1):
        finish(q,replace=True)
        keys=[]
        for p in g.rawdoc(50).findall('.//{*}p'):
            if not any(color in x.attrib.values() for x in p.findall('./{*}r/{*}rPr/{*}highlight')):continue
            text=' '.join(''.join(t.text or '' for t in p.findall('./{*}r/{*}t')).split())
            if text:keys.append(max(text.split('"'),key=len)[:65])
        assert keys
        for key in sorted(set(keys)):
            xml(q,f'//w:body//w:p[contains(normalize-space(.),"{key}") and w:pPr/w:pStyle[@w:val=//w:style[w:name/@w:val="Đề mục {q}"]/@w:styleId]]')
    xpath(5,'//w:txbxContent[.//w:instrText[contains(.,"TOC")] and .//w:tab[@w:pos>=5748 and @w:pos<=5772]]')
    project(51)
    xpath(2,' and '.join(f'//w:p[contains(.,"{txt}") and (.//w14:textFill or .//w14:shadow or .//w14:glow or .//w14:textOutline or .//w14:reflection)]' for txt in ('XÂY DỰNG BỘ','MÔN KỸ THUẬT')),replace=True)
    check(16,'contents',updated=True)
    earth=['Biểu trưng của Giờ Trái Đất','Đấu trường La Mã','Thành phố Hồ Chí Minh','Khu Vườn Bách thảo của Curitiba']
    graphs=['Một ví dụ minh họa của một đồ thị ngẫu nhiên','Một số thể hiện có thể có của đồ thị ngẫu nhiên','Nhận ra ngẫu nhiên của một Stochastic']
    exams=['Mục đích của kiểm tra đánh giá','Trắc nghiệm khách quan','Quy trình xây dựng ngân hàng TNKQ']
    for n in [52,55,58,61]:
        project(n)
        label='Hình minh họa' if n==55 else 'Hình'
        if n in [52,55]:
            captions=earth[:3] if n==52 else [earth[0],earth[1]+' – Giờ Trái Đất 2008',earth[2]+' – Giờ Trái Đất 2009']
            detail(2,'captions',texts=captions,label=label,roman=n==55)
        else:
            captions=graphs if n==58 else exams
            for j,value in enumerate(captions,1):
                detail(j+(1 if n==58 else 2),'captions',texts=[value],number=j,label=label,now=n==58,after=None if n==58 else ['Đánh giá','Khái niệm','Tiến trình xây dựng ngân hàng câu hỏi'][j-1],smart=n==61 and j==3,replace=n==61)
        detail({52:3,55:3,58:5,61:6}[n],'figures',label=label,texts=captions,title='Danh mục hình minh họa' if n in (52,55) else 'DANH MỤC HÌNH' if n==61 else 'DANH MỤC HÌNH ẢNH',page=3 if n in [58,61] else None,leader=0 if n==55 else None,now=n in [52,58])
    project(52)
    xpath(4,'(//w:body//w:drawing[.//a:blip])[4][ancestor::w:p[w:pPr/w:jc[@w:val="center"]] or .//wp:positionH/wp:align[.="center"]]')
    detail(5,'captions',texts=earth[3:],number=4,label='Hình')
    detail(6,'figures',texts=earth,updated=True,replace=True)
    project(58)
    detail(6,'captions',texts=['Tích chập 3x3'],number=1,label='Hình',page=6)
    detail(7,'figures',texts=['Tích chập 3x3']+graphs,updated=True,replace=True)
    project(61)
    detail(7,'contents',updated=True,replace=True)
    for n,q in [(52,8),(57,1),(58,8),(61,8)]:
        project(n)
        detail(q,'pdf' if n==61 else 'xps',name=first(q)['name'],even=n==58,single=n==57,scope='odd',now=True)


def legacy(content,q):
    if q==1:
        return ['Nam quoác sôn haø Nam ñeá cö','Tieät nhieân phaân ñònh taïi thieân thö','Nhö haø nghòch loã lai xaâm phaïm?','Nhöõ ñaúng haønh khan thuû baïi hö!']
    mapping=str.maketrans('àáảãạăằắẳẵặâầấẩẫậđèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵ','µ¸¶·¹¨»¾¼½Æ©ÇÊÈÉË®ÌÐÎÏÑªÒÕÓÔÖ×ÝØÜÞßãáâä«åèæçé¬êíëìîïóñòô­õøö÷ùúýûüþ')
    return [s.translate(mapping) for s in content]
