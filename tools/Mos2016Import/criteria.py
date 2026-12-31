"""Rebuild the criteria in the imported 2016 bank. Run after import.py.
Only reference values, never executable formulas, are loaded by the trainer.
"""
from pathlib import Path
import re,json,sys,collections,zipfile,xml.etree.ElementTree as ET
base=Path(__file__).resolve().parent
root=Path(sys.argv[sys.argv.index('--bank')+1]) if '--bank' in sys.argv else base.parents[1]/'MosTrainer/Exams/mos-2016'
answers=base/'values.json'
values=json.loads(answers.read_text('utf8')) if answers.exists() else {}
jobs=[]
spec={}
def path(app,i):return root/({'w':'word','x':'excel','p':'powerpoint'}[app])/f'practice/project-{i:02}/exam.json'
def read(a,n):return json.loads(path(a,n).read_text('utf8'))
def project(a,n):
    global app,i,tasks,d,names
    app,i=a,n
    d=read(app,i)
    if app=='x' and i in (34,36):d['template']=f'Resources/Thuc-hanh-{i}.xlsx'
    tasks=d['tasks']
    if app=='x':
        with zipfile.ZipFile(path(app,i).parent/d['template']) as z:
            names=[node.get('name') for node in ET.fromstring(z.read('xl/workbook.xml')).findall('.//{*}sheet')]
def sheet(s):return names[s-1] if isinstance(s,int) else s
def add(q,check_type,**kw):
    assert 1<=q<=len(tasks),(app,i,q)
    c=dict(type=check_type,mosRequirement=True,**kw)
    spec.setdefault((app,i,q),[]).append(c)
    return c
def partial(q,why):add(q,'manual.review',reason=why)
def prop(q,target,**tests):
    def test(key,v):
        if key.endswith('__Text') and isinstance(v,dict):v=dict(v,message='Kiểm tra lại nội dung và vị trí văn bản.')
        if isinstance(v,dict):return dict(path=key,**v)
        return dict(path=key,equals=v)
    return add(q,'office.properties',target=target,**{'assert':[test(key.replace('__','.'),v) for key,v in tests.items()]})
def doc(q,**kw):return prop(q,dict(kind='root'),**kw)
def live(c):
    c['live']=True
    return c
def out(q,name):return add(q,'2016.file',name=name)
def r(q,s,rg,**kw):
    # Range.Style is a COM object. Excel returns xlUpward/xlDownward at ±90°.
    if 'Style' in kw:kw['Style__Name']=kw.pop('Style')
    if kw.get('Orientation') in (90,-90):kw['Orientation']=-4171 if kw['Orientation']==90 else -4170
    return prop(q,dict(kind='excel.range',sheet=sheet(s),range=rg),**kw)
def sh(q,s,**kw):return prop(q,dict(kind='excel.sheet',sheet=sheet(s)),**kw)
def tab(q,s,**kw):return prop(q,dict(kind='excel.table',sheet=sheet(s)),**kw)
def op(q,s,mode,**kw):return add(q,'2016.sheet',mode=mode,sheet=sheet(s),**kw)
def named(q,s,name,addr):op(q,s,'named',name=name,range=addr)
def table(q,s,addr,style=None):op(q,s,'table',range=addr,style=style,headers=True)
def seq(q,s,addr):add(q,'2016.cells',sheet=sheet(s),range=addr,sequence=1)
def f(q,s,addr,expr,pattern=None):
    key=f'{i}.{q}.{sheet(s)}.{addr}'
    jobs.append(dict(key=key,id=i,sheet=sheet(s),address=addr,expr=expr))
    # Require an input reference in addition to correct results. Ignore quoted strings.
    c=add(q,'2016.cells',sheet=sheet(s),range=addr,formula=True,pattern=pattern or r'[A-Z]{1,3}[0-9]+|\[[^\]]+\]')
    if key in values:c['values']=values[key]
    elif '--jobs' not in sys.argv:raise ValueError('Missing reference: '+key)
    return c
def formulas(q,s,first,lo,hi,exprs):
    for j,expr in enumerate(exprs):
        col=chr(ord(first)+j)
        f(q+j,s,f'{col}{lo}:{col}{hi}',expr)
def fx(q,s,rg,pattern):
    add(q,'2016.cells',sheet=sheet(s),range=rg,formula=True,pattern=pattern)
def date(q,s,rg,fn='TODAY'):
    fx(q,s,rg,r'^=(?:TODAY|NOW)\(\)$' if fn=='TODAY' else rf'^={fn}\((?:TODAY\(\)|NOW\(\)|D2)\)$')
def text(q,new):tasks[q-1]['text']=new
def compare(q,s,row,end,operators):
    for col,op_ in zip('CDEFGH',operators):f(q,s,f'{col}{row}:{col}{end}',f'A{row}{op_}B{row}')
def quadratic(q,s,start,end):
    for col,expr in zip('DEFG',['B@^2-4*A@*C@','SQRT(D@)','(-B@+E@)/(2*A@)','(-B@-E@)/(2*A@)']):
        f(q,s,f'{col}{start}:{col}{end}',expr.replace('@',str(start)))
def replace_prompt(i,q,msg):
    corrected[i,q]=msg
corrected={}
project('x',14)
compare(1,3,3,6,['>','<','>=','<=','=','<>'])
quadratic(1,3,10,17)
f(3,4,'B3:K12','$A3*B$2')
named(4,4,'DONG_1','B16:K16');named(4,4,'COT_1','A17:A26')
f(5,4,'B17:K26','COT_1*DONG_1',r'(?=.*\bDONG_1\b)(?=.*\bCOT_1\b)')
named(6,4,'BangCuuChuong1','A2:K12')
seq(8,5,'A4:A10')
formulas(10,5,'E',4,10,['D4*$H$2','C4*(D4+E4)','C4*1500','F4+G4'])
seq(19,6,'A3:A9');seq(19,6,'A16:A22')
table(20,6,'A2:H9')
for q,cell,expr in [(21,'L3','MIN(C3:C9)'),(22,'N4','MAX(E3:E9)'),(23,'P5','AVERAGE(G3:G9)')]:f(q,6,cell,expr)
f(25,7,'C3',"'bai 4'!C3+'bai 4'!C16")
f(26,7,'C3:H9',"'bai 4'!C3+'bai 4'!C16")
table(28,9,'A1:G8')
f(29,9,'C2:C8','PROPER(B2)')
for col,expr in zip('DEFGH',['LEFT(A2,1)','RIGHT(A2,1)','MID(A2,2,1)','MID(A2,3,2)','D2&E2']):
    f(30,9,col+'2:'+col+'8',expr)
f(31,9,'I2:I8','LEN(A2)')
for j,fn in enumerate(['TODAY','DAY','MONTH','YEAR']):date(33+j,10,'D'+str(2+j),fn)
f(37,10,'O9:O14','(M9+N9)*IF(MONTH(D9)=4,0.9,1)')
replace_prompt(14,37,'Trong trang tính bai 7, tính Thành tiền = Trị giá + Phí vận chuyển. Giảm 10% cho các mặt hàng bán trong tháng 4.')
replace_prompt(14,38,'Lưu tập tin sau khi tính cột Thành tiền.')
project('x',15)
seq(1,3,'A4:A10');seq(1,3,'K4:K10')
formulas(2,3,'E',4,10,['C4*D4','E4*5%','C4*1500','SUM(E4:G4)','H4*$H$2'])
for q,rg in [(7,'M4:M10'),(8,'M4:R10')]:f(q,3,rg,"'2014'!C3+'2015'!C3+'2016'!C3")
f(9,3,'M11:R11','SUM(M4:M10)')
named(14,4,'DATA','C3:H9')
project('x',16)
quadratic(1,3,4,11);compare(1,3,14,17,['>','<','>=','<='])
named(2,3,'x','A20:A23');named(2,3,'y','B20:B23')
fx(2,3,'C20:F23',r'(?=.*X)(?=.*Y)');partial(2,'Đối chiếu từng kết quả trong bảng 3.')
f(3,7,'E6:E45','SUM(B6:D6)');f(3,7,'H6','SUM(E6:E45)')
named(4,7,'quarter4','B6:D45')
for q,func in enumerate(['SUM','AVERAGE','MAX','MIN'],7):
    pattern=r'(?=.*QUARTER1)(?=.*QUARTER2)(?=.*QUARTER3)(?=.*QUARTER4)' if q>7 else None
    f(q,8,'B'+str(q+4),func+'(Quarter1!B6:D45,Quarter2!B7:D46,Quarter3!B6:D45,Quarter4!B6:D45)',pattern)
for col,expr in zip('DEFG',['B5*C5','D5*$C$2','D5-E5','F5*$F$2']):
    f(11,9,col+'5:'+col+'11',expr)
f(11,9,'D12:G12','SUM(D5:D11)')
for col,expr in zip('HIJ',['LEFT(A5,2)','MID(A5,3,2)','RIGHT(A5,4)']):f(12,9,col+'5:'+col+'11',expr)
f(13,9,'K5:K11','DATE(J5,I5,H5)')
f(14,9,'L5:L11','K5>DATE(2000,1,1)');f(14,9,'M5:M11','K5<DATE(2004,12,31)')
f(15,10,'B2:T20','$A2*B$1')
project('x',17)
f(1,3,'D3','B3^2-4*A3*C3')
f(3,3,'F6:F7','PROPER(D6&" "&E6)')
f(4,3,'E12','(-B12+SQRT(B12^2-4*A12*C12))/(2*A12)')
f(4,3,'F12','(-B12-SQRT(B12^2-4*A12*C12))/(2*A12)')
for q,rg,expr in [(5,'B76','MIN(B6:B75)'),(6,'B77','AVERAGE(B6:B75)'),(7,'M3','SUM(B6:M75)'),(8,'P6','AVERAGE(B6:M75)'),(9,'P3','MAX(B6:M75)')]:f(q,4,rg,expr)
f(10,5,'K10','J10*$B$6');f(11,5,'I10:I59','H10*J10')
date(12,6,'B1');f(13,6,'G4:G13','F4-E4')
named(14,7,'MultiplicationTable','A1:T20');named(15,7,'FirstRow','A1:T1')
project('x',18)
formulas(1,3,'D',2,8,['LEFT(A2,1)','RIGHT(A2,2)','MID(A2,2,1)','MID(A2,3,2)','D2&RIGHT(A2,1)','D2="A"','VALUE(G2)=12','AND(VALUE(E2)=42,B2>=50)','AND(C2>500,D2="B")'])
tab(11,4,ShowAutoFilter=False)
formulas(12,4,'C',5,11,['IF(B5="A","Trà","Sữa")','IF(B5="A",2,4)','D5*E5*IF(AND(D5>100,B5="A"),0.9,1)','F5*$G$2'])
f(16,4,'D15:D16','SUMIF(B$5:B$11,C15,F$5:F$11)');f(16,4,'E15:E16','SUMIF(B$5:B$11,C15,D$5:D$11)')
tab(17,4,AlternativeText='Bảng báo cáo doanh thu')
tab(20,5,ShowAutoFilter=False)
for q,col,expr,heading in [(21,'D','IF(LEFT(C4,1)="A","WORD","EXCEL")','Tên môn'),(22,'F','IF(RIGHT(C4,1)="1",1,0)','Điểm thêm'),(23,'G','E4+F4','Tổng cộng'),(24,'H','IF(G4>5,"Qua môn","Không")','Kết quả')]:
    f(q,5,col+'4:'+col+'12',expr).update(header=heading,headerRow=3)
r(25,5,'B3',Value2='HỌ TÊN ĐÚNG')
sh(28,5,ListObjects__Count=0)
formulas(32,6,'F',4,10,['MAX(E4-D4,1)','F4*IF(LEFT(C4,2)="L1",300000,200000)','IF(AND(D4<DATE(2016,9,2),MID(C4,3,1)="A"),G4*10%,0)','G4-H4','IF(F4>5,"Có","Không")'])
for q,msg in {12:'Tính Tên hàng. Nếu Mã hàng là A thì ghi Trà, ngược lại ghi Sữa.',13:'Tính Đơn giá. Nếu Mã hàng là A thì đơn giá là 2, ngược lại là 4.',14:'Trị giá = Số lượng × Đơn giá. Giảm 10% Trị giá nếu Số lượng lớn hơn 100 và Mã hàng là A.',15:'Dùng tỉ giá tại G2 để tính Doanh thu từ Trị giá.',16:'Hoàn chỉnh bảng thống kê theo mã hàng.',17:'Đặt tiêu đề Alt Text cho bảng là “Bảng báo cáo doanh thu”.',18:'Tính tổng trị giá các mặt hàng có số lượng trên 100.',33:'Tiền phòng = Số ngày ở × Đơn giá. Nếu hai ký tự đầu của mã phòng là L1, đơn giá là 300000, ngược lại là 200000.',34:'Giảm 10% Tiền phòng nếu ngày đến trước 2/9/2016 và ký tự thứ ba của mã phòng là A. Các trường hợp khác không giảm.',35:'Tổng thu = Tiền phòng − Giảm giá.',36:'Ghi chú là “Có” nếu Số ngày ở lớn hơn 5, ngược lại là “Không”.',37:'Hoàn chỉnh số liệu trên các bảng thống kê.'}.items():replace_prompt(18,q,'Trang tính bai '+('2' if q<20 else '4')+'. '+msg)
project('x',19)
formulas(2,3,'D',5,9,['IF(C5>DATE(2001,1,1),1,0)'])
formulas(3,3,'G',5,9,['IF(E5>10,E5/10,E5)','IF(F5>10,F5/10,F5)','D5+AVERAGE(G5:H5)','IF(I5>=5,"Đậu","Rớt")'])
r(7,3,'5:9',RowHeight={'equals':20,'tolerance':0.5})
for rg,v in [('B:B',25),('K:K',25),('C:J',12)]:r(8,3,rg,ColumnWidth={'equals':v,'tolerance':0.15})
f(9,3,'K5:K9','UPPER(B5)')
table(13,4,'A6:G13','TableStyleMedium6')
tab(14,4,ShowTableStyleRowStripes=False,ShowTableStyleColumnStripes=True)

project('x',20)
formulas(1,3,'F',3,37,['IF(E3>=700,"PASS","FAIL")','IF(VALUE(MID(B3,2,2))=13,400,IF(VALUE(MID(B3,2,2))=14,500,IF(VALUE(MID(B3,2,2))=15,700,750)))','IF(E3>=G3,"PASS","FAIL")','IF(G3-E3>100,800000,IF(G3>E3,400000,0))'])
for s,q,exprs in [(4,5,['F3>=600','G3>=6','H3<3','IF(AND(I3:K3),"ĐĐKDT","KĐĐKDT")']),(5,7,['F3<600','G3<6','H3>=3','IF(OR(I3:K3),"KĐĐKDT","ĐĐKDT")'])]:
    for col,expr in zip('IJKL',exprs):f(q+(col=='L'),s,col+'3:'+col+'28',expr)
for j,expr in enumerate(['COUNTIF(F3:F37,"PASS")','COUNTIF(F3:F37,"FAIL")','COUNTIF(H3:H37,"PASS")','COUNTIF(H3:H37,"FAIL")','SUMIF(I3:I37,400000)','SUMIF(I3:I37,800000)']):
    f(9,3,'E'+str(42+j),expr)
for j,expr in enumerate(['COUNTIF(L3:L28,"ĐĐKDT")','COUNTIF(L3:L28,"KĐĐKDT")']+[f'AVERAGEIF(E3:E28,{k},F3:F28)' for k in range(1,5)]):
    f(10,4,'F'+str(33+j),expr)
formulas(11,6,'D',7,16,['IF(AND(C7="A",B7>=5,B7<=7),"Phòng Máy Tính",IF(AND(C7="A",B7=8),"Thư viện","Phòng Học Lý Thuyết"))','IF(OR(C7="A",AND(C7="B",B7=2)),"Có","Không")','IF(D7="Phòng Máy Tính","Không","Có")','IF(D7="Phòng Học Lý Thuyết","Không","Có")','IF(OR(C7="A",AND(C7="B",B7=1)),"Có","Không")'])
project('x',21)
for q,(rg,fn,expr) in enumerate([('C25','AND','I20<200,J20<100'),('C26','OR','I20>200,J20>100'),('L10','IF','I10>J10,I10,J10'),('L11','IF','I11=J11,"Equal","Not Equal"'),('L12','IF','I12<>J12,"Difference","Equal"')],1):
    row='20' if q<=2 else rg[1:]
    f(q,3,rg,f'{fn}({expr})',rf'(?=.*{fn}\()(?=.*I{row})(?=.*J{row})')
f(6,4,'F5:F14','IF(AND(D5>25,E5>2),200,100)')
formulas(7,4,'H',5,14,['IF(C5="A",250,IF(C5="B",200,100))','F5+H5+G5*D5'])
for j,dept in enumerate('ABC',16):
    f(9,4,'C'+str(j),f'AVERAGEIF(C5:C14,"{dept}",I5:I14)')
    f(10,4,'F'+str(j),f'SUMIF(C5:C14,"{dept}",I5:I14)')
    f(11,4,'J'+str(j),f'COUNTIF(C5:C14,"{dept}")')
project('x',22)
seq(1,3,'A6:A10')
f(2,3,'D6:D10','IF(C6>DATE(2001,1,1),1,0)')
f(3,3,'J6:J10','HLOOKUP(I6,$C$13:$F$14,2,TRUE)')
f(4,3,'K6:K10','RANK(I6,I$6:I$10)')
f(5,3,'I12:I14','COUNTIF(J$6:J$10,H12)')
formulas(7,4,'C',6,10,['VLOOKUP(A6,$A$15:$C$17,2,0)','VLOOKUP(A6,$A$15:$C$17,3,0)','VLOOKUP(B6,$E$15:$F$17,2,TRUE)','(B6-E6)*D6'])
f(11,4,'F11','SUM(F6:F10)')
f(12,4,'I16:I17','SUMIF(A$6:A$10,H16,F$6:F$10)')
r(15,5,'3:3',RowHeight=30)
for col,n in [('D',2),('F',3)]:f(16,5,col+'6:'+col+'12',f'VLOOKUP(MID(B6,2,1),$A$16:$C$19,{n},FALSE)')
f(17,5,'G6:G12','IF(AND(E6>D6,MONTH(C6)>9),(E6-D6)*20%*F6,0)')
f(18,5,'H6:H12','(F6+G6)*$F$4')
f(19,5,'H16:H18','SUMIF(B$6:B$12,"?"&G16&"*",H$6:H$12)')
formulas(21,6,'B',6,12,['VLOOKUP(LEFT(A6,2),$A$19:$C$23,2,FALSE)','VLOOKUP(LEFT(A6,2),$A$19:$C$23,3,FALSE)'])
formulas(23,6,'F',6,12,['IF(RIGHT(A6,1)="1",1%,5%)*C6','E6*(C6+F6)','IF(AND(G6>=1000,D6<DATE(2015,1,1)),G6*99%,G6)'])
f(29,7,'F8:F13','MAX(E8-D8,1)')
f(30,7,'G8:G13','F8*VLOOKUP(LEFT(C8,2),$B$17:$D$19,IF(MID(C8,3,1)="A",2,3),0)')
original22=["ĐỊNH MỨC và GIÁ CƯỚC: dựa vào ký tự thứ 2 của LOẠI HÀNG và BẢNG ĐỊNH MỨC VÀ GIÁ CƯỚC.","TIỀN PHẠT: được tính như sau: -Nếu TRỌNG LƯỢNG > ĐỊNH MỨC và tháng vận chuyển sau tháng 9 thì TIỀN PHẠT = (TRỌNG LƯỢNG - ĐỊNH MỨC) * 20% * GIÁ CƯỚC","THÀNH TIỀN = (GIÁ CƯỚC + TIỀN PHẠT) * Tỷ giá USD","Hoàn chỉnh số liệu BẢNG THỐNG KÊ.","Lưu tập tin.","MẶT HÀNG: Dựa vào 2 ký tự đầu của MÃ MH, tra cứu ở BẢNG ĐƠN GIÁ.","ĐƠN GIÁ: Dựa vào 2 ký tự đầu của MÃ MH, tra cứu ở BẢNG ĐƠN GIÁ.","PHÍ CHUYÊN CHỞ:","THÀNH TIỀN = SỐ LƯỢNG * (ĐƠN GIÁ + PHÍ CHUYÊN CHỞ).","TỔNG CỘNG = THÀNH TIỀN - TIỀN GIẢM TIỀN GIẢM được tính như sau: Nếu THÀNH TIỀN >=1000 và hàng được bán trước","Định dạng thông tin trên cột THÀNH TIỀN và cột TỔNG CỘNG có dạng Currency với 1 số lẻ ở phần thập phân.","Hoàn chỉnh số liệu trên các BẢNG THỐNG KÊ.","Lưu tập tin.","SỐ NGÀY Ở = NGÀY ĐI - NGÀY ĐẾN, nhưng nếu NGÀY ĐI = NGÀY ĐẾN thì SỐ NGÀY Ở =1 .","TIỀN PHÒNG = SỐ NGÀY Ở * ĐƠN GIÁ PHÒNG."]
for q,extra in [(17,'Ngược lại, tiền phạt bằng 0.'),(23,'Phí bằng 1% đơn giá với loại 1 và 5% với loại 2.'),(25,'ngày 1/1/2015 thì giảm 1% thành tiền, ngược lại không giảm.'),(30,'Tra đơn giá theo mã phòng trong bảng đơn giá.')]:
    replace_prompt(22,q,'Trang tính bai '+str(3 if q==17 else 5 if q==30 else 4)+'. '+original22[q-16]+' '+extra)
project('x',23)
for col,title in zip('IJK',['Tổng cộng','Điểm chuẩn','Kết quả']):r(1,3,col+'12',Value2=title)
f(2,3,'D13:D20','VLOOKUP(LEFT(A13,1),$A$5:$C$8,2,0)')
f(2,3,'J13:J20','VLOOKUP(LEFT(A13,1),$A$5:$C$8,3,0)')
f(3,3,'E13:E20','MID(A13,2,1)')
f(4,3,'I13:I20','SUM(F13:H13)')
f(5,3,'K13:K20','IF(I13>=J13,"Đậu","Rớt")')
f(7,3,'L13:L20','RANK(I13,I$13:I$20)')
f(9,4,'C7:C17','VLOOKUP(B7,$A$22:$C$26,2,0)')
f(10,4,'F7:F17','VLOOKUP(B7,$A$22:$C$26,3,0)')
f(11,4,'G7:G17','E7*F7*$G$4*IF(D7=DATE(2019,1,20),0.95,1)')
f(12,4,'H7:H17','IF(AND(MONTH(D7)=1,DAY(D7)>=10,DAY(D7)<=20),"Có","")')
f(13,4,'F22:F26','SUMIF(B$7:B$17,E22,E$7:E$17)')
f(13,4,'I22:I26','AVERAGEIF(B$7:B$17,H22,G$7:G$17)')
project('x',24)
for q,col,row in [(1,'C',2),(3,'K',3)]:f(q,3,col+'3:'+col+'26',f'HLOOKUP(B3,$G$31:$J$33,{row},0)')
f(2,3,'J3:J26','VLOOKUP(LEFT(F3,1),$C$32:$D$37,2,0)')
f(4,3,'I3:I26','PROPER(G3&" "&H3)')
f(5,4,'F3:F37','RANK(E3,$E$3:$E$37)')
f(6,4,'G3:G37','HLOOKUP(VALUE(MID(B3,2,2)),$K$2:$N$3,2,TRUE)')
f(7,4,'H3:H37','VLOOKUP(LEFT(B3,1),$J$9:$K$19,2,FALSE)')
f(9,5,'I3:I26','UPPER(G3&" "&H3)')
f(10,6,'G3:G12','F3-E3')
f(11,6,'H3:H12','VLOOKUP(LEFT(C3,2),$A$17:$D$19,D3+1,0)')
f(12,6,'I3:I12','VLOOKUP(D3,$F$18:$I$20,IF(G3<6,2,IF(G3<=15,3,4)),0)')
f(13,6,'J3:J12','H3*G3+I3')
project('x',25)
formulas(1,3,'I',3,14,['G3*VLOOKUP(LEFT(D3,2),$J$19:$L$23,2,0)','H3*VLOOKUP(LEFT(D3,2),$J$19:$L$23,3,0)','(I3+J3)*$N$2'])
f(4,3,'C19:C23','SUMIF(D$3:D$14,B19&"*",K$3:K$14)')
f(5,3,'F19:F23','COUNTIF(D$3:D$14,E19&"*")')
f(6,3,'K15','SUM(K3:K14)',r'SUM\(')
for q,col,idx in [(7,'C',2),(8,'D',3),(10,'H',4)]:f(q,4,col+'5:'+col+'10',f'VLOOKUP(LEFT(A5,4),$A$14:$D$17,{idx},0)')
for q,col,idx in [(9,'E',2),(11,'I',3)]:f(q,4,col+'5:'+col+'10',f'HLOOKUP(B5,$H$13:$J$15,{idx},0)')
f(12,4,'J5:J10','F5*(H5+I5)*$I$2')

project('x',14)
for q,expr in enumerate(['COUNT(B4:D11)','COUNTA(B4:D11)','COUNTBLANK(B4:D11)','COUNTIF(B4:D11,"*")'],14):
    f(q,5,'M'+str((q-12)*2),expr)
project('x',15)
for q,col,fn in [(10,'M','MIN'),(11,'O','MAX'),(12,'Q','AVERAGE')]:
    f(q,3,col+'12',f'{fn}({col}4:{col}10)')
for q,fn in enumerate(['SUM','MAX','AVERAGE'],15):
    f(q,4,'J'+str((q-15)*2+13),fn+'(DATA)',rf'{fn}\(DATA\)')
project('x',18)
f(18,4,'G18','SUMIF(D5:D11,">100",F5:F11)')
for col,expr in zip('CD',['SUMIF(C$4:C$10,B14&"*",F$4:F$10)','SUMIF(C$4:C$10,B14&"*",I$4:I$10)']):
    f(37,6,col+'14:'+col+'15',expr)
f(37,6,'E14:E15','COUNTIF(C$4:C$10,B14&"*")')
for col,expr in zip('HIJ',['COUNTIF(B$4:B$10,G14)','AVERAGEIF(B$4:B$10,G14,I$4:I$10)','AVERAGEIF(B$4:B$10,G14,F$4:F$10)']):f(37,6,col+'14:'+col+'17',expr)
project('x',22)
for q in [18,19,24,26,27]:
    replace_prompt(22,q,'Trang tính bai '+('3' if q<20 else '4')+'. '+original22[q-16])
project('x',24)
for header,columns in [('C','DEF'),('H','IJK')]:
    by='D' if header=='C' else 'C'
    for col,fn,tail in zip(columns,['COUNTIF','SUMIF','AVERAGEIF'],['',',K$3:K$26',',L$3:L$26']):
        f(8,5,col+'39:'+col+'41',f'{fn}({by}$3:{by}$26,{header}39{tail})')
project('x',38)
f(19,6,'O2','COUNTIF(B6:B25,">=100")');f(20,6,'O3','SUMIF(B6:B25,">=100")')
f(23,6,'O6:O25','IF(M6>=L6,"Yes","No")')
project('x',39)
f(2,2,'G5','D5*E5');f(3,2,'G6:G49','D6*E6')
f(4,2,'G1','SUM(D5:D49)');f(5,2,'G2','MIN(D5:D49)')
f(16,5,'C8','AVERAGE(C3:C7)')
project('x',40)
f(9,3,'C4:C12','A4&", "&B4')
# C4 is the target after inserting the new column.
f(17,4,'C4:C8','B4*15%')
f(22,5,'G6:G9','MAX(C6:F6)','MAX\\(')


project('x',16)
for col,expr in zip('CDEF',['(A20+B20)^2','A20^2+2*A20*B20+B20^2','A20/B20','3*A20*B20']):
    f(2,3,col+'20:'+col+'23',expr.replace('A20','x').replace('B20','y'),r'(?=.*\bX\b)(?=.*\bY\b)')
spec['x',16,2]=[c for c in spec['x',16,2] if c['type']!='manual.review' and c.get('range')!='C20:F23']
project('x',23)
f(6,3,'E5','COUNTIF(K13:K20,"Đậu")')
f(6,3,'F5','COUNTIF(K13:K20,"Rớt")')

from datetime import date as Date, timedelta
import csv,calendar
def literal(q,s,addr,v):return add(q,'2016.cells',sheet=sheet(s),range=addr,values=v)
def serial(y,m,d):return (Date(y,m,d)-Date(1899,12,30)).days
def block(q,s,rg,rows):literal(q,s,rg,[x for row in rows for x in row])
def calc(q,s,rg,rows):
    block(q,s,rg,rows)
    spec[app,i,q][-1].update(formula=True,pattern=r'[A-Z]{1,3}\d+|\[')
def csvdata(q,s,addr,name):
    def value(s):
        s=s.strip().replace(',','')
        if re.fullmatch(r'\d+(\.\d+)?',s):return float(s)
        if re.fullmatch(r'\d+/\d+/\d+',s):return serial(*reversed(list(map(int,s.split('/')))))
        return s
    with (path('x',i).parent/'Resources'/name).open(encoding='cp1252') as file:
        data=[[value(v) for v in row] for row in csv.reader(file,delimiter='\t' if name.endswith('.txt') else ',') if row]
    while all(not row[-1] for row in data):
        for row in data:row.pop()
    width=len(data[0]);assert all(len(row)==width for row in data)
    end=chr(ord(addr[0])+width-1)+str(int(addr[1:])+len(data)-1)
    block(q,s,addr+':'+end,data)
def center(q,s,rg):
    op(q,s,'merged',range=rg)
    r(q,s,rg.split(':')[0],HorizontalAlignment=-4108)
def height(q,s,rows,h):
    for rg in rows.split():r(q,s,rg if ':' in rg else rg+':'+rg,RowHeight={'equals':h,'tolerance':0.5})
def width(q,s,cols,w):
    for rg in cols.split():r(q,s,rg if ':' in rg else rg+':'+rg,ColumnWidth={'equals':w,'tolerance':0.15})
def rx(reg):return dict(regex=reg)
def near(v,tol=1):return dict(equals=v,tolerance=tol)
def atleast(n=1):return dict(min=n)
def account(q,s,rg):r(q,s,rg,NumberFormat=rx(r'(?=.*_)(?=.*0\.0(?!0))'))
def manual(q,what='định dạng và bố cục theo hình mẫu'):
    partial(q,'Đối chiếu thêm '+what+'.')
def chart(q,s,**kw):return prop(q,dict(kind='excel.chart',sheet=sheet(s)),**kw)
def merge(q,s,rg):op(q,s,'merged',range=rg)
def foot(q,s,**kw):sh(q,s,**{'PageSetup__'+k:v for k,v in kw.items()})
def stripes(q,s):return tab(q,s,ShowTableStyleRowStripes=False,ShowTableStyleColumnStripes=True)
def title(q,v):doc(q,**{'BuiltInDocumentProperties[Title]__Value':v})
def loop(q,s,rg,kind='same',**kw):return op(q,s,kind,range=rg,**kw)
project('x',1)
for s,rows,first,cols in [
 (1,[['Video',100,4000000],['Ghế',50,150000],['Giường',58,1200000],['Tủ',79,850000],['Nệm',92,200000]],4,'EFGH'),
 (2,[['Trần Thị','Yến','NV',1000,24,1.2],['Nguyễn','Thành','NV',1000,30,1],['Đoàn','An','TP',3000,25,2],['Phạm','Hùng','GĐ',5000,28,3],['Tô','Kim','PGĐ',4000,26,2.5]],6,'HIJK'),
 (3,[[a,b,serial(2016,9,c),serial(2016,9,d),p] for a,b,c,d,p in [('Kim','Korea',1,5,40),('Tân','Mỹ',20,25,25),('Dũng','Việt Nam',24,30,20),('David','Pháp',11,15,30),('John','Mỹ',1,6,25)]],4,'FGHIJ')]:
    q=(s-1)*7+1
    if s<3:block(q,s,'B4:D8' if s==1 else 'B6:G10',rows)
    else:
        block(q,s,'B4:E8',[row[:4] for row in rows])
        literal(q,s,'G4:G8',[row[4] for row in rows])
    results=[]
    for row in rows:
        if s==1:
            v=row[1]*row[2];tot=[v,v*.01,v*.1,v*.91]
        elif s==2:
            v=row[3]*row[4]*row[5];tot=[v,v*.12,v/3,v-v*.12-v/3]
        else:
            days=row[3]-row[2];v=days*row[4];tot=[days,v,v*.05,v*.95]
        results.append(tot)
    for j,col in enumerate(cols):
        if col=='G' and s==3: continue
        k=j-(s==3 and j>=2)
        calc(q+1+k,s,f'{col}{first}:{col}{first+4}',[[row[k]] for row in results])
    calc(q+5,s,('E9:H9','H11:K11','H9:J9')[s-1],[list(map(sum,zip(*results)))[1 if s==3 else 0:]])
    r(q+6,s,['A3:H3','A5:K5','A3:J3'][s-1],Font__Bold=True)
    manual(q+6)
project('x',2)
live(op(1,'Trang 1','after',other='HINH 1'))
op(2,'Trang 1','before',other='Yeu cau');op(3,'Trang 2','before',other='HINH 1')
op(4,'Bai 5','last');op(4,'Bai 5','same',sourceSheet='Bai 3',range='A1:F17',**{'from':'A1:F17'})
live(op(5,'Bai 5','after',workbook='BT2.xlsx',other='Sheet1'))
live(op(5,'Bai 5','same',workbook='BT2.xlsx',sourceSheet='Bai 5',range='A1:F17',**{'from':'A1:F17'}))
op(6,'Sheet3','after',other='Bai 3')
live(op(7,'Sheet1','tabs',workbook='BT2.xlsx',min=3))
sh(9,3,Visible=0);live(sh(10,5,Visible=-1))
for s in (5,6):op(11,s,'absent')
out(12,'BT2.xlsx');manual(12,'vị trí các trang tính trong sổ BT2')
for q,addr in [(13,'J25'),(14,'SBC1000000'),(15,'A1'),(17,'N100:P105')]:live(op(q,3,'goto',range=addr))
for q,name in [(23,'*.xls'),(25,'*.pdf'),(26,'*.pdf'),(27,'*.csv')]:
    out(q,name)
    if q in (25,26):manual(q,'phạm vi xuất PDF')
project('x',3)
out(1,'BAITAP1.xlsx');live(op(2,'bai 5','after',other='Yeu cau'))
op(3,'bai 5','after',other='bai 4');op(4,'bai 1','before',other='Yeu cau')
live(op(6,'bai 3','after',workbook='BAITAP2.xlsx',other='Sheet2'))
live(op(6,'bai 3','same',workbook='BAITAP2.xlsx',sourceSheet='bai 3',range='A1:G17',**{'from':'A1:G17'}))
sh(7,3,Visible=0)
for q,ext in enumerate(['pdf','xps','csv','xls'],11):out(q,'BAITAP1.'+ext)
project('x',4)
op(2,'Test','absent')
live(doc(21,Application__AutoRecover__Time=6))
out(24,'*.xls');out(27,'AllCalendar.pdf');out(28,'January.csv')
project('x',5)
for s in [3,4]:op(2,s,'absent')
for s in ['Bao Cao Quy','Phan Tich Bao Cao']:op(2,s,'exists')
op(3,'Luu Tru','before',other='Yeu cau');sh(4,'Luu Tru',Visible=0)
r(5,'Bao Cao Quy','Tong_hop',Font__Bold=True)
project('x',6)
r(1,3,'A5:J5',WrapText=True);r(2,3,'A5:J5',HorizontalAlignment=-4108)
center(3,3,'A3:J3')
r(5,3,'C7:C11',NumberFormat=rx(r'^dd/mm/yy$'))
r(6,3,'C5',Orientation=90);r(7,3,'H5',Orientation=-90)
height(10,4,'3',40);r(12,4,'A5:F5',Style='Heading 3')
r(13,4,'A5:F5',Font__Size=10,Interior__Color=65535,Font__Color=8388736)
op(14,3,'style',style='KieuOmoi')
r(15,4,'F16:G18',Style='KieuOmoi');account(16,4,'G16:G18')
live(op(19,4,'table',range='A5:F11',style='TableStyleMedium3',headers=True))
tab(20,4,ShowTableStyleRowStripes=False)
tab(22,4,ShowAutoFilter=False);live(tab(23,4,ShowHeaders=False))
tab(24,4,ShowTotals=True);manual(24,'hàm tổng cột Thành tiền')
tab(25,4,AlternativeText='Phiếu',Summary='Phiếu giao nhận')
tab(26,4,ShowHeaders=True)
op(27,4,'empty',range='TongCong')
height(29,5,'4',30);center(30,5,'A4:J4');r(30,5,'A4',Font__Size=20,Font__Bold=True)
r(31,5,'A6:J6',WrapText=True,HorizontalAlignment=-4108,VerticalAlignment=-4108,Font__Bold=True)
r(32,5,'A6:C6',WrapText=True);manual(32)
tab(33,5,ShowTotals=True);manual(33,'các cột cần tính tổng')
for rg in ['A14:B15','G14:H14']:r(34,5,rg,Style='Good')
r(35,5,'A14:B15',Interior__Pattern=4000);manual(35,'hướng chuyển màu')
live(stripes(38,6));sh(39,6,ListObjects__Count=0);manual(39,'định dạng còn lại sau khi chuyển bảng')
height(40,6,'4',30);manual(40)
project('x',7)
height(1,3,'3 15',40);center(2,3,'A3:H3');r(3,3,'A3',Font__Bold=True,Font__Size=20)
r(4,3,'A5:H5',WrapText=True);r(5,3,'A5:H5',HorizontalAlignment=-4108)
r(6,3,'A5:H5',Interior__Color=65535,Font__Color=255,Font__Bold=True)
account(8,3,'C18:D22');r(9,3,'A16:D22',Style='Accent2');doc(10,**{'Styles[Accent2]__Font__Size':10})
live(op(12,4,'table',range='B12:J21',style='TableStyleMedium3',headers=True))
height(14,4,'10',40);height(14,4,'11',4)
live(tab(15,4,ShowTableStyleRowStripes=False));live(tab(17,4,ShowTotals=True));manual(17,'tổng điểm')
project('x',8)
r(2,4,'A1:I1',Style='Title');r(3,4,'A4:I6',Style='Accent5')
r(4,4,'A4:I6',Font__Color=6299648)
op(6,3,'style',style='MyStyle');manual(6,'định dạng trùng với ô E14')
for addr,h in [('1',40),('3:6',20),('7:14',15)]:height(8,4,addr,h)
r(9,5,'C2:C63',NumberFormat=rx(r'^dd/mm/yy$'));r(10,5,'D2:D63',NumberFormat=rx(r'^dd/mm/yy$'))
r(11,5,'A1:I1',Style='Heading 1')
tab(12,5,ShowAutoFilter=False,ShowTableStyleRowStripes=False)
tab(14,5,ShowTotals=True);manual(14,'các phép tính của dòng tổng')
tab(15,5,AlternativeText='Order',Summary='2018')
live(tab(16,6,ShowTableStyleRowStripes=True));r(18,6,'C4',WrapText=True)
sh(19,6,ListObjects__Count=0);manual(19,'định dạng sau khi chuyển bảng thành vùng')
r(20,6,'20:21',EntireRow__Hidden=True);r(21,6,'J:J',EntireColumn__Hidden=True)
project('x',9)
r(3,4,'A4:M6',Interior__Pattern=4000);manual(3,'màu nền và hướng chuyển màu')
height(4,4,'1 4:6',15);width(6,4,'I:L',13)
r(7,4,'E7:H28',NumberFormat=rx(r'(?=.*0\.00)(?=.*[$€£₫])'))
r(9,3,'E5:I11',Interior__Pattern=-4142,Borders__LineStyle=-4142)
op(10,3,'style',style='NewTitle');manual(10,'định dạng NewTitle')
live(op(11,3,'table',range='A4:I11',style='TableStyleLight4',headers=True))
r(12,3,'C:C',EntireColumn__Hidden=True);live(tab(13,3,AlternativeText='Canadian Sales'))
r(14,3,'D2',Style='NewTitle');live(tab(15,3,ShowTableStyleRowStripes=False))
center(18,3,'A2:I2')
project('x',10)
csvdata(3,3,'A5','Bt6.csv')
op(5,4,'same',range='J5:O9',**{'from':'C5:H9'});manual(5,'định dạng và công thức đã sao chép')
op(7,4,'same',range='Q11:U16',transpose=True,**{'from':'C5:H9'})
literal(8,4,'F14:F16',[4300,4450,1100]);literal(9,4,'G14:G16',[4150,4300,950])
live(op(13,5,'table',range='D12:E15',headers=True));live(op(13,5,'table',range='J11:O21',headers=True))
live(r(15,5,'J11',Value2='STT'));seq(15,5,'J12:J21');live(spec['x',10,15][-1])
op(17,5,'same',range='E25:E29',**{'from':'D5:D9'})
project('x',11)
op(1,3,'same',range='J5:O9',**{'from':'C5:H9'});manual(1,'định dạng và công thức đã sao chép')
op(2,3,'same',range='J11:N16',transpose=True,**{'from':'C5:H9'})
center(3,3,'C3:H3');r(4,3,'E5',Value2='SỐ LƯỢNG')
csvdata(5,3,'C10','btvnt6.csv')
live(op(8,4,'table',range='C5:I9',style='TableStyleMedium14',headers=True))
seq(11,5,'A2:A26');literal(12,5,'B2:B26',[serial(2015+(m-1)//12,(m-1)%12+1,25) for m in range(2,27)])
literal(14,5,'D2:D26',['A'+str(n) for n in range(1,26)])
project('x',12)
csvdata(1,3,'D21','Q3Data.csv');csvdata(2,3,'D25','Q4Data.txt')
for q in [1,2]:live(spec['x',12,q][0])
live(op(5,3,'same',range='B5:D9',**{'from':'C13:E17'}));manual(5,'định dạng và công thức')
live(op(6,3,'same',range='G5:I9',**{'from':'F13:H17'}));live(r(6,3,'G5:I9',HasFormula=False))
live(op(7,3,'copyFormat',range='F5:I10',source='A5:D10'))
op(8,3,'copyFormula',range='G10:I10',source='B10')
live(op(13,3,'empty',range='A11:I11'))
live(op(13,3,'copyFormat',source='A12:I12',range='A11:I11'))
live(literal(13,3,'A13',['Units Sold per Month']))
for q,col,dest in [(14,'J','I13:I19'),(15,'L','J13:K19')]:
    live(literal(q,3,col+'13:'+col+'19',['Top Sellers','TOTAL',52700,40300,12500,21800,127300]))
    live(op(q,3,'empty',range=dest))
    live(op(q,3,'copyFormat',source='H13:H19' if q==14 else 'I13:I19',range=dest))
live(op(17,3,'same',range='I14:K18',transpose=True,**{'from':'D22:H24'}))
live(r(17,3,'I14:K18',HasFormula=False))
live(op(19,3,'copyFormat',range='I13:N19',source='H13:H19'))
literal(20,3,'I14:N14',['Jul','Aug','Sep','Oct','Nov','Dec'])
op(21,3,'copyFormula',range='I19:N19',source='H19')
csvdata(18,3,'L13','Q4Data.txt');op(18,3,'empty',range='D25:F31')
for criterion in spec[app,i,18]: live(criterion) # Later autofill overwrites the inserted cells.
literal(23,4,'D5:O5',[serial(2007,m,calendar.monthrange(2007,m)[1]) for m in range(1,13)])
days=[];today=Date(2011,1,7)
while len(days)<57:
    if today.weekday()<5:days.append(serial(today.year,today.month,today.day))
    today+=timedelta(days=1)
literal(24,5,'D2:D58',days)
project('x',13)
csvdata(1,4,'A3','MexicanData.csv');live(spec['x',13,1][0])
imported=spec['x',13,1][0]['values'][7:]
live(literal(3,4,'A5:G10',imported))
live(op(3,4,'empty',range='A4:G4'))
live(op(3,4,'copyFormat',range='A4:G4',source='A5:G5'))
literal(4,4,'D5:H10',[value for j,value in enumerate(imported) if j%7>=2])
live(op(4,4,'empty',range='C5:C10'))
r(9,4,'C5',Value2='M001',Font__Italic=True,Font__Underline=2)
literal(10,4,'C5:C10',[f'M{n:03}' for n in range(1,7)])
literal(11,3,'C5:C11',[f'C{2200+2*n}' for n in range(7)])

# PowerPoint. Keep checking the outline after the cover slide shifts all indices.
def pp(q,mode,**kw):return add(q,'2016.ppt',mode=mode,label=tasks[q-1]['title'].rstrip('.'),**kw)
project('p',1)
pp(1,'topic',texts=['Powerpoint','2016'],count=8,exact=True,length=23);manual(1,'họ tên và tổ')
pp(2,'master')
for q,test in [(3,'footer'),(4,'background'),(6,'buttons'),(7,'transition'),(8,'animate')]:pp(q,'all',test=test,count=8)
pp(5,'links',slide=2,labels=['Hình ảnh','Biểu đồ','Chia cột','Chèn bảng','Video','WordArt'],end=True,count=8)
project('p',2)
pp(1,'topic',texts=['Trắc nghiệm','Windows'],count=6,exact=True);manual(1)
pp(2,'times',count=6,times=[5,9,15,41,38,19])
out(3,'*.ppsx')
out(4,'*.pdf');manual(4,'bố cục handout 4 slide trên một trang')
project('p',3)
with zipfile.ZipFile(path('p',3).parent/'Resources/wordOutline.docx') as z:
    headings=[' '.join(''.join(p.itertext()).split()) for p in ET.fromstring(z.read('word/document.xml')).findall('.//{*}p') if p.find('.//{*}pStyle') is not None and list(p.find('.//{*}pStyle').attrib.values())[0]=='Heading1']
assert len(headings)==24
pp(2,'outline',outline=True,count=24,texts=headings)
doc(3,SlideMaster__Shapes__Title__TextFrame2__TextRange__Font__Fill__ForeColor__ObjectThemeColor=8);manual(3,'hiệu ứng Soft Bevel và các bố cục')
pp(7,'layout',outline=True,slides=[1,3,7,13,18,22],layout=2,name='Title and Content')
for q in [8,9,11,12]:pp(q,'media',outline=True,slide=1 if q<11 else 25,media=2 if q<11 else 3,auto=q in [9,12],hide=q==9,left=q==11)
pp(10,'layout',outline=True,slides=[25],layout=34,name='Comparison')
with zipfile.ZipFile(path('p',3).parent/'Resources/wordOutline.docx') as z:
    topics=[' '.join(''.join(p.itertext()).split()) for p in ET.fromstring(z.read('word/document.xml')).findall('.//{*}p')[1:7]]
pp(14,'links',outline=True,count=24,labels=topics,destinations=[2,3,7,13,18,22])
pp(15,'return',outline=True,count=3)
pp(17,'cover',count=26,layout=1,texts=['Bài giảng Powerpoint','Trường ĐH Tôn Đức Thắng','Trung Tâm Tin Học'])
pp(18,'web',host='cait.tdtu.edu.vn',text='Trường ĐH Tôn Đức Thắng')
pp(19,'ink');manual(19,'vị trí các vòng tròn')
out(20,'MyHandout.docx');manual(20,'bố cục Blank lines below slides')
out(21,'MyPDF.pdf')['folder']='student'

# Excel charts, layout, page setup and mixed review projects.
def shape(q,s,kind=13,**kw):return op(q,s,'object',kind=kind,**kw)
def plot(q,s,**kw):return op(q,s,'chart',**kw)
def spark(q,s,rg,source,style):return op(q,s,'sparks',style=style,range=rg,**{'from':source})
def cf(q,s,rg,kind,**kw):return op(q,s,'conditional',range=rg,kind=kind,**kw)
def total(q,s,rg,fn):return op(q,s,'subtotal',range=rg,function=fn)
project('x',26)
plot(1,3,style=51);manual(1)
plot(2,3,style=51,plot=1)
plot(5,4,style=51,title='THÀNH TIỀN');manual(5)
live(plot(6,4,series='SL'))
shape(7,4,3,range='K1:O10');op(9,4,'chartSheet',name='Bieu do Line')
plot(10,4,title='THÀNH TIỀN',legend=-4160)
for q in [11,12,13,14]:
    s=7 if q==14 else 4
    c=shape(q,s,3,title='BÁO CÁO VỀ SỐ LƯỢNG') if q==13 else plot(q,s,style=5,**({11:dict(design=3),12:dict(title='BÁO CÁO THÁNG 10')}.get(q,{})))
    if q<14:live(c)
spark(18,5,'K4','C9:H9',2)
shape(23,7);manual(23,'ảnh ClipArt')
shape(24,7,title='Hình ClipArt',alt='Công việc')
shape(25,7,24);manual(25)
shape(26,7,24,min=2);manual(26)
shape(27,4,1);manual(27)
shape(28,7,range='A25');shape(29,7,range='A25',width=2.7,height=3)
project('x',27)
plot(1,3,style=51);plot(2,3,title='BÁO CÁO DOANH THU')
op(3,3,'chartSheet',name='CAIT');plot(3,3,style=51)
plot(5,4,series='Tháng 2');shape(6,4,3,title='Báo cáo quý 1')
shape(7,4,3,range='G3:N15');plot(10,5,title='Báo cáo Quý 1')
plot(11,5,plot=1);plot(12,5,design=3)
shape(13,5,range='A2',height=.53)
spark(15,6,'C33:F33','C5:F32',1);manual(15,'kiểu và điểm đánh dấu')
spark(16,6,'I5:I8','C5:F8',2);manual(16,'kiểu và điểm âm')
project('x',28)
plot(1,3,style=-4102);manual(1)
plot(2,4,style=5);manual(2)
plot(3,4,index=1,x='Items',y='Sales');manual(3,'cỡ chữ')
plot(4,4,index=1,legend=-4152);plot(5,4,index=1,style=54)
plot(6,4,index=1,design=11,title='Speciality');plot(7,4,index=1,units=-3)
plot(8,4,index=1,range='F6:F9',series='TOTAL');manual(8,'màu cột TOTAL')
plot(13,4,index=2,max=10000,step=2000)
shape(16,6,width=5,height=3);manual(16,'căn chỉnh hình')
shape(18,6,title='Chart1',alt='3D-Pie Chart');shape(19,6,24);manual(19)
project('x',29)
live(plot(1,3,style=54,range='B6:B23'))
live(plot(2,3,plot=1))
live(plot(3,3,design=10,legend=-4131))
live(plot(4,3,range='C6:C23'))
op(8,3,'chartSheet',name='Chart')
spark(9,4,'P4:P34','C4:O34',1);spark(10,4,'C35:O35','C4:O34',2)
shape(11,3,range='A1:C2',title='Company Logo')
shape(12,5,1,width=2.5,height=.6);manual(12)
shape(13,5,24);manual(13)
def page(q,s,**props):return sh(q,s,**{'PageSetup__'+k:v for k,v in props.items()})
def margins(t,l,h=None):
    v=dict(TopMargin=near(t*72),BottomMargin=near(t*72),LeftMargin=near(l*72),RightMargin=near(l*72))
    if h:v.update(HeaderMargin=near(h*72),FooterMargin=near(h*72))
    return v
narrow=margins(.75,.25)
fit=dict(Zoom=False,FitToPagesTall=1,FitToPagesWide=1)
numbers=dict(CenterFooter=rx('&P.*&N'))
def headers(q,s):page(q,s,DifferentFirstPageHeaderFooter=True,LeftHeader=rx('&D'),CenterHeader=rx('&F'),RightHeader=rx('&P'),LeftFooter=rx('&A'))
def spacing(q,s):page(q,s,HeaderMargin=near(28.8),FooterMargin=near(36))
def privacy(q):doc(q,RemovePersonalInformation=True)
project('x',34)
live(page(1,3,PrintTitleRows='$4:$4'));live(page(2,3,PrintTitleColumns='$A:$B'))
live(page(3,3,PrintTitleRows='$4:$4',PrintTitleColumns='$A:$B'))
page(4,3,PrintArea='$A$4:$E$10',PrintGridlines=True,PrintHeadings=True)
live(op(5,3,'break',row=22));manual(5,'chế độ xem và đặt lại ngắt trang')
page(6,3,Orientation=1,**narrow)
for q,s in [(8,4),(11,5)]:page(q,s,PrintArea='$A$2:$M$52')
page(9,4,Orientation=2,PaperSize=9,**fit);page(12,5,Zoom=55)
headers(14,6);spacing(15,6)
live(page(17,7,LeftHeader='',CenterHeader='',RightHeader='',LeftFooter='',RightFooter='',CenterFooter=''))
page(18,7,LeftHeader=rx('.+'),CenterHeader=rx('&P'),RightHeader=rx('&D'))
page(19,7,RightFooter=rx('&F'));page(20,7,Orientation=2,**margins(1.25,1.5,.7));page(21,7,**fit)
tab(24,3,AlternativeText='Phiếu giao nhận');shape(25,3,3,title='Thống kê theo sản phẩm')
privacy(26);title(27,'Bài tập tại lớp tuần 12')
project('x',35)
page(1,3,PrintTitleRows='$4:$4');page(2,3,PrintArea='$A$2:$G$20',PrintGridlines=True)
live(op(3,3,'break',row=21));manual(3,'chế độ xem')
page(5,3,PaperSize=1,Orientation=1,**narrow)
headers(7,4);spacing(8,4);privacy(10);title(11,rx(r'\d{5,}'))
tab(12,5,AlternativeText='Bảng doanh thu');shape(13,5,3,title='Biểu đồ doanh thu')
project('x',36)
for q,name in [(1,'JanFeb1'),(2,'JanFeb2'),(7,'JanFeb3'),(12,'Score Report 1')]:
    out(q,name+'.pdf');manual(q,'thiết lập trang in và định dạng tệp')
page(3,5,PaperSize=11,Orientation=1,**margins(.9,.3,.4))
page(4,5,**numbers);page(5,5,PrintTitleColumns='$A:$B');page(6,5,PrintGridlines=True,Zoom=False);manual(6,'số trang')
page(8,6,PrintTitleRows='$1:$4');page(9,6,Orientation=2,PaperSize=9,Zoom=False,FitToPagesWide=1)
for cell in ['A26','A51']:op(10,6,'break',row=int(cell[1:]))
page(11,6,LeftHeader=rx('.+'),CenterHeader=rx('&D'),RightHeader=rx('&P.*/.*&N'))
page(13,7,PrintArea='$F$1:$O$3,$A$4:$O$5');page(14,7,**fit);manual(14,'xóa vùng theo yêu cầu')
privacy(16);title(18,'Week 12 In Class')
project('x',37)
page(1,1,CenterHeader=rx('&F'),**margins(.6,.25,.2),**fit,**numbers)
page(2,3,Orientation=2,PaperSize=9,PrintTitleRows='$9:$9',Zoom=False,**narrow,**numbers);manual(2,'in 2 trang')
page(3,4,PrintArea='$A$1:$E$32',PrintGridlines=True,PrintHeadings=True,**margins(1,1),**numbers)
out(4,'HomeWork_W12.pdf');manual(4,'bố cục in')
privacy(6);doc(7,**{'BuiltInDocumentProperties[Content status]__Value':'Done'})
project('x',38)
width(1,3,'H:I',15);height(2,3,'3:3',25)
r(3,3,'A65:A67',EntireRow__Hidden=True)
live(cf(4,3,'I4:I64',12,above=0,fill=13561798,font=24832))
op(5,'Total Sales Report','exists');sh(6,2,Visible=-1)
total(8,3,'I4:I150',9);manual(8,'nhóm LOCATION')
live(op(9,4,'table',range='A4:I87',style='TableStyleLight17',headers=True))
center(10,4,'A2:I2')
r(11,4,'I5:I87',NumberFormat=rx(r'^[#,0]+$'))
sh(13,'Sales Report',Tab__Color=65535)
csvdata(14,5,'A23','bt13.csv');live(spec[app,i,14][0])
r(15,5,'J4',Value2='Email')
r(17,5,'B2',Value2='URL',**{'Hyperlinks[1]__Address':rx(r'^https?://www\.coffeebean\.com\.vn/?$')})
sh(18,5,Index=1)
live(op(21,6,'table',range='A5:M25',headers=True));tab(22,6,ShowTotals=True)
project('x',39)
sh(1,2,ListObjects__Count=0)
for q in [2,3]:spec[app,i,q][0].update(header='Value',headerRow=4)
literal(6,2,'G4:H4',['Discount','Value']);page(7,2,PrintTitleRows='$4:$4')
plot(8,3,style=60,title='Targets by Region');manual(8,'dữ liệu loại Region3')
op(9,3,'chartSheet',name='Invoice Report')
page(11,3,**numbers);tab(12,3,AlternativeText='Targets',Summary='Regions')
plot(13,5,range='C3:C7');shape(14,5,3,range='G2:N17')
plot(15,5,series='Ad',plot=1);privacy(17)
plot(18,6,style=-4102,range='C2:C13');manual(18,'vị trí biểu đồ')
plot(19,6,style=4,design=3);manual(19,'màu Monochromatic 2')
plot(20,6,style=4,range='C2:C13')
spark(21,6,'C14','C2:C13',2);page(22,6,**narrow)
project('x',40)
live(r(1,2,'A2:A6',WrapText=True));manual(1,'hiển thị đúng hai dòng')
literal(2,2,'A1:C1',['No.','Title','Title2'])
csvdata(6,2,'B7','MOAC.txt');seq(7,2,'A2:A6')
r(8,3,'C3',Value2='FullName')
live(doc(10,**{'Windows[1]__FreezePanes':True,'Windows[1]__SplitRow':3}));shape(11,3,range='D1')
r(13,3,'A15',Hyperlinks__Count=0)
live(op(14,4,'table',style='TableStyleMedium3'));live(tab(15,4,ShowTableStyleRowStripes=True))
r(16,4,'B4:B8',NumberFormat=rx(r'\.000(?!0)'));sh(18,4,ListObjects__Count=0)
plot(19,4,range='B9:C9')
for row in range(5,10):
    merge(20,5,f'J{row}:K{row}');r(20,5,f'J{row}',HorizontalAlignment=-4131)
plot(21,5,x='Category',y='Sales')
plot(24,5,plot=1)
sh(25,6,ListObjects__Count=0)
for q,fn in [(26,4),(27,5),(28,1)]:
    live(total(q,6,'K7:K150',fn));shape(q,7,min=q-25);manual(q,'nhóm và hình chụp kết quả')

# Full names may be produced with Flash Fill; unlike formulas, case is material.
for q in [4,9]:
    c=spec['x',24,q][0];del c['formula'],c['pattern']
    c['caseSensitive']=True
# Word
def wd(q,mode,**kw):return add(q,'2016.word',mode=mode,label=tasks[q-1]['title'].rstrip('.'),**kw)
def wr(q,key,**props):return prop(q,dict(kind='word.range',text=key),**props)
def pic(q,**kw):return wd(q,'picture',**kw)
def body(q,*texts,exclude=None):return wd(q,'content',texts=list(texts),exclude=exclude or [])
def sec(q,num=1,**props):return doc(q,**{f'Sections[{num}]__PageSetup__'+k:v for k,v in props.items()})
def wtable(q,num=1,**props):return prop(q,dict(kind='word.table'),**props)
def field(q,code,n=1):return wd(q,'field',code=code,n=n)
def positioning(q,t,b,l,r,num=1):
    return sec(q,num,TopMargin=near(t*72),BottomMargin=near(b*72),LeftMargin=near(l*72),RightMargin=near(r*72))
def wc(q,**props):return live(doc(q,**{'Application__'+k:v for k,v in props.items()}))
def paragraphs(filename):
    with zipfile.ZipFile(filename) as z:
        return [' '.join(''.join(t.text or '' for t in p.findall('.//{*}t')).split()) for p in ET.fromstring(z.read('word/document.xml')).findall('.//{*}p')]
for n in range(1,64):
    project('w',n)
    for q,t in enumerate(tasks,1):
        line=t['text'].split('\n')[-1]
        dest=re.match(r'(?:[a-z]\. )?Lưu văn bản với tên ([\w.-]+\.(?:docx|pdf|xps))',line)
        if dest:out(q,dest[1])
        if 'ký tự đánh dấu đoạn' in line:live(doc(q,ActiveWindow__View__ShowParagraphs=True))
        if line.startswith('Kiểm tra văn bản và xóa các thông tin'):doc(q,RemovePersonalInformation=True)
        if 'sao cho tương thích với các phiên bản cũ' in line:out(q,line.split('với tên ')[1].split()[0]+'.doc')
        if 'Thêm thuộc tính tiêu đề (Title)' in line:title(q,line.split('“')[1].split('”')[0])
        if (n,q) in ((3,13),(5,13)):live(wd(q,'folder'))
        if 'Tách văn bản thành 2 phần' in line:live(doc(q,ActiveWindow__Split=True))
        if 'Mở một cửa sổ mới' in line or 'Mở thêm một cửa sổ' in line or 'Mở văn bản hiện tại trong một cửa sổ' in line:live(doc(q,Windows__Count=atleast(2)))
    if n in [2,3,4,5]:
        wc({2:10,3:12,4:8,5:12}[n],Options__SaveInterval={2:10,3:1,4:3,5:1}[n])
        if n==2:manual(10,'tần suất 10 phút có thể đã được đặt sẵn')
        if n==4:manual(8,'thư mục sao lưu')
    if n in [2,3,4]:
        src={2:'Introduction.docx',3:'History.docx',4:'Gioithieu.docx'}[n]
        lines=[p for p in paragraphs(path('w',n).parent/'Resources'/src) if len(p)>16]
        if lines:
            q=3 if n==2 else 4
            body(q,*lines);manual(q,'vị trí chèn và ký tự đặc biệt theo đề')
    if n in [2,3]:doc(4 if n==2 else 5,Content__Text=rx(r'^\s*©?\s*iPhone\s*™'))
    if n in [6,11,12,16]:
        q=2 if n==12 else 1
        wr(q,'Du lịch Đà Lạt',**{'Paragraphs[1]__OutlineLevel':1})
        for key in ['Combo 3','HOẶC nâng cấp','Điều kiện sử dụng','Hướng dẫn cách đặt khuyến mãi này']:
            wr(q,key,**{'Paragraphs[1]__OutlineLevel':2})
    if n in [7,10]:
        wd(1,'section',text='Thông tin thêm');sec(2,1 if n==7 else 2,Orientation=1)
        positioning(3,.5,.5,.5,.5)
        if n==7:doc(4,PageSetup__PaperSize=7)
        else:sec(4,PaperSize=7)
        wd(5,'columns',n=2);manual(5,'vị trí ngắt và kích thước cột')
    if n in [6,7,10]:
        wd({6:7,7:11,10:9}[n],'watermark',text='Du Lịch' if n==10 else 'Xách balo lên và đi',size=54)
        manual({6:7,7:11,10:9}[n],'góc xoay và định dạng chữ')
    if n in [11,12]:
        wr(6 if n==11 else 7,'HƯỚNG DẪN CÁCH ĐẶT KHUYẾN MÃI NÀY',Font__Spacing=8 if n==11 else dict(max=-.01))
        wr(7 if n==11 else 8,'Du lịch Đà Lạt',Font__Spacing=8 if n==11 else 16.5)
    if n in [16,18]:
        wr(6 if n==16 else 3,'Bên cạnh đó',ParagraphFormat__KeepTogether=True)
        wr(7 if n==16 else 4,'Lưu trú tại khách sạn',ParagraphFormat__KeepWithNext=True)
    if n in [35,37]:
        pad=.07 if n==35 else .08
        wtable(2 if n==35 else 7,TopPadding=near(2.88,.15),BottomPadding=near(2.88,.15),LeftPadding=near(72*pad,.15),RightPadding=near(72*pad,.15))
        wtable(4 if n==35 else 8,**{'Rows[1]__HeadingFormat':True})
    if n in [52,55]:
        live(wd(1,'category',name='Hình' if n==52 else 'Hình minh họa'))
        field(2,'SEQ',3);manual(2,'nội dung từng chú thích')
        doc(3,TablesOfFigures__Count=atleast());manual(3,'bố cục và vị trí danh mục')
    if n in [56,62]:
        shift=3 if n==56 else 0
        doc(1+shift,ShowSpellingErrors=False);doc(2+shift,ShowGrammaticalErrors=False)
        for q,key in [(3,'CorrectInitialCaps'),(4,'CorrectSentenceCaps'),(5,'CorrectDays'),(7,'ReplaceText')]:
            wc(q+shift,**{'AutoCorrect__'+key:False})
        live(wd(8+shift,'entry',name='progrm',value='program'))
project('w',1)
for q,font,size,file in [(1,'VNI-Script',32,'Baitho.docx'),(2,'.VNTime',18,'ThoThuphap.docx')]:
    out(q,file);doc(q,**{f'Paragraphs[{1 if q==1 else 5}]__Range__Font__Size':size,f'Paragraphs[{1 if q==1 else 5}]__Range__Font__Name':font})
    manual(q,'nội dung bài thơ trong bảng mã cũ')
project('w',2)
doc(5,Content__Text=rx(r'^\s*©\s*iPhone'))
project('w',5)
doc(5,Content__Text=rx('Một số hình ảnh về trường\\s*©'))
project('w',6)
live(positioning(2,1,1,2,2));sec(2,Orientation=1,PaperSize=7)
positioning(3,.5,.5,.5,.5);sec(3,Orientation=1);wd(4,'columns',n=2);manual(4)
project('w',9)
sec(1,Orientation=1);positioning(2,1,1,.5,.5);sec(3,PaperSize=7)
doc(4,Content__Text=rx(r'\x0e\s*Ngài Vítězslav Grepl'));wd(5,'section',text='BẠN MUỐN TỰ TẠO CƠ HỘI CHO MÌNH?')
doc(6,Sections__Count=atleast(2),**{'Sections__Last__PageSetup__Orientation':0})
project('w',11)
wd(5,'highlight',text='Đặt online TẠI ĐÂY',color=11)
wtable(10,Range__Text=rx('(?s)^(?!.*3N2Đ).*3 ngày 2 đêm'))
live(doc(11,ActiveWindow__View__Zoom__PageFit=1))
project('w',12)
for key in ['Du lịch Đà Lạt','Thông tin thêm']:wr(4,key,Font__Size=36)
manual(4,'hiệu ứng chữ')
wr(5,'mệnh danh',**{'Paragraphs[1]__DropCap__Position':1})
wd(6,'highlight',text='giá hấp dẫn chỉ 1.599.000 đồng/khách')
body(9,'3 ngày 2 đêm',exclude=['3N2Đ'])
live(doc(10,ActiveWindow__View__Zoom__PageColumns=atleast(2),ActiveWindow__View__Zoom__PageFit=3))
project('w',14)
live(doc(15,ActiveWindow__DocumentMap=True))
live(wd(18,'highlight',text='kinh doanh'));live(body(19,'buôn bán',exclude=['kinh doanh']))
body(20,'kinh doanh','buôn bán');manual(20,'phạm vi đoạn Drop Cap')
project('w',16)
wr(5,'Với mức giá',ParagraphFormat__LineSpacingRule=1)
wr(8,'Với mức giá',ParagraphFormat__LeftIndent=36,ParagraphFormat__RightIndent=36,ParagraphFormat__FirstLineIndent=36)
live(wr(11,'Combo bao gồm',ListFormat__ListType=2));manual(11,'toàn bộ phạm vi')
wr(12,'Vé máy bay khứ hồi',ListFormat__ListType=3);manual(12,'kiểu đánh số và phạm vi')
project('w',18)
doc(1,Content__ParagraphFormat__SpaceAfter=12)
doc(2,Content__ParagraphFormat__LineSpacingRule=5,Content__ParagraphFormat__LineSpacing=near(14.4,.1))
wr(3,'Lưu trú tại khách sạn',ParagraphFormat__KeepTogether=True)
for j in [2,3]:
    doc(5,**{f'Paragraphs[{j}]__Format__'+k:v for k,v in [('LeftIndent',72),('RightIndent',72),('FirstLineIndent',36)]})
for q,key,typ in [(8,'Combo bao gồm',2),(9,'Vé máy bay khứ hồi',3)]:
    wr(q,key,ListFormat__ListType=typ);manual(q,'kiểu và phạm vi danh sách')
for n,q,kind,count in [(22,1,None,2),(22,7,1,1),(22,9,1,2),(23,1,None,1),(23,2,1,3),(27,3,17,2),(28,2,15,1),(29,4,15,1),(29,7,15,2),(29,8,None,1),(29,9,17,2),(30,1,None,1),(30,2,17,1),(30,3,17,2),(31,6,17,1),(33,4,24,1),(34,4,24,1),(52,4,None,4),(58,6,None,4),(61,3,None,1),(61,5,24,1)]:
    project('w',n);live(pic(q,kind=kind,n=count));manual(q)
for n,q,num in [(22,10,2),(23,3,3),(27,6,2),(28,3,2)]:
    project('w',n);pic(q,kind=6,group=num)
    if n>23:manual(q,'đủ các hình theo mẫu')
project('w',25)
pic(1,width=4);manual(1,'tỉ lệ ảnh')
pic(2,title='Mê cung tình yêu',alt='Mê cung tình yêu ở Thung lũng tình yêu – Đà Lạt')
pic(3,wrap=2);pic(6,angle=350)
project('w',27)
for q in [1,2]:live(pic(q,alt=tasks[q-1]['text'].split('Description): ')[-1]));manual(q)
project('w',29)
pic(5,kind=15,wrap=4)
project('w',31)
live(pic(1,kind=15,wrap=1));pic(5,kind=15,wrap=0)
pic(7,kind=17,width=2.4);manual(7,'chiều cao')
project('w',35)
doc(5,Tables__Count=atleast(2));manual(5)
doc(7,Tables__Count=atleast(3));manual(7,'vị trí tách bảng')
doc(9,Bookmarks__Count=atleast(9));manual(9,'vị trí 9 dấu trang')
doc(10,Hyperlinks__Count=atleast(9));manual(10,'đích của liên kết')
wd(11,'link',text='2 bánh',url='https://giaxe.2banh.vn');manual(11,'gợi ý khi rê chuột')
project('w',37)
wtable(1,Style__NameLocal=rx('Grid Table 5 Dark.*Accent 5'))
body(4,'Bảo hành');manual(4,'vị trí cột')
wr(6,'12 tháng',ParagraphFormat__Alignment=1)
wtable(9,Rows__Alignment=1)
wtable(10,Title='Bảng giá iPhone',Descr='Bảng giá iPhone chính hãng - Cập nhật 4/2018')
wd(11,'mark',name='iphonex',text='iPhone X')
wd(13,'link',bookmark='iphonex',text='iPhone thế hệ mới nhất – iPhone X');manual(13,'gợi ý khi rê chuột')
wd(14,'link',url='https://www.apple.com/iphone');manual(14,'liên kết trên hình')
project('w',38)
wtable(1,Style__NameLocal=rx('Grid Table 4.*Accent 3'))
live(doc(6,Tables__Count=atleast(3)));manual(6,'nội dung bảng')
doc(11,Bookmarks__Count=atleast(3));manual(11,'tên dấu trang')
project('w',40)
wd(4,'section',text='Giờ Trái Đất qua các năm')
doc(8,PageSetup__HeaderDistance=near(43.2,.2));doc(9,PageSetup__FooterDistance=near(14.4,.2))
project('w',42)
pic(3,wrap=1)
doc(8,Sections__Count=atleast(3),**{'Sections[3]__Footers[1]__PageNumbers__StartingNumber':6});manual(8,'số trang các phần trước')
for n,q,num in [(46,1,2),(47,2,1),(48,2,3),(49,2,1),(51,8,1)]:
    project('w',n);live(doc(q,Footnotes__Count=atleast(num)));manual(q,'vị trí và nội dung chú thích')
for n,q,num in [(46,2,1),(46,3,4),(48,5,4),(49,3,1),(51,10,1)]:
    project('w',n);doc(q,Endnotes__Count=atleast(num));manual(q,'vị trí và nội dung chú thích')
for n,q in [(46,6),(47,1),(48,6),(49,5),(51,11),(56,2)]:
    project('w',n);doc(q,TablesOfContents__Count=atleast());manual(q,'kiểu và vị trí mục lục')
for n,q in [(46,9),(47,4),(48,9),(49,9),(51,14)]:
    project('w',n);field(q,'CITATION');manual(q,'nguồn và vị trí trích dẫn')
for n,q in [(46,10),(47,3),(48,10),(49,11),(51,16)]:
    project('w',n);field(q,'BIBLIOGRAPHY');manual(q,'kiểu và vị trí danh mục')
for n,q in [(49,8),(51,13)]:
    project('w',n);doc(q,Bibliography__Sources__Count=atleast(2));manual(q,'tác giả và năm')
project('w',52)
field(5,'SEQ',4);manual(5)
project('w',53)
doc(1,ShowSpellingErrors=False,ShowGrammaticalErrors=False)
wc(2,AutoCorrect__CorrectSentenceCaps=False)
live(wd(3,'entry',name='HCMC',value='Ho Chi Minh City'))
wc(5,AutoCorrect__ReplaceText=False)
project('w',56)
doc(1,Content__Text=rx(r'\x0c\s*Open Letter'))

project('w',58)
for q in [2,3,4]:field(q,'SEQ',q-1);manual(q,'tên và vị trí chú thích')
doc(5,TablesOfFigures__Count=atleast());manual(5,'bố cục danh mục')

# Snapshot source rows from the shipped books. Keep cell types and duplicates.
from functools import lru_cache
@lru_cache(None)
def source(n,s):
    with zipfile.ZipFile(path('x',n).parent/read('x',n)['template']) as z:
        strings=[''.join(t.text or '' for t in p.findall('.//{*}t')) for p in ET.fromstring(z.read('xl/sharedStrings.xml')).findall('{*}si')]
        formats=ET.fromstring(z.read('xl/styles.xml')).find('{*}cellXfs')
        result=collections.defaultdict(dict)
        for c in ET.fromstring(z.read(f'xl/worksheets/sheet{s}.xml')).findall('.//{*}c'):
            v=c.findtext('{*}v')
            if not v:continue
            col,row=re.fullmatch(r'([A-Z]+)(\d+)',c.get('r')).groups()
            if c.get('t')=='s':v=strings[int(v)]
            elif c.get('t') in [None,'n']:v=float(v)
            result[int(row)][col]=v
            result[int(row)]['color'+col]=int(formats[int(c.get('s','0'))].get('fillId','0'))
        return result
def rows(s,lo,hi):return [source(i,s)[j] for j in range(lo,hi+1)]
def records(q,s,rs,cols,addr=None,**kw):
    assert rs,(i,q)
    return op(q,s,'records',range=addr,records=[[row.get(c) for c in cols] for row in rs],**kw)
def top(rs,col,num):
    threshold=sorted([r[col] for r in rs],reverse=True)[num-1]
    return [r for r in rs if r[col]>=threshold]
for n,q,s,lo,hi,cols,key in [(6,21,4,6,11,'ABCDEF','A'),(6,43,7,7,11,'ABCDEFGHI',None),(7,16,4,13,21,'BCDEFGHIJ',None),(8,13,5,2,63,'ABCDEFGHI','A'),(8,17,6,5,42,'ABCDEFGHIJK','A'),(9,16,5,5,10,'ABCDEFGHI','C'),(38,12,4,5,87,'ABCDEFGHI','D')]:
    project('x',n)
    rs=rows(s,lo,hi)
    unique={}
    for row in rs:unique.setdefault(row[key] if key else tuple(row.get(k) for k in cols),row)
    if len(unique)<len(rs):
        live(records(q,s,list(unique.values()),cols,f'{cols[0]}{lo}:{cols[-1]}{lo+len(unique)-1}'))
        live(op(q,s,'empty',range=f'{cols[0]}{lo+len(unique)}:{cols[-1]}{hi}'))
for n,offset in [(2,19),(4,16)]:
    project('x',n)
    for j,k in enumerate(['DisplayFormulaAutoComplete','DisplayFunctionToolTips','MoveAfterReturn']):live(doc(offset+j,**{'Application__'+k:False}))
project('x',3)
live(op(5,1,'tabs'))
project('x',5)
op(1,1,'allVisible')
for s in ['Bao Cao Quy','Phan Tich Bao Cao']:sh(7,s,UsedRange__Font__Name='Arial',UsedRange__Font__Size=13,UsedRange__Font__Color=255)
project('x',7)
sh(18,4,ListObjects__Count=0);manual(18,'giữ định dạng của bảng')
project('x',9)
sh(17,5,ListObjects__Count=0);manual(17,'giữ định dạng của bảng')
project('x',14)
table(9,5,'G3:H10','TableStyleLight7')
project('x',16)
fx(5,8,'D7',r'^=(?:\(D6-C6\)/C6|D6/C6-1)$')
fx(6,8,'B10',r'^=YEAR\((?:TODAY|NOW)\(\)\)$')
project('x',17)
calc(2,3,'G6:G7',[[6],[19/3]]);manual(2,'trọng số nếu có trong đề gốc')
for n,q,s in [(15,18,'2016'),(22,13,'bai 2'),(23,14,'bai 2')]:
    project('x',n)
    live(doc(q,ActiveSheet__Name=s,**{'Windows[1]__DisplayFormulas':True}))
project('x',30)
rs=rows(3,6,11)
for q,filtered in enumerate([[r for r in rs if r['B'] in ('Korea','Pháp')],[r for r in rs if r['B']!='Việt Nam' and r['D'] in [serial(2006,9,11),serial(2006,9,12)]],[r for r in rs if r['colorE']],[r for r in rs if not r['colorE']]],1):
    records(q,7,filtered,'ABCDEFG',isolated=True,keys=[r['A'] for r in rs])
records(5,7,rs,'ABCDEFG',sort=[2,-7])
records(11,7,rs,'ABCDEFG',sort=[2],order=['Việt Nam','Mỹ','Pháp','Korea'])
cf(6,3,'G6:G11',1,operator=5,value=200,fill=65535)
cf(7,3,'F6:F11',6,icon=1);cf(8,3,'G6:G11',4,bar=1);manual(8,'màu xanh lá')
rs=rows(4,6,35)
for q,filtered in enumerate([top(rs,'M',2),[r for r in rs if r['J']<=20 and r['K']>=3000],[r for r in rs if 'ô' in r['D'].lower()],[r for r in rs if r['H'].startswith('T') and r['J']>30]],13):
    records(q,8,filtered,'ABCDEFGHIJKLM',isolated=True,keys=[r['A'] for r in rs])
cf(17,4,'J6:J35',1,operator=1,value=30,value2=40)
records(18,7,rs,'ABCDEFGHIJKLM',sort=[4,-8])
cf(20,4,'M6:M35',6,icon=1);cf(21,4,'M6:M35',4,bar=0);manual(21,'màu xanh lá')
cf(22,4,'M6:M35',12,above=0,fill=16711680)
cf(24,5,'C5:H32',12,above=1)
calc(25,5,'K5',[[sum(r[c] for r in rows(5,5,32) for c in 'CDEFGH')]])
cf(26,5,'K5',1,operator=7,value=20000)
for q,fn in [(28,9),(29,1)]:
    live(total(q,6,'M6:M100',fn));shape(q,8,min=q-27);manual(q,'nhóm và hình chụp kết quả')
project('x',31)
rs=rows(3,4,68)
for q,filtered in enumerate([[r for r in rs if r['F'] in ('Bình Dương','Đồng Nai') and r['Q']<17],[r for r in rs if r['N']<=20 and r['O']>=20],top(rs,'P',4),[r for r in rs if r['colorL']]],1):
    records(q,5,filtered,'ABCDEFGHIJKLMNOPQRSTU',isolated=True,keys=[r['A'] for r in rs])
cf(5,3,'L4:L68',1,operator=5,value=20)
records(6,3,rs,'ABCDEFGHIJKLMNOPQRSTU','A4:U68',sort=[6,-16])
cf(7,3,'Q4:Q68',1,operator=5,value=15,font=255);cf(7,3,'Q4:Q68',1,operator=6,value=15,fill=65535)
cf(8,3,'P4:P68',4,bar=1);manual(8,'màu xanh lá')
pos=[r['N'] for r in rs if r['N']>0]
calc(9,3,'N69',[[sum(pos)/len(pos)]])
cf(11,4,'C5:H32',12,above=1)
calc(12,4,'K5',[[sum(r[c] for r in rows(4,5,32) for c in 'CDEFGH')/168]])
cf(13,4,'K5',1,operator=5,value=50)
project('x',32)
rs=rows(3,2,34)
for q,addr,by in [(1,'A2:D34',[3]),(2,'F2:I34',[-4]),(3,'K2:N34',[3,-4])]:
    records(q,9,rs,'ABCD',addr,sort=by,order=['Chi','Hanh'] if q==1 else [])
    manual(q,'độ rộng cột và tiêu đề')
for q,city,key in [(4,'Ottawa',4),(5,'Gilbert',-4)]:
    live(records(q,q,rows(q,2,127),'ABCDEF','A2:F127',sort=[5,3,key],order=['Toronto',city]))
rs=rows(7,7,78)
for q,(start,filtered) in enumerate([(2,[r for r in rs if r['K']<750]),(20,[r for r in rs if 700<=r['K']<750]),(29,top(rs,'K',3)),(35,[r for r in rs if 'H' not in str(r['B'])]),(42,[r for r in rs if str(r['B']).startswith('4') and r['K']>=750]),(47,[r for r in rs if str(r['B'])[1:3]=='16' and r['K']>=750]),(51,[r for r in rs if r['F']<serial(1998,10,1)]),(58,[r for r in rs if r['colorK']])],6):
    records(q,8,filtered,'ABCDEFGHIJK',f'A{start+1}:K{start+len(filtered)}')
    literal(q,8,f'A{start}:K{start}',[source(i,7)[6][c] for c in 'ABCDEFGHIJK'])
for q,s,fn in [(14,4,1),(15,5,9)]:
    total(q,s,'F2:F200',fn);manual(q,'nhóm điểm giao hàng')
cf(18,7,'K7:K78',12,above=0,fill=13561798,font=24832)
cf(19,7,'D7:D78',8,fill=65535)
cf(20,7,'K7:K78',1,operator=7,value=750)
cf(21,3,'D2:D34',6,icon=5);cf(21,3,'A2:D34',2,fill=65535);manual(21,'điều kiện dưới 6 điểm')
calc(22,7,'B2:B4',[[sum(r['K']==1000 for r in rs)],[sum(r['K']>=700 for r in rs)],[sum(r['K']<700 for r in rs)]])
project('x',33)
for q in range(1,5):
    rs=rows(4+q,10,59)
    filtered=[[r for r in rs if r['D'].startswith('L')],[r for r in rs if r['H']<2000 and r['J']>=14],[r for r in rs if r['E']=='Road' and r['H']>2000],top(rs,'I',5)][q-1]
    records(q,4+q,filtered,'I','I10:I59',filtered=True)
for q,by,order in [(5,[3],['Educational Fun, Ltd','Lucky Atlantic Imports']),(6,[3,-8],[]),(7,[6,-10],['Wooden Toys','Soft Toys']),(8,[3,-5,10],[])]:
    records(q,4+q,rows(4+q,10,59),'BCDEFGHIJK','B10:K59',sort=[key-1 if key>0 else key+1 for key in by],order=order)
total(9,4,'C2:C120',9);manual(9,'nhóm mặt hàng')
cf(10,3,'I3',1,operator=7,value=100000)
cf(11,3,'I10:I59',1,operator=1,value=10000,value2=20000,fill=13561798,font=24832)
cf(12,3,'J10:J59',4,bar=0);manual(12,'màu xanh lá')
project('x',36)
passed=sum(r['R']>=600 for r in rows(6,5,68))
calc(19,6,'D72:D73',[[passed],[64-passed]])
project('x',39)
block(10,3,'A10:C13',[[r.get(c) for c in 'ABC'] for r in rows(4,1,4)])
project('x',40)
titles=[r['A'].replace('ms','Microsoft') for r in rows(2,2,6)]
literal(3,2,'B2:B6',titles).update(caseSensitive=True)
for q,addr,strings in [(4,'C2',titles[:1]),(5,'C3:C6',titles[1:])]:
    literal(q,2,addr,[s.title() for s in strings]).update(caseSensitive=True,formula=True,pattern=r'PROPER\(')
r(13,3,'A15',Value2=source(40,3)[15]['A'])

# Only a student save recorded before SaveProject can satisfy these steps.
import hashlib
for n in range(1,41):
    project('x',n)
    for q,t in enumerate(tasks,1):
        if re.fullmatch(r'Lưu tập tin(?: sau khi tính cột Thành tiền)?\.?',t['text'].split('\n')[-1]) and (app,i,q) not in spec:
            live(op(q,1,'saved',original=hashlib.sha256((path(app,i).parent/d['template']).read_bytes()).hexdigest()))

# Word stores drawing effects, theme settings and page borders in its XML.
def xml(q,expr):
    return add(q,'word.xml',query='boolean('+expr+')',message='Kiểm tra lại '+tasks[q-1]['title'].rstrip('.')+'.')
def hasheader(q):xml(q,'//w:hdr[.//w:t or .//w:drawing or .//w:instrText]')
def hasfooter(q):xml(q,'//w:ftr[.//w:t or .//w:drawing or .//w:instrText]')
def drop(q):xml(q,'//w:framePr[@w:dropCap="drop"]')
def namedfile(q,name):
    c=out(q,name);p=path(app,i).parent/'Resources'/name
    if p.exists():c['original']=hashlib.sha256(p.read_bytes()).hexdigest()
def rawdoc(i):return ET.fromstring(zipfile.ZipFile(path('w',i).parent/get_template(i)).read('word/document.xml'))
def get_template(i):return read('w',i)['template']
def highlighted(q,color,style):
    keys=[]
    for par in rawdoc(i).findall('.//{*}p'):
        if not any(color in e.attrib.values() for e in par.findall('.//{*}highlight')):continue
        value=''.join(t.text or '' for t in par.findall('.//{*}t')).strip()
        if value and value not in keys:keys.append(value)
    if keys:
        predicates=[]
        for val in keys:
            if '"' in val:val=max(val.split('"'),key=len)
            predicates.append('//w:body//w:p[contains(normalize-space(.),"'+ ' '.join(val.split()) +'") and w:pPr/w:pStyle[@w:val="'+style+'"]]')
        xml(q,' and '.join(predicates))
project('w',5)
if (path('w',5).parent/'Resources/HinhAnh.docx').exists():
    images=ET.fromstring(zipfile.ZipFile(path('w',5).parent/'Resources/HinhAnh.docx').read('word/document.xml')).findall('.//{*}drawing')
    if images:xml(4,'count(//w:body//w:drawing)>='+str(len(images)));manual(4,'ảnh và vị trí chèn')
for n in [6,7,9,10]:
    project('w',n)
    if n==6:
        xml(5,'//a:theme[@name="Celestial"]');manual(5,'màu và phông chữ của chủ đề')
        xml(6,'//w:pgBorders and //w:background[@w:themeColor="accent2"]');manual(6)
    if n==7:
        xml(6,'//a:theme[@name="Metropolitan"]')
        xml(7,'//a:clrScheme[@name="Yellow"]')
        xml(8,'//a:majorFont/a:latin[@typeface="Calibri Light"] and //a:minorFont/a:latin[@typeface="Constantia"]')
        xml(9,'//w:pgBorders[@w:offsetFrom="text" or not(@w:offsetFrom)]/w:top[@w:shadow="1" and @w:sz="24" and @w:themeColor="accent1"]');manual(9,'sắc độ vàng và các cạnh')
        xml(10,'//w:background//v:fill[contains(@type,"gradient")]');manual(10,'màu nền')
    if n==9:
        xml(7,'//a:theme[@name="Facet"]')
        xml(8,'//w:background[@w:themeColor="accent5"]');manual(8,'sắc độ')
        xml(9,'//w:pgBorders[@w:display="firstPage"]')
        wd(10,'watermark',text='TDTU',size=90);out(10,'BT2.docx')
        xml(11,'//a:clrScheme[@name="Violet II"]');manual(11,'phông chữ')
        xml(12,'//w:sdtPr/w:docPartObj/w:docPartGallery[@w:val="Cover Pages"]');manual(12,'mẫu Motion')
    if n==10:
        xml(6,'//a:theme[@name="Facet"] and //a:clrScheme[@name="Yellow"]');manual(6,'kiểu chữ')
        xml(7,'(//w:body//w:sectPr)[1]/w:pgBorders[@w:offsetFrom="page"]/w:top[@w:sz="24" and @w:color="FF0000"]');manual(7,'kiểu khung 3-D')
        xml(8,'//w:background[@w:themeColor="accent1"]');manual(8,'sắc độ')
for n,accent,font in [(11,6,'Tahoma'),(16,1,'Tw Cen MT')]:
    project('w',n)
    for level in [1,2]:
        xml(2,f'//w:style[@w:styleId="Heading{level}"]/w:pPr/w:shd[@w:themeFill="accent{accent}"]')
    manual(2,'phông chữ '+font+' và sắc độ')
    xml(3,'//w:p[contains(.,"Du lịch Đà Lạt")]//w14:textFill | //w:p[contains(.,"Du lịch Đà Lạt")]//w14:scene3d');manual(3,'hiệu ứng chữ')
project('w',11)
drop(4);manual(4)
live(doc(8,ActiveWindow__View__Type=6))
if (path('w',11).parent/'Resources/Tours.docx').exists():
    lines=[k for k in paragraphs(path('w',11).parent/'Resources/Tours.docx') if len(k)>10]
    if lines:body(9,*lines[:3]);manual(9,'vị trí và định dạng nội dung đã chèn')
project('w',12)
live(doc(1,ActiveWindow__View__Type=7));manual(1,'chuyển lại chế độ Print Layout')
project('w',14)
wd(1,'section',text='Những công việc cụ thể')
wr(2,'Công ty TNHH Phương Bắc',Style__NameLocal='Tên Công ty')
wr(3,'Biên bản ghi nhớ',Font__Name='Times New Roman',Font__Bold=True,Font__Size=30,Font__Color=255,ParagraphFormat__Alignment=1)
xml(3,'//w:body//w:p[contains(.,"BIÊN BẢN GHI NHỚ")]')
drop(6);manual(6,'vị trí')
live(doc(7,ActiveWindow__View__Type=6));live(doc(9,ActiveWindow__View__ShowAll=True))
live(doc(10,ActiveWindow__View__Zoom__Percentage=200));manual(10,'thu nhỏ lại')
live(wd(16,'navigate',text='Biên bản ghi nhớ'));live(wd(17,'navigate',page=2));live(wd(21,'navigate',section=2))
project('w',15)
highlighted(1,'yellow','Heading1');highlighted(1,'magenta','Heading2')
xml(1,'not(//w:body//w:highlight[not(@w:val="none")])')
wr(2,'Giới thiệu và biểu diễn',ParagraphFormat__Alignment=1,Font__Size=42,Font__Underline=3)
wr(3,'Âm nhạc dân tộc việt nam',ParagraphFormat__Alignment=1,Font__Size=56);manual(3,'chữ hoa và hiệu ứng chữ')
for q,style,size,color in [(4,'Heading1',48,'C00000'),(5,'Heading2',40,'000080'),(6,'Normal',32,'7030A0')]:
    xml(q,f'//w:style[@w:styleId="{style}"]/w:rPr[w:sz/@w:val="{size}" and w:color/@w:val="{color}"]')
    if q>4:manual(q,'hiệu ứng và căn lề')
project('w',17)
wr(2,'Tới:',ParagraphFormat__TabStops__Count=atleast());manual(2)
xml(4,'//w:body//w:numPr/w:numId[number(@w:val)>0]');manual(4)
lines=[k for k in paragraphs(path('w',17).parent/'Resources/San pham ben A.docx') if len(k)>10]
if lines:body(5,*lines);manual(5,'vị trí chèn')
project('w',20)
wr(1,'Giới thiệu với quí',ParagraphFormat__FirstLineIndent=36,ParagraphFormat__LineSpacingRule=1,ParagraphFormat__SpaceBefore=18)
wr(2,'Đại học Tôn Đức Thắng (TDTU)',ParagraphFormat__LeftIndent=36,ParagraphFormat__FirstLineIndent=-36,ParagraphFormat__LineSpacingRule=5,ParagraphFormat__LineSpacing=near(38.4,.1),ParagraphFormat__SpaceAfter=12,ParagraphFormat__SpaceBefore=12)
for key in ['Ngài Bruno','Ngài Vítězslav']:
    wr(3,key,ParagraphFormat__KeepTogether=True,ParagraphFormat__LineSpacingRule=1,ParagraphFormat__SpaceBefore=12,ParagraphFormat__SpaceAfter=12,ListFormat__ListType=2)
xml(4,'//w:body//w:tab[@w:val="right" and @w:pos="6480" and @w:leader="hyphen"]');manual(4,'vị trí và các tab còn lại')
wr(5,'Đăng ký',ListFormat__ListValue=4);wr(5,'Tham gia',ListFormat__ListValue=5);manual(5,'kiểu đánh số')
project('w',21)
wr(1,'GIỚI THIỆU PHÒNG QUAY VỀ TÂM TẠI TDTU',Style__NameLocal='Title',ParagraphFormat__Alignment=1,Font__Color=255)
highlighted(2,'yellow','Heading1');manual(2,'danh sách nhiều cấp')
for q,anchors,props in [(3,['Mọi thứ trong cuộc sống','Cuộc sống của xã hội'],dict(ParagraphFormat__FirstLineIndent=36,ParagraphFormat__LineSpacingRule=1)),(4,['Với cuộc sống','Được sự cho phép'],dict(ParagraphFormat__LeftIndent=36,ParagraphFormat__LineSpacingRule=3,ParagraphFormat__LineSpacing=18))]:
    for anchor in anchors:wr(q,anchor,ParagraphFormat__SpaceBefore=6,ParagraphFormat__SpaceAfter=6,ParagraphFormat__KeepTogether=True,**props)
    wr(q,anchors[0],ParagraphFormat__KeepWithNext=True)
wr(5,'Trả lời câu hỏi',ListFormat__ListString=rx('^m'));manual(5,'mức thụt lề và các đoạn còn lại')
project('w',24)
xml(1,'//w:body//w:drawing');manual(1)
project('w',25)
for q,condition in [(4,'//wp:positionH/wp:align[.="center"]'),(7,'//a14:saturation[@sat="400000"]'),(8,'//a14:artisticLightScreen'),(9,'//a:lum[@contrast="40000"]'),(11,'//a14:backgroundRemoval')]:xml(q,condition)
xml(12,'//w:body//a:scene3d');manual(12,'Preset 5')
project('w',27)
xml(5,'//a14:backgroundRemoval');manual(5,'vị trí và kích thước ảnh')
project('w',29)
wd(1,'page',texts=['Với mức giá hấp dẫn'])
for key in ['Combo 3','HOẶC nâng cấp','Điều kiện sử dụng','Hướng dẫn cách đặt khuyến mãi này']:wr(2,key,**{'Paragraphs[1]__OutlineLevel':2})
xml(3,'//w:style[@w:styleId="Heading2"]/w:pPr/w:shd');manual(3,'màu nền')
project('w',31)
xml(2,'//wp:positionH/wp:align[.="center"]');manual(2,'WordArt')
xml(4,'//a:prstTxWarp[@prst!="textNoShape"]');manual(4,'kiểu Transform')
project('w',35)
xml(8,'//w:tbl[contains(.,"Giá xe Rebel") and contains(.,"151.000.000")]');manual(8)
project('w',36)
xml(1,'//w:tbl/w:tr/w:tc[1]/w:tcPr/w:vMerge[@w:val="restart"]');manual(1)
xml(6,'//w:body//w:tbl//w:sym');manual(6)
project('w',37)
xml(5,'//w:tbl//w:tc[w:tcPr/w:vMerge and contains(.,"12 tháng")]');manual(5,'phạm vi gộp ô')
for key in ['Giới thiệu iPhone','Bảng giá iPhone chính hãng']:wd(12,'link',text=key)
manual(12,'đích liên kết')
project('w',38)
xml(3,'//w:tbl/w:tr[1]//w:jc[@w:val="center"]');manual(3,'tất cả các ô trên dòng')
xml(5,'count(//w:tbl/w:tr[count(w:tc)=1])>=2');manual(5)
wd(9,'link',text='Địa chỉ Website',url='www.vppdieptienhuy.com',tip='Bấm vào đây để liên kết đến Website')
wd(10,'link',text='diepha@vppdieptienhuy.com',url='mailto:diepha@vppdieptienhuy.com')
project('w',39)
xml(1,'//w:tbl[contains(.,"Mã HS") and contains(.,"0003")]');manual(1,'đủ hàng và cột')
xml(2,'//w:tblPr/w:tblStyle[contains(@w:val,"GridTable4") and contains(@w:val,"Accent6")]')
xml(3,'//w:tr[contains(.,"Mã HS")]//w:color[@w:val="FFFFFF"]');manual(3,'tất cả các ô của dòng')
xml(6,'//w:tbl/w:tr[1][count(w:tc)=1]');manual(6)
wd(8,'link',text='website',url='www.tdtu.edu.vn',tip='Bấm vào đây để đến trang web')
doc(9,Tables__Count=atleast(2));manual(9)
wd(10,'mark',name='BDC');manual(10,'vị trí bảng điểm chuẩn')
wd(11,'link',text='Vui lòng click vào đây để xem điểm chuẩn',bookmark='BDC')
project('w',40)
xml(1,'//w:docPartGallery[@w:val="Cover Pages"]');manual(1)
pic(3,wrap=0);manual(3,'đối tượng')
sec(5,DifferentFirstPageHeaderFooter=True);hasheader(5);manual(5)
xml(6,'(//w:body//w:sectPr)[2]/w:headerReference');manual(6)
hasfooter(7);manual(7)
project('w',41)
hasheader(1);hasfooter(1);manual(1)
project('w',42)
for key in ['Biểu trưng chính thức','Tham khảo']:wd(2,'section',text=key)
xml(4,'//wp:positionH/wp:align[.="right"]')
xml(5,'//wp:positionV/wp:align[.="top"]')
for q,what in [(6,'default'),(7,'even')]:
    xml(q,f'//w:evenAndOddHeaders and //w:headerReference[@w:type="{what}"]');manual(q,'kiểu Motion')
hasfooter(9);manual(9,'kiểu Filigree')
project('w',43)
body(1,'BẢNG BÁO GIÁ','DTH');manual(1,'trang bìa Grid')
xml(2,'//w:hdr[contains(.,"BÁO GIÁ VĂN PHÒNG PHẨM")]');manual(2,'kiểu và vị trí')
sec(3,FooterDistance=near(.7*72));xml(3,'//w:ftr[contains(.,"Trang")]');manual(3,'kiểu và đánh số trang')
doc(4,Sections__Count=atleast(2));manual(4,'vị trí trước Bảng 2')
xml(5,'(//w:body//w:sectPr)[2]/w:headerReference');manual(5,'kiểu Integral')
xml(6,'(//w:body//w:sectPr)[2]/w:footerReference');manual(6,'kiểu và đánh số trang')
project('w',44)
for q,t in enumerate(['Phần Giới thiệu','Phần Nội dung','Phần Kết luận'],1):
    xml(q,f'//w:hdr//w:p[contains(.,"{t}") and .//w:i and .//w:jc[@w:val="center"] and .//w:pBdr/w:bottom]');manual(q,'màu đường viền và phân vùng')
xml(4,'//w:evenAndOddHeaders and //w:ftr//w:instrText[contains(.,"PAGE")]');manual(4,'vị trí số trang')
project('w',45)
body(1,'Tôn Đức Thắng');xml(1,'//w:docPartGallery[@w:val="Cover Pages"]');manual(1,'kiểu Grid')
xml(2,'//w:evenAndOddHeaders and //w:pgNumType[@w:fmt="lowerRoman"]');manual(2,'kiểu Facet')
xml(3,'//w:ftr[contains(.,"Điểm trúng tuyển")]');manual(3,'kiểu Crop và trang chẵn')
xml(4,'count(//w:body//a:blip)>=4');manual(4)
project('w',48)
wd(1,'page',texts=['Biểu trưng chính thức','Những tổ chức ủng hộ','Tham khảo'])
doc(3,Footnotes__Count=2);manual(3,'đã xóa đúng chú thích thứ ba')
project('w',49)
xml(6,'//w:style[contains(@w:styleId,"TOC")]//w:tab[@w:leader="hyphen"]');manual(6,'các mức mục lục')
project('w',50)
for q,color in enumerate(['yellow','green','magenta'],1):
    xml(q,'//w:style[w:name/@w:val="Đề mục '+str(q)+'" and @w:styleId=//w:body//w:pStyle/@w:val]');manual(q,'các dòng màu tương ứng')
xml(5,'//a:prstGeom[@prst="hexagon"]');manual(5)
project('w',51)
xml(1,'//w:pgBorders[@w:display="firstPage"]')
xml(2,'//w:body//w:p[contains(.,"XÂY DỰNG BỘ")]//w14:textFill');manual(2,'hiệu ứng chữ')
for q,color in enumerate(['yellow','magenta','cyan'],3):highlighted(q,color,'Heading'+str(q-2))
xml(6,'not(//w:body//w:highlight[not(@w:val="none")])')
for n,q,name in [(52,8,'Sample.xps'),(57,1,'Draft.xps'),(58,8,'Sample.xps'),(61,8,'Sample.pdf')]:
    project('w',n);namedfile(q,name);manual(q,'các trang được in và số trang trên mỗi tờ')
for n,q in [(53,4),(56,9),(62,6)]:
    project('w',n);live(wd(q,'exception'))
project('w',54)
doc(1,TablesOfFigures__Count=atleast());manual(1)
project('w',58)
live(wd(1,'category',name='Hình'))
project('w',59)
doc(1,ShowSpellingErrors=False,ShowGrammaticalErrors=False)
wc(1,AutoCorrect__CorrectSentenceCaps=False,AutoCorrect__ReplaceText=False)
live(wd(1,'entry',name='HCMC',value='Ho Chi Minh City'));live(wd(1,'exception'))
project('w',61)
hasheader(1);hasfooter(1)
live(wd(2,'category',name='Hình'))
xml(4,'count(//w:body//a:blip)>=2');manual(4)
doc(6,TablesOfFigures__Count=atleast());manual(6,'vị trí và nội dung danh mục')
project('w',63)
xml(1,'//w:body//a:blip');manual(1)

project('p',3)
for q,which in [(4,'texture'),(5,'footer'),(13,'animation'),(16,'buttons')]:
    pp(q,'layoutProperty',property=which,names=['Title and Content','Title and Text','Tiêu đề và Nội dung'])
    if q==13:manual(13,'hiệu ứng Entrance trên nội dung')
project('x',40)
r(20,5,'J5',Value2='Menu Category')
project('w',1)
for q in [1,2]:
    spec[app,i,q]=[c for c in spec[app,i,q] if c['type']!='office.properties']
    font,size=('VNI-Script',64) if q==1 else ('.VNTime',36)
    xml(q,f'//w:body//w:r[w:rPr/w:rFonts/@w:ascii="{font}" and w:rPr/w:sz/@w:val="{size}" and w:t]')
project('w',10)
spec.pop(('w',10,2));wd(2,'orientation',n=2)
for n in [27,33,52,58]:
    project('w',n)
    for q in {27:[1,2,3,6],33:[4],52:[4],58:[6]}[n]:
        spec.pop(('w',n,q))
        if n==27:
            if q<=2:
                desc=tasks[q-1]['text'].split('Description): ')[-1]
                xml(q,f'//wp:docPr[@descr="{desc}"] | //*[local-name()="cNvPr" and @descr="{desc}"]')
            elif q==3:xml(q,'count(//w:body//w:txbxContent)>=2')
            else:xml(q,'//w:body//*[local-name()="wgp"] | //w:body//v:group')
        elif n==33:xml(q,'//dgm:relIds')
        else:xml(q,'count(//w:body//a:blip)>='+str(4 if n==52 else 5))
        manual(q)
project('w',56)
xml(3,'//w:footnote[contains(.,"Ton Duc Thang University")]');manual(3,'vị trí chú thích')

# These tasks ask for the complete output PDF layout. A mismatch in a whole
# page must not be used to score a separate single-formatting instruction.
for n in [8,13,19,24,26,32,41,54,60,63]:
    project('w',n)
    layouts=json.loads((base/'layouts'/f'word-{n:02}.json').read_text('utf8'))
    spec[app,i,1]=[c for c in spec.get((app,i,1),[]) if c['type']!='manual.review']
    add(1,'2016.layout',pages=layouts)

# Extra validations for replacement, deduplication, subtotals and source-linked formulas.
for n,s,q,value,before,after in [(10,7,25,60000,'TP','Thành phố'),(11,6,16,75000,'Trong TP','Nội thành')]:
    project('x',n)
    rs=rows(s,4,33)
    literal(q,s,'M4:M33',[70000 if r['M']==value else r['M'] for r in rs])
    literal(q+1,s,'H4:H33',[r['H'].replace(before,after) for r in rs])
project('x',11)
r(7,4,'E5',Value2='Ngày bán')
r(9,4,'H5',Value2='THÀNH TIỀN');op(9,4,'table',range='C5:H9',headers=True)
project('x',12)
for q,col,src,offset in [(10,'B','C',50),(11,'C','D',-100)]:
    literal(q,3,col+'6:'+col+'9',[r[src]+offset for r in rows(3,14,17)])
for cell in ['D6','I6']:live(op(9,3,'comment',range=cell,source='G14'))
live(op(4,3,'widths',range='D:H',source='C13'))
project('x',13)
literal(12,3,'H5:H11',[r['H']/2 for r in rows(3,5,11)])
project('x',18)
for q in range(20,25):
    for c in spec[app,i,q]:live(c)
rs=rows(5,4,12)
live(literal(26,5,'B4:B12',[r['B'].title() for r in rs])).update(formula=True,caseSensitive=True,pattern=r'PROPER\(')
names_only=list(dict.fromkeys(r['B'] for r in rs))
literal(27,5,'C4:C10',names_only);op(27,5,'empty',range='C11:C12')
# Two duplicate names (rows 10,12) are removed within the table.
unique=[r for r in rs if r['A'] not in (7,9)]
points=[r['E']+int(r['C'].endswith('1')) for r in unique]
stats=[[v for r,v in zip(unique,points) if r['C'].startswith(key)] for key in 'AB']
calc(29,5,'C16:D17',[[len(v),sum(v)/len(v)] for v in stats])
calc(29,5,'G16:G17',[[sum(int(r['C'].endswith('1'))==int(key) for r in unique)] for key in '10'])
calc(29,5,'J16:J17',[[sum(p>5 for p in points)],[sum(p<=5 for p in points)]])
project('x',19)
for row in [21,22,23]:merge(12,4,f'C{row}:D{row}')
r(12,4,'C21',Value2='Trung bình thành tiền')
project('x',22)
r(26,6,'G6:H12',NumberFormat=rx(r'(?=.*[$₫€£])(?=.*0\.0(?!0))'))
def groups22(s,first,last,key,amount,codes,method):
    grouped=[[v for r,v in zip(rows(s,first,last),amount) if key(r)==k] for k in codes]
    return [[method(items)] for items in grouped]
calc(27,6,'F19:F23',groups22(6,6,12,lambda r:r['A'][:2],[r['E'] for r in rows(6,6,12)],['HD','FD','MS','SD','DD'],sum))
calc(27,6,'I19:I23',groups22(6,6,12,lambda r:r['A'][:2],values['22.25.bai 4.H6:H12'],['HD','FD','MS','SD','DD'],lambda v:sum(v)/len(v)))
account(31,7,'G8:G13')
for addr,key,codes in [('H17:H18',lambda r:r['C'][:2],['L1','L2']),('K17:K18',lambda r:r['C'][2],['A','B'])]:
    calc(32,7,addr,groups22(7,8,13,key,values['22.30.bai 5.G8:G13'],codes,sum))
project('x',27)
live(plot(9,5,range='C4:C9,D4:D9,E4:E9'))
project('x',28)
plot(10,4,index=2,plot=1)
plot(11,4,index=2,range='C15:E15',count=4)
project('x',29)
plot(5,3,decimals=0)
project('x',30)
cf(9,3,'C6:C11',9,font=255,substring='L2',where=2)
cf(10,3,'A6:B11',2,fill=16711680);manual(10,'điều kiện Tiền phòng nhỏ hơn 180')
cf(19,4,'I6:I35',9,font=255,substring='i',where=3)
project('x',32)
cf(17,7,'B7:B78',9,font=255,substring='3',where=2)
project('x',40)
live(plot(23,5,range='C6:E6'))
project('w',14)
wr(4,tasks[3]['text'].split('“')[-1].split('”')[0],HighlightColorIndex=4,Font__Underline=1)
live(doc(8,ActiveWindow__DisplayRulers=True));manual(8,'ẩn lại thước sau khi kiểm tra')
project('w',15)
live(wd(8,'navigate',bookmark='DHTDT'));manual(8,'những bước tìm kiếm trước đó')
project('w',16)
for q in [9,10]:
    live(wr(q,'Gọi 1900',ParagraphFormat__TabStops__Count=atleast()));manual(q)
project('w',18)
for q,positions in [(6,[(2160,'left',''),(3600,'left','dot'),(6480,'right','dot')]),(7,[(3600,'left','dot'),(6480,'right','dot')])]:
    expr=' and '.join(f'w:tab[@w:pos="{pos}" and @w:val="{kind}"'+(f' and @w:leader="{leader}"' if leader else '')+']' for pos,kind,leader in positions)
    if q==7:expr+=' and not(w:tab[@w:pos="2160" and @w:val="left"])'
    live(xml(q,'//w:body//w:pPr/w:tabs['+expr+']'));manual(q,'tất cả các đoạn cần đặt tab')
project('w',22)
xml(4,'//a14:artisticLightScreen');manual(4,'hình thứ nhất')
xml(8,'//w:body//w:txbxContent[.//w:t]');manual(8)
project('w',25)
xml(5,'//a:prstGeom[@prst="round2DiagRect"]');manual(5,'viền trắng')
project('w',28)
xml(1,'//a14:sharpenSoften[@amount="50000"]');manual(1)
project('w',31)
xml(3,'//a:reflection[@dist="50800"] | //w14:reflection[@w14:dist="50800"]');manual(3,'kiểu Tight')
for q,parent in [(9,'spPr'),(10,'ln')]:
    xml(q,f'//*[local-name()="{parent}"]/a:solidFill/a:schemeClr[@val="accent1"]');manual(q,'sắc độ màu')
for q,x in [(11,1.5),(12,4.6)]:
    xml(q,f'//wp:anchor[.//w:txbxContent and wp:positionH[@relativeFrom="page" and wp:posOffset>{x*914400-15000} and wp:posOffset<{x*914400+15000}] and wp:positionV[@relativeFrom="page" and wp:posOffset>6294360 and wp:posOffset<6324360]]')
project('w',38)
xml(7,'//w:tblPr[w:tblCaption/@w:val="Bảng có đơn giá nhỏ" and w:tblDescription/@w:val="Là bảng có đơn giá nhỏ hơn hoặc bằng 60,000"]');manual(7,'các phần bảng sau khi tách')
project('w',48)
doc(4,Footnotes__NumberStyle=3,Footnotes__StartingNumber=12)
project('w',49)
xml(7,'count(//w:body//w:p[contains(.,"Convolutional neural network (CNN)")])>=2')
project('w',51)
xml(9,'//w:footnote[contains(.,"Là một khái niệm trong lĩnh vực giáo dục")]');manual(9,'vị trí chú thích')
for title_text in ['Ý nghĩa việc xây dựng ngân hàng câu hỏi trắc nghiệm khách quan','Tiến trình xây dựng ngân hàng câu hỏi trắc nghiệm khách quan']:
    xml(12,f'count(//w:body//w:p[contains(.,"{title_text}")])>=2')
for n,q in [(52,6),(58,7),(61,7)]:
    project('w',n)
    doc(q,TablesOfFigures__Count=atleast());xml(q,'//w:body//w:instrText[contains(.,"PAGEREF")]');manual(q,'đối chiếu số trang với vị trí chú thích')

project('x',2)
live(op(8,'Bai 1','sameTabs',tabs=['Trang 1','Bai 1','Sheet3','Bai 5']))
live(op(16,'Bai 1','lastCell'));live(op(18,'Yeu cau','goto',range='A7:I7'))
project('x',3)
live(op(9,'bai 4','goto',range='A6:F10'));shape(9,'HINH');manual(9,'ảnh chụp vùng phieu')
live(op(10,'bai 4','lastCell'));shape(10,'HINH',min=2);manual(10,'ảnh chụp ô cuối')
project('x',4)
live(op(1,1,'allVisible'));live(op(3,1,'tabs'))
out(25,'CalendarVer2016.xlsx');out(26,'*.pdf');manual(26,'trang Calendar và việc mở tệp')
project('x',5)
live(spec[app,i,1][0])
with zipfile.ZipFile(path('x',i).parent/d['template']) as z:
    cells=[c.get('ref') for key in z.namelist() if key.startswith('xl/comments') for c in ET.fromstring(z.read(key)).findall('.//{*}comment')]
    op(6,'Bao Cao Quy','commentFormat',cells=cells)
for q,yes in enumerate([False,False,False,False,True,False],8):
    op(q,'Yeu cau','choice',row=q+7,yes=yes)
out(14,'*.pdf');manual(14,'phạm vi toàn bộ sổ tính')
project('x',6)
op(18,4,'format',range='F16:G18',source='H1')
tab(37,6,ShowTableStyleRowStripes=True)
project('x',8)
r(5,4,'A12:E14',Interior__Pattern=14,Interior__PatternThemeColor=6);manual(5,'hướng đường chéo')
project('x',9)
for addr in ['J7:J28','M7:M28']:live(op(1,4,'format',range=addr,source='E7'))
r(2,4,'A1:M3',Interior__Color=5296274)
for col in 'NOPQ':r(8,4,col+'1',EntireColumn__Hidden=False)
project('x',12)
op(3,3,'caseText',range='A1:N35',before='Total',after='TOTAL')
seq(22,4,'B6:B29');manual(22,'giữ định dạng từng ô')
project('x',13)
op(2,4,'format',range='A1',sourceSheet=sheet(3),source='A1')
op(5,4,'columnWidths',range='A4:I4',sourceSheet=sheet(3))
literal(6,4,'A4:I4',[source(13,3)[4][c] for c in 'ABCDEFGHI']);manual(6,'định dạng và thuộc tính ô đã sao chép')
op(7,4,'copyFormula',range='I5:I10',sourceSheet=sheet(3),source='I5',numberFormat=True)
op(8,4,'format',range='E5:H10',sourceSheet=sheet(3),source='E5')
project('x',18)
calc(30,5,'D19',[[sum(r['E']>=5 for r in unique)]])
project('x',19)
by_product=[[r['G'] for r in rows(4,7,13) if r['B'][1]==key] for key in 'AB']
calc(11,4,'G17:G18',[[sum(v)] for v in by_product])
calc(11,4,'C22:C23',[[sum(v)/len(v)] for v in by_product])
project('x',38)
live(op(7,3,'empty',range='K13:L15'))

project('x',10)
op(6,4,'copyFormula',range='J11:O15',source='C5:H9')
items=rows(5,11,21)
for q,addr in [(11,'J11:O21'),(14,'K11:P21'),(16,'L11:Q21')]:
    live(literal(q,5,addr,[row[col] for row in items for col in 'LMNOPQ']))
live(op(14,5,'empty',range='J12:J21'))
op(16,5,'empty',range='J11:J21')
literal(16,5,'K11:K21',['STT',*range(1,11)])
op(16,5,'copyFormat',range='J11:J21',source='K11:K21')
literal(12,5,'D5:F9',[row[col] for row in rows(5,5,9) for col in 'EFD'])
for n,q in [(5,15),(40,29)]:
    project('x',n)
    live(op(q,1,'saved',original=hashlib.sha256((path(app,i).parent/d['template']).read_bytes()).hexdigest()))
project('x',36)
shape(17,6,title='TDT',index=1);shape(17,6,title='CAIT',index=2)
shape(17,7,3,title='Pie Chart1',pie=True)
project('x',37)
shape(5,4,24,title='Sales');shape(5,4,title='Toys')

for n in (2,3):
    project('w',n)
    add(2,'2016.file',name='Cau2.docx',image=True)
    manual(2,'giao diện Ribbon trong ảnh chụp màn hình')
project('w',18)
wd(10,'plainList',texts=['Áp dụng cho đặt phòng tối thiểu','Thời gian đặt phòng & lưu trú'])
project('w',22)
pic(5,width=2.7,height=2);manual(5,'hình LamVienSquare.jpg thay đúng hình thứ nhất')
project('w',31)
spec.pop(('w',31,7))
pic(7,kind=17,width=2.4,height=3.1)
pic(8,kind=17,content=tasks[7]['text'].split('10 pt: ')[1],size=10)
project('w',35)
vehicle_rows=[[''.join(cell.itertext()) for cell in row.findall('{*}tc')]
              for row in rawdoc(35).find('.//{*}tbl').findall('{*}tr')]
wd(3,'sortedTable',rows=vehicle_rows,keys=[1])
for n,q,keys in [(37,3,[-1,3]),(39,5,[1])]:
    project('w',n)
    data=[]
    for p in rawdoc(n).findall('.//{*}p'):
        line=''.join((x.text or '') if x.tag.endswith('}t') else '\t' if x.tag.endswith('}tab') and not x.attrib else '' for x in p.iter())
        if '\t' in line:data.append(line.split('\t'))
    assert len(data)==(18 if n==37 else 15) and all(len(row)==len(data[0]) for row in data)
    live(wd(q,'sortedTable',rows=data,keys=keys))
project('w',37)
live(wd(2,'alignColumns',titles=['Dung lượng','Giá bán (triệu đồng)'],align=2))
project('w',40)
doc(2,**{'BuiltInDocumentProperties[Title]__Value':'GIỜ TRÁI ĐẤT',
         'BuiltInDocumentProperties[Author]__Value':'Wikipedia',
         'BuiltInDocumentProperties[Company]__Value':'Wikimedia Foundation, Inc.'})
manual(2,'các trường trên trang bìa và việc xóa Company Address')
project('w',48)
for q,mode in [(7,'headings'),(8,'tocEntries')]:
    wd(q,mode,texts=['Giờ Trái Đất 2017','Giờ Trái Đất 2018'],level=2)

import practice
practice.install(sys.modules[__name__])
import complete
complete.install(sys.modules[__name__],practice)

def practice_location(a,n,q,t):
    # "Tài nguyên" opens the active OfficeTrainer attempt, including after resume.
    key=a,n,q
    if key==('p',3,1):
        t['title']='Tạo thư mục T2_HOTEN_MSSV trong Tài nguyên.'
        t['text']=t['title']+'\nThay HOTEN và MSSV bằng họ tên và mã số của bạn.'
    elif key==('p',3,20):
        t['text']='Tạo Handouts với bố cục Blank lines below slides. Lưu MyHandout.docx trong Tài nguyên.'
    elif key==('p',3,21):
        t['title']=t['text']='Xuất MyPDF.pdf vào thư mục T2_HOTEN_MSSV đã tạo ở câu 1 trong Tài nguyên.'
    elif key==('x',3,1):
        t['title']=t['text']='Lưu bai tap ve nha tuan 3.xlsx thành BAITAP1.xlsx trong Tài nguyên.'
    elif a=='w' and n==1:
        t['text']=t['text'].replace('thư mục Tuan1','thư mục Tài nguyên')
    elif a=='w' and n in (2,3) and q==2:
        t['text']=t['text'].replace('thư mục T2_HoTen_MSSV','thư mục Tài nguyên')
    elif a=='w' and n in (3,5) and q==13:
        t['title']='Đổi thư mục AutoRecover thành “Van ban”.'
        t['text']='Tạo thư mục con “Van ban” trong Tài nguyên. Chọn thư mục này làm vị trí lưu tự động (AutoRecover) của Word.'
    elif key==('w',4,8):
        t['text']='Trong Tài nguyên, tạo thư mục CLC_T2_HoTen_MSSV với họ tên và mã số của bạn. Đặt Word tự động lưu sau mỗi 3 phút, chọn thư mục vừa tạo làm vị trí AutoRecover.'
    elif key==('w',9,11):
        t['text']=t['text'].replace('thư mục CLC_T3_HoTen_MSSV với tên là MyTheme.', 'Tài nguyên với tên MyTheme.thmx.')

def generate():
    counts=collections.Counter()
    pending=[]
    for a,limit in [('x',40),('p',3),('w',67)]:
        for n in range(1,limit+1):
            project(a,n)
            practice.prepare(a,n,d)
            for q,t in enumerate(tasks,1):
                if a=='x' and i==5 and 8<=q<=13:
                    t['text']=f'Trang Yeu cau, dòng {q+7}. Đánh dấu X vào cột L nếu đúng (1) hoặc cột M nếu sai (0).\n'+t['text'].split('\n')[-1]
                if a=='x' and (i,q) in corrected:
                    t['text']=corrected[i,q]
                    t['title']=t['text'][:82]
                practice_location(a,n,q,t)
                checks=spec.get((app,i,q)) or [dict(type='manual.review',reason=t['hint'].split(' Bấm “Chấm câu này”')[0])]
                live_hint=' Bấm “Chấm câu này” ngay sau khi làm bước này để ghi nhận trước khi chuyển bước.'
                t['hint']=t['hint'].replace(live_hint,'')
                if any(c.get('live') for c in checks):t['hint']+=live_hint
                t['checks']=checks
                auto=sum(c['type']!='manual.review' for c in checks)
                status='automatic' if auto==len(checks) else 'partial' if auto else 'review'
                t['gradingStatus']=status;counts[a,status]+=1
            if any(t['gradingStatus']!='review' for t in tasks):
                d['description']=d['description'].replace('Tự đối chiếu từng câu.','Chấm từng câu khi ôn luyện. Xem điểm và các mục cần đối chiếu khi nộp bài.')
            target=path(a,n)
            data=json.dumps(d,ensure_ascii=False,indent=2)+'\n'
            if target.read_text('utf8')!=data:
                pending.append(target)
                if '--check' not in sys.argv:target.write_bytes(data.encode('utf8'))
    print(counts)
    if '--check' in sys.argv and pending:raise SystemExit('Cần cập nhật '+str(pending[0]))

if __name__=='__main__':
    if '--jobs' in sys.argv: print(json.dumps(jobs))
    else: generate()

