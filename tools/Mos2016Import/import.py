"""Build the Vietnamese Office 2016 practice bank from the supplied folder.
Usage: python import.py SOURCE DESTINATION BLANK_DOCX BLANK_PPTX
Requires PyMuPDF. Use a fresh destination, then compare with the installed bank.
"""
from pathlib import Path
import json, re, shutil, sys, zipfile
import xml.etree.ElementTree as E
import pymupdf

src, dest, blank_word, blank_ppt = map(Path,sys.argv[1:])
dest.mkdir(parents=True, exist_ok=False)
counts = {}
def xml(f,n):
    with zipfile.ZipFile(f) as z:
        return E.fromstring(z.read(n)).findall

def txt(el):
    return ''.join(x.text or '' for x in el.iter() if x.tag.endswith('}t'))

def clean(s):
    return re.sub(r'\s+',' ',s.replace('\uf0e0','→').replace('\uf0b7','•').replace('\uf0a7','▪').replace('\uf0fc','✓')).strip()

def doc(f):
    return [clean(txt(p)) for p in xml(f,'word/document.xml')('.//{*}p') if txt(p).strip()]

def cells(f,n=1):
    shared=[txt(si) for si in xml(f,'xl/sharedStrings.xml')('{*}si')]
    for row in xml(f,'xl/worksheets/sheet%d.xml'%n)('.//{*}row'):
        values=[]
        for c in row.findall('{*}c'):
            v=c.findtext('{*}v') or txt(c)
            if v:
                values.append(clean(shared[int(v)] if c.get('t')=='s' else v))
        if any(values):
            yield int(row.get('r')),values

def task(text,ref,hint,images=()):
    text=text.strip()
    assert text and ref and hint
    title=(text.split('\n')[-1] if len(text.splitlines())==2 else text.split('\n')[0]).lstrip('• ')
    if len(title)>84:
        title=title[:82].rsplit(' ',1)[0]+'…'
    return dict(title=title,text=text,hint=hint,sourceReference=ref,images=list(images),
                gradingStatus='review',checks=[dict(type='manual.review',reason=hint)])

def emit(app,title,source,starter,resources,tasks,desc=''):
    assert tasks
    k=counts.get(app,0)+1
    counts[app]=k
    folder=dest/app/'practice'/f'project-{k:02}'
    res=folder/'Resources'
    res.mkdir(parents=True)
    for f in resources:
        assert f.suffix.lower() in {'.docx','.xlsx','.xltx','.csv','.txt','.jpg','.jpeg','.png','.wmv','.mp3','.pdf','.thmx','.xps','.ttf'}
        target=res/f.relative_to(source.parent)
        target.parent.mkdir(exist_ok=True,parents=True)
        shutil.copyfile(f,target)
    template=''
    if starter:
        name=(f'Bai-{k:02}'+starter.suffix) if starter in [blank_word,blank_ppt] else starter.name
        shutil.copyfile(starter,res/name)
        template='Resources/'+name
    if app=='word' and source.suffix=='.pdf':
        # Retain the PDF page layout for diagrams, tables and examples lost in plain text.
        with pymupdf.open(source) as pdf:
            for t in tasks:
                match=re.search(r'trang (\d+)',t['sourceReference'])
                start=int(match[1]) if match else 1
                for page in [start]+[i for i in range(1,len(pdf)+1) if i!=start]:
                    preview=folder/'Mau'/f'Trang-{page}.jpg'
                    if not preview.exists():
                        preview.parent.mkdir(exist_ok=True)
                        pdf[page-1].get_pixmap(dpi=144).save(preview,jpg_quality=85)
                    t['images'].append(preview.relative_to(folder).as_posix())
    d=dict(id=f'mos-2016-{app}-practice-{k:02}',program='mos',officeVersion='2016',app=app,
           category='practice',projectNumber=k,studyOnly=True,title=title,
           description=desc or f'{title}. Mở Tài nguyên để xem đề và dữ liệu đi kèm. Tự đối chiếu từng câu.',
           sourceReference=source.relative_to(src).as_posix(),template=template,
           resourcesFolder='Resources',timeMinutes=0,tasks=tasks)
    (folder/'exam.json').write_text(json.dumps(d,ensure_ascii=False,indent=2)+'\n','utf8')
    return folder

def week(f):
    return int(re.search(r'(\d+)$',f.stem)[1])

def flags(f):
    return ('CLC' in f.stem, 'VN' in f.stem or 'nha' in f.stem)

def label(w,clc,home):
    return f'Tuần {w} · '+('CLC · ' if clc else '')+('Về nhà' if home else 'Tại lớp')

def word_questions(f,w):
    items=[]
    with pymupdf.open(f) as pdf:
        for page in pdf:
            for line in page.get_text().splitlines():
                s=clean(line)
                if not s or re.match(r'CAIT - TDT|TRUNG TÂM CNTT|ĐẠI HỌC TÔN|https?://(?:cait|facebook)|Trang [0-9]+$|TUẦN |BÀI TẬP (VỀ NHÀ|TẠI LỚP)',s):
                    continue
                m=re.match(r'^(\d+)[.)](?:\s|$)',s)
                if m and not s.startswith('2. Trắc nghiệm khách quan'):
                    items.append([page.number+1,int(m[1]),s[m.end():]])
                elif items:
                    sep='\n' if (w==1 and items[-1][1] in (44,45) and s.startswith(('Nam quốc','Tiệt nhiên','Như hà','Nhữ đẳng','Dịch thơ','Sông núi','Rành rành','Cớ sao','Chúng bay'))) or re.match(r'^(?:[•▪✓]|[a-z][.)]|o )',s) else ' '
                    items[-1][2]+=sep+s
    return items

def word():
    root=src/'word'
    f=next(root.glob('*/Bai Tap Tuan 1.pdf'))
    items=word_questions(f,1)
    # The remainder of this PDF is a separate introduction to Windows.
    tasks=[task(t,f'{f.name} · trang {p}, câu {n}',f'Xem câu {n} trong {f.name}. Chọn bảng mã phù hợp với phông chữ trước khi gõ.') for p,n,t in items if n in (44,45)]
    emit('word','Tuần 1 · Gõ tiếng Việt',f,blank_word,[f,*[font for font in f.parent.rglob('*') if font.suffix.lower()=='.ttf']],tasks)
    sources=[f for f in root.glob('*/*.pdf') if re.match(r'(?:CLC_)?BT(?:Tailop|Venha|TL|VN)_',f.name)]
    assert len(sources)==40
    for f in sorted(sources,key=lambda f:(week(f),flags(f))):
        w=week(f)
        clc,home=flags(f)
        sections={}
        current=2 if home else 1
        for p,n,text in word_questions(f,w):
            # The second advanced exercise in week 10 references week 9 by mistake.
            if clc and w==10 and not home and n==2:
                text=text.replace('Data2_Tuan9','Data2_Tuan10')
            if clc and w==3 and home:
                text=text.replace('Data2_Tuan3_Output.docx','Data2_Tuan3_Output.pdf')
            match=re.search(r'Data(\d)_Tuan\d+(?:_Input)?\.docx',text,re.I)
            if match:
                current=int(match[1])
            elif w==6 and n==13 and not clc and not home:
                current=4
            if w==2:
                current=2 if home else 1
            if home and clc and w==10:
                current=3
            sections.setdefault(current,[]).append((p,n,text))
        for num,group in sections.items():
            key=f'Data{num}_Tuan{w}'
            attachments=[a for a in f.parent.rglob('*') if a.is_file() and
                (a==f or (not re.search(r'(?i)PracticeInClass|Homework|(?:CLC_)?BT(?:Tailop|Venha|TL|VN)_',a.name)
                 and (not a.name.startswith('Data') or a.name.startswith(key)))
                 and ('iPhone11' not in a.parts or num==4 and w==6))]
            starter=next((a for a in attachments if a.stem in (key,key+'_Input') and a.suffix=='.docx'),None)
            if w==6 and num==4:
                starter=blank_word
            assert starter,(f,key)
            expected=next((a.name for a in attachments if a.stem.startswith(key) and a.suffix=='.pdf'),None)
            extra=' Đối chiếu với '+expected+'.' if expected else ''
            tasks=[]
            for page,number,t in group:
                ref=f'{f.name} · trang {page}, câu {number}'
                helptext=f'Mở Tài nguyên → {f.name}, trang {page}, câu {number} để xem bố cục và minh họa.'+extra
                # Keep substeps and parent instruction together, but separate long lists.
                parts=re.split(r'\n(?=• |[a-z][.)] )',t.strip())
                if len(t)>420 and len(parts)>2:
                    for detail in parts[1:]:
                        tasks.append(task(parts[0]+'\n'+detail,ref,helptext))
                else:
                    tasks.append(task(t,ref,helptext))
            suffix=(' · '+('Quảng cáo' if starter==blank_word else f'Data{num}')) if len(sections)>1 else ''
            emit('word',label(w,clc,home)+suffix,f,starter,attachments,tasks)
    f=next(root.glob('*/Bai Tap ung dung Tuan 12.pdf'))
    emit('word','Tuần 12 · Bài ứng dụng',f,f.parent/'Input.docx',[f,f.parent/'KetQua.pdf'],[
        task('Định dạng văn bản trong Input.docx giống với KetQua.pdf. Dùng chức năng Screenshot để lấy hình từ tệp mẫu.',f.name,'Mở Tài nguyên → KetQua.pdf. Dùng Insert → Screenshot, sau đó đối chiếu từng trang với mẫu.')])
    for f in sorted(root.glob('BT_On_Word*.xlsx')):
        tasks=[]
        for j,values in list(cells(f))[1:]:
            no,question,filename=values
            tasks.append(task(filename+' · '+question,f'{f.name} · dòng {j}',f'Đề gốc yêu cầu {filename}. Thư mục nguồn thiếu tệp này. Xem lại câu {no} trong {f.name}.'))
        emit('word',f'Tuần {week(f)} · Ôn tập (đọc đề)',f,None,[f],tasks,
             'Chỉ có bảng câu hỏi. Thiếu các văn bản đầu vào ghi trong đề, cần bổ sung để thực hành.')

def excel_tasks(f):
    tasks=[]
    sheets=[x.get('name') for x in xml(f,'xl/workbook.xml')('.//{*}sheet')]
    intro=f.stem=='BT_LamQuenExcel'
    review='_On_' in f.parent.name
    for i,sheet in enumerate(sheets,1):
        if review and i==1 or not (intro or review) and i>1:
            continue
        rows=[(j,' '.join(values).strip()) for j,values in cells(f,i)]
        if intro or review:
            start=next((ix for ix,(_,s) in enumerate(rows) if s.startswith('Yêu cầu:')),None)
            if start is None:
                continue
            rows=rows[start+1:]
        else:
            rows=[(j,s) for j,s in rows if j>=5 and not re.match(
                r'(?:nén thư mục|xong BT|sau khi làm xong|Chỉ thực hiện|Thực hiện các yêu cầu trên trang tính này)',s,re.I)]
        def add(line,t):
            ref=f'{sheet} · dòng {line}'
            tasks.append(task(t.strip(),ref,f'Xem trang “{sheet}”, dòng {line} trong {f.name}. Đối chiếu yêu cầu với dữ liệu và hình mẫu của sổ tính.'))
        main=context=section=''
        numbered=re.compile(r'^(?!\d+/\d+/)\d+\s*(?:[./)]-?|-|(?= ))\s*')
        letter=re.compile(r'^[a-z][./)]\s*')
        roman=re.compile(r'^[IVX]+[./]-?\s*')
        for k,(j,s) in enumerate(rows):
            after=rows[k+1][1] if k+1<len(rows) else ''
            if f.stem=='CLC_BTVN_Excel_Tuan6' and j>18:
                continue # isolated empty section headings below the actual assignment
            if f.stem=='CLC_BTVN_Excel_Tuan3' and j in (13,14):
                main='Chọn đúng (1) hoặc sai (0) cho nhận định sau.'
                continue
            if roman.match(s) and after:
                main=roman.sub('',s)
                context=section=''
            elif s.startswith('Lưu tập tin bai tap ve nha'):
                add(j,s)
            elif not (numbered.match(s) or letter.match(s)) and after and (
                    re.match(r'^(?:Trong|Trên) (?:trang tính|phần thiết lập)',s) or k==0 and not main):
                section=s
                context=''
            elif not letter.match(s) and letter.match(after):
                context=numbered.sub('',s)
            elif numbered.match(s) or letter.match(s) or not after and roman.match(rows[k-1][1]):
                if numbered.match(s) and k>0 and (letter.match(rows[k-1][1]) or re.match('^\\d+[-/].*[Tt]rong trang tính',s)):
                    context=''
                prefix=' '.join(x for x in (main,section,context) if x)
                if review or intro:
                    prefix='Trang tính '+sheet
                add(j,(prefix+'\n' if prefix else '')+letter.sub('',numbered.sub('',s)))
            elif tasks:
                tasks[-1]['text']+=' '+s
            else:
                add(j,s)
    return tasks

def excel():
    root=src/'excel'
    for f in [root/'BT_LamQuenExcel.xlsx']+sorted(root.glob('*/*.xlsx'),key=lambda f:(week(f),flags(f))):
        if f.parent==root:
            title='Làm quen với Excel'
            resources=[]
        else:
            title=f'Tuần {week(f)} · Ôn tập' if '_On_' in f.parent.name else label(week(f),*flags(f))
            resources=[a for a in f.parent.iterdir() if a.is_file() and a.suffix.lower()!='.xlsx']
        emit('excel',title,f,f,resources,excel_tasks(f))

def powerpoint():
    f,g=sorted((src/'pp').glob('*/*Power*.docx'))
    first=doc(f)
    q1=re.split(r'Câu \d+\. +',' '.join(first[1:20]))[1:]
    assert len(q1)==8
    q3=doc(g)[1:22]
    assert q3[-1].startswith('Xuất bài')
    for i,(source,questions,title,images) in enumerate([
        (f,q1,'Giới thiệu PowerPoint 2016',range(1,6)),
        (f,first[22:26],'Trình chiếu trắc nghiệm',[6]),
        (g,q3,'Trình chiếu từ dàn bài Word',[])],1):
        tasks=[]
        refs=[f'Mau/Slide-{j}.png' for j in images]
        for j,s in enumerate(questions,1):
            hint='Mở Tài nguyên → '+source.name+f', bài tổng hợp {i}.'
            if refs:
                hint+=' Xem các hình trong thẻ Mẫu đề gốc để đối chiếu.'
            if i==3 and j==2:
                hint+=' Chọn Home → New Slide → Slides from Outline và chọn wordOutline.docx.'
            s=s.replace('','•').replace(' •','\n•').replace('tương ứngVí dụ:', ' tương ứng.\nVí dụ: ').replace('slide2Chỉnh','slide 2\nChỉnh')
            tasks.append(task(s,f'{source.name} · bài {i}, mục {j}',hint,refs))
        files=[source] if i==2 else list(source.parent.glob('*.*'))
        folder=emit('powerpoint',f'Tổng hợp {i} · {title}',source,blank_ppt,files,tasks)
        with zipfile.ZipFile(source) as z:
            for j,name in zip(images,refs):
                data=z.read(next(n for n in z.namelist() if n.startswith(f'word/media/image{j}.')))
                assert data.startswith(b'\x89PNG')
                (folder/name).parent.mkdir(exist_ok=True)
                (folder/name).write_bytes(data)

if __name__=='__main__':
    word()
    excel()
    powerpoint()
    print(counts)

