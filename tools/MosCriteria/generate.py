"""Apply reviewed MOS 2019 specifications, with a question-text fingerprint.

Run: python tools/MosCriteria/generate.py [--check]
Original resources and Office 365 definitions are never changed.
"""
from pathlib import Path
from collections import Counter
import copy, csv, hashlib, json, re, sys, zipfile
import xml.etree.ElementTree as ET
from criteria_specs import SPECS, M, QUESTION_PROMPTS, QUESTION_HINTS

ROOT = Path(__file__).resolve().parents[2]
BANK = ROOT/'MosTrainer/Exams/mos-2019'
OUT = ROOT/'artifacts/mos-criteria'
CHECK = '--check' in sys.argv
S = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
profiles = json.loads((OUT/'template-profiles.json').read_text('utf-8-sig'))
for profile in profiles.values():
    name = profile.get('file', '').replace('\\', '/')
    if '/MosTrainer/Exams/' in name:
        profile['file'] = str(ROOT/'MosTrainer/Exams'/name.split('/MosTrainer/Exams/',1)[1])

def worksheet(archive, name):
    rel = {x.attrib['Id']:x.attrib['Target'] for x in ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))}
    for sheet in ET.fromstring(archive.read('xl/workbook.xml')).findall(f'{S}sheets/{S}sheet'):
        if sheet.attrib['name'] == name:
            path = rel[sheet.attrib[f'{R}id']]
            return ET.fromstring(archive.read(path.lstrip('/') if path.startswith('/') else 'xl/'+path))
    return None

def enrich(check, exam, directory):
    profile = profiles.get(exam['id'],{})
    if check['type']=='word.table_rule' and check.get('preserve_rows'):
        w='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        with zipfile.ZipFile(profile['file']) as archive:
            document=ET.fromstring(archive.read('word/document.xml'))
            tables=document.findall('.//'+w+'tbl')
            assert len(tables)==1, 'Row preservation needs a unique source table'
            check['baseline_rows']=[[''.join(t.text or '' for t in cell.iter(w+'t')) for cell in row.findall(w+'tc')] for row in tables[0].findall(w+'tr')[1:]]
    if check.get('baseline') and profile.get('file') and zipfile.is_zipfile(profile['file']):
        with zipfile.ZipFile(profile['file']) as archive:
            if check['type'] == 'excel.fill_rule':
                sheet = check['target'].get('sheet')
                xml = worksheet(archive, sheet)
                cell = next((c for c in xml.iter(S+'c') if c.attrib.get('r') == check['seed']),None)
                formula = cell.find(S+'f') if cell is not None else None
                if formula is not None and formula.text: check['seed_formula'] = '='+formula.text
            if check['type'] == 'excel.shift_rule':
                rows = next(s['rows'] for s in profile['sheets'] if s['name']==check['sheet'])
                cells = {k:v for row in rows for k,v in row.items()}
                expected = []
                for row in range(7,23):
                    for col in ['E','F']:
                        value = cells.get(col+str(row+1))
                        expected.append({'cell':col+str(row),'value':number(value) if value is not None else None})
                check['expected_cells']=expected
    if check['type'] == 'ppt.baseline_geometry_rule' and profile.get('file'):
        shapes=[]
        with zipfile.ZipFile(profile['file']) as archive:
            for path in archive.namelist():
                if re.fullmatch(r'ppt/slides/slide\d+\.xml',path):
                    for shape in ET.fromstring(archive.read(path)).iter(P+'sp'):
                        props=shape.find(f'{P}nvSpPr/{P}cNvPr')
                        size=shape.find(f'{P}spPr/{A}xfrm/{A}ext')
                        if props is not None and size is not None:
                            shapes.append({'name':props.attrib['name'],'height':int(size.attrib['cy'])/12700})
        check['baseline_shapes']=shapes
    if check['type']=='excel.import_rule':
        matches=list(directory.rglob(check['filename']))
        if len(matches)==1 and matches[0].suffix.lower()=='.csv':
            with matches[0].open(encoding='utf-8-sig',newline='') as stream:
                check['expected_rows']=list(csv.reader(stream))
    # Importing slides requires the complete source; missing files stay reviewable.
    if check['type']=='ppt.import_slides_rule':
        candidates=[p for p in directory.rglob('*.pptx') if p.stem.casefold().startswith(Path(check['filename']).stem.casefold()) and str(p)!=profile.get('file')]
        if len(candidates)==1:
            check['expected_slides']=slide_texts(candidates[0])
    return check

def number(value):
    try: return float(value) if '.' in value or 'E' in value.upper() else int(value)
    except (ValueError,TypeError): return value

def slide_texts(file):
    result=[]
    with zipfile.ZipFile(file) as archive:
        rel={x.attrib['Id']:x.attrib['Target'] for x in ET.fromstring(archive.read('ppt/_rels/presentation.xml.rels'))}
        for slide in ET.fromstring(archive.read('ppt/presentation.xml')).findall(f'{P}sldIdLst/{P}sldId'):
            path=rel[slide.attrib[f'{R}id']]
            path=path.lstrip('/') if path.startswith('/') else 'ppt/'+path
            xml=ET.fromstring(archive.read(path)); texts=[]
            for shape in xml.findall(f'{P}cSld/{P}spTree/{P}sp'):
                ph=shape.find(f'{P}nvSpPr/{P}nvPr/{P}ph')
                if ph is not None and ph.get('type') in ('dt','ftr','hdr','sldNum'): continue
                paragraphs=shape.findall(f'{P}txBody/{A}p')
                text='\n'.join(''.join(t.text or '' for t in p.iter(A+'t')) for p in paragraphs)
                if text: texts.append(text)
            result.append('\n'.join(texts))
    return result

ALWAYS_REVIEW={'manual.review','ppt.animation_order_rule','ppt.middle_picture_rule','ppt.import_slides_rule'}
def review_check(c):
    return c['type'] in ALWAYS_REVIEW or c['type']=='ppt.zoom_rule' and c.get('kind')=='summary' or c['type']=='excel.import_rule' and ('expected_rows' not in c or c.get('data_model')) or c['type']=='excel.shift_rule' and 'expected_cells' not in c

catalog={}; audit=[]
for definition in sorted(BANK.rglob('exam.json')):
    exam=json.loads(definition.read_text('utf-8-sig'))
    specs=copy.deepcopy(SPECS[exam['id']])
    assert len(specs)==len(exam['tasks']),exam['id']
    entries=[]
    for index,(task,criteria) in enumerate(zip(exam['tasks'],specs),1):
        criteria=[enrich(c,exam,definition.parent) for c in criteria]
        assert criteria and all(c.get('type') for c in criteria)
        review=any(review_check(c) for c in criteria)
        automated=any(c['type'] not in ALWAYS_REVIEW and not (c['type']=='excel.import_rule' and 'expected_rows' not in c) and not(c['type']=='excel.shift_rule' and 'expected_cells' not in c) for c in criteria)
        status='partial' if review and automated else 'review' if review else 'automatic'
        digest=hashlib.sha256(task['text'].encode('utf-8')).hexdigest()
        entries.append({'questionSha256':digest,'checks':criteria,'gradingStatus':status})
        prompt=QUESTION_PROMPTS.get(exam['id'],{}).get(index)
        if prompt:
            entries[-1]['displayText']=prompt
            if CHECK:
                assert task.get('displayText')==prompt,f"Outdated prompt: {exam['id']} Q{index}"
            else:
                task['displayText']=prompt
                task['title']=prompt if len(prompt)<=78 else prompt[:75]+'…'
        hint=QUESTION_HINTS.get(exam['id'],{}).get(index)
        if hint:
            entries[-1]['displayHint']=hint
            if CHECK:
                assert task.get('displayHint')==hint,f"Outdated hint: {exam['id']} Q{index}"
            else:
                task['displayHint']=hint
        audit.append({'exam':exam['id'],'question':index,'status':status,'hasStarter':bool(exam.get('template')),'text':task['text'],'checks':[c['type'] for c in criteria],'review':[c['reason'] for c in criteria if c['type']=='manual.review']})
        if CHECK:
            assert task['checks']==criteria and task.get('gradingStatus')==status,f"Outdated criteria: {exam['id']} Q{index}"
        else:
            task['checks']=criteria
            task['gradingStatus']=status
            task['gradingReference']='MOS 2019: yêu cầu và hướng dẫn trong giáo trình; dữ liệu đối chiếu từ file thực hành đi kèm nếu có.'
    catalog[exam['id']]=entries
    if not CHECK: definition.write_text(json.dumps(exam,ensure_ascii=False,indent=2)+'\n','utf-8')
assert len(catalog)==66 and len(audit)==402
stats=dict(Counter(row['status'] for row in audit))
if not CHECK:
    (ROOT/'tools/MosCriteria/catalog.json').write_text(json.dumps(catalog,ensure_ascii=False,indent=2)+'\n','utf-8')
    (OUT/'coverage.json').write_text(json.dumps({'counts':stats,'questions':audit},ensure_ascii=False,indent=2)+'\n','utf-8')
print(json.dumps({'projects':len(catalog),'questions':len(audit),'coverage':stats},ensure_ascii=False))
