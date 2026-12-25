"""Import supplied CNTT papers as combined sets, retaining authoritative page images."""
import hashlib
import json
import re
import shutil
import sys
import unicodedata
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')
workspace = Path(sys.argv[1]).resolve()
sys.path.insert(0, str(workspace / 'artifacts/cntt-import/python-deps'))
import pymupdf

audit = workspace / 'artifacts/cntt-import'
records = json.loads((audit / 'source-pdfs.json').read_text(encoding='utf-8'))
names = {'windows': 'Windows', 'word': 'Word', 'excel': 'Excel', 'powerpoint': 'PowerPoint'}

def norm(value):
    return ''.join(c for c in unicodedata.normalize('NFD', value.lower().replace('đ', 'd')) if unicodedata.category(c) != 'Mn')

def basic_order(record):
    match = re.search(r'luyen\s*de\s*(\d+)', norm(Path(record['path']).parent.name))
    return int(match[1]) if match else 5

def detect_markers(doc):
    result = []
    for page_index, page in enumerate(doc):
        for block in page.get_text('dict')['blocks']:
            for line in block.get('lines', []):
                text = norm(''.join(span['text'] for span in line['spans']).strip())
                match = re.match(r'^(?:[abcivx]+)[.\)]\s*(?:phan\s*)?(?:microsoft\s*)?(windows|word|excel|powerpoint)\b', text)
                if match:
                    result.append((page_index, max(0, line['bbox'][1] - 3), match[1]))
                elif re.match(r'^phan\s+[abc][.:]', text):
                    app = 'word' if 'van ban' in text else 'excel' if 'ban tinh' in text else 'powerpoint' if 'powerpoint' in text else None
                    if app:
                        result.append((page_index, max(0, line['bbox'][1] - 3), app))
    return sorted(result)

def sections(doc, record):
    filename = Path(record['path']).name
    if filename in ('Luyen De 1.pdf', 'LuyenDe2.pdf'):
        # These originals contain raster pages with selectable marking annotations only.
        # Boundaries were checked against complete rendered pages, not inferred from annotations.
        split_word, split_powerpoint = (338, 330) if filename == 'Luyen De 1.pdf' else (298, 305)
        return {
            'windows': [(0, 122, split_word)], 'word': [(0, split_word, 800)],
            'excel': [(1, 40, split_powerpoint)], 'powerpoint': [(1, split_powerpoint, 800)]
        }, True
    markers = detect_markers(doc)
    expected = {'word', 'excel', 'powerpoint'} | ({'windows'} if record['program'] == 'cntt-basic' and filename != 'DE_THI.pdf' else set())
    if {m[2] for m in markers} != expected or len(markers) != len(expected):
        raise ValueError(f'Unrecognized section structure in {record["path"]}: {markers}')
    result = {app: [] for app in expected}
    for index, (start_page, start_y, app) in enumerate(markers):
        end_page, end_y = (markers[index + 1][:2] if index + 1 < len(markers) else (len(doc) - 1, doc[-1].rect.height))
        for page_index in range(start_page, end_page + 1):
            top = start_y if page_index == start_page else 0
            bottom = end_y if page_index == end_page else doc[page_index].rect.height
            if bottom - top > 10:
                result[app].append((page_index, top, bottom))
    return result, False

def pick_template(folder, app):
    extensions = {'word': {'.docx', '.doc'}, 'excel': {'.xlsx', '.xls'}, 'powerpoint': {'.pptx', '.ppt'}}
    candidates = [p for p in folder.rglob('*') if p.is_file() and p.suffix.lower() in extensions[app]
                  and 'goi y' not in norm(p.name) and not p.name.startswith('~$')]
    if not candidates:
        return ''
    def score(path):
        key = norm(str(path.relative_to(folder)))
        return ((20 if 'mau' in key or '\\de_thi\\' in '\\' + key else 0)
                + (12 if 'dlthiexcel' in key or 'dulieu_excel' in key or 'du_lieu_excel' in key or 'dulieuexcel' in key else 0)
                + (5 if app == 'excel' and 'excel' in key else 0)
                - (30 if path.name == 'DE_THI.docx' else 0))
    selected = sorted(candidates, key=lambda p: (-score(p), str(p)))[0]
    return 'Resources/' + selected.relative_to(folder).as_posix()

inventory = []
for program in ('cntt-basic', 'cntt-advanced'):
    papers = [r for r in records if r['program'] == program and 'trac nghiem' not in norm(r['relative'])]
    if program == 'cntt-basic': papers.sort(key=basic_order)
    for number, record in enumerate(papers, 1):
        source = Path(record['path'])
        target = workspace / 'MosTrainer/Exams' / program / f'de-{number:02}'
        resource_target = target / 'Resources'
        target.mkdir(parents=True, exist_ok=True)
        resource_target.mkdir(exist_ok=True)
        for file in source.parent.rglob('*'):
            if file.is_file() and not file.name.startswith('~$'):
                destination = resource_target / file.relative_to(source.parent)
                destination.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(file, destination)
        required = ('windows', 'word', 'excel', 'powerpoint') if program == 'cntt-basic' else ('word', 'excel', 'powerpoint')
        with pymupdf.open(source) as doc:
            fragments, raster = sections(doc, record)
            imported_sections = []
            for app in required:
                images, texts, source_pages = [], [], []
                for image_number, (page_index, top, bottom) in enumerate(fragments.get(app, []), 1):
                    page = doc[page_index]
                    clip = pymupdf.Rect(0, top, page.rect.width, bottom)
                    image_relative = f'Images/{app}-{image_number:02}.png'
                    image_path = target / image_relative
                    image_path.parent.mkdir(exist_ok=True)
                    page.get_pixmap(matrix=pymupdf.Matrix(1.6, 1.6), clip=clip).save(image_path)
                    images.append(image_relative)
                    source_pages.append(page_index + 1)
                    if not raster: texts.append(page.get_text(clip=clip, sort=True).strip())
                text = '\n\n'.join(t for t in texts if t)
                if images and raster:
                    text = f'Thực hiện toàn bộ yêu cầu phần {names[app]} trong hình đề gốc. PDF nguồn của phần này ở dạng ảnh; chọn tab Mẫu đề gốc để đọc chính xác các câu hỏi và mẫu định dạng, có thể phóng to 125–200%.'
                tasks = [] if not images else [{
                    'title': f'Nội dung và yêu cầu phần {names[app]}',
                    'text': text, 'hint': '', 'checks': [], 'images': images,
                    'sourceReference': f'{source.name}, trang ' + ', '.join(map(str, source_pages))
                }]
                imported_sections.append({
                    'app': app, 'description': f'Phần {names[app]} theo đề gốc.' if images else f'Đề nguồn chưa có phần {names[app]}; chờ bổ sung, không tự tạo yêu cầu.',
                    'resourcesFolder': 'Resources', 'sourceReference': source.name,
                    'template': pick_template(source.parent, app) if app != 'windows' else '', 'tasks': tasks
                })
        label = 'CNTT cơ bản' if program == 'cntt-basic' else 'CNTT nâng cao'
        source_label = source.parent.name
        title = f'Đề {number} – {source_label}'
        exam = {
            'id': f'{program}-de-{number:02}', 'program': program, 'app': 'combined',
            'title': title, 'description': f'Bộ đề {label} kết hợp ' + ', '.join(names[app] for app in required) + '. Nội dung và hình mẫu giữ theo PDF nguồn; tự luyện, chưa chấm tự động.',
            'studyOnly': True, 'timeMinutes': 90 if program == 'cntt-basic' and number != 5 else 120 if program == 'cntt-advanced' else 0,
            'sourceReference': source.name, 'resourcesFolder': 'Resources', 'sections': imported_sections
        }
        (target / 'exam.json').write_text(json.dumps(exam, ensure_ascii=False, indent=2), encoding='utf-8')
        inventory.append({
            'id': exam['id'], 'program': program, 'title': title, 'source': str(source),
            'sourceSha256': hashlib.sha256(source.read_bytes()).hexdigest(), 'sourcePages': record['pages'],
            'rasterSource': raster, 'sections': [{'app': s['app'], 'hasContent': bool(s['tasks']), 'template': s['template'], 'images': sum(len(t['images']) for t in s['tasks'])} for s in imported_sections]
        })
        print(json.dumps({'id': exam['id'], 'sections': len(imported_sections), 'contentSections': sum(bool(s['tasks']) for s in imported_sections), 'images': sum(len(t['images']) for s in imported_sections for t in s['tasks'])}, ensure_ascii=False))

supplementary = workspace / 'MosTrainer/Exams/cntt-advanced/tai-lieu-trac-nghiem'
supplementary.mkdir(exist_ok=True)
for record in records:
    if 'trac nghiem' in norm(record['relative']): shutil.copy2(record['path'], supplementary / Path(record['path']).name)
(audit / 'import-manifest.json').write_text(json.dumps({'sets': inventory, 'supplementaryPdfs': 8}, ensure_ascii=False, indent=2), encoding='utf-8')
print(f'Imported {len(inventory)} combined exam sets. Original source PDFs and companion files copied without edits.')
