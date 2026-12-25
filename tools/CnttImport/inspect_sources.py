import json
import re
import sys
from pathlib import Path
sys.stdout.reconfigure(encoding='utf-8')

workspace = Path(sys.argv[1]).resolve()
sys.path.insert(0, str(workspace / 'artifacts/cntt-import/python-deps'))
import pymupdf

roots = {'cntt-basic': Path(sys.argv[2]), 'cntt-advanced': Path(sys.argv[3])}
output = workspace / 'artifacts/cntt-import'
output.mkdir(parents=True, exist_ok=True)
records = []
for program, root in roots.items():
    for index, path in enumerate(sorted(root.rglob('*.pdf')), 1):
        with pymupdf.open(path) as doc:
            pages = [page.get_text(sort=True) for page in doc]
            record = {'program': program, 'path': str(path), 'relative': str(path.relative_to(root)), 'pages': len(pages), 'texts': pages}
            records.append(record)
            text_file = output / f'{program}-{index:02}.txt'
            text_file.write_text('\n\n'.join(f'=== TRANG {n + 1} ===\n{text}' for n, text in enumerate(pages)), encoding='utf-8')
            if index <= 2 or index == 5 and program == 'cntt-basic':
                doc[0].get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5)).save(output / f'{program}-{index:02}-page-1.png')
        heads = [line.strip() for text in pages for line in text.splitlines() if re.search(r'(?i)(windows|word|excel|powerpoint|phần|bài\s*[1-4]\b)', line)]
        print(json.dumps({'program': program, 'index': index, 'file': path.name, 'pages': len(pages), 'chars': sum(map(len, pages)), 'heads': heads[:12]}, ensure_ascii=False))
(output / 'source-pdfs.json').write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding='utf-8')
