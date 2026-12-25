"""Read starter package structure without opening or changing the Office documents."""
from pathlib import Path
import json
import zipfile
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / 'artifacts' / 'mos-criteria'
OUT.mkdir(parents=True, exist_ok=True)
S = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'

profiles = {}
for definition in sorted((ROOT / 'MosTrainer' / 'Exams' / 'mos-2019').rglob('exam.json')):
    exam = json.loads(definition.read_text(encoding='utf-8-sig'))
    starter = definition.parent / exam.get('template', '')
    if not exam.get('template') or not starter.is_file():
        continue
    profile = {'file': str(starter), 'app': exam['app']}
    if not zipfile.is_zipfile(starter):
        profiles[exam['id']] = {**profile, 'legacy_binary': True}
        print('LEGACY', exam['id'], starter)
        continue
    with zipfile.ZipFile(starter) as archive:
        if exam['app'] == 'excel':
            strings = []
            if 'xl/sharedStrings.xml' in archive.namelist():
                strings = [''.join(x.itertext()) for x in ET.fromstring(archive.read('xl/sharedStrings.xml'))]
            workbook = ET.fromstring(archive.read('xl/workbook.xml'))
            relationships = {x.attrib['Id']: x.attrib['Target'] for x in ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))}
            profile['names'] = {x.attrib['name']: x.text for x in workbook.findall(f'{S}definedNames/{S}definedName')}
            profile['sheets'] = []
            for sheet in workbook.findall(f'{S}sheets/{S}sheet'):
                target = relationships[sheet.attrib[f'{R}id']]
                target = target.lstrip('/') if target.startswith('/') else 'xl/' + target
                if '/worksheets/' not in target:
                    profile['sheets'].append({'name': sheet.attrib['name'], 'chart_sheet': True})
                    continue
                xml = ET.fromstring(archive.read(target))
                rows = []
                for row in xml.findall(f'{S}sheetData/{S}row'):
                    cells = {}
                    for cell in row:
                        value = cell.find(f'{S}v')
                        text = value.text if value is not None else ''.join(cell.find(f'{S}is').itertext()) if cell.find(f'{S}is') is not None else ''
                        if cell.attrib.get('t') == 's' and text:
                            text = strings[int(text)]
                        if text:
                            cells[cell.attrib['r']] = text
                    if cells:
                        rows.append(cells)
                profile['sheets'].append({'name': sheet.attrib['name'], 'rows': rows})
            profile['tables'] = []
            for name in archive.namelist():
                if name.startswith('xl/tables/table') and name.endswith('.xml'):
                    table = ET.fromstring(archive.read(name))
                    profile['tables'].append({'name': table.attrib.get('name'), 'ref': table.attrib.get('ref'), 'columns': [c.attrib.get('name') for c in table.findall(f'{S}tableColumns/{S}tableColumn')]})
        elif exam['app'] == 'word':
            document = ET.fromstring(archive.read('word/document.xml'))
            profile['paragraphs'] = [''.join(t.text or '' for t in p.iter(f'{W}t')) for p in document.iter(f'{W}p')]
            profile['tables'] = [[[''.join(t.text or '' for t in cell.iter(f'{W}t')) for cell in row.findall(f'{W}tc')] for row in table.findall(f'{W}tr')] for table in document.iter(f'{W}tbl')]
            profile['shapes'] = [{'tag': x.tag.split('}')[-1], **x.attrib} for x in document.iter() if x.tag.endswith('}docPr')]
            profile['footnotes'] = []
            if 'word/footnotes.xml' in archive.namelist():
                profile['footnotes'] = [''.join(t.text or '' for t in n.iter(f'{W}t')) for n in ET.fromstring(archive.read('word/footnotes.xml')) if int(n.attrib.get(f'{W}id', '0')) > 0]
        else:
            profile['slides'] = []
            for name in sorted((n for n in archive.namelist() if __import__('re').fullmatch(r'ppt/slides/slide\d+\.xml', n)), key=lambda n: int(__import__('re').search(r'(\d+)\.xml', n).group(1))):
                slide = ET.fromstring(archive.read(name))
                shapes = []
                for shape in slide.findall(f'{P}cSld/{P}spTree/*'):
                    prop = next((x for x in shape.iter() if x.tag == f'{P}cNvPr'), None)
                    if prop is None:
                        continue
                    ph = next(shape.iter(f'{P}ph'), None)
                    shapes.append({'id': prop.attrib['id'], 'name': prop.attrib.get('name'), 'text': '\n'.join(t.text or '' for t in shape.iter(f'{A}t')), 'kind': shape.tag.split('}')[-1], 'placeholder': ph.attrib if ph is not None else None})
                profile['slides'].append({'number': int(__import__('re').search(r'(\d+)\.xml', name).group(1)), 'shapes': shapes})
        profiles[exam['id']] = profile
(OUT / 'template-profiles.json').write_text(json.dumps(profiles, ensure_ascii=False, indent=2), encoding='utf-8')
for key, p in profiles.items():
    if p['app'] == 'excel' and 'sheets' in p:
        print(key, 'SHEETS', [s['name'] for s in p['sheets']], 'TABLES', p['tables'])
