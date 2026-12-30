
"""Summarize evidence from the last full --office run. Never count a blank rejection as a positive test."""
import collections
import csv
import json
from pathlib import Path

root = Path(__file__).resolve().parents[2]
output = root / 'artifacts' / 'mos2016-audit'
names = {'word': 'Word', 'excel': 'Excel', 'powerpoint': 'PowerPoint'}


def read_rows(file):
    for line in (output / file).read_text(encoding='utf-8-sig').splitlines():
        item = json.loads(line)
        yield (item['App'], item['ProjectNumber'], item['q']), item


def save(file, records):
    with (output / file).open('w', encoding='utf-8-sig', newline='') as stream:
        writer = csv.DictWriter(stream, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(records)
    print(file, len(records), collections.Counter(row['Môn'] for row in records))


tests = collections.defaultdict(set)
for key, item in read_rows('baseline-cases.jsonl'):
    if item['kind'] == 'scenario':
        tests[key].add('positive' if item['passed'] else 'negative')
    else:
        tests[key].add('formula')
        if item['passed']:
            tests[key].add('positive')

baseline = dict(read_rows('baseline.jsonl'))
rows = []
missing = []
pending = []
review = []
original = Path(__file__).with_name('focus.json')
selected = {
    int(count): {(group['app'], group['project'], q)
                 for group in groups for q in group['questions']}
    for count, groups in json.loads(original.read_text('utf8')).items()
}
focus = {count: [] for count in selected}

for app, name in names.items():
    for path in sorted((root/'MosTrainer'/'Exams'/'mos-2016'/app).glob('practice/*/exam.json')):
        exam = json.loads(path.read_text('utf-8-sig'))
        n = int(path.parent.name.split('-')[-1])
        for q, task in enumerate(exam['tasks'], 1):
            key = app,n,q
            item = baseline.pop(key)
            checks = task['checks']
            cases = tests[key]
            yes = lambda flag: 'Có' if flag else 'Không'
            layout = any(c['type']=='2016.layout' for c in checks)
            live = any(c.get('live') for c in checks)
            automatic = task['gradingStatus']=='automatic' and checks and all(c['type']!='manual.review' for c in checks)
            positive = 'positive' in cases
            risk = []
            if not automatic:
                risk.append('Thiếu tiêu chí')
            if item['RequiresReview']:
                risk.append('Có tiêu chí cần đối chiếu khi mở tệp mẫu')
            if item['Passed'] is not False:
                risk.append('Cần xem lại kết quả tệp chưa làm')
            if layout:
                risk.append('So bố cục PDF, có ngưỡng cần đối chiếu')
            if not positive:
                risk.append('Chưa có bài đúng trọn câu trong lần chạy này')
            if live:
                risk.append('Chấm ngay sau thao tác')
            row = {
                'Môn': name, 'Project': n, 'Câu': q, 'Yêu cầu': task['text'],
                'Đã cấu hình chấm tự động': yes(automatic),
                'Số tiêu chí':len(checks),
                'Tệp chưa làm': {True:'Được điểm',False:'Không được điểm',None:'Chờ đối chiếu'}[item['Passed']],
                'Đã thử đạt toàn bộ tiêu chí':yes(positive),
                'Đã thử công thức đúng và sai':yes('formula' in cases),
                'Có tình huống không đạt ngoài tệp gốc':yes('negative' in cases or 'formula' in cases),
                'Cần chấm ngay':yes(live),
                'Lưu ý':' | '.join(risk),
                'Tiêu chí':', '.join(c['type']+('/'+c['mode'] if c.get('mode') else '') for c in checks),
            }
            rows.append(row)
            for count, keys in selected.items():
                if key in keys:
                    focus[count].append(row)
            if not automatic:
                missing.append(row)
            if not positive:
                pending.append(row)
            if layout or item['RequiresReview'] or not automatic or item['Passed'] is not False:
                review.append(row)

if len(rows)!=1475 or baseline or any(len(group)!=count for count, group in focus.items()):
    raise SystemExit('Chạy lại toàn bộ bộ kiểm thử --office trước khi xuất báo cáo.')
save('kiem-thu-mos-2016.csv',rows)
save('chua-thu-bai-dung.csv',pending)
save('can-doi-chieu.csv',review)
save('thieu-tieu-chi.csv',missing)
for count, group in focus.items():
    save(f'tu-cham-{count}-cau.csv',group)
    save(f'can-thu-them-{count}.csv',[r for r in group if r['Đã thử đạt toàn bộ tiêu chí']=='Không'])
