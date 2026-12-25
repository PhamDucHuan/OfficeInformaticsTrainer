from html.parser import HTMLParser
from pathlib import Path
import json
import re

root = Path(__file__).resolve().parents[2]
report = root / 'Bao_cao_loi_Office_2019.html'
text = report.read_text('utf-8')
ids = re.findall(r' id="([^"]+)"', text)
links = re.findall(r'href="#([^"]+)"', text)
rows = re.findall(r'<tr id="mos-2019-', text)
assert len(rows) == 402 and text.count('data-app=') == 402
assert len(ids) == len(set(ids))
assert all(link in ids for link in links)
resources = re.findall(r'(?:src|href)="([^"]+)"', text)
assert all(url.startswith('#') or url.startswith('data:') for url in resources)
HTMLParser().feed(text)
script = text.split('<script>')[1].split('</script>')[0]
(root / 'artifacts/office2019-audit-20261211/report-script.js').write_text(script, encoding='utf-8')
print(json.dumps({'report_bytes':report.stat().st_size,'question_rows':len(rows),'unique_ids':len(ids),'valid_internal_links':len(links),'external_dependencies':0}))
