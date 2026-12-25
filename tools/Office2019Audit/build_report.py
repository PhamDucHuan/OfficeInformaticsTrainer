"""Build one offline, self-contained Vietnamese audit report from completed runs."""
from pathlib import Path
from collections import Counter
from datetime import datetime, timezone, timedelta
import base64
import hashlib
import html
import json
import shutil

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / 'artifacts/office2019-audit-20261211'
def read(path):
    return json.loads(Path(path).read_text('utf-8-sig'))
audit = read(OUT / 'audit.json')
ui = read(OUT / 'ui-audit.json')
edges = read(OUT / 'edge-tests.json')
readonly = read(OUT / 'read-only-tests.json')
questions = audit['Questions']
assert len(questions) == 402 and len({(q['ExamId'],q['Question']) for q in questions}) == 402
assert audit['Native'] == 176 and ui['Total'] == 402
assert sum(q['HasTemplate'] is False for q in questions) == 226
assert sum(bool(e.get('Mismatch')) for e in edges) == 6

suites = []
for label, path, total_key, failure_key in [
    ('Quy tắc chấm: fixture đúng/sai trong Office thật và kiểm tra cấu hình', ROOT/'artifacts/mos-criteria/tests.json', 'observations','failures'),
    ('Word project 1–2: ảnh Square, TOC và Text Box', ROOT/'artifacts/word-project12/results.json', 'checks','failures'),
    ('Word project 3: Accessibility của 5 bảng', ROOT/'artifacts/word-accessibility/results.json', 'checks','failures'),
    ('Đối chiếu giáo trình, dữ liệu gốc và điều hướng project', ROOT/'artifacts/mos-2019-import/test-results.json', 'Total','Failures'),
]:
    data = read(path)
    shutil.copy2(path, OUT / ('regression-' + path.parent.name + '.json'))
    suites.append({'name':label, 'checks':data[total_key], 'failures':data[failure_key]})
assert all(s['failures'] == 0 for s in suites)
counts = Counter(q['GradingStatus'] for q in questions)
def esc(text): return html.escape(str(text if text is not None else ''))
def code(data): return '<pre>' + esc(json.dumps(data,ensure_ascii=False,indent=2)) + '</pre>'
def app_name(app): return {'word':'Word','excel':'Excel','powerpoint':'PowerPoint'}[app]
def group_name(category): return {'practice':'Ôn luyện','mock-1':'Thi thử 1','mock-2':'Thi thử 2'}[category]
def address(q): return f"{app_name(q['App'])} · {group_name(q['Category'])} · Project {q['Project']} · Câu {q['Question']}"
def ref(exam, question):
    q = next(q for q in questions if q['ExamId']==exam and q['Question']==question)
    return f'<a href="#{exam}-q{question}">{esc(address(q))}</a>'
def references(rows): return '<ul>' + ''.join('<li>'+ref(r['Id'],r['Question'])+'</li>' for r in rows) + '</ul>'
chart_edges = [r for r in edges if r.get('Kind')=='grading' and r['Id'].startswith('mos-2019-excel')]
replace_edges = [r for r in edges if r.get('Kind')=='grading' and r['Id'].startswith('mos-2019-word')]
starter_edges = [r for r in edges if r.get('Kind')=='starter']
issue_map = {}
for r in chart_edges: issue_map[(r['Id'],r['Question'])] = 'BUG-01'
for r in replace_edges: issue_map[(r['Id'],r['Question'])] = 'BUG-02'
for i,r in enumerate(starter_edges,3): issue_map[(r['Id'],r['Question'])] = f'BUG-{i:02}'
positive = {('mos-2019-word-practice-01',8),('mos-2019-word-practice-02',4),('mos-2019-word-practice-02',5),('mos-2019-word-practice-03',1)}
ui_by_id = {(r['Id'],r['Question']):r for r in ui['Results']}
changed = [r for r in readonly if r.get('Changed')]
unexpected_baseline = [p for p in audit['Projects'] if not p['GradingPreservesDocument']]
stamp = datetime.now(timezone(timedelta(hours=7))).strftime('%d/%m/%Y %H:%M GMT+7')
parts = [f'''<!doctype html><html lang="vi"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Báo cáo lỗi Office 2019 — MOS Trainer</title>
<style>
:root{{--ink:#203449;--brand:#3e5b98;--muted:#5d6d80;--line:#dce3eb}}*{{box-sizing:border-box}}body{{margin:0;background:#f2f5f9;color:var(--ink);font:15px/1.6 'Segoe UI',Arial,sans-serif}}main{{max-width:1280px;margin:auto;padding:36px 28px 70px}}h1{{font-size:32px;line-height:1.25;margin:0 0 10px}}h2{{font-size:23px;margin-top:36px}}h3{{font-size:19px;margin:0 0 10px}}p{{margin:9px 0}}.muted{{color:var(--muted)}}.panel,article{{background:white;border:1px solid var(--line);border-radius:10px;padding:22px;margin:18px 0}}.notice{{border-left:5px solid #b36a08;background:#fff8e7}}.cards{{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:22px 0}}.card{{padding:18px;background:white;border:1px solid var(--line);border-radius:8px}}.card strong{{font-size:30px;display:block;line-height:1.2}}table{{width:100%;border-collapse:collapse;background:white}}th,td{{border:1px solid var(--line);padding:11px;text-align:left;vertical-align:top}}th{{background:#eaf0f8}}a{{color:#264e96}}.tag{{display:inline-block;background:#eef2f7;padding:2px 9px;border-radius:4px;font-size:12px;margin-right:5px}}.bad{{background:#ffe6e4;color:#922b21}}.warn{{background:#fff1d5;color:#825211}}.good{{background:#e5f3ed;color:#166044}}details{{margin-top:8px}}summary{{cursor:pointer;color:#315694}}pre{{white-space:pre-wrap;overflow-wrap:anywhere;font:12px/1.5 Consolas,monospace;background:#f4f6fa;padding:12px;border-radius:5px;max-height:500px;overflow:auto}}.filters{{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:14px}}input,select{{font:inherit;padding:9px;border:1px solid #aebccc;border-radius:5px;background:white}}input{{flex:1;min-width:240px}}.table-wrap{{overflow:auto}}#matrix{{font-size:13px}}#matrix td:nth-child(1){{min-width:160px}}#matrix td:nth-child(2){{min-width:310px}}#matrix td:nth-child(3){{min-width:220px}}.small{{font-size:13px}}.evidence-image{{width:100%;height:auto;border:1px solid var(--line)}}nav a{{margin-right:15px}}@media(max-width:800px){{.cards{{grid-template-columns:repeat(2,1fr)}}main{{padding:22px 14px}}}}@media print{{body{{background:white}}main{{max-width:none;padding:0}}.filters,nav{{display:none}}article,.panel{{break-inside:avoid}}pre{{max-height:none}}details{{display:block}}}}
</style><main>
<h1>Báo cáo kiểm thử &amp; lỗi Office 2019</h1><p class="muted">MOS Trainer · Ngân hàng đề phiên bản 2019 · Lập lúc {stamp}</p>
<nav><a href="#issues">Lỗi xác nhận</a><a href="#limits">Phạm vi còn thiếu</a><a href="#tests">Các lượt kiểm thử</a><a href="#questions">Tra cứu 402 câu</a></nav>
<div class="panel notice"><strong>Kết luận: có lỗi chấm cần sửa; chưa đủ điều kiện xác nhận mọi đáp án của 402 câu.</strong>
<p>Đã rà soát cấu hình và kiểm thử tích hợp hiển thị/chọn câu cho đủ 402 câu. Đã gọi bộ chấm trên file mẫu của 176 câu bằng Microsoft Office thật; thử thêm các trạng thái đúng/sai có kiểm soát. Không thể thực hiện lượt thao tác chuột/phím trực tiếp vì kết nối Computer Use không hoạt động. 226 câu thiếu file đầu vào nên chưa thể làm trọn bài theo đề.</p>
<p>Báo cáo này ghi nhận hiện trạng; chưa sửa các lỗi sản phẩm vừa phát hiện.</p></div>
<div class="cards"><div class="card"><strong>402</strong>Câu đã rà soát cấu hình &amp; giao diện tích hợp</div><div class="card"><strong>176</strong>Câu gọi chấm trên file mẫu thật</div><div class="card"><strong>6</strong>Câu có lỗi chấm đã tái hiện</div><div class="card"><strong>3</strong>Câu Word mẫu đã có sẵn trạng thái đúng</div></div>
<p><strong>Lưu ý cách đọc kết quả:</strong> file mẫu chưa làm được báo “chưa đúng” là bình thường, không phải lỗi. “Gọi chấm không lỗi API” cũng chưa chứng minh bộ chấm sẽ nhận đúng mọi đáp án hợp lệ. Chỉ các lỗi bên dưới đã có tình huống và bằng chứng tương ứng mới được kết luận là lỗi xác nhận.</p>
<h2 id="issues">Lỗi đã tái hiện</h2>
<article id="BUG-01"><h3>BUG-01 · Excel làm đúng Chart Sheet nhưng không chấm được</h3><span class="tag bad">Cao · 3 câu</span>{references(chart_edges)}
<p><strong>Bước tái hiện:</strong> mở bản sao file mẫu; chuyển biểu đồ thành Chart Sheet đúng tên Fee Chart hoặc Living Online Chart. Với Informatics Exam, giữ đúng Chart Sheet, tắt Legend và đặt các Data Labels chỉ hiển thị Value. Giữ nguyên các biểu đồ khác trong workbook, rồi chấm câu tương ứng.</p>
<p><strong>Mong đợi:</strong> đạt khi Chart Sheet đích đúng yêu cầu. <strong>Thực tế:</strong> bộ chấm trả “Cần đối chiếu thêm: Có nhiều biểu đồ cần chấm; cần xác định đúng đối tượng của câu hỏi.”</p>
<p><strong>Bằng chứng:</strong> khi chỉ giới hạn đối tượng chấm vào chính Chart Sheet đã tạo, giữ nguyên các kiểm tra còn lại, cả ba trường hợp đều đạt. Số biểu đồ nhúng không liên quan còn lại lần lượt là 3, 1 và 2.</p>
<p><strong>Nguyên nhân trong mã:</strong> <code>ExcelRequirementChecks.Resolve</code> vẫn duyệt ChartObjects của worksheet khi target đã có <code>chart_sheet</code>, rồi mới lấy chart sheet theo tên. <code>Chart</code> đòi đúng một đối tượng nên trả trạng thái cần đối chiếu.</p>
<p><strong>Đề xuất:</strong> khi target chỉ định Chart Sheet, chỉ tìm trong <code>Workbook.Charts</code> theo đúng tên; không lấy kèm biểu đồ nhúng. Giữ ca kiểm thử có các biểu đồ khác để tránh lỗi quay lại.</p><details><summary>Bằng chứng chạy thực tế</summary>{code(chart_edges)}</details></article>
<article id="BUG-02"><h3>BUG-02 · Word chấm đúng dù nội dung thay thế bị đặt sai vị trí</h3><span class="tag bad">Cao · 3 câu</span>{references(replace_edges)}
<p><strong>Bước tái hiện:</strong> xác nhận Replace All đúng tại chỗ được chấm đạt. Sau đó, trên bản sao khác/trạng thái kiểm thử, xóa các cụm cũ ở câu văn gốc nhưng thêm cụm mới ở cuối tài liệu thay vì tại vị trí cũ, rồi chấm.</p>
<p><strong>Mong đợi:</strong> không đạt vì nội dung ở câu văn gốc đã bị mất. <strong>Thực tế:</strong> cả ba câu vẫn được báo “Câu này đã làm đúng.”</p>
<p><strong>Nguyên nhân:</strong> tiêu chí chỉ kiểm tra cụm cũ không còn và cụm mới xuất hiện ở đâu đó. Chưa đối chiếu vị trí, ngữ cảnh và số lần thay thế với nội dung nguồn.</p>
<p><strong>Đề xuất:</strong> dựa vào file mẫu để tạo kết quả Replace All mong đợi; so phần văn bản có liên quan, giữ nguyên ngữ cảnh và đủ số lần. Không xác nhận hoàn thành chỉ bằng hai điều kiện tồn tại/không tồn tại.</p><details><summary>Bằng chứng chạy thực tế</summary>{code(replace_edges)}</details></article>''']
starter_explanations = [
    ('Word bài ôn 4 câu 5: đã có Continuous Section Break', 'File mẫu đã có một section bắt đầu ở vị trí 763, đúng điểm bắt đầu tiêu đề MOS 2019; SectionStart = 0 (Continuous). Bộ chấm báo đúng ngay khi mở. Đây là vấn đề trạng thái đầu vào để luyện thao tác, không phải bằng chứng chấm sai.', 'Tạo Starter riêng chưa có ngắt phần tại vị trí này, giữ nguyên tài nguyên gốc.'),
    ('Word bài ôn 5 câu 2: danh sách đã là 1–6', 'Sáu mục danh sách trong file mẫu đã có ListValue lần lượt 1, 2, 3, 4, 5, 6. Người học chưa cần Continue Numbering đã được chấm đúng.', 'Tạo Starter với nhóm ở cột hai bắt đầu lại từ 1, để người học phải nối lại thành 4–6.'),
    ('Word bài ôn 5 câu 4: Keep with next đã bật', 'Tiêu đề Founder Information trong file mẫu đã có KeepWithNext = true. Tắt cờ này trên bản sao thì bộ chấm chuyển sang chưa đúng, cho thấy tiêu chí đang đọc đúng trạng thái có sẵn.', 'Tắt Keep with next trên Starter riêng của bài luyện, giữ nguyên file nguồn.'),
]
for i,(r,(title,body,suggestion)) in enumerate(zip(starter_edges,starter_explanations),3):
    parts.append(f'<article id="BUG-{i:02}"><h3>BUG-{i:02} · {esc(title)}</h3><span class="tag warn">Trung bình · trạng thái file luyện</span><p>{ref(r["Id"],r["Question"])}</p><p>{esc(body)}</p><p><strong>Đề xuất:</strong> {esc(suggestion)}</p><details><summary>Bằng chứng thuộc tính Office</summary>{code(r)}</details></article>')

parts.append('''<h2 id="limits">Giới hạn dữ liệu và phần chưa kiểm chứng hết</h2><article><h3>DATA-01 · Thiếu 44 file thực hành đầu vào, ảnh hưởng 226 câu</h3><span class="tag bad">Cao · chặn làm trọn bài theo mẫu</span>
<p>Thiếu PowerPoint ôn luyện project 1 và 8: 16 câu. Thiếu cả 42 project thi thử: 7 project × 2 bài thi × 3 môn, tổng 210 câu. Đây là kiểm kê theo file được cấu hình trong ngân hàng đề hiện tại; không suy diễn rằng file không tồn tại ở mọi vị trí khác trên máy.</p>
<p>App có thể mở file trắng cho các project này, nhưng file trắng không thay thế được tài liệu/dữ liệu nguồn. Cần bổ sung đúng file starter cùng ảnh, CSV, video, presentation và tài nguyên liên quan trước khi xác nhận các câu này.</p></article>
<article><h3>GRADE-01 · 174 câu chưa có khả năng chấm đầy đủ theo cấu hình</h3>
<p>228 câu gắn nhãn automatic, 134 câu partial và 40 câu review. Có 168 câu chứa tiêu chí manual.review; phần còn lại có tiêu chí tự trả về trạng thái cần đối chiếu. Một câu có tiêu chí chấm không đồng nghĩa mọi yêu cầu đã được xác nhận tự động.</p>
<p>Lý do cụ thể được giữ nguyên trong từng dòng ở bảng 402 câu: thiếu ảnh/tệp đối chiếu; thiếu đối tượng đích rõ ràng; yêu cầu về vị trí/bố cục chưa kiểm tra đủ; hoặc thao tác giao diện/lịch sử thao tác không thể suy ra chỉ từ tài liệu.</p>
<p>Đây là giới hạn phạm vi hiện có. Không coi mọi kết quả “cần đối chiếu thêm” là bộ chấm sai; riêng ba câu Chart Sheet tại BUG-01 đã có bằng chứng chặn chấm sai đối tượng.</p></article>
<article><h3>ENV-01 · Chưa chạy được chuột/phím qua Computer Use</h3>
<p>Đã thử liệt kê ứng dụng, thử lại và reset phiên JavaScript rồi khởi tạo lại; cả ba lần kết nối đều trả lỗi dưới đây. Không có lượt thao tác trực tiếp trên desktop nào được ghi là đạt.</p>
<pre>Computer Use native pipe is unavailable: failed to connect native pipe: The system cannot find the file specified. (os error 2)</pre>
<p>Các ca giao diện trong báo cáo là kiểm thử tích hợp WinForms có bộ mở Office giả lập. Các lượt chấm thật gọi qua chính bộ chấm của app với tài liệu Office thật bằng COM. Cần một lượt kiểm thử người dùng qua giao diện sau khi khôi phục kết nối để kiểm tra Ribbon, hộp thoại, focus và mọi thao tác đầu cuối.</p></article>''')

parts.append('<article><h3>OBS-01 · Theo dõi trạng thái tài liệu khi chỉ chấm</h3>')
if changed:
    parts.append('<p>Lượt kiểm tra lại phát hiện thay đổi Saved/path/độ dài nội dung ở các dòng sau. Cần phân biệt cập nhật nền của Word với tác động do bộ chấm trước khi kết luận lỗi nội dung.</p>'+code(changed))
else:
    parts.append('<p>Lượt mở/chấm ban đầu có hai file Word project 3 và 6 đổi cờ Saved hoặc độ dài nội dung tổng thể. Sau khi gọi Repaginate để ổn định bố cục, kiểm tra lại hai vòng × 8 câu × 2 project (32 lần gọi) không tái hiện thay đổi. Chưa đủ bằng chứng quy lỗi cho bộ chấm; giữ lại dấu vết để theo dõi cập nhật nền của Word.</p>')
parts.append('<p>Hash của cả 22 file starter nguồn không đổi trong lượt quét. Không có tài liệu nguồn nào được dùng làm nơi nhập đáp án thử.</p></article>')

parts.append(f'''<h2 id="tests">Phạm vi và các lượt kiểm thử đã chạy</h2><div class="panel">
<p><strong>Môi trường:</strong> ngân hàng đề MOS 2019; ứng dụng Office thực tế trên máy là Microsoft 365 Click-to-Run, ProductReleaseIds <code>O365ProPlusRetail,O365HomePremRetail</code>, x64, phiên bản <code>16.0.20625.20174</code>. Chưa kiểm chứng trên một bản cài Office 2019 vĩnh viễn riêng biệt.</p>
<table><thead><tr><th>Lượt kiểm tra</th><th>Phạm vi</th><th>Kết quả / giới hạn</th></tr></thead><tbody>
<tr><td>Cấu hình &amp; dữ liệu nhập</td><td>402 câu / 66 project</td><td>Không thiếu nội dung câu, không có loại tiêu chí chưa đăng ký, không thiếu ảnh câu hỏi được khai báo. 44 project thiếu file starter.</td></tr>
<tr><td>Giao diện tích hợp WinForms</td><td>402 câu / 66 project</td><td>402/402 chọn được và hiển thị đúng nội dung; nút Chấm câu này hiện sau khi “mở” hoàn tất và nằm sau Lưu project. Bộ mở Office giả lập; không phải thao tác chuột/phím thực tế.</td></tr>
<tr><td>Gọi bộ chấm trên starter thật</td><td>176 câu / 22 project</td><td>0 ngoại lệ/API lỗi. Ban đầu: 142 chưa đúng, 31 cần đối chiếu, 3 đúng sẵn. Đây là trạng thái file chưa làm, không phải tỷ lệ chấm chính xác.</td></tr>
<tr><td>Ca đáp án thực tế trên file nguồn sao chép</td><td>10 câu có kịch bản cụ thể</td><td>4 câu Word hồi quy đạt; 6 câu có lỗi chấm xác nhận. Ngoài ra 3 câu Word mẫu có sẵn trạng thái đúng.</td></tr>
<tr><td>Giữ ổn định tài liệu sau Repaginate</td><td>32 lần gọi / Word project 3 và 6</td><td>{len(changed)} lần thay đổi Saved/path/độ dài nội dung trong lượt xác minh lại.</td></tr>
''')
for s in suites:
    parts.append(f'<tr><td>{esc(s["name"])}</td><td>{s["checks"]} kiểm tra</td><td>{s["failures"]} kiểm tra thất bại; không thay cho xác nhận mọi đáp án của toàn bộ 402 câu.</td></tr>')
parts.append('''</tbody></table><p class="small muted">Các con số trên là các lớp kiểm thử có giao nhau, không cộng chúng thành số câu độc lập đã làm hoàn chỉnh. “Fixture” là tài liệu kiểm thử có dữ liệu được dựng theo trường hợp cần thử.</p></div>
<h2>Thứ tự xử lý đề xuất</h2><ol><li>Sửa bộ tìm Chart Sheet của Excel, kiểm tra lại ba câu BUG-01 cùng workbook còn nhiều biểu đồ.</li><li>Bổ sung đối chiếu vị trí/ngữ cảnh cho các câu Replace All của Word, dùng các ca sai ở BUG-02 làm hồi quy.</li><li>Chuẩn bị Starter chưa hoàn thành cho ba câu Word tại BUG-03–05.</li><li>Bổ sung 44 file starter và tài nguyên liên quan; hoàn thiện 174 câu chưa chấm đầy đủ.</li><li>Khôi phục Computer Use và chạy lượt thao tác người dùng trên cả ba môn; bổ sung ca đáp án đúng/sai cho các câu chưa có thử nghiệm đầu cuối.</li></ol>
<h2 id="questions">Bảng theo dõi đủ 402 câu</h2><p>Dùng bộ lọc để tìm câu lỗi, câu thiếu file hoặc phần cần đối chiếu. Mở “Chi tiết” để xem hướng dẫn, tiêu chí và thông báo gốc.</p>
<div class="filters"><input id="search" placeholder="Tìm nội dung, project, số câu, mã lỗi…" aria-label="Tìm câu hỏi"><select id="app"><option value="">Cả ba môn</option><option value="word">Word</option><option value="excel">Excel</option><option value="powerpoint">PowerPoint</option></select><select id="state"><option value="">Tất cả trạng thái</option><option value="bug">Có lỗi xác nhận</option><option value="missing">Thiếu file đầu vào</option><option value="partial">Partial / review</option><option value="native">Đã gọi chấm trên starter thật</option><option value="positive">Có ca đáp án đúng/sai đạt hồi quy</option></select></div><p id="count" class="small muted">402 / 402 câu</p><div class="table-wrap"><table id="matrix"><thead><tr><th>Môn / project / câu</th><th>Yêu cầu</th><th>Phạm vi &amp; kết quả</th></tr></thead><tbody>''')
for q in sorted(questions,key=lambda q:({'word':0,'excel':1,'powerpoint':2}[q['App']],q['Category'],q['Project'],q['Question'])):
    key=(q['ExamId'],q['Question']); bug=issue_map.get(key); flags=[]
    if bug: flags.append('bug')
    if not q['HasTemplate']: flags.append('missing')
    if q['GradingStatus']!='automatic': flags.append('partial')
    if q['NativeChecked']: flags.append('native')
    if key in positive: flags.append('positive')
    status=[]
    if bug: status.append(f'<a class="tag bad" href="#{bug}">{bug}</a>')
    if not q['HasTemplate']: status.append('<span class="tag warn">Thiếu starter</span>')
    if key in positive: status.append('<span class="tag good">Hồi quy đúng/sai đạt</span>')
    status.append('<p>Giao diện tích hợp: '+('đạt' if ui_by_id[key]['Passed'] else 'lỗi')+'.</p>')
    status.append('<p>Tiêu chí: '+esc(q['GradingStatus'])+'.</p>')
    if q['NativeChecked']:
        initial='đúng sẵn' if q['BaselinePassed'] is True else 'chưa đúng (starter chưa làm)' if q['BaselinePassed'] is False else 'cần đối chiếu'
        status.append('<p>Chấm trên starter thật: '+initial+'.</p>')
    else: status.append('<p>Chưa làm/chấm trọn câu trên dữ liệu nguồn.</p>')
    details={'Nguồn':q['Source'],'Hướng dẫn':q['Hint'],'Thông báo trên starter':q['Message'],'Phần cần đối chiếu':q['ManualReasons'],'Tiêu chí gốc':q['Checks'],'Lỗi API':q['ApiIssue'],'Ngoại lệ':q['ExecutionException']}
    search=' '.join([address(q),q['Prompt'],bug or '',q['ExamId']])
    parts.append(f'<tr id="{q["ExamId"]}-q{q["Question"]}" data-app="{q["App"]}" data-state="{" ".join(flags)}" data-search="{esc(search.lower())}"><td>{esc(address(q))}<br><span class="small muted">{esc(q["ExamId"])}</span></td><td>{esc(q["Prompt"])}<details><summary>Chi tiết</summary>{code(details)}</details></td><td>{"".join(status)}</td></tr>')
parts.append('''</tbody></table></div><h2>Dấu vết và tính độc lập của báo cáo</h2><div class="panel"><p>File HTML này chứa toàn bộ bảng câu hỏi, các thông báo và bằng chứng tái hiện quan trọng; không cần mạng hay tải dữ liệu ngoài. Dữ liệu thô và mã chạy lưu trong thư mục <code>artifacts/office2019-audit-20261211</code>, các công cụ <code>tools/Office2019Audit</code>, <code>tools/Office2019UiAudit</code>, <code>tools/Office2019EdgeTests</code>.</p><p>Không có ca nào được coi là đạt chỉ vì tài liệu mở được, vì có tiêu chí, hoặc vì bộ chấm không ném ngoại lệ. Các trường hợp chưa đủ bằng chứng được giữ trạng thái chưa kiểm chứng.</p></div>
<script>
const rows=[...document.querySelectorAll('#matrix tbody tr')];
function filter(){const text=document.querySelector('#search').value.toLocaleLowerCase('vi').trim(),app=document.querySelector('#app').value,state=document.querySelector('#state').value;let count=0;for(const row of rows){const visible=(!app||row.dataset.app===app)&&(!state||row.dataset.state.split(' ').includes(state))&&(!text||row.dataset.search.includes(text));row.hidden=!visible;if(visible)count++}document.querySelector('#count').textContent=count+' / '+rows.length+' câu'}
for(const id of ['search','app','state'])document.getElementById(id).addEventListener('input',filter);
window.addEventListener('hashchange',()=>{const target=document.getElementById(decodeURIComponent(location.hash.slice(1)));if(target&&target.tagName==='TR'){document.querySelector('#search').value='';document.querySelector('#app').value='';document.querySelector('#state').value='';filter();target.scrollIntoView({block:'center'});}});
</script></main></html>''')
report=ROOT/'Bao_cao_loi_Office_2019.html'
report.write_text(''.join(parts),encoding='utf-8')
summary={'report':str(report),'questions':402,'native':176,'missing_starters':44,'missing_source_questions':226,'confirmed_grading_questions':6,'already_completed_starter_questions':3,'ui_failures':ui['Failures'],'suite_checks':sum(s['checks'] for s in suites),'read_only_changes_after_repagination':len(changed),'sha256':hashlib.sha256(report.read_bytes()).hexdigest()}
(OUT/'report-summary.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps(summary,ensure_ascii=False,indent=2))
