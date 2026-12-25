from pathlib import Path
r=Path('D:/UNITY/APPMOSTrainer')
p=r/'tools/MosCriteria/criteria_specs.py';s=p.read_text('utf-8');i=s.index("set_project('word','practice',6,");j=s.index("set_project('word','practice',7,",i)
s=s[:i]+'''set_project('word','practice',6,
 ART('artisticPencilSketch',name='Picture 1'),
 C('word.border_rule',width=24,theme_color=5,color_name='Red, Accent 1'),
 LIST(text='Update knowledge for free',count=3,list='bullet',character=0x25B8,bullet_font='Segoe UI Emoji'),
 PROP('Category','bikes'),[NO('community'),YES('connectivity')],
 C('word.logo_link_rule',target=WS(shape='picture',name='Picture 1'),address='https://www.facebook.com/profile.php?id=61582683428787&locale=vi_VN'),
 C('word.clear_format_rule',text='awarded to'),
 C('office.export',filename='Cert.dotx',folder='MOSTrainer'))
'''+s[j:]
lines=s.splitlines();seen=0
for i,line in enumerate(lines):
 if line.startswith(" 'mos-2019-word-practice-06':"):
  lines[i] = (" 'mos-2019-word-practice-06': {6: 'Thêm Hyperlink vào logo góc trên bên phải đến https://www.facebook.com/profile.php?id=61582683428787&locale=vi_VN', 8: 'Lưu bản sao Word Template không hỗ trợ Macro tên Cert.dotx vào thư mục MOSTrainer trong Documents. Đổi đường dẫn bằng nút Thư mục lưu….'}," if seen==0 else " 'mos-2019-word-practice-06': {6: 'Chọn logo góc trên bên phải → Ctrl+K → Address: https://www.facebook.com/profile.php?id=61582683428787&locale=vi_VN → OK.', 7: 'Chọn awarded to → Home → Clear All Formatting. Bộ chấm dùng định dạng mặc định của style tại đoạn; style Normal của file này có thể vẫn nghiêng.', 8: 'F12 → Word Template (*.dotx) → tên Cert.dotx → lưu vào đường dẫn hiện dưới đề, mặc định thư mục MOSTrainer bên Documents. Bấm Thư mục lưu… để đổi đường dẫn.'},")
  seen+=1
p.write_text('\n'.join(lines)+'\n','utf-8')
p=r/'MosTrainer/UI/StudyProjectForm.cs';s=p.read_text('utf-8');lines=s.splitlines()
for i,line in enumerate(lines):
 if 'private readonly Button _exportFolder' in line: lines[i]='    private readonly Button _exportFolder = Theme.Button("Thư mục lưu…");'
 if '_exportFolder.AccessibleName =' in line: lines[i]='        _exportFolder.AccessibleName = "Đổi thư mục lưu MOSTrainer";'
 if 'using var picker = new FolderBrowserDialog' in line: lines[i]='            using var picker = new FolderBrowserDialog { Description = "Chọn thư mục lưu Cert.dotx", SelectedPath = ExportFolderSettings.Folder, ShowNewFolderButton = true };'
 if 'catch (Exception ex) { MessageBox.Show(this, ex.Message,' in line: lines[i]='                catch (Exception ex) { MessageBox.Show(this, ex.Message, "Không đổi được thư mục lưu"); }'
 if 'if (_exportFolder.Visible) _text.Text +=' in line: lines[i]='        if (_exportFolder.Visible) _text.Text += "\\n\\nThư mục lưu hiện tại: " + ExportFolderSettings.Folder + "\\nBấm Thư mục lưu… để đổi đường dẫn.";'
p.write_text('\n'.join(lines)+'\n','utf-8')
p=r/'MosTrainer/Grading/WordRequirementExtras.cs';s=p.read_text('utf-8');lines=s.splitlines()
for i,line in enumerate(lines):
 if 'CheckResult.Fail("Page Border' in line: lines[i]='                    return CheckResult.Fail("Page Border phải đủ bốn cạnh Box, nét liền, độ dày 3 pt.");'
 if 'if (!correct || tinted)' in line: lines[i]='                if (!correct || tinted) return CheckResult.Fail("Màu Page Border phải là Red, Accent 1 của theme hiện tại, không chọn biến thể sáng/tối.");'
p.write_text('\n'.join(lines)+'\n','utf-8')
p=r/'MosTrainer/Grading/MosRequirementChecks.cs';s=p.read_text('utf-8');lines=s.splitlines()
for i,line in enumerate(lines):
 if 'if (file == null && a.Str("folder")' in line: lines[i]='        if (file == null && a.Str("folder") == "MOSTrainer") return CheckResult.Fail("Chưa thấy " + expected + " tại " + ExportFolderSettings.Folder + ". Lưu đúng thư mục hoặc bấm Thư mục lưu để đổi đường dẫn.");'
p.write_text('\n'.join(lines)+'\n','utf-8')
p=r/'tools/CertificateTests/Program.cs';s=p.read_text('utf-8').replace('dynamic picture=doc.InlineShapes[1];','dynamic picture=null;');p.write_text(s,'utf-8')
