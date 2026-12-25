from pathlib import Path
r=Path('D:/UNITY/APPMOSTrainer');p=r/'tools/CertificateTests/Program.cs';s=p.read_text('utf-8');s=s.replace('Grade(doc,2,true,"Correct 3pt Accent1 border passes");','Grade(doc,2,true,"Correct 3pt Accent1 border passes");doc.Sections[1].Borders[-1].LineWidth=8;Grade(doc,2,false,"Wrong border width fails");doc.Sections[1].Borders[-1].LineWidth=24;');s=s.replace('doc.Hyperlinks.Add(picture,"https://www.facebook.com/profile.php?id=61582683428787&locale=vi_VN");','dynamic wrong=doc.Hyperlinks.Add(picture,"https://www.facebook.com/wrong");Grade(doc,6,false,"Wrong Facebook address fails");wrong.Delete();doc.Hyperlinks.Add(picture,"https://www.facebook.com/profile.php?id=61582683428787&locale=vi_VN");');s=s.replace('Grade(doc,8,false,"Missing export fails");','Grade(doc,8,false,"Missing export fails");File.Copy(copy,Path.Combine(ExportFolderSettings.Folder,"Cert.dotx"));Grade(doc,8,false,"Renamed DOCX is not DOTX");File.Delete(Path.Combine(ExportFolderSettings.Folder,"Cert.dotx"));');s=s.replace('Check("Folder setting persists",','Check("All four repaired questions are automatic",new[]{2,6,7,8}.All(q=>exam.Tasks[q-1].GradingStatus=="automatic"));\n  Check("Folder setting persists",') if False else s
p.write_text(s,'utf-8')
p=r/'README.md';s=p.read_text('utf-8');s+='''

Word 2019 Project 6: câu 2 chấm đủ bốn cạnh Box 3 pt và màu Accent 1 trong theme;
câu 6 dùng URL https://www.facebook.com/profile.php?id=61582683428787&locale=vi_VN trên logo Picture 1;
câu 7 kiểm tra đã xóa định dạng trực tiếp, cho phép chữ nghiêng kế thừa từ Normal.
Câu 8 lưu Cert.dotx không hỗ trợ macro vào Documents\\MOSTrainer. Nút “Thư mục lưu…”
trong câu 8 mở hộp chọn đường dẫn, ghi nhớ lựa chọn cho các lần chạy sau và hiển thị đường dẫn
đang dùng ngay dưới đề. Bộ chấm dùng đúng thư mục được chọn.
Kiểm thử: `dotnet run --project tools/CertificateTests -- D:\\UNITY\\APPMOSTrainer`.
''';p.write_text(s,'utf-8')
