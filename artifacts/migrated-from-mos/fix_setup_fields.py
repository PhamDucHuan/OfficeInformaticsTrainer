from pathlib import Path
r=Path('D:/UNITY/APPMOSTrainer')
p=r/'MosTrainer/UI/MosExamVisuals.cs';s=p.read_text('utf-8').replace('page.Controls.Add(_mode, 1, 2);','_mode.Dock = DockStyle.Fill; _mode.MinimumSize = new Size(180, 0); page.Controls.Add(_mode, 1, 2);').replace('_student.Text = student; page.Controls.Add(_student, 1, 3);','_student.Text = student; _student.Dock = DockStyle.Fill; _student.MinimumSize = new Size(180, 0); page.Controls.Add(_student, 1, 3);');p.write_text(s,'utf-8')
p=r/'MosTrainer/UI/MainForm.Mos.cs';s=p.read_text('utf-8').replace('title.Dock = DockStyle.Top;', 'title.Dock = DockStyle.Top;').replace('_mosSubjects.Visible = subjects;', '_mosSubjects.Visible = subjects;\n        _mosSubjects.Controls.OfType<Label>().First().Text = OfficeVersions.Display(_officeVersion);')
p.write_text(s,'utf-8')
