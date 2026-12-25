from pathlib import Path
p=Path('D:/UNITY/APPMOSTrainer/MosTrainer/UI/StudyProjectForm.Mos.cs');s=p.read_text('utf-8').replace('header.Controls.Add(tools, 2, 0); headerActions.Dispose();','header.Controls.Add(tools, 2, 0);');p.write_text(s,'utf-8')
