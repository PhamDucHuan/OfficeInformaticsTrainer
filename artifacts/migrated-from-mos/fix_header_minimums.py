from pathlib import Path
p=Path('D:/UNITY/APPMOSTrainer/MosTrainer/UI/StudyProjectForm.Mos.cs');s=p.read_text('utf-8').replace('_saveProject.Parent = tools;', '_saveProject.MinimumSize = Size.Empty; _saveProject.Parent = tools;').replace('tools.Controls.Add(_dockCollapse);', '_dockCollapse.MinimumSize = Size.Empty; tools.Controls.Add(_dockCollapse);');p.write_text(s,'utf-8')
