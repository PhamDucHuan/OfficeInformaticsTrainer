from pathlib import Path
p=Path('D:/UNITY/APPMOSTrainer/MosTrainer/UI/StudyProjectForm.cs');s=p.read_text('utf-8').replace('if (_exportFolder.Visible)', 'if (Current.Id == "mos-2019-word-practice-06" && index == 7)');p.write_text(s,'utf-8')
