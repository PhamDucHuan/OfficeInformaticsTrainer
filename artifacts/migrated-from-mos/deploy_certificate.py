from pathlib import Path
import shutil
r=Path('D:/UNITY/APPMOSTrainer'); s=Path(__file__).parent/'staging'
files={'WordRequirementExtras.cs':'MosTrainer/Grading','MosRequirementChecks.cs':'MosTrainer/Grading','WordCertificateChecks.cs':'MosTrainer/Grading','ExportFolderSettings.cs':'MosTrainer/Office','StudyProjectForm.cs':'MosTrainer/UI','criteria_specs.py':'tools/MosCriteria'}
for name,folder in files.items():
    dest=r/folder/name
    shutil.copy2(s/name,dest)
p=r/'MosTrainer/Grading/MosRequirementChecks.cs';t=p.read_text('utf-8-sig').replace('WordRequirementExtras.Register(checks);','WordRequirementExtras.Register(checks);\n        WordCertificateChecks.Register(checks);');p.write_text(t,'utf-8')
p=r/'tools/MosCriteria/generate.py';t=p.read_text('utf-8-sig').replace(" or c['type']=='word.border_rule' and c.get('theme_color') is not None",'');p.write_text(t,'utf-8')
