from pathlib import Path
r=Path('D:/UNITY/APPMOSTrainer')
p=r/'MosTrainer/UI/MosAppCard.cs';s=p.read_text('utf-8').replace('new Font("Segoe UI", 17)', 'new Font("Segoe UI", _name == "PowerPoint" ? 14 : 17)');p.write_text(s,'utf-8')
p=r/'MosTrainer/UI/MainForm.cs';s=p.read_text('utf-8').replace('Size = new Size(188, 44)', 'Size = new Size(188, 36)').replace('button.Margin = new Padding(0, 0, 0, 6);','button.Margin = new Padding(0, 0, 0, 4);').replace('Dock = DockStyle.Bottom, Height = 102','Dock = DockStyle.Bottom, Height = 92').replace('footer.Height = 56;', 'footer.Height = 34;');p.write_text(s,'utf-8')
p=r/'MosTrainer/UI/StudyProjectForm.Mos.cs';s=p.read_text('utf-8').replace('header.Height = 38;', 'header.Height = 32; header.Padding = new Padding(10, 2, 8, 1);').replace('b.Width = width; tools.Controls.Add(b);', 'b.Width = width; b.Height = 26; tools.Controls.Add(b);').replace('_saveProject.Height = 30;', '_saveProject.Height = 26;').replace('_dockCollapse.Width = 80;', '_dockCollapse.Width = 80; _dockCollapse.Height = 26;').replace('_dockTabs.Height = 30;', '_dockTabs.Height = 26;').replace('Height = 34, WrapContents', 'Height = 30, WrapContents').replace(': 104, 28)', ': 104, 24)').replace('_status.Height = 22;', '_status.Height = 18;')
s=s.replace('    private void ShowMosSummary()\n    {','    private void ShowMosSummary()\n    {\n        if (_openingDocument || _savingProject || !_documentReady) return;')
s=s.replace('        header.Controls.Add(tools, 2, 0);', '        header.Controls.Add(tools, 2, 0); headerActions.Dispose();')
p.write_text(s,'utf-8')
p=r/'MosTrainer/UI/StudyProjectForm.cs';s=p.read_text('utf-8').replace('IsMosDock ? 26 : 30', 'IsMosDock ? 22 : 30');p.write_text(s,'utf-8')
