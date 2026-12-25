from pathlib import Path
r=Path('D:/UNITY/APPMOSTrainer')
p=r/'MosTrainer/UI/MosExamVisuals.cs';s=p.read_text('utf-8').replace('buttons.Controls.Add(cancel);','buttons.Controls.Add(cancel);\n        var preview = MosVisuals.Action("Xem đề", MosVisuals.Blue, (_, _) => DialogResult = DialogResult.Ignore); preview.Width = 85; buttons.Controls.Add(preview);');p.write_text(s,'utf-8')
p=r/'MosTrainer/UI/MainForm.Mos.cs';s=p.read_text('utf-8').replace('if (dialog.ShowDialog(this) != DialogResult.OK) return;', 'var result = dialog.ShowDialog(this);\n        if (result == DialogResult.Ignore) { OpenSample(); return; }\n        if (result != DialogResult.OK) return;')
s=s.replace('foreach (var tile in _tiles) tile.Visible = tile.Exam.NumberedTitle.IndexOf(_mosSearch.Text, StringComparison.OrdinalIgnoreCase) >= 0;', 'ApplyMosSearch();')
s=s.replace('        _catalogSummary.Visible = !subjects;', '        ApplyMosSearch();\n        _catalogSummary.Visible = !subjects;')
idx=s.index('    private void ConfigureMosSelection')
s=s[:idx]+'''    private void ApplyMosSearch()
    {
        foreach (var tile in _tiles) tile.Visible = (tile.Exam.AppDisplay + " " + tile.Exam.NumberedTitle).IndexOf(_mosSearch.Text, StringComparison.OrdinalIgnoreCase) >= 0;
        foreach (var card in _mosSubjects.Controls.OfType<TableLayoutPanel>().SelectMany(p => p.Controls.OfType<Button>()))
            card.Visible = card.AccessibleName.IndexOf(_mosSearch.Text, StringComparison.OrdinalIgnoreCase) >= 0;
    }
'''+s[idx:];p.write_text(s,'utf-8')
p=r/'MosTrainer/UI/MosSummaryDialog.cs';s=p.read_text('utf-8').replace('        search.TextChanged +=', '''        _tree.DrawMode = TreeViewDrawMode.OwnerDrawText;
        _tree.DrawNode += (_, e) => {
            if (e.Node.Tag != null) { e.DrawDefault = true; return; }
            using var bg = new SolidBrush(Color.FromArgb(4, 111, 183));
            e.Graphics.FillRectangle(bg, new Rectangle(0, e.Bounds.Y, _tree.ClientSize.Width, e.Bounds.Height));
            TextRenderer.DrawText(e.Graphics, e.Node.Text, _tree.Font, e.Bounds, Color.White, TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        };
        search.TextChanged +=''');p.write_text(s,'utf-8')
p=r/'MosTrainer/UI/StudyProjectForm.Mos.cs';s=p.read_text('utf-8').replace('    private Label _mosClock;', '    private bool _mosStarted;\n    private Label _mosClock;').replace('        _mosTimer.Tick +=', '        _elapsed.Reset();\n        _mosTimer.Tick +=').replace('        var duration =', '        if (!_mosStarted && _documentReady) { _mosStarted = true; _elapsed.Start(); }\n        var duration =');p.write_text(s,'utf-8')
p=r/'MosTrainer/UI/StudyProjectForm.cs';s=p.read_text('utf-8').replace('        _dockBody.Visible = _documentReady && !_collapsed;', '        if (IsMosDock) TickMosClock();\n        _dockBody.Visible = _documentReady && !_collapsed;');p.write_text(s,'utf-8')
