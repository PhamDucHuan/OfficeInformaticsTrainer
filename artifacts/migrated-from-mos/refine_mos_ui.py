from pathlib import Path
r=Path('D:/UNITY/APPMOSTrainer');base=Path(__file__).parent
(r/'MosTrainer/UI/MosAppCard.cs').write_bytes((base/'MosAppCard.cs').read_bytes())
p=r/'MosTrainer/UI/MainForm.Mos.cs';s=p.read_text('utf-8');start=s.index('            var button = new Button');end=s.index('button.Click +=',start);s=s[:start]+'            var button = new MosAppCard(pair.Item2, pair.Item3, Theme.AppColor(app)); '+s[end:];p.write_text(s,'utf-8')
p=r/'MosTrainer/UI/StudyProjectForm.cs';s=p.read_text('utf-8');s=s.replace('        if (_dockProjectTitle != null) _dockProjectTitle.Text', '        if (IsMosDock) _dockSummary.Text = $"Project {_project.SelectedIndex + 1} / {_projects.Count}";\n        if (_dockProjectTitle != null) _dockProjectTitle.Text')
s=s.replace('RuntimeCompat.Clear(_completed[Current.Id]);', 'RuntimeCompat.Clear(_completed[Current.Id]);\n                if (IsMosDock) { RuntimeCompat.Clear(_mosReview[Current.Id]); RuntimeCompat.Clear(_mosViewed[Current.Id]); }')
p.write_text(s,'utf-8')
p=r/'MosTrainer/UI/MainForm.cs';s=p.read_text('utf-8');start=s.index('        _programNav[ExamPrograms.Basic] = Nav');end=s.index('        var label = Theme.Label("ỨNG DỤNG"',start)
s=s[:start]+'''        _programNav[ExamPrograms.Mos] = Nav("⌂   Trang chủ MOS", () => SelectProgram(ExamPrograms.Mos), true);
        _historyNav = Nav("▤   Bảng điểm", () => ShowHistory());
        _programNav[ExamPrograms.Basic] = Nav("▦   Thi CNTT cơ bản", () => SelectProgram(ExamPrograms.Basic));
        _programNav[ExamPrograms.Advanced] = Nav("▦   Thi CNTT nâng cao", () => SelectProgram(ExamPrograms.Advanced));
'''+s[end:];p.write_text(s,'utf-8')
# The reference's summary is compact. Keep complete text in tooltips while searching full prompts.
p=r/'MosTrainer/UI/MosSummaryDialog.cs';s=p.read_text('utf-8').replace('HideSelection = false, ItemHeight = 30,','HideSelection = false, ShowNodeToolTips = true, ItemHeight = 30,').replace('new TreeNode(flags + text) { Tag', 'new TreeNode(flags + (text.Length > 70 ? text.Substring(0, 67) + "…" : text)) { ToolTipText = text, Tag');p.write_text(s,'utf-8')
