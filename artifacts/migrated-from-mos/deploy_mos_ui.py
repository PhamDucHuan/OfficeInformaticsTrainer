from pathlib import Path
import shutil
root=Path('D:/UNITY/APPMOSTrainer'); stage=Path(__file__).parent
for name in ['MosExamVisuals.cs','MosSummaryDialog.cs','MainForm.Mos.cs','StudyProjectForm.Mos.cs']:
 shutil.copy2(stage/name,root/'MosTrainer/UI'/name)
p=root/'MosTrainer/UI/StudyProjectForm.cs';s=p.read_text('utf-8-sig').replace('public sealed class StudyProjectForm','public sealed partial class StudyProjectForm')
s=s.replace('        UpdateOpeningVisibility();\n    }\n\n    private void BuildDockQuestionTabs()', '        if (_combinedExam == null) ApplyMosDock(header, headerActions, questionBody);\n        UpdateOpeningVisibility();\n    }\n\n    private void BuildDockQuestionTabs()')
s=s.replace('button.Size = new Size(UiScale.Pixels(this, width), UiScale.Pixels(this, 30));','button.Size = new Size(UiScale.Pixels(this, IsMosDock ? Math.Min(width, 94) : width), UiScale.Pixels(this, IsMosDock ? 26 : 30));')
s=s.replace('            button.BackColor = active ? Theme.Brand : Color.White;\n            button.ForeColor = active ? Color.White : Theme.Ink;', '            button.BackColor = IsMosDock ? (active ? Color.FromArgb(183, 183, 183) : MosVisuals.Tab) : active ? Theme.Brand : Color.White;\n            button.ForeColor = IsMosDock ? (active ? Color.FromArgb(40, 40, 40) : Color.White) : active ? Color.White : Theme.Ink;')
s=s.replace('Style(button, !_overview && index == _questions.SelectedIndex);','if (IsMosDock && _mosReview.ContainsKey(Current.Id) && _mosReview[Current.Id][index]) button.Text += " ⚑";\n            Style(button, !_overview && index == _questions.SelectedIndex);')
s=s.replace('        Style(_dockOverview, _overview);','        Style(_dockOverview, _overview);\n        if (IsMosDock) RefreshMosNavigation();')
s=s.replace(': Math.Min(UiScale.Pixels(this, _combinedExam != null ? 420 : 260), area.Height / 2);', ': IsMosDock ? Math.Min(UiScale.Pixels(this, 250), Math.Max(180, (int)(area.Height * .27))) : Math.Min(UiScale.Pixels(this, _combinedExam != null ? 420 : 260), area.Height / 2);')
s=s.replace('            _questionLayout.RowStyles[0].Height = titleHeight;', '            _questionLayout.RowStyles[0].Height = IsMosDock ? 0 : titleHeight;')
s=s.replace('        _check.Visible = _documentReady;', '        _check.Visible = _documentReady && (!IsMosDock || _training);')
s=s.replace('            _practiceSession?.Dispose();','            _mosTimer.Stop(); _mosTimer.Dispose();\n            _practiceSession?.Dispose();')
p.write_text(s,'utf-8')
p=root/'MosTrainer/UI/MainForm.cs';s=p.read_text('utf-8-sig').replace('public class MainForm','public partial class MainForm')
s=s.replace('        Load += (_, _) =>', '        BuildMosSubjects();\n        Load += (_, _) =>',1)
s=s.replace('tile.Click += (_, _) => SelectExam(tile.Exam);','tile.Click += (_, _) => ConfigureMosSelection(tile.Exam);')
s=s.replace('        _catalog.AutoScrollPosition = Point.Empty;','        UpdateMosCatalog();\n        _catalog.AutoScrollPosition = Point.Empty;')
s=s.replace('new StudyProjectForm(projects, first, false, launchOptions:', 'new StudyProjectForm(projects, first, _training.Checked, launchOptions:').replace('new StudyProjectForm(projects, _selected, _selected.Category == ExamCollections.Practice,', 'new StudyProjectForm(projects, _selected, _training.Checked,')
# Match the video's sidebar: navy navigation, brand at the bottom.
s=s.replace('BackColor = Theme.Navy };\n        var brandHeader', 'BackColor = MosVisuals.Navy };\n        var brandHeader',1)
s=s.replace('var brandHeader = new Panel { Dock = DockStyle.Top, Height = 112 };','var brandHeader = new Panel { Dock = DockStyle.Bottom, Height = 102 };')
s=s.replace('BackColor = active ? Color.FromArgb(51, 77, 109) : Theme.Navy;', 'BackColor = active ? Color.FromArgb(4, 34, 65) : MosVisuals.Navy;').replace('active ? Color.FromArgb(51, 77, 109) : Theme.Navy','active ? Color.FromArgb(4, 34, 65) : MosVisuals.Navy')
s=s.replace('"▦   Thi MOS"', '"⌂   Trang chủ MOS"').replace('"◷   Kết quả đã làm"','"▤   Bảng điểm"')
p.write_text(s,'utf-8')
print('Applied MOS interface changes')
