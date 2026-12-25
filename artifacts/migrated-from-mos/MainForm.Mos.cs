using MosTrainer.Models;
using MosTrainer.Office;
namespace MosTrainer.UI;

public partial class MainForm
{
    private Panel _mosSubjects;
    private CueTextBox _mosSearch;
    private void BuildMosSubjects()
    {
        _mosSubjects = new Panel { Dock = DockStyle.Top, Height = 260, Visible = false, AccessibleName = "Chọn môn thi MOS" };
        var title = Theme.Label("Microsoft Office", 18, color: Color.FromArgb(105, 114, 127)); title.Dock = DockStyle.Top; title.AutoSize = false; title.Height = 56;
        var grid = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1 };
        for (int i = 0; i < 3; i++) grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / 3));
        int col = 0;
        foreach (var pair in new[] { ("word", "Word", "W"), ("excel", "Excel", "E"), ("powerpoint", "PowerPoint", "P") })
        {
            var app = pair.Item1;
            var button = new Button { Dock = DockStyle.Fill, Margin = new Padding(0, 12, 18, 28), FlatStyle = FlatStyle.Flat, BackColor = Color.White, ForeColor = Theme.AppColor(app), Text = pair.Item3 + "     " + pair.Item2, Font = new Font("Segoe UI", 21), Cursor = Cursors.Hand, AccessibleName = "Chọn môn " + pair.Item2 };
            button.FlatAppearance.BorderColor = Theme.Line; button.Click += (_, _) => Filter(app); grid.Controls.Add(button, col++, 0);
        }
        _mosSubjects.Controls.Add(grid); _mosSubjects.Controls.Add(title);
        _mosSearch = new CueTextBox { Width = 240, PlaceholderText = "Tìm kiếm bài thi", AccessibleName = "Tìm kiếm bài thi MOS" };
        _mosSearch.TextChanged += (_, _) => { foreach (var tile in _tiles) tile.Visible = tile.Exam.NumberedTitle.IndexOf(_mosSearch.Text, StringComparison.OrdinalIgnoreCase) >= 0; };
        _versionBar.Controls.Add(_mosSearch);
        // Put the subject chooser above the project grid in the existing catalog stack.
        var stack = (TableLayoutPanel)_cards.Parent;
        int row = stack.RowCount++; stack.RowStyles.Add(new RowStyle(SizeType.AutoSize)); stack.Controls.Add(_mosSubjects, 0, row);
    }
    private void UpdateMosCatalog()
    {
        if (_mosSubjects == null) return;
        bool mos = _program == ExamPrograms.Mos, subjects = mos && _appFilter == "all";
        _mosSubjects.Visible = subjects; _cards.Visible = !subjects;
        _mosSubjects.Height = UiScale.Pixels(this, 240);
        if (mos) { _setupHost.Visible = false; _pageTitle.Text = _appFilter == "all" ? "Trang chủ" : "Bài thi " + (_appFilter == "powerpoint" ? "PowerPoint" : _appFilter == "word" ? "Word" : "Excel"); _pageDescription.Text = subjects ? "Chọn môn thi, phiên bản Office và bài ôn luyện hoặc thi thử." : "Chọn một bài để thiết lập chế độ và bắt đầu."; }
        _mosSearch.Visible = mos; _collectionBar.Visible = mos && !subjects && HasCollections;
        _collectionRow.Height = _collectionBar.Visible ? UiScale.Pixels(this, 46) : 0;
        _catalogSummary.Visible = !subjects; _catalogSummaryRow.Height = subjects ? 0 : UiScale.Pixels(this, 32);
        _appFilterBar.Visible = mos && !subjects; _appFilterRow.Height = _appFilterBar.Visible ? UiScale.Pixels(this, 48) : 0;
    }
    private void ConfigureMosSelection(Exam exam)
    {
        SelectExam(exam);
        if (_program != ExamPrograms.Mos) return;
        using var dialog = new MosSetupDialog(exam, _training.Checked, _name.Text, StudyPracticeSession.HasSavedProject(exam, _studyLaunchOptions));
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        _name.Text = dialog.Student; _training.Checked = dialog.Training; _testing.Checked = !dialog.Training;
        StartExam(!dialog.Resume);
    }
}
