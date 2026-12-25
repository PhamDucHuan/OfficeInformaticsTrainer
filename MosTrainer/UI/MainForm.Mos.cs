using MosTrainer.Models;
using MosTrainer.Office;
namespace MosTrainer.UI;

public partial class MainForm
{
    private Panel _mosSubjects;
    private CueTextBox _mosSearch;
    private bool _englishMosQuestions;
    private void BuildMosSubjects()
    {
        _mosSubjects = new Panel { Dock = DockStyle.Top, Height = 260, Visible = false, AccessibleName = L("Chọn môn thi MOS", "Choose a MOS application") };
        var title = Theme.Label("Microsoft Office", 18, color: Color.FromArgb(105, 114, 127)); title.Dock = DockStyle.Top; title.AutoSize = false; title.Height = 56;
        var grid = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1 };
        for (int i = 0; i < 3; i++) grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / 3));
        int col = 0;
        foreach (var (app, name) in new[] { ("word", "Word"), ("excel", "Excel"), ("powerpoint", "PowerPoint") })
        {
            var button = new MosAppCard(app, name) { Tag = app };
            button.Click += (_, _) => Filter(app);
            grid.Controls.Add(button, col++, 0);
        }
        _mosSubjects.Controls.Add(grid); _mosSubjects.Controls.Add(title);
        _mosSearch = new CueTextBox { Width = 240, PlaceholderText = L("Tìm kiếm bài thi", "Search exams"), AccessibleName = L("Tìm kiếm bài thi MOS", "Search MOS exams") };
        _mosSearch.TextChanged += (_, _) => { ApplyMosSearch(); };
        _versionBar.Controls.Add(_mosSearch);
        // Put the subject chooser above the project grid in the existing catalog stack.
        var stack = (TableLayoutPanel)_cards.Parent;
        int row = stack.RowCount++; stack.RowStyles.Add(new RowStyle(SizeType.AutoSize)); stack.Controls.Add(_mosSubjects, 0, row);
    }
    private void UpdateMosCatalog()
    {
        if (_mosSubjects == null) return;
        bool mos = _program == ExamPrograms.Mos, subjects = mos && CanSee(_program) && _appFilter == "all";
        _mosSubjects.Visible = subjects;
        _mosSubjects.Controls.OfType<Label>().First().Text = OfficeVersions.Display(_officeVersion); _cards.Visible = !subjects;
        _mosSubjects.Height = UiScale.Pixels(this, 240);
        if (mos) { _setupHost.Visible = false; _pageTitle.Font = new Font("Segoe UI", 18); _pageTitle.Text = _appFilter == "all" ? L("Trang chủ", "Home") : L("Bài thi ", "Exams for ") + (_appFilter == "powerpoint" ? "PowerPoint" : _appFilter == "word" ? "Word" : "Excel"); _pageDescription.Text = subjects ? L("Chọn môn thi, phiên bản Office và bài ôn luyện hoặc thi thử.", "Select an application, Office version, and a practice or mock exam.") : L("Chọn một bài để thiết lập chế độ và bắt đầu.", "Select an exam to choose a mode and begin."); }
        if (mos && !CanSee(_program))
        {
            _cards.Visible = false;
            _pageTitle.Text = L("Chưa có quyền làm bài", "Exam access unavailable");
            _pageDescription.Text = L("Liên hệ quản trị viên để được cấp quyền. Đăng nhập lại sau khi quyền được cập nhật.", "Contact your administrator to request access. Sign in again after your permissions are updated.");
        }
        _mosSearch.Visible = mos && CanSee(_program); _collectionBar.Visible = mos && !subjects && HasCollections;
        _collectionRow.Height = _collectionBar.Visible ? UiScale.Pixels(this, 46) : 0;
        ApplyMosSearch();
        _catalogSummary.Visible = !subjects; _catalogSummaryRow.Height = subjects ? 0 : UiScale.Pixels(this, 32);
        _appFilterBar.Visible = mos && !subjects; _appFilterRow.Height = _appFilterBar.Visible ? UiScale.Pixels(this, 48) : 0;
    }
    private void ApplyMosSearch()
    {
        foreach (var tile in _tiles) tile.Visible = (tile.Exam.AppDisplay + " " + tile.Exam.NumberedTitle).IndexOf(_mosSearch.Text, StringComparison.OrdinalIgnoreCase) >= 0;
        foreach (var card in _mosSubjects.Controls.OfType<TableLayoutPanel>().SelectMany(p => p.Controls.OfType<Button>()))
            card.Visible = CanSee(ExamPrograms.Mos, (string)card.Tag) && card.AccessibleName.IndexOf(_mosSearch.Text, StringComparison.OrdinalIgnoreCase) >= 0;
    }
    private void ConfigureMosSelection(Exam exam)
    {
        if (!CanSee(exam)) return;
        SelectExam(exam);
        if (_program != ExamPrograms.Mos) return;
        using var dialog = new MosSetupDialog(exam, _training.Checked, _name.Text, StudyPracticeSession.HasSavedProject(exam, _studyLaunchOptions),
            accountNameLocked: _accounts != null, englishQuestions: _englishMosQuestions);
        var result = dialog.ShowDialog(this);
        if (result == DialogResult.Abort) { ShowHistory(); return; }
        if (result == DialogResult.No) { ShowGuide(); return; }
        if (exam.SupportsEnglishQuestions && result is DialogResult.Ignore or DialogResult.OK)
            _englishMosQuestions = dialog.EnglishQuestions;
        if (result == DialogResult.Ignore) { OpenSample(); return; }
        if (result != DialogResult.OK) return;
        _name.Text = dialog.Student; _training.Checked = dialog.Training; _testing.Checked = !dialog.Training;
        StartExam(!dialog.Resume);
    }
}
