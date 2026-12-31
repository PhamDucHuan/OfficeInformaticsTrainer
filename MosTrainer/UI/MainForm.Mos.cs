using MosTrainer.Models;
using MosTrainer.Office;
namespace MosTrainer.UI;

public partial class MainForm
{
    private Panel _mosSubjects;
    private CueTextBox _mosSearch;
    private bool _englishMosQuestions;
    private readonly Label _emptyCatalog = Theme.Label("", 11, color: Theme.Muted);
    private readonly Button _clearSearch = Theme.Button(L("Xóa tìm kiếm", "Clear search"));
    private readonly Font _mosTitleFont = Theme.TextFont(18);
    private int _resultCount;
    private bool _arrangingCatalog;

    private string SearchTerm => _program == ExamPrograms.Mos ? _mosSearch.Text.Trim() : string.Empty;

    private void BuildMosSubjects()
    {
        _mosSubjects = new Panel { Dock = DockStyle.Top, Height = 260, Visible = false, AccessibleName = L("Chọn môn thi MOS", "Choose a MOS application") };
        var title = Theme.Label("Microsoft Office", 18, color: Theme.Muted); title.Dock = DockStyle.Top; title.AutoSize = false; title.Height = 56;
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
        _mosSearch.TextChanged += (_, _) => UpdateMosCatalog();
        _mosSearch.PreviewKeyDown += (_, e) =>
        {
            if (e.KeyCode is Keys.Enter or Keys.Down or Keys.Escape) e.IsInputKey = true;
        };
        _mosSearch.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Escape && _mosSearch.TextLength > 0)
            {
                _mosSearch.Clear();
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Down)
            {
                _tiles.FirstOrDefault(t => t.Visible)?.Focus();
                e.SuppressKeyPress = true;
            }
        };
        _clearSearch.AutoSize = false;
        _clearSearch.MinimumSize = Size.Empty;
        _clearSearch.Size = new Size(112, 28);
        _clearSearch.Padding = Padding.Empty;
        _clearSearch.Margin = new Padding(4, 1, 0, 0);
        _clearSearch.Visible = false;
        _clearSearch.Click += (_, _) => { _mosSearch.Focus(); _mosSearch.Clear(); };
        _versionBar.Controls.Add(_mosSearch);
        _versionBar.Controls.Add(_clearSearch);
        _versionBar.SizeChanged += (_, _) => FitSearch();
        _emptyCatalog.AutoSize = false;
        _emptyCatalog.Dock = DockStyle.Fill;
        _emptyCatalog.TextAlign = ContentAlignment.MiddleCenter;
        _emptyCatalog.Visible = false;
        _cards.Controls.Add(_emptyCatalog);
        Disposed += (_, _) => _mosTitleFont.Dispose();
        // Put the subject chooser above the project grid in the existing catalog stack.
        var stack = (TableLayoutPanel)_cards.Parent;
        int row = stack.RowCount++; stack.RowStyles.Add(new RowStyle(SizeType.AutoSize)); stack.Controls.Add(_mosSubjects, 0, row);
    }
    private void UpdateMosCatalog()
    {
        if (_mosSubjects == null) return;
        // Batch the row heights and visibility changes before WinForms measures the grid.
        var stack = _cards.Parent;
        stack.SuspendLayout();
        try { ArrangeMosCatalog(); }
        finally { stack.ResumeLayout(true); }
        _catalog.AutoScrollPosition = Point.Empty;
    }

    private void ArrangeMosCatalog()
    {
        bool mos = _program == ExamPrograms.Mos;
        bool allowed = CanSee(_program);
        bool subjects = mos && allowed && _appFilter == "all" && SearchTerm.Length == 0;
        _mosSubjects.Visible = subjects;
        _mosSubjects.Controls.OfType<Label>().First().Text = OfficeVersions.Display(_officeVersion);
        if (subjects) _cards.Visible = false;
        _mosSubjects.Height = UiScale.Pixels(this, 240);
        if (mos)
        {
            _setupHost.Visible = false;
            _pageTitle.Font = _mosTitleFont;
            _pageTitle.Text = subjects ? L("Trang chủ", "Home") : _appFilter == "all"
                ? L("Kết quả tìm kiếm", "Search results")
                : L("Bài thi ", "Exams for ") + (_appFilter == "powerpoint" ? "PowerPoint" : _appFilter == "word" ? "Word" : "Excel");
            _pageDescription.Text = subjects
                ? L("Chọn môn hoặc tìm bài theo tên, số bài hay tuần học.", "Choose a subject or search by title, number or week.")
                : L("Chọn một bài để thiết lập chế độ và bắt đầu.", "Select an exam to choose a mode and begin.");
        }
        if (mos && !allowed)
        {
            _cards.Visible = false;
            _pageTitle.Text = L("Chưa có quyền làm bài", "Exam access unavailable");
            _pageDescription.Text = L("Liên hệ quản trị viên để được cấp quyền. Đăng nhập lại sau khi quyền được cập nhật.", "Contact your administrator to request access. Sign in again after your permissions are updated.");
        }
        _mosSearch.Visible = mos && allowed;
        _clearSearch.Visible = mos && allowed && _mosSearch.TextLength > 0;
        FitSearch();
        bool filters = mos && allowed && !subjects;
        bool collections = filters && HasCollections;
        _collectionBar.Visible = collections;
        _collectionRow.Height = collections ? UiScale.Pixels(this, 46) : 0;
        _catalogSummary.Visible = allowed && !subjects;
        _catalogSummaryRow.Height = allowed && !subjects ? UiScale.Pixels(this, 32) : 0;
        _appFilterBar.Visible = filters;
        _appFilterRow.Height = filters ? UiScale.Pixels(this, 48) : 0;
        ApplyMosSearch();
        _cards.Visible = !subjects && allowed;
    }

    private void FitSearch()
    {
        int available = _versionBar.ClientSize.Width - _versions.Right - _mosSearch.Margin.Horizontal;
        available -= _clearSearch.Width + _clearSearch.Margin.Horizontal;
        _mosSearch.Width = Math.Max(UiScale.Pixels(this, 120), Math.Min(UiScale.Pixels(this, 300), available));
    }

    private void ApplyMosSearch()
    {
        string term = SearchTerm;
        var matches = new List<Exam>();
        _cards.SuspendLayout();
        foreach (var tile in _tiles)
        {
            var exam = tile.Exam;
            bool match = term.Length == 0 ||
                (exam.AppDisplay + " " + exam.NumberedTitle).IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0 ||
                (exam.ProjectNumber > 0 && ("Project " + exam.ProjectNumber).Equals(term, StringComparison.OrdinalIgnoreCase));
            tile.Visible = match;
            if (match) matches.Add(exam);
        }
        _resultCount = matches.Count;
        _emptyCatalog.Visible = _resultCount == 0;
        if (_resultCount == 0)
        {
            string group = _program == ExamPrograms.Mos ? OfficeVersions.Display(_officeVersion) : ExamPrograms.Display(_program);
            _emptyCatalog.Text = term.Length > 0
                ? L("Không có bài phù hợp. Thử từ khóa khác hoặc xóa tìm kiếm.", "No matching exams. Try another term or clear the search.")
                : L($"Chưa có bài thi cho {group} với bộ lọc này.", $"No exams for {group} with these filters.");
        }
        ResizeCatalog(true);
        _cards.ResumeLayout(true);
        if (_appFilter == "all" && term.Length == 0 && _program == ExamPrograms.Mos)
        {
            foreach (var card in _mosSubjects.Controls.OfType<TableLayoutPanel>().SelectMany(p => p.Controls.OfType<MosAppCard>()))
            {
                string app = (string)card.Tag;
                card.Visible = CanSee(ExamPrograms.Mos, app);
                int count = matches.Count(e => e.App.Equals(app, StringComparison.OrdinalIgnoreCase) ||
                    app == "powerpoint" && e.App.Equals("ppt", StringComparison.OrdinalIgnoreCase));
                card.ShowCount(count, ExamCollections.Display(_collection));
            }
        }

        string module = _appFilter switch { "word" => "Word", "excel" => "Excel", "powerpoint" => "PowerPoint", _ => "MOS" };
        string prefix = $"{module} {OfficeVersions.Normalize(_officeVersion)} – {ExamCollections.Display(_collection)}";
        if (_program != ExamPrograms.Mos)
            _catalogSummary.Text = L($"{matches.Count} bộ đề – {CnttExamStructure.RequiredApps(_program).Count} phần trong mỗi đề", $"{matches.Count} exams – {CnttExamStructure.RequiredApps(_program).Count} sections per exam");
        else if (term.Length > 0)
            _catalogSummary.Text = L($"{prefix} · {matches.Count}/{_tiles.Count} bài phù hợp", $"{prefix} · {matches.Count} of {_tiles.Count} matches");
        else if (matches.Any(e => e.IsMosMock))
            _catalogSummary.Text = L($"{prefix}: {matches.Count} bài thi · {matches.Sum(e => e.MosProjects.Count)} project", $"{prefix}: {matches.Count} exams · {matches.Sum(e => e.MosProjects.Count)} projects");
        else
            _catalogSummary.Text = $"{prefix}: {matches.Count} " + (_collection == ExamCollections.Practice ? L("bài ôn", "practice exams") : "project");

        var selected = matches.FirstOrDefault(e => e.Id == _selected?.Id) ?? matches.FirstOrDefault();
        if (selected != _selected || selected == null) SelectExam(selected);
    }

    private void ResizeCatalog(bool force = false)
    {
        if (_arrangingCatalog || _mosSearch == null || IsDisposed) return;
        int available = _catalog.ClientSize.Width - _catalog.Padding.Horizontal;
        int columns = _program != ExamPrograms.Mos ? 3 : Math.Max(1, Math.Min(3, available / UiScale.Pixels(this, 260)));
        int height = UiScale.Pixels(this, _program != ExamPrograms.Mos ? 178 : _appFilter == "all" ? 154 : 124);
        int rows = Math.Max(1, (_resultCount + columns - 1) / columns);
        if (columns == _cards.ColumnCount && (!force || (rows == _cards.RowStyles.Count &&
            _cards.RowCount == rows && _cards.RowStyles[0].Height == height))) return;
        _arrangingCatalog = true;
        _cards.SuspendLayout();
        try
        {
            _cards.ColumnCount = columns;
            _cards.ColumnStyles.Clear();
            for (int i = 0; i < columns; i++) _cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / columns));
            _cards.SetColumnSpan(_emptyCatalog, columns);
            _cards.RowStyles.Clear();
            _cards.RowCount = rows;
            for (int i = 0; i < _cards.RowCount; i++)
                _cards.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
        }
        finally
        {
            _cards.ResumeLayout(true);
            _arrangingCatalog = false;
        }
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
