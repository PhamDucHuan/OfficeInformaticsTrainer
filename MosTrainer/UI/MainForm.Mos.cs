using MosTrainer.Models;
using MosTrainer.Office;
namespace MosTrainer.UI;

public partial class MainForm
{
    private readonly WorkspaceBanner _welcome = new()
    {
        Text = L("Luyện thi MOS", "MOS practice"), Margin = new Padding(0,0,12,16), Visible = false
    };
    private RowStyle _welcomeRow;
    private readonly Panel _subjectScroll = new BufferedPanel
    {
        Name = "mos-versions", Dock = DockStyle.Fill, AutoScroll = true, Visible = false
    };
    private readonly MosSubjectGrid _mosSubjects = new();
    private IReadOnlyList<Exam> _mosBank = Array.Empty<Exam>();
    private bool _showGroups, _byApp, _switchingSubject;
    private bool IsMosHome => _program == ExamPrograms.Mos && _appFilter == "all";
    private readonly Button _byVersionButton = Theme.Button(L("Phiên bản", "Version"), true);
    private readonly Button _byAppButton = Theme.Button(L("Môn học", "Subject"));
    private readonly Button _backToSubjects = Theme.Button(L("Trang chủ MOS", "MOS home"));
    private readonly Label _groupLabel = Theme.Label(L("Nhóm theo", "Group by"), 10, true);
    private CueTextBox _mosSearch;
    private bool _englishMosQuestions;
    private readonly Label _emptyCatalog = Theme.Label("", 11, color: Theme.Muted);
    private readonly Button _clearSearch = Theme.Button(L("Xóa tìm kiếm", "Clear search"));
    private readonly Font _mosTitleFont = Theme.TextFont(18, FontStyle.Bold);
    private int _resultCount;
    private bool _arrangingCatalog;

    private string SearchTerm => _program == ExamPrograms.Mos ? _mosSearch.Text.Trim() : string.Empty;

    private void BuildMosSubjects()
    {
        var options = new FlowLayoutPanel
        {
            Anchor = AnchorStyles.Left, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Margin = Padding.Empty, WrapContents = false
        };
        _groupLabel.Margin = new Padding(0,7,12,0);
        _byAppButton.Name = "group-by-app";
        _byVersionButton.Name = "group-by-version";
        _backToSubjects.Name = "mos-home";
        _byAppButton.Click += (_, _) => GroupSubjects(true);
        _byVersionButton.Click += (_, _) => GroupSubjects(false);
        _backToSubjects.Click += (_, _) => BrowseSubject("all");
        options.Controls.AddRange(new Control[] { _groupLabel, _byVersionButton, _byAppButton, _backToSubjects });
        _searchBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        _searchBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        _searchBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        _searchBar.RowStyles.Add(new RowStyle(SizeType.Percent,100));
        _searchBar.Controls.Add(options,0,0);
        _mosSearch = new CueTextBox { Width = 240, PlaceholderText = L("Tìm kiếm bài thi", "Search exams"), AccessibleName = L("Tìm kiếm bài thi MOS", "Search MOS exams") };
        _mosSearch.TextChanged += (_, _) =>
        {
            if (_switchingSubject) return;
            if (IsMosHome) Filter("all");
            else UpdateMosCatalog();
        };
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
                if (_showGroups) _mosSubjects.FocusFirst();
                else _tiles.FirstOrDefault(t => t.Visible)?.Focus();
                e.SuppressKeyPress = true;
            }
        };
        _clearSearch.AutoSize = false;
        _clearSearch.MinimumSize = Size.Empty;
        _clearSearch.Size = new Size(108, 40);
        _clearSearch.Padding = Padding.Empty;
        _clearSearch.Margin = new Padding(4, 1, 0, 0);
        _clearSearch.Visible = false;
        _clearSearch.Click += (_, _) => { _mosSearch.Focus(); _mosSearch.Clear(); };
        var slot = new Panel { Dock = DockStyle.Fill, Margin = new Padding(8,4,0,4) };
        var search = new InputFrame(_mosSearch, "search") { Dock = DockStyle.Right };
        slot.Controls.Add(search);
        slot.SizeChanged += (_, _) => search.Width = Math.Min(slot.ClientSize.Width, UiScale.Pixels(slot,360));
        _searchBar.Controls.Add(slot,1,0);
        _clearSearch.Anchor = AnchorStyles.Right;
        _searchBar.Controls.Add(_clearSearch,2,0);
        _emptyCatalog.AutoSize = false;
        _emptyCatalog.Dock = DockStyle.Fill;
        _emptyCatalog.TextAlign = ContentAlignment.MiddleCenter;
        _emptyCatalog.Visible = false;
        _cards.Controls.Add(_emptyCatalog);
        Disposed += (_, _) => _mosTitleFont.Dispose();
    }

    private void GroupSubjects(bool byApp)
    {
        _byApp = byApp;
        Theme.SetPrimary(_byAppButton, byApp);
        Theme.SetPrimary(_byVersionButton, !byApp);
        Filter("all");
    }

    private void SetCatalogQuery(string query)
    {
        _switchingSubject = true;
        try { _mosSearch.Text = query; }
        finally { _switchingSubject = false; }
    }

    private void BrowseSubject(string app)
    {
        bool showVersions = IsMosHome && app != "all";
        SetCatalogQuery(showVersions ? _mosBank.FirstOrDefault(e => e.AppDisplay.Equals(app, StringComparison.OrdinalIgnoreCase))?.AppDisplay ?? app : "");
        Filter(showVersions ? "all" : app);
    }

    private void OpenSubject(MosAppCard card)
    {
        if (!CanSee(ExamPrograms.Mos, card.App)) return;
        _officeVersion = card.Office;
        _collection = ExamCollections.Practice;
        UpdateCollectionVisibility();
        UpdateProgramHeading();
        SetCatalogQuery("");
        Filter(card.App);
    }

    private void UpdateMosCatalog()
    {
        // Batch the row heights and visibility changes before WinForms measures the grid.
        var stack = _cards.Parent;
        stack.SuspendLayout();
        try { ArrangeMosCatalog(); }
        finally { stack.ResumeLayout(true); }
        if (_showGroups) _subjectScroll.AutoScrollPosition = Point.Empty;
        else _catalog.AutoScrollPosition = Point.Empty;
    }

    private void ArrangeMosCatalog()
    {
        bool mos = _program == ExamPrograms.Mos;
        bool allowed = CanSee(_program);
        bool home = IsMosHome && allowed;
        bool subjects = _showGroups && allowed;
        // Keep the banner and search outside the scrolling version list.
        _catalog.AutoScroll = !subjects;
        _subjectScroll.Visible = subjects;
        _welcome.Visible = home;
        _pageTitle.Visible = _pageDescription.Visible = !home;
        _titleRow.Height = home ? 0 : UiScale.Pixels(this, 39);
        _introRow.Height = home ? 0 : UiScale.Pixels(this, 32);
        _searchBar.Visible = mos && allowed;
        _searchRow.Height = mos && allowed ? UiScale.Pixels(this,48) : 0;
        _groupLabel.Visible = _byVersionButton.Visible = _byAppButton.Visible = home;
        _backToSubjects.Visible = !home;
        if (subjects) _cards.Visible = false;

        if (mos)
        {
            _setupHost.Visible = false;
            _pageTitle.Font = _mosTitleFont;
            string subject = _appFilter switch { "word" => "Word", "excel" => "Excel", "powerpoint" => "PowerPoint", _ => "MOS" };
            _pageTitle.Text = subject + " " + _officeVersion;
            _breadcrumb.Text = home || !allowed
                ? L("Không gian học viên   /   Trang chủ MOS", "Student workspace   /   MOS home")
                : L("Trang chủ MOS   /   ", "MOS home   /   ") + _pageTitle.Text;
            _pageDescription.Text = L("Chọn một bài để xem đề hoặc bắt đầu làm bài.", "Select an exam to preview it or start working.");
        }
        if (mos && !allowed)
        {
            _cards.Visible = false;
            _pageTitle.Text = L("Chưa có quyền làm bài", "Exam access unavailable");
            _pageDescription.Text = L("Liên hệ quản trị viên để được cấp quyền. Đăng nhập lại sau khi quyền được cập nhật.", "Contact your administrator to request access. Sign in again after your permissions are updated.");
        }
        _clearSearch.Visible = mos && allowed && _mosSearch.TextLength > 0;

        bool filters = mos && allowed && !home;
        bool collections = filters && HasCollections && _exams
            .Where(e => e.ProgramKey == _program && e.OfficeVersionKey == _officeVersion && CanSee(e))
            .Select(e => e.Category).Distinct().Skip(1).Any();
        _collectionBar.Visible = collections;
        _collectionRow.Height = collections ? UiScale.Pixels(this, 50) : 0;
        _catalogSummary.Visible = allowed && !subjects;
        _catalogSummaryRow.Height = allowed && !subjects ? UiScale.Pixels(this, 39) : 0;
        _appFilterBar.Visible = filters;
        _appFilterRow.Height = filters ? UiScale.Pixels(this, 49) : 0;
        ApplyMosSearch();
        _cards.Visible = !subjects && allowed;
    }

    private static bool MatchesExam(Exam exam, string term) =>
        term.Length == 0 ||
        (exam.AppDisplay + " " + exam.NumberedTitle).IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0 ||
        (exam.ProjectNumber > 0 && ("Project " + exam.ProjectNumber).Equals(term, StringComparison.OrdinalIgnoreCase));

    private void ApplyMosSearch()
    {
        string term = SearchTerm;
        var matches = new List<Exam>();
        _cards.SuspendLayout();
        foreach (var tile in _tiles)
        {
            var exam = tile.Exam;
            bool match = IsMosHome || MatchesExam(exam, term);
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

        string module = _appFilter switch { "word" => "Word", "excel" => "Excel", "powerpoint" => "PowerPoint", _ => "MOS" };
        string prefix = $"{module} {OfficeVersions.Normalize(_officeVersion)} – {ExamCollections.Display(_collection)}";
        int total = IsMosHome ? _mosBank.Count : _tiles.Count;
        if (IsMosHome) prefix = L("Tất cả phiên bản", "All versions");
        if (_program != ExamPrograms.Mos)
            _catalogSummary.Text = L($"{matches.Count} bộ đề – {CnttExamStructure.RequiredApps(_program).Count} phần trong mỗi đề", $"{matches.Count} exams – {CnttExamStructure.RequiredApps(_program).Count} sections per exam");
        else if (term.Length > 0)
            _catalogSummary.Text = L($"{prefix} · {matches.Count}/{total} bài phù hợp", $"{prefix} · {matches.Count} of {total} matches");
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
        int banner = IsMosHome && CanSee(ExamPrograms.Mos)
            ? Math.Max(UiScale.Pixels(this, 146), Math.Min(UiScale.Pixels(this, 200), _catalog.ClientSize.Height / 4))
            : 0;
        if (_welcomeRow.Height != banner) _welcomeRow.Height = banner;
        if (_showGroups) return;
        int available = _catalog.ClientSize.Width - _catalog.Padding.Horizontal;
        int columns = _program != ExamPrograms.Mos ? 3 : Math.Max(1, Math.Min(3, available / UiScale.Pixels(this, 228)));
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
