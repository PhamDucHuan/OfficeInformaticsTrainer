using MosTrainer.Models;
using MosTrainer.Accounts;
using MosTrainer.Office;
using MosTrainer.Grading;

namespace MosTrainer.UI;

public partial class MainForm : Form
{
    private readonly CueTextBox _name = new() { Dock = DockStyle.Top, PlaceholderText = L("Nhập họ và tên học viên", "Enter the student's full name"), AccessibleName = L("Họ tên học viên", "Student's full name"), MaxLength = 120 };
    private readonly RadioButton _training = new() { Text = L("Luyện tập", "Practice"), AutoSize = true, Checked = true };
    private readonly RadioButton _testing = new() { Text = L("Thi thử", "Mock exam"), AutoSize = true };
    private readonly Label _selection = Theme.Label(L("Chọn một bài kiểm tra", "Choose an exam"), 12, true);
    private readonly Label _description = Theme.Label("", 9.5F, color: Theme.Muted);
    private readonly Label _modeInfo = Theme.Label(L("Có gợi ý và kiểm tra từng câu.", "Hints and question-by-question grading are available."), 9, color: Theme.Muted);
    private readonly Label _user = Theme.Label(L("Học viên", "Student"), 9.5F, color: Theme.Muted);
    private readonly Button _sample = Theme.Button(L("Mở bài mẫu", "Preview exam"));
    private readonly Button _start = Theme.Button(L("Làm bài", "Start"), true);
    private readonly Button _resume = Theme.Button(L("Mở lại bài cũ", "Resume saved exam"), true);
    private TableLayoutPanel _setupTable, _setupActions;
    private readonly TableLayoutPanel _cards = new BufferedTableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, Margin = new Padding(0) };
    private readonly List<ExamTile> _tiles = new();
    private readonly List<Button> _filters = new();
    private readonly FlowLayoutPanel _appFilterBar = new() { Margin = Padding.Empty, WrapContents = false };
    private readonly List<Button> _applicationNav = new();
    private readonly FlowLayoutPanel _cnttStructure = new() { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, FlowDirection = FlowDirection.TopDown, WrapContents = false, Margin = Padding.Empty };
    private Label _applicationHeading;
    private readonly ComboBox _versions = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 190, AccessibleName = L("Phiên bản Office", "Office version"), DisplayMember = "Value", ValueMember = "Key" };
    private readonly FlowLayoutPanel _versionBar = new() { Margin = Padding.Empty, WrapContents = false };
    private readonly List<Button> _collectionFilters = new();
    private readonly FlowLayoutPanel _collectionBar = new() { Margin = Padding.Empty, WrapContents = false };
    private readonly Label _catalogSummary = Theme.Label("", 11, true);
    private readonly Panel _catalog = new BufferedPanel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(28, 24, 14, 16) };
    private readonly Panel _catalogSurface = new BufferedPanel { Dock = DockStyle.Fill };
    private readonly Panel _pageHost = new() { Dock = DockStyle.Fill, Visible = false, AccessibleName = L("Nội dung trang kết quả", "Results page") };
    private readonly Label _pageTitle = Theme.Label(L("Thi MOS", "MOS exams"), 22, true);
    private readonly Label _pageDescription = Theme.Label("", 10, color: Theme.Muted);
    private readonly Label _breadcrumb = Theme.Label(L("Không gian học viên   /   Thi MOS", "Student workspace   /   MOS exams"), 10);
    private readonly Label _setupHeading = Theme.Label(L("THIẾT LẬP BÀI LÀM", "EXAM SETUP"), 9, true, Theme.Muted);
    private readonly Label _pageNote = Theme.Label("", 9, color: Theme.Muted);
    private readonly Dictionary<string, Button> _programNav = new();
    private readonly string _examsRoot;
    private readonly StudyLaunchOptions _studyLaunchOptions;
    private Control _setupCard, _setupHost;
    private RowStyle _setupRow, _setupHeadingRow, _versionRow, _collectionRow, _catalogSummaryRow, _appFilterRow;
    private string _program = ExamPrograms.Mos;
    private string _officeVersion = OfficeVersions.Office365;
    private string _appFilter = "all";
    private string _collection = ExamCollections.Practice;
    private List<Exam> _exams = new();
    private Exam _selected;
    private Button _historyNav;
    private bool _gradingSubmission;
    private readonly ComboBox _language;
    internal bool LanguageChanged { get; private set; }
    internal (string Program, string Office, string App, string Collection) CatalogSelection => (_program, _officeVersion, _appFilter, _collection);

    public MainForm(string examsRoot = null, string initialProgram = ExamPrograms.Mos, string initialOfficeVersion = OfficeVersions.Office365, StudyLaunchOptions studyLaunchOptions = null, AccountClient accounts = null)
    {
        if (!ExamPrograms.IsKnown(initialProgram)) throw new ArgumentException("Nhóm thi không hợp lệ.", nameof(initialProgram));
        if (!OfficeVersions.IsKnown(initialOfficeVersion)) throw new ArgumentException("Phiên bản Office không hợp lệ.", nameof(initialOfficeVersion));
        _accounts = accounts;
        _program = ExamPrograms.Normalize(initialProgram);
        DoubleBuffered = true;
        _examsRoot = examsRoot ?? Path.Combine(AppContext.BaseDirectory, "Exams");
        _studyLaunchOptions = studyLaunchOptions ?? new StudyLaunchOptions();
        Theme.Configure(this, L("MOS Trainer – Thi CNTT cơ bản, nâng cao & MOS", "MOS Trainer – Basic IT, Advanced IT & MOS"), new Size(1180, 760), new Size(960, 620));
        var sidebar = BuildSidebar();
        var workspace = new Panel { Dock = DockStyle.Fill };
        var header = new Panel { Dock = DockStyle.Top, Height = 42, BackColor = Color.White, Padding = new Padding(28, 0, 28, 0) };
        _breadcrumb.Dock = DockStyle.Fill;
        _breadcrumb.TextAlign = ContentAlignment.MiddleLeft;
        _breadcrumb.AutoSize = false;
        _user.Dock = DockStyle.Right;
        _user.AutoSize = false;
        _user.Width = 260;
        _user.TextAlign = ContentAlignment.MiddleRight;
        _language = UiLanguage.CreateSelector((sender, _) =>
        {
            if (!UiLanguage.TrySelect((ComboBox)sender)) return;
            LanguageChanged = true;
            Close();
        });
        var languageHost = new FlowLayoutPanel { Dock = DockStyle.Right, Width = 144, Padding = new Padding(10, 7, 0, 0), WrapContents = false };
        languageHost.Controls.Add(_language);
        header.Controls.Add(_breadcrumb);
        header.Controls.Add(_user);
        header.Controls.Add(languageHost);
        var stack = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1, Margin = new Padding(0) };
        stack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        void Row(Control control, int height)
        {
            int row = stack.RowCount++;
            stack.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
            control.Dock = DockStyle.Fill;
            stack.Controls.Add(control, 0, row);
        }
        Row(_pageTitle, 42);
        Row(_pageDescription, 38);
        var versionLabel = Theme.Label(L("Phiên bản Office", "Office version"), 10, true);
        versionLabel.Margin = new Padding(0, 6, 14, 0);
        _versions.Margin = Padding.Empty;
        _versions.DataSource = OfficeVersions.All.Select(key => new KeyValuePair<string, string>(key, OfficeVersions.Display(key))).ToList();
        _versionBar.Controls.Add(versionLabel);
        _versionBar.Controls.Add(_versions);
        Row(_versionBar, 44);
        _versionRow = stack.RowStyles[stack.RowCount - 1];
        _versions.SelectedValueChanged += (_, _) =>
        {
            if (_versions.SelectedValue is not string version) return;
            _officeVersion = version;
            if (_program == ExamPrograms.Mos)
            {
                UpdateProgramHeading();
                UpdateCollectionVisibility();
                Filter(_appFilter);
            }
        };
        var collectionLabel = Theme.Label(L("Nội dung", "Content"), 10, true);
        collectionLabel.Margin = new Padding(0, 6, 14, 0);
        _collectionBar.Controls.Add(collectionLabel);
        foreach (string category in ExamCollections.All)
        {
            var button = Theme.Button(ExamCollections.Display(category));
            button.Tag = category;
            button.AccessibleName = L($"Lọc {ExamCollections.Display(category)}", $"Filter {ExamCollections.Display(category)}");
            button.Click += (_, _) => { _collection = category; Filter(_appFilter); };
            _collectionFilters.Add(button);
            _collectionBar.Controls.Add(button);
        }
        Row(_collectionBar, 52);
        _collectionRow = stack.RowStyles[stack.RowCount - 1];
        foreach (var (key, title) in new[] { ("all", L("Tất cả", "All")), ("word", "Word"), ("excel", "Excel"), ("powerpoint", "PowerPoint") })
        {
            var button = Theme.Button(title);
            button.Tag = key;
            button.Click += (_, _) => Filter(key);
            _filters.Add(button);
            _appFilterBar.Controls.Add(button);
        }
        Row(_appFilterBar, 52);
        _appFilterRow = stack.RowStyles[stack.RowCount - 1];
        Row(_catalogSummary, 32);
        _catalogSummaryRow = stack.RowStyles[stack.RowCount - 1];
        for (int i = 0; i < 3; i++) _cards.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / 3));
        stack.Controls.Add(_cards, 0, stack.RowCount++);
        stack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var setup = new TableLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, RowCount = 3, Padding = new Padding(28, 4, 14, 8) };
        setup.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        _setupHeadingRow = new RowStyle(SizeType.Absolute, 26);
        _setupRow = new RowStyle(SizeType.Absolute, 184);
        setup.RowStyles.Add(_setupHeadingRow);
        setup.RowStyles.Add(_setupRow);
        setup.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
        _setupHeading.Dock = DockStyle.Fill;
        _setupCard = BuildSetup();
        _setupCard.Dock = DockStyle.Fill;
        _pageNote.Dock = DockStyle.Fill;
        setup.Controls.Add(_setupHeading, 0, 0);
        setup.Controls.Add(_setupCard, 0, 1);
        setup.Controls.Add(_pageNote, 0, 2);
        _setupHost = setup;
        _catalog.Controls.Add(stack);
        _catalogSurface.Controls.Add(_catalog);
        _catalogSurface.Controls.Add(setup);
        workspace.Controls.Add(_catalogSurface);
        workspace.Controls.Add(_pageHost);
        workspace.Controls.Add(header);
        Controls.Add(workspace);
        Controls.Add(sidebar);
        _start.Click += (_, _) => StartExam(startFresh: true);
        _resume.Click += (_, _) => StartExam(startFresh: false);
        _sample.Click += (_, _) => OpenSample();
        _sample.AccessibleName = L("Mở bài mẫu", "Preview exam");
        _sample.AccessibleDescription = L("Xem đề và hình mẫu của bài đang chọn trong ứng dụng.", "Preview the selected exam instructions and reference images.");
        _start.AccessibleName = L("Làm bài", "Start");
        _resume.AccessibleName = L("Mở lại bài cũ", "Resume saved exam");
        _resume.Visible = false;
        _start.Enabled = false;
        _sample.Enabled = false;
        AcceptButton = _start;
        _training.CheckedChanged += (_, _) => UpdateModeInfo();
        _name.TextChanged += (_, _) => _user.Text = string.IsNullOrWhiteSpace(_name.Text) ? L("Học viên", "Student") : _name.Text.Trim();
        BuildMosSubjects();
        if (_accounts != null)
        {
            _name.Text = _accounts.Profile.Name;
            _name.ReadOnly = true;
            foreach (var entry in _programNav) entry.Value.Visible = CanSee(entry.Key);
        }
        Load += (_, _) => { LoadExams(); _versions.SelectedValue = OfficeVersions.Normalize(initialOfficeVersion); };
        ResumeLayout(true);
    }

    internal void RestoreCatalog(string app, string collection)
    {
        _collection = collection;
        Filter(app);
    }

    private Panel BuildSidebar()
    {
        var sidebar = new Panel { Dock = DockStyle.Left, Width = 220, BackColor = MosVisuals.Navy };
        var brandHeader = new Panel { Dock = DockStyle.Bottom, Height = 92 };
        using var logoStream = typeof(MainForm).Assembly.GetManifestResourceStream("MosTrainer.Assets.tin-hoc-can-tho.png");
        using var logoSource = Image.FromStream(logoStream);
        var logo = new PictureBox
        {
            Name = "BrandLogo",
            AccessibleName = "Tin Học Cần Thơ – Học thật - Làm thật - Chất lượng thật",
            AccessibleRole = AccessibleRole.Graphic,
            Image = new Bitmap(logoSource),
            SizeMode = PictureBoxSizeMode.Zoom,
            BackColor = Color.FromArgb(244, 244, 244),
            Dock = DockStyle.Top,
            Height = 88,
            TabStop = false
        };
        logo.Disposed += (_, _) => logo.Image.Dispose();
        var sub = Theme.Label("CNTT CƠ BẢN · NÂNG CAO · MOS", 7.5F, color: Color.FromArgb(159, 181, 204));
        sub.Dock = DockStyle.Fill;
        sub.AutoSize = false;
        sub.TextAlign = ContentAlignment.MiddleCenter;
        sub.Visible = false; logo.Dock = DockStyle.Fill;
        brandHeader.Controls.Add(sub);
        brandHeader.Controls.Add(logo);
        var nav = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true };
        Button Nav(string text, Action action, bool active = false)
        {
            var button = Theme.Button(text);
            button.AutoSize = false;
            button.Size = new Size(188, 36);
            button.Margin = new Padding(0, 0, 0, 4);
            button.TextAlign = ContentAlignment.MiddleLeft;
            button.ForeColor = Color.White;
            button.BackColor = active ? Color.FromArgb(4, 34, 65) : MosVisuals.Navy;
            button.FlatAppearance.BorderSize = 0;
            button.FlatAppearance.MouseOverBackColor = Color.FromArgb(51, 77, 109);
            button.Click += (_, _) => action();
            nav.Controls.Add(button);
            return button;
        }
        _programNav[ExamPrograms.Mos] = Nav(L("⌂   Trang chủ MOS", "⌂   MOS home"), () => SelectProgram(ExamPrograms.Mos), true);
        _historyNav = Nav(L("▤   Bảng điểm", "▤   Score history"), () => ShowHistory());
        _programNav[ExamPrograms.Basic] = Nav(L("▦   Thi CNTT cơ bản", "▦   Basic IT exams"), () => SelectProgram(ExamPrograms.Basic));
        _programNav[ExamPrograms.Advanced] = Nav(L("▦   Thi CNTT nâng cao", "▦   Advanced IT exams"), () => SelectProgram(ExamPrograms.Advanced));
        var label = Theme.Label(L("ỨNG DỤNG", "APPLICATIONS"), 8.5F, true, Color.FromArgb(159, 181, 204));
        _applicationHeading = label;
        label.Margin = new Padding(14, 24, 0, 12);
        nav.Controls.Add(label);
        foreach (var (app, title) in new[] { ("word", "Microsoft Word"), ("excel", "Microsoft Excel"), ("powerpoint", "PowerPoint") })
        {
            var button = Nav(title, () => Filter(app));
            button.Image = OfficeAppIcons.For(app);
            _applicationNav.Add(button);
        }
        nav.Controls.Add(_cnttStructure);
        Nav(L("?    Hướng dẫn", "?    Help"), ShowGuide);
        if (_accounts != null) Nav(L("Đăng xuất", "Sign out"), () => { SignOutRequested = true; Close(); });
        var navHost = new Panel { Dock = DockStyle.Fill, Padding = new Padding(8, 10, 8, 0) };
        navHost.Controls.Add(nav);
        nav.SizeChanged += (_, _) => { foreach (Button b in nav.Controls.OfType<Button>()) b.Width = Math.Max(100, nav.ClientSize.Width - SystemInformation.VerticalScrollBarWidth - 4); };
        var footer = Theme.Label("MOS Trainer Desktop", 8, color: Color.FromArgb(159, 181, 204));
        footer.Dock = DockStyle.Bottom;
        footer.AutoSize = false;
        footer.Height = 26;
        footer.Padding = new Padding(16, 8, 0, 0);
        sidebar.Controls.Add(navHost);
        sidebar.Controls.Add(footer);
        sidebar.Controls.Add(brandHeader);
        return sidebar;
    }

    private Control BuildSetup()
    {
        var card = new CardPanel { Padding = new Padding(20, 12, 20, 12), Margin = new Padding(0, 0, 14, 0) };
        var table = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 5 };
        _setupTable = table;
        table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 52));
        table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 48));
        foreach (int height in new[] { 26, 28, 22, 34, 44 }) table.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
        _selection.AutoSize = false;
        _selection.Dock = DockStyle.Fill;
        _selection.AutoEllipsis = true;
        table.Controls.Add(_selection, 0, 0);
        table.SetColumnSpan(_selection, 2);
        _description.AutoSize = false;
        _description.AutoEllipsis = true;
        _description.Dock = DockStyle.Fill;
        table.Controls.Add(_description, 0, 1);
        table.SetColumnSpan(_description, 2);
        table.Controls.Add(Theme.Label(L("Chế độ làm bài", "Exam mode"), 9, true), 0, 2);
        table.Controls.Add(Theme.Label(L("Họ tên học viên", "Student's full name"), 9, true), 1, 2);
        var modes = new FlowLayoutPanel { Dock = DockStyle.Fill, Margin = new Padding(0), WrapContents = true };
        _training.Margin = new Padding(0, 2, 16, 0);
        _testing.Margin = new Padding(0, 2, 0, 0);
        modes.Controls.AddRange(new Control[] { _training, _testing });
        table.Controls.Add(modes, 0, 3);
        table.Controls.Add(_name, 1, 3);
        _modeInfo.Dock = DockStyle.Fill;
        _modeInfo.AutoSize = false;
        table.Controls.Add(_modeInfo, 0, 4);
        var actions = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = Padding.Empty };
        _setupActions = actions;
        actions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 60));
        actions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40));
        actions.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        foreach (var button in new[] { _sample, _resume, _start })
        {
            button.Dock = DockStyle.Fill;
            button.AutoSize = false;
            button.MinimumSize = new Size(80, 40);
            button.Padding = new Padding(10, 3, 10, 3);
        }
        _sample.Margin = new Padding(0, 0, 8, 0);
        _start.Margin = new Padding(0);
        actions.Controls.Add(_sample, 0, 0);
        actions.Controls.Add(_start, 1, 0);
        table.Controls.Add(actions, 1, 4);
        card.Controls.Add(table);
        return card;
    }

    private void LoadExams()
    {
        var errors = new List<string>();
        _exams = ExamLoader.LoadAll(_examsRoot, errors)
            .OrderBy(e => e.App.ToLowerInvariant() switch
            {
                "word" => 0,
                "excel" => 1,
                "powerpoint" or "ppt" => 2,
                _ => 3
            })
            .ThenBy(e => e.Id)
            .ToList();
        RefreshPermissions();
        if (errors.Count > 0) MessageBox.Show(this, string.Join(Environment.NewLine, errors), L("Một số đề bị lỗi", "Some exams could not be loaded"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    private void SelectProgram(string program)
    {
        program = ExamPrograms.Normalize(program);
        if (!CanSee(program) && (CanSee(ExamPrograms.Mos) || CanSee(ExamPrograms.Basic) || CanSee(ExamPrograms.Advanced))) return;
        _program = program;
        _versionBar.Visible = _program == ExamPrograms.Mos;
        _versionRow.Height = _program == ExamPrograms.Mos ? UiScale.Pixels(this, 44) : 0;
        bool isMos = _program == ExamPrograms.Mos;
        _appFilterBar.Visible = isMos;
        _appFilterRow.Height = isMos ? UiScale.Pixels(this, 52) : 0;
        for (int i = 0; i < _applicationNav.Count; i++)
            _applicationNav[i].Visible = isMos && CanSee(ExamPrograms.Mos, new[] { "word", "excel", "powerpoint" }[i]);
        foreach (var button in _filters) button.Visible = isMos && CanSee(ExamPrograms.Mos, (string)button.Tag);
        _applicationHeading.Text = isMos ? L("ỨNG DỤNG", "APPLICATIONS") : L("CẤU TRÚC BỘ ĐỀ", "EXAM STRUCTURE");
        foreach (Control label in _cnttStructure.Controls.Cast<Control>().ToArray()) label.Dispose();
        _cnttStructure.Controls.Clear();
        if (!isMos)
        {
            var sections = CnttExamStructure.RequiredApps(_program);
            var rowStyle = _applicationNav[0];
            foreach (string app in sections)
            {
                string text = app switch
                {
                    "word" => _applicationNav[0].Text,
                    "excel" => _applicationNav[1].Text,
                    "powerpoint" => _applicationNav[2].Text,
                    _ => "⊞   Windows"
                };
                var label = new Label
                {
                    Text = text, AccessibleName = CnttExamStructure.Display(app),
                    AutoSize = false, Size = rowStyle.Size, Margin = rowStyle.Margin,
                    Padding = rowStyle.Padding, Font = rowStyle.Font,
                    TextAlign = rowStyle.TextAlign, ForeColor = rowStyle.ForeColor,
                    BackColor = Theme.Navy
                };
                var icon = OfficeAppIcons.For(app);
                if (icon != null)
                {
                    var padding = label.Padding;
                    label.Padding = new Padding(padding.Left + UiScale.Pixels(label, 28), padding.Top, padding.Right, padding.Bottom);
                    label.Paint += (_, e) =>
                    {
                        int size = UiScale.Pixels(label, 20);
                        OfficeAppIcons.Draw(e.Graphics, icon, new Rectangle(padding.Left, (label.Height - size) / 2, size, size));
                    };
                }
                _cnttStructure.Controls.Add(label);
            }
        }
        _cnttStructure.Visible = !isMos;
        UpdateCollectionVisibility();
        UpdateProgramHeading();
        foreach (var entry in _programNav)
            entry.Value.BackColor = entry.Key == _program ? Color.FromArgb(51, 77, 109) : Theme.Navy;
        Filter("all");
    }

    private bool HasCollections => _program == ExamPrograms.Mos && _exams.Any(e => e.ProgramKey == _program && e.OfficeVersionKey == _officeVersion && e.StudyOnly);

    private void UpdateCollectionVisibility()
    {
        foreach (var button in _collectionFilters)
            button.Visible = _exams.Any(e => e.ProgramKey == _program && e.OfficeVersionKey == _officeVersion && e.Category == (string)button.Tag);
        _collectionBar.Visible = HasCollections;
        _collectionRow.Height = HasCollections ? UiScale.Pixels(this, 52) : 0;
        bool showSummary = HasCollections || _program != ExamPrograms.Mos;
        _catalogSummary.Visible = showSummary;
        _catalogSummaryRow.Height = showSummary ? UiScale.Pixels(this, 32) : 0;
    }

    private void UpdateProgramHeading()
    {
        string name = ExamPrograms.Display(_program);
        _pageTitle.Text = $"Thi {name}";
        _breadcrumb.Text = L($"Không gian học viên   /   Thi {name}", $"Student workspace   /   {name} exams");
        _breadcrumb.AutoEllipsis = true;
        _pageDescription.Text = _program == ExamPrograms.Mos
            ? L($"Chọn dự án MOS {OfficeVersions.Display(_officeVersion)}: Word, Excel hoặc PowerPoint.", $"Choose a MOS {OfficeVersions.Display(_officeVersion)} project for Word, Excel, or PowerPoint.")
            : L($"Mỗi bộ đề gồm {string.Join(", ", CnttExamStructure.RequiredApps(_program).Select(CnttExamStructure.Display))}. Chọn một bộ đề để làm các phần cùng nhau.", $"Each exam contains {string.Join(", ", CnttExamStructure.RequiredApps(_program).Select(CnttExamStructure.Display))}. Select an exam to work on its sections together.");
        _pageNote.Text = _program == ExamPrograms.Mos
            ? L($"Đang xem {OfficeVersions.Display(_officeVersion)}. Các phiên bản khác có danh sách đề riêng.", $"Showing {OfficeVersions.Display(_officeVersion)}. Other versions have their own exams.")
            : L($"Bài thi và lịch sử kết quả {name} được quản lý riêng.", $"{name} exams and results are listed separately.");
    }

    private void Filter(string app)
    {
        ShowCatalogHost();
        if (_program != ExamPrograms.Mos) app = "all";
        if (!CanSee(_program, app)) app = "all";
        _appFilter = app;
        _cards.SuspendLayout();
        foreach (Control control in _cards.Controls.Cast<Control>().ToArray()) control.Dispose();
        _tiles.Clear();
        _cards.Controls.Clear();
        _cards.RowStyles.Clear();
        _cards.RowCount = 0;
        bool hasCollections = HasCollections;
        if (hasCollections && !_exams.Any(e => e.ProgramKey == _program && e.OfficeVersionKey == _officeVersion && e.Category == _collection))
            _collection = ExamCollections.Practice;
        var visible = MosMockExams.ForCatalog(_exams.Where(e => e.ProgramKey == _program && CanSee(e) &&
            (_program != ExamPrograms.Mos || e.OfficeVersionKey == _officeVersion) &&
            (!hasCollections || e.Category == _collection) &&
            (app == "all" || e.App.Equals(app, StringComparison.OrdinalIgnoreCase) || app == "powerpoint" && e.App.Equals("ppt", StringComparison.OrdinalIgnoreCase))));
        for (int i = 0; i < visible.Count; i++)
        {
            if (i % 3 == 0) { _cards.RowCount++; _cards.RowStyles.Add(new RowStyle(SizeType.Absolute, UiScale.Pixels(this, 178))); }
            var tile = new ExamTile(visible[i]);
            tile.Margin = new Padding(0, 0, UiScale.Pixels(this, 14), UiScale.Pixels(this, 14));
            tile.Click += (_, _) => ConfigureMosSelection(tile.Exam);
            _tiles.Add(tile);
            _cards.Controls.Add(tile, i % 3, i / 3);
        }
        if (visible.Count == 0)
        {
            _cards.RowCount = 1;
            _cards.RowStyles.Add(new RowStyle(SizeType.Absolute, UiScale.Pixels(this, 150)));
            string group = _program == ExamPrograms.Mos ? $"MOS · {OfficeVersions.Display(_officeVersion)}" + (HasCollections ? " · " + ExamCollections.Display(_collection) : "") : ExamPrograms.Display(_program);
            string appName = app switch { "word" => "Word", "excel" => "Excel", "powerpoint" => "PowerPoint", _ => app };
            var empty = Theme.Label(L($"Chưa có bài thi {group}{(app == "all" ? "" : " cho " + appName)}.\nCác bài thi sẽ xuất hiện tại đây khi được bổ sung.", $"No {group} exams are available{(app == "all" ? "" : " for " + appName)}.\nNew exams will appear here."), 11, color: Theme.Muted);
            empty.AutoSize = false;
            empty.Dock = DockStyle.Fill;
            empty.TextAlign = ContentAlignment.MiddleCenter;
            empty.BackColor = Color.White;
            empty.Margin = new Padding(0, 0, UiScale.Pixels(this, 14), UiScale.Pixels(this, 14));
            _cards.Controls.Add(empty, 0, 0);
            _cards.SetColumnSpan(empty, 3);
        }
        bool needsSetup = visible.Count > 0;
        _setupHost.Visible = needsSetup;
        _setupCard.Visible = _setupHeading.Visible = needsSetup;
        _setupRow.Height = needsSetup ? UiScale.Pixels(this, 184) : 0;
        _setupHeadingRow.Height = needsSetup ? UiScale.Pixels(this, 26) : 0;
        _cards.ResumeLayout(true);
        foreach (var button in _filters)
        {
            bool active = (string)button.Tag == app;
            if (active) Theme.Solid(button, Theme.Brand);
            else
            {
                button.BackColor = Color.White;
                button.ForeColor = Theme.Ink;
                button.FlatAppearance.BorderSize = 1;
                button.FlatAppearance.MouseOverBackColor = Theme.BrandLight;
            }
        }
        foreach (var button in _collectionFilters)
        {
            bool active = (string)button.Tag == _collection;
            button.BackColor = active ? Theme.Brand : Color.White;
            button.ForeColor = active ? Color.White : Theme.Ink;
            button.FlatAppearance.BorderColor = active ? Theme.Brand : Theme.Line;
            button.FlatAppearance.MouseOverBackColor = active ? Color.FromArgb(51, 78, 134) : Theme.BrandLight;
        }
        string module = app switch { "word" => "Word", "excel" => "Excel", "powerpoint" => "PowerPoint", _ => "MOS" };
        _catalogSummary.Text = $"{module} {(_program == ExamPrograms.Mos ? OfficeVersions.Normalize(_officeVersion) : "")} – {ExamCollections.Display(_collection)}: {visible.Count} " + (_collection == ExamCollections.Practice ? L("bài ôn", "practice exams") : "project");
        if (visible.Any(e => e.IsMosMock)) _catalogSummary.Text = L($"{module} {OfficeVersions.Normalize(_officeVersion)} – {ExamCollections.Display(_collection)}: {visible.Count} bài thi · {visible.Sum(e => e.MosProjects.Count)} project", $"{module} {OfficeVersions.Normalize(_officeVersion)} – {ExamCollections.Display(_collection)}: {visible.Count} exams · {visible.Sum(e => e.MosProjects.Count)} projects");
        if (_program != ExamPrograms.Mos) _catalogSummary.Text = L($"{visible.Count} bộ đề – {CnttExamStructure.RequiredApps(_program).Count} phần trong mỗi đề", $"{visible.Count} exams – {CnttExamStructure.RequiredApps(_program).Count} sections per exam");
        _cards.Invalidate(true);
        SelectExam(visible.FirstOrDefault(e => e.Id == _selected?.Id) ?? visible.FirstOrDefault());
        if (hasCollections && _officeVersion == OfficeVersions.Office2016)
            _pageNote.Text = L("Chọn bài theo tuần. Chấm từng câu khi ôn luyện hoặc hoàn thành để xem điểm trên thang 100. Đạt từ 70 điểm.", "Check questions during practice or submit for a score out of 100. Pass at 70.");
        else if (HasCollections) _pageNote.Text = visible.Any(e => e.IsMosMock)
            ? L("Mỗi bài thi gồm các project cùng môn. Bấm Làm bài rồi chọn project trên thanh đề để chuyển bài.", "Each exam contains projects for the same application. Select Start, then switch projects from the exam toolbar.")
            : L($"{OfficeVersions.Display(_officeVersion)} · {ExamCollections.Display(_collection)} · {visible.Count} project. Hoàn thành để xem điểm; ôn luyện 100 điểm, thi thử 1.000 điểm, đạt từ 70%.", $"{OfficeVersions.Display(_officeVersion)} · {ExamCollections.Display(_collection)} · {visible.Count} projects. Submit to see your score. Practice is out of 100, mock exams out of 1,000, with a 70% passing score.");
        UpdateMosCatalog();
        _catalog.AutoScrollPosition = Point.Empty;
    }

    private void ShowCatalogHost()
    {
        bool wasResultPage = _pageHost.Controls.Count > 0;
        foreach (Control page in _pageHost.Controls.Cast<Control>().ToArray()) page.Dispose();
        _pageHost.Controls.Clear();
        _pageHost.Visible = false;
        _catalogSurface.Visible = true;
        _catalog.Visible = true;
        _language.Enabled = true;
        AcceptButton = _start;
        CancelButton = null;
        foreach (var entry in _programNav)
            entry.Value.BackColor = entry.Key == _program ? Color.FromArgb(51, 77, 109) : Theme.Navy;
        if (_historyNav != null) _historyNav.BackColor = Theme.Navy;
        if (wasResultPage) UpdateProgramHeading();
    }

    private void ReturnToCatalog()
    {
        UpdateProgramHeading();
        Filter(_appFilter);
    }

    private void ShowPage(UserControl page, Button back, string breadcrumb)
    {
        foreach (Control previous in _pageHost.Controls.Cast<Control>().ToArray()) previous.Dispose();
        _pageHost.Controls.Clear();
        _catalogSurface.Visible = false;
        _language.Enabled = false;
        page.Dock = DockStyle.Fill;
        _pageHost.Controls.Add(page);
        _pageHost.Visible = true;
        _pageHost.BringToFront();
        _breadcrumb.Text = breadcrumb;
        AcceptButton = CancelButton = back;
        foreach (var button in _programNav.Values) button.BackColor = Theme.Navy;
        _historyNav.BackColor = Color.FromArgb(51, 77, 109);
        back.Focus();
        page.AutoScrollPosition = Point.Empty;
    }

    public void ShowHistory(string historyPath = null)
    {
        var view = new HistoryView(_accounts?.Profile.HistoryPath(_program) ?? historyPath, _program);
        view.BackRequested += (_, _) => ReturnToCatalog();
        ShowPage(view, view.ReturnButton, L($"Kết quả thi {ExamPrograms.Display(_program)}", $"{ExamPrograms.Display(_program)} exam results"));
    }

    public void ShowExamResult(Exam exam, string student, List<TaskResult> results, TimeSpan elapsed, bool englishQuestions = false)
    {
        var view = new ResultView(exam, student, results, elapsed, englishQuestions);
        view.BackRequested += (_, _) => ReturnToCatalog();
        ShowPage(view, view.ReturnButton, L($"Kết quả bài làm {exam.AppDisplay}", $"{exam.AppDisplay} results"));
    }

    private void SelectExam(Exam exam)
    {
        _selected = exam;
        foreach (var tile in _tiles) tile.Selected = tile.Exam == exam;
        _selection.Text = exam?.NumberedTitle ?? L("Chưa có bài kiểm tra cho ứng dụng này", "No exams are available for this application");
        _description.Text = exam == null ? L("Thêm đề vào thư mục Exams để bắt đầu.", "Add exams to the Exams folder to get started.") : L($"Microsoft {exam.AppVersionDisplay}  ·  {exam.QuestionCount} câu hỏi  ·  ", $"Microsoft {exam.AppVersionDisplay}  ·  {exam.QuestionCount} questions  ·  ") +
            (exam.StudyOnly ? exam.CategoryDisplay + (exam.HasTemplate ? L(" · Có file thực hành", " · Practice file available") : L(" · Chưa có file thực hành", " · Practice file unavailable")) : L($"{exam.TimeMinutes} phút", $"{exam.TimeMinutes} minutes"));
        if (exam?.IsCombined == true) _description.Text = L($"{exam.Sections.Count} phần: {string.Join(", ", exam.Sections.Select(section => section.AppDisplay))}. Nội dung và hình mẫu theo đề gốc.", $"{exam.Sections.Count} sections: {string.Join(", ", exam.Sections.Select(section => section.AppDisplay))}. Instructions and images come from the original exam.");
        if (exam?.IsMosMock == true) _description.Text = L($"Microsoft {exam.AppVersionDisplay} · {exam.MosProjects.Count} project · {exam.QuestionCount} câu hỏi · Chuyển project trong cùng bài thi.", $"Microsoft {exam.AppVersionDisplay} · {exam.MosProjects.Count} projects · {exam.QuestionCount} questions · Switch projects within the exam.");
        _setupHeading.Text = exam?.StudyOnly == true ? L("ÔN LUYỆN THEO GIÁO TRÌNH", "GUIDED PRACTICE") : L("THIẾT LẬP BÀI LÀM", "EXAM SETUP");
        if (exam?.IsMosMock == true) _setupHeading.Text = L("THIẾT LẬP BÀI THI THỬ", "MOCK EXAM SETUP");
        if (exam?.IsCombined == true) _setupHeading.Text = L("THIẾT LẬP BỘ ĐỀ", "EXAM SETUP");
        _start.Enabled = exam != null && (exam.QuestionCount > 0 || exam.IsCombined);
        _sample.Enabled = exam?.QuestionCount > 0;
        _sample.AccessibleDescription = exam == null ? L("Chọn một đề để xem bài mẫu.", "Select an exam to preview it.") : L("Xem đề và hình mẫu: ", "Preview instructions and reference images: ") + exam.NumberedTitle;
        _start.AccessibleDescription = exam == null ? L("Chọn một đề để làm bài.", "Select an exam to begin.") : L("Làm bài: ", "Start: ") + exam.NumberedTitle;
        UpdateProjectChoices();
        UpdateModeInfo();
    }

    private void UpdateProjectChoices()
    {
        bool saved = _selected != null && StudyPracticeSession.HasSavedProject(_selected, _studyLaunchOptions);
        _setupTable.SuspendLayout();
        _setupActions.SuspendLayout();
        _setupActions.Controls.Clear();
        _setupActions.ColumnStyles.Clear();
        _setupActions.ColumnCount = saved ? 3 : 2;
        _modeInfo.Visible = !saved;
        _setupTable.SetCellPosition(_setupActions, new TableLayoutPanelCellPosition(saved ? 0 : 1, 4));
        _setupTable.SetColumnSpan(_setupActions, saved ? 2 : 1);
        _resume.Visible = _resume.Enabled = saved;
        _start.Text = saved ? L("Làm bài mới", "Start a new attempt") : L("Làm bài", "Start");
        _start.AccessibleName = _start.Text;
        _start.AccessibleDescription = saved ? L("Bắt đầu từ file mẫu mới; bài đã lưu vẫn được giữ lại.", "Start a new attempt from the template. Your saved attempt is retained.") : L("Làm bài: ", "Start: ") + _selected?.NumberedTitle;
        _resume.AccessibleDescription = L("Tiếp tục project từ bản đã lưu gần nhất.", "Resume the most recently saved project.");
        foreach (float width in saved ? new float[] { 30, 36, 34 } : new float[] { 60, 40 })
            _setupActions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, width));
        _setupActions.Controls.Add(_sample, 0, 0);
        if (saved) _setupActions.Controls.Add(_resume, 1, 0);
        _setupActions.Controls.Add(_start, saved ? 2 : 1, 0);
        _resume.Margin = new Padding(0, 0, 8, 0);
        if (_catalogSurface.Visible) AcceptButton = saved ? _resume : _start;
        _setupActions.ResumeLayout(true);
        _setupTable.ResumeLayout(true);
    }

    private async void OpenSample()
    {
        var selected = _selected;
        if (selected == null || selected.QuestionCount == 0 || !await CheckAccountAccess(selected) || selected != _selected) return;
        var projects = _selected.IsMosMock ? _selected.MosProjects.ToList() : _selected.IsCombined
            ? _selected.Sections.Select((section, index) => section.ToStudyExam(_selected, index)).ToList()
            : new List<Exam> { _selected };
        var first = projects.FirstOrDefault(part => part.Tasks.Count > 0) ?? projects[0];
        using var sample = new StudyProjectForm(projects, first, true, _selected.IsCombined ? _selected : null, previewOnly: true, mockExam: _selected.IsMosMock ? _selected : null, englishQuestions: _englishMosQuestions);
        sample.ShowDialog(this);
    }

    private void UpdateModeInfo() => _modeInfo.Text = _selected?.StudyOnly == true && _selected.OfficeVersionKey == OfficeVersions.Office2016 && !_selected.Tasks.Any(MosTrainer.Grading.Grader.NeedsDocument)
        ? L("Tự đối chiếu từng câu với đề gốc trong Tài nguyên.", "Review each task against the original in Resources.")
        : _selected?.StudyOnly == true
        ? (_training.Checked ? L("Bấm Làm bài, dùng Chấm câu này trên thanh đề.", "Select Start, then Check question on the exam toolbar.") : L("Tự làm trước; kết thúc để xem hướng dẫn.", "Complete the exam, then view the guidance."))
        : (_training.Checked ? L("Bấm Làm bài để mở Office và chấm từng câu.", "Select Start to open Office and check individual questions.") : L("Đếm ngược thời gian, xem điểm sau khi nộp.", "Take a timed exam and view your score after submitting."));

    private async void StartExam(bool startFresh)
    {
        var selected = _selected;
        if (selected == null || !await CheckAccountAccess(selected) || selected != _selected) return;
        if (_selected.IsMosMock)
        {
            var projects = _selected.MosProjects;
            string savedProject = startFresh ? "" : StudyPracticeSession.SavedProjectId(_selected, _studyLaunchOptions);
            var first = projects.FirstOrDefault(p => p.Id == savedProject) ?? projects[0];
            using var mock = new StudyProjectForm(projects, first, _training.Checked, launchOptions: _studyLaunchOptions, startFresh: startFresh, mockExam: _selected, englishQuestions: _englishMosQuestions);
            Hide();
            try { mock.ShowDialog(); }
            finally { Show(); Activate(); UpdateProjectChoices(); if (mock.SavedProjectFolder.Length > 0) _pageNote.Text = L("Đã lưu các project của bài thi. Chọn Mở lại bài cũ để tiếp tục hoặc Làm bài mới từ đầu.", "Exam projects saved. Resume the saved exam or start a new attempt."); }
            if (mock.Submission != null) GradeSubmission(mock.Submission, mock.EnglishQuestions);
            return;
        }
        if (_selected.IsCombined)
        {
            var parts = _selected.Sections.Select((section, index) => section.ToStudyExam(_selected, index)).ToList();
            var first = parts.FirstOrDefault(part => part.Tasks.Count > 0) ?? parts[0];
            using var combined = new StudyProjectForm(parts, first, _training.Checked, _selected, _studyLaunchOptions, startFresh: startFresh);
            Hide();
            try { combined.ShowDialog(); }
            finally { Show(); Activate(); UpdateProjectChoices(); if (combined.SavedProjectFolder.Length > 0) _pageNote.Text = L("Đã lưu project. Chọn Mở lại bài cũ để tiếp tục hoặc Làm bài mới từ file mẫu.", "Project saved. Resume it or start a new attempt from the template."); }
            if (combined.Submission != null) GradeSubmission(combined.Submission);
            return;
        }
        if (_selected.StudyOnly || _selected.ProgramKey == ExamPrograms.Mos)
        {
            var projects = _selected.StudyOnly ? _exams.Where(e => e.StudyOnly && e.ProgramKey == _selected.ProgramKey &&
                e.OfficeVersionKey == _selected.OfficeVersionKey && e.App == _selected.App && e.Category == _selected.Category)
                .OrderBy(e => e.ProjectNumber).ToList() : new List<Exam> { _selected };
            using var study = new StudyProjectForm(projects, _selected, _training.Checked, launchOptions: _studyLaunchOptions, startFresh: startFresh, englishQuestions: _englishMosQuestions);
            Hide();
            try { study.ShowDialog(); }
            finally { Show(); Activate(); UpdateProjectChoices(); if (study.SavedProjectFolder.Length > 0) _pageNote.Text = L("Đã lưu project. Chọn Mở lại bài cũ để tiếp tục hoặc Làm bài mới từ file mẫu.", "Project saved. Resume it or start a new attempt from the template."); }
            if (study.Submission != null) GradeSubmission(study.Submission, study.EnglishQuestions);
            return;
        }
        string student = _name.Text.Trim();
        if (student.Length == 0)
        {
            MessageBox.Show(this, L("Vui lòng nhập họ tên học viên.", "Enter the student's full name."), L("Bắt đầu làm bài", "Start exam"), MessageBoxButtons.OK, MessageBoxIcon.Information);
            _name.Focus();
            return;
        }
        OfficeSession session = null;
        UseWaitCursor = true;
        _start.Enabled = false;
        try { session = OfficeSession.Create(_selected.App, _selected.TemplatePath); session.Start(); }
        catch (Exception ex)
        {
            session?.Dispose();
            MessageBox.Show(this, L("Không mở được Microsoft Office:", "Could not open Microsoft Office:") + Environment.NewLine + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }
        finally { UseWaitCursor = false; _start.Enabled = true; }
        var bar = new TaskBarForm(_selected, session, _training.Checked, student);
        ExamCompletedEventArgs completed = null;
        bar.ExamCompleted += (_, result) => completed = result;
        bar.FormClosed += (_, _) =>
        {
            session.Dispose();
            Show();
            if (completed != null) ShowExamResult(completed.Exam, completed.Student, completed.Results, completed.Elapsed);
            Activate();
        };
        Hide();
        bar.Show();
    }

    private void GradeSubmission(StudySubmission submission, bool englishQuestions = false)
    {
        if (_gradingSubmission) return;
        _gradingSubmission = true;
        var page = new UserControl { Dock = DockStyle.Fill, Padding = new Padding(28) };
        var status = Theme.Label(L("Đang chấm bài đã lưu…", "Grading the saved exam…"), 16, true);
        status.Dock = DockStyle.Top;
        var progress = new ProgressBar { Dock = DockStyle.Top, Height = 18, Maximum = Math.Max(1, submission.Exam.QuestionCount) };
        var note = Theme.Label(L("Bài làm đã được lưu. Kết quả sẽ hiện tại đây khi chấm xong.", "Your submission was saved. Results will appear when grading finishes."), 10, color: Theme.Muted);
        note.Dock = DockStyle.Top;
        var back = Theme.Button(L("Về danh sách bài thi", "Back to exams"));
        back.Dock = DockStyle.Bottom; back.Enabled = false;
        back.Click += (_, _) => ReturnToCatalog();
        page.Controls.Add(note); page.Controls.Add(progress); page.Controls.Add(status); page.Controls.Add(back);
        ShowPage(page, back, L("Đang chấm bài", "Grading"));
        Enabled = false; UseWaitCursor = true;
        string student = string.IsNullOrWhiteSpace(_name.Text) ? L("Học viên", "Student") : _name.Text.Trim();
        void OnUi(Action action)
        {
            if (IsDisposed || !IsHandleCreated) return;
            try { BeginInvoke((Action)(() => { if (!IsDisposed) action(); })); }
            catch (InvalidOperationException) { }
        }
        void Finish(List<TaskResult> results, Exception failure)
        {
            try
            {
                if (failure != null) throw failure;
                string historyError = "";
                try { ResultStore.Save(submission.Exam, student, submission.Exam.Category == ExamCollections.Practice, results, submission.Elapsed, _accounts?.Profile.HistoryPath(submission.Exam.ProgramKey) ?? _studyLaunchOptions.HistoryPath); }
                catch (Exception ex) { historyError = ex.Message; }
                ShowExamResult(submission.Exam, student, results, submission.Elapsed, englishQuestions);
                if (historyError.Length > 0) _breadcrumb.Text = L("Đã chấm bài; chưa lưu được lịch sử: ", "Graded, but could not save score history: ") + historyError;
            }
            catch (Exception ex)
            {
                status.Text = L("Chưa chấm được bài: ", "Could not grade the exam: ") + ex.Message;
                note.Text = L("Bài nộp vẫn được giữ tại: ", "Your submission is retained at: ") + submission.Folder;
                back.Enabled = true;
            }
            finally { Enabled = true; UseWaitCursor = false; _gradingSubmission = false; Activate(); }
        }
        var worker = new Thread(() =>
        {
            List<TaskResult> results = null; Exception failure = null;
            try { results = submission.Grade((done, total) => OnUi(() => { if (!progress.IsDisposed) { progress.Value = Math.Min(progress.Maximum, done); status.Text = L($"Đang chấm câu {done}/{total}…", $"Grading question {done}/{total}…"); } })); }
            catch (Exception ex) { failure = ex; }
            OnUi(() => Finish(results, failure));
        }) { IsBackground = true, Name = "MOS submission grading" };
        worker.SetApartmentState(ApartmentState.STA);
        try { worker.Start(); } catch (Exception ex) { Finish(null, ex); }
    }

    private void ShowGuide() => MessageBox.Show(this,
        UiLanguage.English
            ? "1. Choose MOS, Basic IT or Advanced IT from the sidebar. In MOS, select your Office version and application.\n"
              + "2. Select an exam and choose Preview exam to view its instructions or Start to open the practice file.\n"
              + "3. Select a question tab to work. In training mode, check individual questions and view guidance.\n"
              + "4. Use Save project or Save exam to return to the list and resume later. A new attempt starts from the template.\n"
              + "5. Mock exams group projects for the same application. Switch projects from the exam toolbar.\n"
              + "6. Finish to submit your work and see results. The passing score is 70 out of 100 for practice or 700 out of 1,000 for mock exams."
            :
        "1. Chọn Thi CNTT cơ bản, Thi CNTT nâng cao hoặc Thi MOS ở menu bên trái.\n" +
        "2. Trong MOS, chọn phiên bản Office rồi chọn Word, Excel hoặc PowerPoint. Office 365 giữ ba bài mẫu có chấm điểm.\n" +
        "3. Chọn thẻ đề rồi bấm Mở bài mẫu để xem nội dung, hoặc Làm bài để mở ứng dụng. Câu hỏi hiện sau khi tệp thực hành đã mở xong.\n" +
        "4. Chọn câu bằng các tab. Nút Chấm câu này nằm ngay sau Lưu project trên thanh trên cùng; câu cần đối chiếu sẽ nêu rõ.\n" +
        "5. Bấm Lưu project để lưu bài vào thư mục tạm, đóng các file của phiên làm bài và quay về danh sách. Chọn Mở lại bài cũ để tiếp tục, hoặc Làm bài mới để bắt đầu từ file mẫu và giữ nguyên bản đã lưu.\n" +
        "6. Mỗi bài thi thử MOS gộp 7 project cùng môn; chọn project trên thanh đề để chuyển. Lưu project lưu cả bài thi. Reset project chỉ làm mới project đang chọn.\n" +
        "7. Hoàn thành lưu và đóng bài, rồi hiển thị kết quả tại đây. Project ôn chấm trên 100 điểm (đạt 70); bài thi thử trên 1.000 điểm (đạt 700). Điểm tính theo toàn bộ số câu; câu chưa xác minh được sẽ ghi Cần đối chiếu.\n\n" +
        "Ba nhóm thi có danh sách bài và lịch sử kết quả riêng. Đánh dấu hoàn thành chỉ ghi nhận tiến độ, không thay thế chấm điểm.",
        L("Hướng dẫn làm bài", "Exam help"), MessageBoxButtons.OK, MessageBoxIcon.Information);
}
