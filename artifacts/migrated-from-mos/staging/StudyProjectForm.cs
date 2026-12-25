using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.Grading;

namespace MosTrainer.UI;

/// <summary>Đọc nguyên đề, thực hành trên bản sao và đối chiếu hướng dẫn của giáo trình.</summary>
public sealed class StudyProjectForm : Form
{
    private readonly IReadOnlyList<Exam> _projects;
    private readonly Exam _combinedExam;
    private readonly Exam _mockExam;
    private readonly StudyPracticeSession _practiceSession;
    private readonly bool _previewOnly;
    private readonly bool _dockWithOffice;
    private readonly bool _training;
    private FlowLayoutPanel _dockTabs;
    private Panel _dockBody;
    private Label _dockSummary;
    private Button _dockOverview, _dockCollapse, _dockExpand;
    private Label _dockProjectTitle;
    private Panel _openingPanel;
    private Label _openingText;
    private Button _retryOpen;
    private Button _reset;
    private Button _saveProject;
    private bool _savingProject;
    public string SavedProjectFolder { get; private set; } = "";
    public StudySubmission Submission { get; private set; }
    private readonly System.Diagnostics.Stopwatch _elapsed = System.Diagnostics.Stopwatch.StartNew();
    private ProgressBar _openingProgress;
    private readonly List<Button> _dockQuestionButtons = new();
    private bool _overview, _collapsed, _expanded;
    private bool _automaticOpeningReady, _documentReady, _openingDocument, _resetPending;
    private readonly List<Button> _sectionButtons = new();
    private readonly ComboBox _project = new() { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, DisplayMember = "NumberedTitle", AccessibleName = "Project trong bộ đề" };
    private readonly ListBox _questions = new() { Dock = DockStyle.Fill, IntegralHeight = false, BorderStyle = BorderStyle.None, AccessibleName = "Câu hỏi trong project" };
    private readonly RichTextBox _text = new() { Dock = DockStyle.Fill, ReadOnly = true, BorderStyle = BorderStyle.None, BackColor = Color.White, Font = new Font("Segoe UI", 11F), ScrollBars = RichTextBoxScrollBars.Vertical, DetectUrls = false, AccessibleName = "Đề bài và hướng dẫn giáo trình" };
    private readonly Label _questionTitle = Theme.Label("", 11, true);
    private readonly TableLayoutPanel _questionLayout = new() { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Margin = Padding.Empty, AccessibleName = "Vùng đề bài" };
    private bool _layingOutQuestion;
    private readonly Panel _status = new() { Dock = DockStyle.Fill, Margin = Padding.Empty };
    private readonly Label _reference = Theme.Label("", 9, color: Theme.Muted);
    private readonly Label _progress = Theme.Label("", 9, color: Theme.Muted);
    private readonly TabControl _contentTabs = new() { Dock = DockStyle.Fill, AccessibleName = "Nội dung và hình mẫu đề gốc" };
    private readonly TabPage _imageTab = new("Mẫu đề gốc");
    private readonly ReferenceImageView _images = new();
    private readonly Button _check = Theme.Button("Chấm câu này", true);
    private readonly Label _feedback = new() { Dock = DockStyle.Fill, AutoSize = false, AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft, UseMnemonic = false, Font = new Font("Segoe UI", 9F), Margin = Padding.Empty, BackColor = Color.Transparent, Visible = false, AccessibleName = "Kết quả kiểm tra câu" };
    private readonly Button _hint = Theme.Button("Xem hướng dẫn");
    private readonly Button _mark = Theme.Button("Đánh dấu hoàn thành");
    private readonly Button _exportFolder = Theme.Button("Th? m?c l?u?");
    private readonly Button _finish = Theme.Button("Hoàn thành", true);
    private readonly Dictionary<string, bool[]> _completed = new();
    private readonly Dictionary<string, QuestionCheckResult[]> _questionChecks = new();
    private readonly Dictionary<string, int> _selectedQuestions = new();
    private bool _changingProject;
    private bool _answersUnlocked, _showHint;
    private Exam Current => (Exam)_project.SelectedItem;

    public StudyProjectForm(IReadOnlyList<Exam> projects, Exam selected, bool training, Exam combinedExam = null, StudyLaunchOptions launchOptions = null, bool previewOnly = false, bool startFresh = false, Exam mockExam = null)
    {
        if (projects.Count == 0 || !projects.Contains(selected)) throw new ArgumentException("Bộ đề không có project được chọn.");
        _projects = projects;
        _combinedExam = combinedExam;
        _mockExam = mockExam;
        _training = training;
        DoubleBuffered = true;
        _check.AccessibleName = "Chấm câu này";
        _check.AccessibleDescription = "Chấm riêng câu đang chọn và hiển thị kết quả ngay dưới nội dung câu hỏi.";
        _previewOnly = previewOnly;
        _dockWithOffice = !previewOnly && launchOptions != null;
        if (!previewOnly && launchOptions != null && (combinedExam != null || _dockWithOffice)) _practiceSession = new StudyPracticeSession(mockExam ?? combinedExam ?? selected, launchOptions, startFresh);
        bool compactCombined = combinedExam != null && projects.All(project => project.Tasks.Count <= 1) && !projects.SelectMany(project => project.Tasks).Any(task => task.Guidance.Length > 0);
        _answersUnlocked = training;
        foreach (var exam in projects)
        {
            _completed[exam.Id] = new bool[exam.Tasks.Count];
            _questionChecks[exam.Id] = new QuestionCheckResult[exam.Tasks.Count];
        }
        string headingText = mockExam != null ? mockExam.Title : combinedExam == null ? $"{selected.AppVersionDisplay} – {selected.CategoryDisplay}" : combinedExam.Title;
        if (previewOnly) headingText = "Bài mẫu – " + (mockExam?.NumberedTitle ?? combinedExam?.NumberedTitle ?? selected.NumberedTitle);
        Theme.Configure(this, $"MOS Trainer – {headingText}", new Size(1160, 780), new Size(900, 620));
        var body = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(20), ColumnCount = 1, RowCount = 5 };
        body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        foreach (float height in new float[] { 68, 44, 0, 50, 104 })
            body.RowStyles.Add(new RowStyle(height == 0 ? SizeType.Percent : SizeType.Absolute, height == 0 ? 100 : height));
        if (compactCombined)
        {
            body.Padding = new Padding(12);
            body.RowStyles[0].Height = 68;
            body.RowStyles[3].Height = 28;
            body.RowStyles[4].Height = 56;
        }
        var heading = new Panel { Dock = DockStyle.Fill };
        var title = Theme.Label(headingText, 18, true);
        title.Dock = DockStyle.Top;
        var note = Theme.Label(previewOnly ? "Xem đề và hình mẫu. Bấm Làm bài ở danh sách đề để bắt đầu thực hành." : "Chấm câu này kiểm tra câu đang mở. Hoàn thành lưu bài, đóng file và xem điểm; phần cần đối chiếu được nêu rõ.", 9.5F, color: Theme.Muted);
        note.Dock = DockStyle.Bottom;
        note.AutoSize = false;
        note.Height = 27;
        heading.Controls.Add(title); heading.Controls.Add(note);
        body.Controls.Add(heading, 0, 0);
        var projectRow = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, Margin = Padding.Empty };
        projectRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 80));
        projectRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        var projectLabel = Theme.Label(combinedExam == null ? "Project" : "Phần thi", 10, true);
        projectLabel.Dock = DockStyle.Fill;
        projectLabel.TextAlign = ContentAlignment.MiddleLeft;
        projectRow.Controls.Add(projectLabel, 0, 0);
        if (combinedExam == null) projectRow.Controls.Add(_project, 1, 0);
        else
        {
            _project.AccessibleName = "Phần trong bộ đề CNTT";
            _project.Visible = false;
            var sectionHost = new Panel { Dock = DockStyle.Fill };
            sectionHost.Controls.Add(_project);
            var sectionTabs = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, AutoScroll = true };
            for (int index = 0; index < projects.Count; index++)
            {
                int selectedIndex = index;
                var button = Theme.Button($"{index + 1}. {projects[index].AppDisplay}");
                button.AccessibleName = projects[index].Title;
                button.Click += (_, _) =>
                {
                    if (_project.SelectedIndex == selectedIndex && _automaticOpeningReady) OpenAutomaticPart();
                    else _project.SelectedIndex = selectedIndex;
                };
                _sectionButtons.Add(button);
                sectionTabs.Controls.Add(button);
            }
            sectionHost.Controls.Add(sectionTabs);
            sectionTabs.BringToFront();
            projectRow.Controls.Add(sectionHost, 1, 0);
        }
        body.Controls.Add(projectRow, 0, 1);
        var content = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, Padding = new Padding(0, 4, 0, 4) };
        content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 24));
        content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 76));
        var questionList = new CardPanel { Dock = DockStyle.Fill, Padding = new Padding(8), Margin = new Padding(0, 0, 10, 0) };
        questionList.Controls.Add(_questions);
        var questionBody = new CardPanel { Dock = DockStyle.Fill, Padding = new Padding(14), Margin = Padding.Empty };
        _questionTitle.Dock = DockStyle.Fill;
        _questionTitle.Height = 55;
        if (combinedExam != null) _questionTitle.Height = 26;
        _questionTitle.AutoSize = false;
        _questionTitle.AutoEllipsis = true;
        var textTab = new TabPage("Nội dung") { BackColor = Color.White };
        textTab.Controls.Add(_text);
        _imageTab.Controls.Add(_images);
        _contentTabs.TabPages.Add(textTab);
        _questionLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        _questionLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, _questionTitle.Height));
        _questionLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        Control questionContent = combinedExam != null || projects.Any(p => p.Tasks.Any(t => t.Images.Count > 0)) ? _contentTabs : _text;
        questionContent.Margin = Padding.Empty;
        _questionLayout.Controls.Add(_questionTitle, 0, 0);
        _questionLayout.Controls.Add(questionContent, 0, 1);
        questionBody.Controls.Add(_questionLayout);
        _questionLayout.SizeChanged += (_, _) => UpdateQuestionRows();
        _questionTitle.FontChanged += (_, _) => UpdateQuestionRows();
        content.Controls.Add(questionList, 0, 0); content.Controls.Add(questionBody, 1, 0);
        if (compactCombined)
        {
            questionList.Visible = false;
            content.ColumnStyles[0].SizeType = SizeType.Absolute;
            content.ColumnStyles[0].Width = 0;
            content.ColumnStyles[1].Width = 100;
        }
        body.Controls.Add(content, 0, 2);
        _reference.Dock = DockStyle.Fill;
        _reference.AutoSize = false;
        _reference.AutoEllipsis = true;
        _status.Controls.Add(_reference);
        _status.Controls.Add(_feedback);
        _feedback.BringToFront();
        body.Controls.Add(_status, 0, 3);
        var actions = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 3, ColumnCount = 1, Margin = Padding.Empty };
        actions.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
        actions.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
        actions.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        var navigation = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, AutoScroll = true, Margin = Padding.Empty };
        navigation.Controls.AddRange(new Control[] { _mark, _hint });
        var files = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, AutoScroll = true, Margin = Padding.Empty };
        files.Controls.AddRange(new Control[] { _exportFolder, _check, _finish });
        if (compactCombined)
        {
            navigation.Visible = false;
            actions.RowStyles[0].Height = 0;
            files.Controls.Add(_mark);
            files.Controls.Add(_check);
            files.Controls.SetChildIndex(_mark, 0);
            files.Controls.SetChildIndex(_check, 0);
            _mark.Text = "Đánh dấu đã làm";
        }
        _finish.Visible = true;
        _finish.AccessibleName = "Hoàn thành";
        _finish.AccessibleDescription = "Lưu bài, đóng file làm bài và chấm điểm toàn bộ project ôn hoặc bài thi thử.";
        _finish.Enabled = projects.Any(project => project.Tasks.Count > 0);
        _progress.Dock = DockStyle.Fill;
        _progress.AutoSize = false;
        actions.Controls.Add(navigation, 0, 0); actions.Controls.Add(files, 0, 1); actions.Controls.Add(_progress, 0, 2);
        if (previewOnly)
        {
            _mark.Visible = false;
            _check.Visible = _finish.Visible = _progress.Visible = false;
            files.Visible = false;
            actions.RowStyles[1].Height = 0;
            body.RowStyles[4].Height = compactCombined ? 0 : 44;
        }
        body.Controls.Add(actions, 0, 4);
        Controls.Add(body);
        if (_dockWithOffice) BuildOfficeDock(body, questionBody);
        _project.SelectedIndexChanged += (_, _) => ShowProject();
        _questions.SelectedIndexChanged += (_, _) =>
        {
            if (!_changingProject && Current != null && _questions.SelectedIndex >= 0) _selectedQuestions[Current.Id] = _questions.SelectedIndex;
            _overview = false; _showHint = false; ShowQuestion();
        };
        _check.Click += (_, _) => CheckCurrent();
        _exportFolder.AccessibleName = "??i th? m?c l?u MOSTrainer";
        _exportFolder.Click += (_, _) => {
            using var picker = new FolderBrowserDialog { Description = "Ch?n th? m?c l?u Cert.dotx", SelectedPath = ExportFolderSettings.Folder, ShowNewFolderButton = true };
            if (picker.ShowDialog(this) == DialogResult.OK) {
                try { ExportFolderSettings.Folder = picker.SelectedPath; ShowQuestion(); }
                catch (Exception ex) { MessageBox.Show(this, ex.Message, "Kh?ng ??i ???c th? m?c l?u"); }
            }
        };
        _hint.Click += (_, _) => { _showHint = !_showHint; ShowQuestion(); if (_dockWithOffice) PlaceOfficeDock(); };
        _mark.Click += (_, _) =>
        {
            int index = _questions.SelectedIndex;
            if (index < 0) return;
            _completed[Current.Id][index] = !_completed[Current.Id][index];
            ShowQuestion();
        };
        _finish.Click += (_, _) =>
        {
            if (_practiceSession != null) SaveProjectAndReturn(complete: true);
            else { _answersUnlocked = true; _showHint = true; _finish.Enabled = false; ShowQuestion(); }
        };
        _project.DataSource = projects.ToList();
        _project.SelectedItem = selected;
        if (_practiceSession != null)
        {
            Shown += (_, _) =>
            {
                _automaticOpeningReady = true;
                if (_dockWithOffice) PlaceOfficeDock();
                BeginInvoke((Action)(() => { if (!IsDisposed) OpenAutomaticPart(); }));
            };
        }
        ResumeLayout(true);
    }

    private void BuildOfficeDock(Control reader, Control questionBody)
    {
        FormBorderStyle = FormBorderStyle.None;
        TopMost = true;
        StartPosition = FormStartPosition.Manual;
        MinimumSize = Size.Empty;
        BackColor = Color.White;

        var header = new BufferedTableLayoutPanel { Dock = DockStyle.Top, Height = 42, ColumnCount = 3, RowCount = 1, BackColor = Theme.Brand, Padding = new Padding(14, 4, 10, 3) };
        header.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 27));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 43));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, _combinedExam == null ? 500 : 480));
        _dockSummary = Theme.Label("", 9.5F, true, Color.White);
        _dockSummary.Dock = DockStyle.Fill;
        _dockSummary.AutoSize = false;
        _dockSummary.AutoEllipsis = true;
        _dockSummary.TextAlign = ContentAlignment.MiddleLeft;
        header.Controls.Add(_dockSummary, 0, 0);
        _dockProjectTitle = Theme.Label("", 9.5F, true, Color.White);
        _dockProjectTitle.Dock = DockStyle.Fill;
        _dockProjectTitle.AutoSize = false;
        _dockProjectTitle.AutoEllipsis = true;
        _dockProjectTitle.TextAlign = ContentAlignment.MiddleLeft;
        _dockProjectTitle.AccessibleName = "Tên bài đang làm";
        header.Controls.Add(_dockProjectTitle, 1, 0);
        if (_mockExam != null)
        {
            header.Controls.Remove(_dockProjectTitle);
            _dockProjectTitle.Dispose();
            _dockProjectTitle = null;
            _project.AccessibleName = "Chuyển project trong bài thi thử";
            _project.AccessibleDescription = "Chọn project bất kỳ trong cùng bài thi; bài làm ở project khác được giữ nguyên.";
            _project.Dock = DockStyle.Fill;
            _project.Margin = new Padding(4, 1, 8, 1);
            header.Controls.Add(_project, 1, 0);
        }
        else
        {
            // Practice and CNTT retain their existing navigation.
            _project.Dock = DockStyle.None;
            _project.Visible = false;
            Controls.Add(_project);
        }
        var headerActions = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false, Margin = Padding.Empty };
        var back = Theme.Button("Lưu project", true);
        _saveProject = back;
        back.AccessibleName = "Lưu project";
        back.AccessibleDescription = _mockExam != null ? "Lưu các project đang làm của bài thi, đóng các file của phiên làm bài rồi quay về danh sách." : "Lưu bài đang làm vào thư mục tạm, đóng các file của phiên làm bài và quay về danh sách để mở lại bài cũ hoặc làm bài mới.";
        back.Click += (_, _) => SaveProjectAndReturn();
        var collapse = Theme.Button("Thu gọn", true);
        _dockCollapse = collapse;
        collapse.AccessibleName = "Thu gọn thanh câu hỏi";
        collapse.Click += (_, _) =>
        {
            _collapsed = !_collapsed;
            collapse.Text = _collapsed ? "Hiện đề" : "Thu gọn";
            UpdateOpeningVisibility();
            PlaceOfficeDock();
        };
        _check.BackColor = Color.White;
        _check.ForeColor = Theme.Brand;
        _check.FlatAppearance.MouseOverBackColor = Theme.BrandLight;
        foreach (var button in new[] { _check, back, collapse })
        {
            button.MinimumSize = new Size(60, 30);
            button.Padding = new Padding(6, 0, 6, 0);
            button.Margin = new Padding(3, 0, 0, 0);
            button.Size = new Size(button.GetPreferredSize(Size.Empty).Width, 30);
            button.AutoSize = false;
            headerActions.Controls.Add(button);
        }
        if (_combinedExam == null)
        {
            _reset = Theme.Button("Reset project", true);
            _reset.AccessibleName = "Reset project";
            _reset.AccessibleDescription = "Mở bản làm mới từ file gốc, xóa kết quả chấm và dấu hoàn thành của project này. Bản làm trước được giữ nguyên.";
            _reset.MinimumSize = new Size(110, 30);
            _reset.Padding = new Padding(8, 0, 8, 0);
            _reset.Margin = new Padding(3, 0, 0, 0);
            _reset.Size = new Size(_reset.GetPreferredSize(Size.Empty).Width, 30);
            _reset.AutoSize = false;
            _reset.Click += (_, _) =>
            {
                if (_openingDocument || !_documentReady) return;
                _resetPending = true;
                OpenAutomaticPart();
            };
            headerActions.Controls.Add(_reset);
        }
        if (_combinedExam != null)
        {
            var expand = Theme.Button("Phóng to đề", true);
            _dockExpand = expand;
            expand.AccessibleName = "Phóng to vùng đề";
            expand.MinimumSize = new Size(60, 30);
            expand.Padding = new Padding(6, 0, 6, 0);
            expand.Margin = new Padding(3, 0, 0, 0);
            expand.Size = new Size(expand.GetPreferredSize(Size.Empty).Width, 30);
            expand.AutoSize = false;
            expand.Click += (_, _) =>
            {
                _expanded = !_expanded;
                _collapsed = false;
                UpdateOpeningVisibility();
                collapse.Text = "Thu gọn";
                expand.Text = _expanded ? "Cỡ thường" : "Phóng to đề";
                PlaceOfficeDock();
            };
            headerActions.Controls.Add(expand);
        }
        header.Controls.Add(headerActions, 2, 0);

        _dockBody = new BufferedPanel { Dock = DockStyle.Fill };
        _dockTabs = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 42, Padding = new Padding(14, 4, 14, 0), BackColor = Theme.Toolbar, WrapContents = false, AutoScroll = true, AccessibleName = _combinedExam == null ? "Các câu hỏi MOS" : "Các phần thi và yêu cầu CNTT" };
        foreach (var button in _sectionButtons)
        {
            button.MinimumSize = new Size(80, 30);
            button.Padding = new Padding(8, 0, 8, 0);
            button.Margin = new Padding(0, 0, 4, 0);
            _dockTabs.Controls.Add(button);
        }
        questionBody.Dock = DockStyle.Fill;
        questionBody.Padding = new Padding(16, 4, 16, 4);
        questionBody.Margin = Padding.Empty;
        var actions = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 48, BackColor = Theme.Toolbar, Padding = new Padding(14, 6, 14, 4), WrapContents = false, AutoScroll = true };
        foreach (var button in new Button[] { _mark, _hint, _finish, _exportFolder })
        {
            button.MinimumSize = new Size(80, 32);
            button.Padding = new Padding(8, 0, 8, 0);
            actions.Controls.Add(button);
        }
        _check.Visible = true;
        _status.Dock = DockStyle.Bottom;
        _status.Height = 24;
        _status.Padding = new Padding(14, 0, 14, 0);
        _reference.TextAlign = ContentAlignment.MiddleLeft;
        _dockBody.Controls.Add(questionBody);
        _dockBody.Controls.Add(_status);
        _dockBody.Controls.Add(actions);
        _dockBody.Controls.Add(_dockTabs);
        // Keep the selection and progress models, but use horizontal question tabs while Office is open.
        _questions.Dock = DockStyle.None;
        _questions.Visible = false;
        _progress.Visible = false;
        Controls.Add(_questions);
        Controls.Add(_progress);
        Controls.Remove(reader);
        reader.Dispose();
        _openingPanel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(18, 10, 18, 8), AccessibleName = "Trạng thái mở bài thực hành" };
        _openingText = Theme.Label("Đang chuẩn bị tệp thực hành…", 10, color: Theme.Muted);
        _openingText.Dock = DockStyle.Fill;
        _openingText.AutoSize = false;
        _openingText.TextAlign = ContentAlignment.MiddleLeft;
        _retryOpen = Theme.Button("Thử mở lại", true);
        _retryOpen.Dock = DockStyle.Right;
        _retryOpen.AccessibleName = "Thử mở tệp thực hành";
        _retryOpen.Visible = false;
        _retryOpen.Click += (_, _) => OpenAutomaticPart();
        _openingPanel.Controls.Add(_openingText);
        _openingPanel.Controls.Add(_retryOpen);
        _openingProgress = new ProgressBar { Dock = DockStyle.Bottom, Height = 4, Style = ProgressBarStyle.Marquee, MarqueeAnimationSpeed = 0, AccessibleName = "Tiến trình mở project" };
        _openingPanel.Controls.Add(_openingProgress);
        Controls.Add(_dockBody);
        Controls.Add(_openingPanel);
        Controls.Add(header);
        UpdateOpeningVisibility();
    }

    private void BuildDockQuestionTabs()
    {
        foreach (Control button in _dockTabs.Controls.Cast<Control>().ToArray())
            if (button is not Button section || !_sectionButtons.Contains(section)) button.Dispose();
        _dockTabs.Controls.Clear();
        _dockTabs.Controls.AddRange(_sectionButtons.ToArray());
        _dockQuestionButtons.Clear();
        void AddTab(Button button, int width)
        {
            button.AutoSize = false;
            button.Size = new Size(UiScale.Pixels(this, width), UiScale.Pixels(this, 30));
            button.MinimumSize = Size.Empty;
            button.Margin = new Padding(0, 0, UiScale.Pixels(this, 4), 0);
            button.Padding = Padding.Empty;
            _dockTabs.Controls.Add(button);
        }
        _dockOverview = Theme.Button("Tổng quan");
        _dockOverview.AccessibleName = _combinedExam == null ? "Tổng quan project MOS" : "Tổng quan phần thi";
        _dockOverview.Click += (_, _) => ShowDockOverview();
        AddTab(_dockOverview, 96);
        for (int index = 0; index < Current.Tasks.Count; index++)
        {
            int question = index;
            var button = Theme.Button(DockQuestionLabel(index));
            button.AccessibleName = _combinedExam == null ? $"Câu {index + 1}" : $"Yêu cầu {index + 1} – {Current.AppDisplay}";
            button.Click += (_, _) => SelectDockQuestion(question);
            _dockQuestionButtons.Add(button);
            AddTab(button, _combinedExam == null ? 70 : 130);
        }
        _dockSummary.Text = _combinedExam == null ? $"{Current.AppVersionDisplay}  |  Project {_project.SelectedIndex + 1}/{_projects.Count}" : $"{_combinedExam.ProgramDisplay}  |  Phần {_project.SelectedIndex + 1}/{_projects.Count}: {Current.AppDisplay}";
        if (_dockProjectTitle != null) _dockProjectTitle.Text = _combinedExam?.NumberedTitle ?? Current.NumberedTitle;
    }

    private string DockQuestionLabel(int index) => _combinedExam == null ? $"Câu {index + 1}" : Current.Tasks.Count == 1 ? "Yêu cầu đề gốc" : $"Mục {index + 1}";

    private void SelectDockQuestion(int index)
    {
        _overview = false;
        _showHint = false;
        if (_questions.SelectedIndex == index) ShowQuestion();
        else _questions.SelectedIndex = index;
        PlaceOfficeDock();
    }

    private void ShowDockOverview()
    {
        _overview = true;
        _showHint = false;
        _questionTitle.Text = Current.NumberedTitle;
        _text.Text = Current.Description.Replace("Đối chiếu bài làm với hướng dẫn; chưa chấm điểm tự động.", "Bấm Hoàn thành để lưu bài, chấm điểm và xem kết quả.") + "\n\n" + string.Join("\n", Current.Tasks.Select((task, index) => $"{DockQuestionLabel(index)}. {task.Title}")) + (Current.Tasks.Count == 0 ? "\n\nChưa có nội dung nguồn cho phần này." : "\n\nChọn tab yêu cầu và thực hiện trực tiếp trong cửa sổ làm bài phía trên.");
        if (_combinedExam != null) _contentTabs.SelectedIndex = 0;
        _mark.Enabled = _hint.Enabled = _check.Enabled = false;
        SetFeedback("", Theme.Muted, false);
        UpdateDockTabs();
        PlaceOfficeDock();
    }

    private void UpdateDockTabs()
    {
        void Style(Button button, bool active)
        {
            button.BackColor = active ? Theme.Brand : Color.White;
            button.ForeColor = active ? Color.White : Theme.Ink;
            button.FlatAppearance.BorderColor = active ? Theme.Brand : Theme.Line;
        }
        Style(_dockOverview, _overview);
        for (int index = 0; index < _dockQuestionButtons.Count; index++)
        {
            var button = _dockQuestionButtons[index];
            bool done = _completed[Current.Id][index];
            var result = _questionChecks[Current.Id][index];
            button.Text = DockQuestionLabel(index) + (result?.Passed == true ? " ✓" : result?.Passed == false ? " ✕" : done ? " ●" : result != null ? " ?" : "");
            button.AccessibleDescription = Current.Tasks[index].Title + (done ? ". Đã đánh dấu hoàn thành." : "") + (result != null ? ". " + result.Message : "");
            Style(button, !_overview && index == _questions.SelectedIndex);
        }
    }

    private void PlaceOfficeDock(bool activateOffice = false)
    {
        var area = Screen.FromControl(this).WorkingArea;
        int height = !_documentReady ? UiScale.Pixels(this, 112) : _collapsed ? UiScale.Pixels(this, 42)
            : _expanded ? Math.Min(UiScale.Pixels(this, 650), area.Height - UiScale.Pixels(this, 180))
            : Math.Min(UiScale.Pixels(this, _combinedExam != null ? 420 : 260), area.Height / 2);
        Bounds = new Rectangle(area.Left, area.Bottom - height, area.Width, height);
        try { _practiceSession.Arrange(Current, new Rectangle(area.Left, area.Top, area.Width, Top - area.Top), UiScale.Dpi(this), activateOffice); }
        catch (Exception ex) { _reference.Text = "Chưa sắp xếp được cửa sổ làm bài: " + ex.Message; }
    }

    private void ShowProject()
    {
        if (Current == null) return;
        _changingProject = true;
        if (_dockWithOffice)
        {
            _resetPending = false;
            _documentReady = false;
            _openingText.Text = "Đang chuẩn bị tệp thực hành…";
            _retryOpen.Visible = false;
            UpdateOpeningVisibility();
        }
        _questions.Items.Clear();
        foreach (var (task, index) in Current.Tasks.Select((t, i) => (t, i)))
            _questions.Items.Add(_combinedExam == null ? $"Câu {index + 1}. {task.Title}" : task.Title);
        if (_dockWithOffice) BuildDockQuestionTabs();
        foreach (var (button, index) in _sectionButtons.Select((button, index) => (button, index)))
        {
            button.BackColor = index == _project.SelectedIndex ? Theme.Brand : Color.White;
            button.ForeColor = index == _project.SelectedIndex ? Color.White : Theme.Ink;
        }
        if (_questions.Items.Count > 0) _questions.SelectedIndex = RuntimeCompat.Clamp(_selectedQuestions.GetValueOrDefault(Current.Id), 0, _questions.Items.Count - 1);
        else
        {
            _questionTitle.Text = Current.Title;
            _text.Text = Current.Description + "\n\nChưa có câu hỏi cho phần này trong bộ đề. Câu hỏi sẽ hiển thị khi được bổ sung.";
            if (_contentTabs.TabPages.Contains(_imageTab)) _contentTabs.TabPages.Remove(_imageTab);
            _reference.Text = _combinedExam == null ? Current.SourceReference : $"{_combinedExam.Title} – {Current.Title}";
            _hint.Enabled = _mark.Enabled = _check.Enabled = false;
            SetFeedback("", Theme.Muted, false);
            UpdateProgress();
        }
        if (_dockWithOffice && _combinedExam != null)
        {
            _hint.Visible = Current.Tasks.Any(task => task.Guidance.Length > 0);
        }
        _changingProject = false;
        if (_practiceSession != null)
        {
            if (_automaticOpeningReady) OpenAutomaticPart();
        }
    }

    private void ShowQuestion()
    {
        int index = _questions.SelectedIndex;
        if (Current == null || index < 0) return;
        var task = Current.Tasks[index];
        _exportFolder.Visible = Current.Id == "mos-2019-word-practice-06" && index == 7;
        if (task.Images.Count > 0)
        {
            if (!_contentTabs.TabPages.Contains(_imageTab)) _contentTabs.TabPages.Add(_imageTab);
            _images.SetImages(task.Images.Select(path => Path.Combine(Current.Folder, path)));
            if (_combinedExam != null) _contentTabs.SelectedTab = _imageTab;
        }
        else if (_contentTabs.TabPages.Contains(_imageTab)) _contentTabs.TabPages.Remove(_imageTab);
        _questionTitle.Text = _combinedExam == null ? $"Câu {index + 1}/{Current.Tasks.Count}: {task.Title}" : Current.Title + ": yêu cầu đề gốc";
        _text.Text = task.Prompt + (_answersUnlocked && _showHint && task.Guidance.Length > 0 ? "\n\nHƯỚNG DẪN\n" + task.Guidance : "");
        if (_exportFolder.Visible) _text.Text += "\n\nTh? m?c l?u hi?n t?i: " + ExportFolderSettings.Folder + "\nB?m Th? m?c l?u? ?? ??i ???ng d?n.";
        _hint.Enabled = _answersUnlocked && task.Guidance.Length > 0;
        _mark.Enabled = true;
        _check.Enabled = !_previewOnly && (!_dockWithOffice || _documentReady);
        _hint.Text = _showHint && _answersUnlocked ? "Ẩn hướng dẫn" : "Xem hướng dẫn";
        _mark.Text = _combinedExam != null
            ? (_completed[Current.Id][index] ? "Bỏ dấu đã làm" : "Đánh dấu đã làm")
            : (_completed[Current.Id][index] ? "Bỏ dấu hoàn thành" : "Đánh dấu hoàn thành");
        string source = _combinedExam == null ? Current.SourceReference : _combinedExam.SourceReference;
        _reference.Text = "Nguồn: " + (_combinedExam == null ? $"{source} – {task.SourceReference}" : task.SourceReference) + "\n" +
            (Current.App == "windows" ? "Thực hiện phần Windows trên máy theo yêu cầu đề; không mở một ứng dụng Office cho phần này." :
            Current.HasTemplate ? "Có file thực hành đi kèm. Bài làm được mở từ bản sao riêng." : "Chưa có file thực hành gốc cho phần này. Có thể đọc đề, xem hướng dẫn và chọn file bổ sung.");
        if (_combinedExam != null) _reference.Text = "Nguồn: " + task.SourceReference;
        if (_previewOnly) _reference.Text = string.IsNullOrWhiteSpace(task.SourceReference) && string.IsNullOrWhiteSpace(source)
            ? "Đang xem bài mẫu: " + Current.NumberedTitle
            : "Nguồn: " + (string.IsNullOrWhiteSpace(task.SourceReference) ? source : task.SourceReference);
        if (_dockWithOffice)
        {
            _reference.Text = Current.App == "windows" ? "Thực hành Windows trong thư mục bài làm phía trên. Tự luyện theo đề gốc, chưa chấm tự động."
                : Current.HasTemplate ? "Bài làm là bản sao riêng; Ctrl+S để lưu. " + CriteriaLabel(task) : "Phần này chưa có file đầu vào: đang dùng tài liệu trắng. Bổ sung file gốc để thực hiện các yêu cầu phụ thuộc dữ liệu có sẵn. " + CriteriaLabel(task);
            UpdateDockTabs();
        }
        UpdateProgress();
        ShowCheckFeedback();
    }

    private void CheckCurrent()
    {
        if (_savingProject || _openingDocument) return;
        int index = _questions.SelectedIndex;
        if (Current == null || index < 0 || _overview || _dockWithOffice && !_documentReady) return;
        QuestionCheckResult result;
        UseWaitCursor = true;
        try
        {
            result = !Grader.NeedsDocument(Current.Tasks[index]) ? Grader.CheckQuestion(index, Current.Tasks[index], null)
                : _practiceSession?.CheckQuestion(Current, index) ?? new QuestionCheckResult(null, "Bấm Làm bài ở danh sách đề để kết nối với bài thực hành trước khi kiểm tra.", null);
        }
        catch (Exception ex) when (Com.IsBusy(ex)) { result = new(null, "Ứng dụng đang bận. Đóng hộp thoại hoặc nhấn Enter rồi kiểm tra lại.", null); }
        catch (Exception ex) { result = new(null, "Chưa kiểm tra được: " + ex.Message, null); }
        finally { UseWaitCursor = false; }
        _questionChecks[Current.Id][index] = result;
        ShowCheckFeedback();
        if (_dockWithOffice) UpdateDockTabs();
    }

    private void ShowCheckFeedback()
    {
        int index = _questions.SelectedIndex;
        var result = _overview || Current == null || index < 0 ? null : _questionChecks[Current.Id][index];
        SetFeedback(result?.Message ?? "", result?.Passed switch { true => Theme.Pass, false => Theme.Fail, _ => Theme.Muted }, !_previewOnly && result != null);
    }

    private void SetFeedback(string text, Color color, bool visible)
    {
        _feedback.Text = text.Replace("\r", " ").Replace("\n", " ");
        _feedback.ForeColor = color;
        _feedback.Visible = visible;
        _reference.Visible = !visible;
    }

    private void UpdateQuestionRows()
    {
        if (_layingOutQuestion || _questionLayout.RowStyles.Count != 2) return;
        _layingOutQuestion = true;
        _questionLayout.SuspendLayout();
        try
        {
            // Only the title and prompt live here. Grading status is plain text
            // in the existing footer, so checking cannot consume question space.
            int titleHeight = _dockWithOffice ? _questionTitle.Font.Height + UiScale.Pixels(this, 2)
                : UiScale.Pixels(this, _combinedExam != null ? 26 : 55);
            _questionLayout.RowStyles[0].Height = titleHeight;
        }
        finally { _questionLayout.ResumeLayout(true); _layingOutQuestion = false; }
    }

    private static string CriteriaLabel(ExamTask task) => task.GradingStatus switch
    {
        "automatic" => "Có tiêu chí chấm tự động cho câu này.",
        "partial" => "Chấm tự động phần đủ dữ liệu; phần còn lại cần đối chiếu.",
        "review" => "Câu này cần đối chiếu mẫu hoặc dữ liệu bổ sung.",
        _ => task.Checks.Count > 0 ? "Có tiêu chí chấm cho câu này." : "Câu này chưa có tiêu chí chấm tự động."
    };

    private void UpdateProgress() => _progress.Text = $"Đã tự đánh dấu {_completed.Values.Sum(values => values.Count(done => done))}/{_projects.Sum(p => p.Tasks.Count)} " + (_combinedExam == null ? "câu" : "mục yêu cầu") + $" trong {_projects.Count} " +
        (_combinedExam == null ? "project" : "phần của cùng bộ đề") + ". Dấu hoàn thành không phải điểm chấm.";

    private void OpenAutomaticPart()
    {
        if (IsDisposed || Disposing || _practiceSession == null || Current == null || _openingDocument) return;
        if (Current.Tasks.Count == 0)
        {
            // An empty source section has no questions or file to open.
            _documentReady = true;
            UpdateOpeningVisibility();
            if (_dockWithOffice) PlaceOfficeDock();
            return;
        }
        _openingDocument = true;
        _documentReady = false;
        try
        {
            UseWaitCursor = true;
            if (_dockWithOffice)
            {
                _openingText.ForeColor = Theme.Muted;
                _openingText.Text = _resetPending ? "Đang mở bản làm mới từ file gốc…" : Current.App == "windows" ? "Đang mở thư mục làm bài Windows…" : $"Đang mở tệp Microsoft {Current.AppDisplay}…";
                _retryOpen.Visible = false;
                _openingProgress.Visible = true;
                _openingProgress.MarqueeAnimationSpeed = !SystemInformation.HighContrast && SystemInformation.IsMenuAnimationEnabled ? 25 : 0;
                UpdateOpeningVisibility();
                PlaceOfficeDock();
                _openingPanel.Update();
            }
            _reference.ForeColor = Theme.Muted;
            _reference.Text = Current.App == "windows" ? "Đang mở thư mục làm bài Windows…" : $"Đang mở Microsoft {Current.AppDisplay}…";
            _reference.Refresh();
            bool wasReset = _resetPending;
            if (wasReset) _practiceSession.ResetProject(Current);
            else _practiceSession.Open(Current);
            if (IsDisposed || Disposing) return;
            if (wasReset)
            {
                RuntimeCompat.Clear(_completed[Current.Id]);
                RuntimeCompat.Clear(_questionChecks[Current.Id]);
                _answersUnlocked = _training;
                _showHint = _overview = _collapsed = false;
                _dockCollapse.Text = "Thu gọn";
                _finish.Enabled = Current.Tasks.Count > 0;
                _resetPending = false;
                if (_questions.SelectedIndex != 0) _questions.SelectedIndex = 0;
                else ShowQuestion();
                _selectedQuestions[Current.Id] = 0;
                UpdateProgress();
            }
            _documentReady = true;
            _reference.Text = _combinedExam != null ? Current.App == "windows" ? "Đã mở thư mục thực hành Windows phía trên. Các phần dùng chung thư mục của bộ đề." : "Đã mở " + Current.AppDisplay + (Current.HasTemplate ? " trên bản sao riêng." : " trắng vì phần này chưa có file đầu vào.") + " Tự luyện theo đề gốc, chưa chấm tự động."
                : _dockWithOffice
                ? Current.HasTemplate ? "Đã mở " + Current.AppDisplay + ". Ctrl+S để lưu bài. Bấm Chấm câu này để kiểm tra bài đang mở." : "Đã mở " + Current.AppDisplay + " trắng vì project chưa có file đầu vào. Các câu yêu cầu dữ liệu sẵn cần bổ sung file gốc."
                : "Đang làm phần " + Current.AppDisplay + ". Bài làm và tài nguyên được giữ trong cùng thư mục của bộ đề.";
            if (wasReset) _reference.Text = "Đã reset project và mở bản làm mới. Bản làm trước vẫn được giữ nguyên.";
            if (_dockWithOffice)
            {
                // Open returns after the document/window exists. Arrange it first,
                // then reveal the question tabs and the grading action together.
                PlaceOfficeDock(true);
                UpdateOpeningVisibility();
                _check.Enabled = !_overview && _questions.SelectedIndex >= 0;
            }
        }
        catch (Exception ex)
        {
            if (IsDisposed || Disposing) return;
            _reference.ForeColor = Theme.Fail;
            _reference.Text = "Chưa mở được " + Current.AppDisplay + ": " + ex.Message;
            if (_dockWithOffice)
            {
                _documentReady = false;
                _openingText.ForeColor = Theme.Fail;
                _openingText.Text = _reference.Text;
                _retryOpen.Visible = true;
                _openingProgress.Visible = false;
                UpdateOpeningVisibility();
                PlaceOfficeDock();
            }
        }
        finally
        {
            _openingDocument = false;
            if (!IsDisposed)
            {
                UseWaitCursor = false;
                if (_openingProgress != null) _openingProgress.MarqueeAnimationSpeed = 0;
                if (_saveProject != null) _saveProject.Enabled = !_savingProject;
                UpdateOpeningVisibility();
            }
        }
    }

    private void SaveProjectAndReturn(bool complete = false)
    {
        if (_openingDocument || _savingProject || _practiceSession == null) return;
        _savingProject = true;
        _saveProject.Enabled = false;
        _dockBody.Enabled = false;
        UpdateOpeningVisibility();
        UseWaitCursor = true;
        try
        {
            _reference.Text = complete ? "Đang lưu bài nộp và đóng file làm bài…" : _mockExam != null ? "Đang lưu các project của bài thi và đóng file làm bài…" : "Đang lưu project và đóng file làm bài…";
            _reference.Refresh();
            if (complete)
            {
                Submission = _practiceSession.Submit(_mockExam ?? _combinedExam ?? Current, _elapsed.Elapsed);
                SavedProjectFolder = Submission.Folder;
            }
            else SavedProjectFolder = _practiceSession.SaveProject();
            Close();
        }
        catch (Exception ex)
        {
            SetFeedback(Com.IsBusy(ex) ? "Office đang bận. Hãy đóng hộp thoại hoặc hoàn tất nhập dữ liệu rồi bấm Lưu project lại." : "Chưa lưu/đóng xong project: " + ex.Message, Theme.Fail, true);
            _reference.Text = "Project chưa đóng. Hãy kiểm tra thông báo và thử Lưu project lại.";
            _collapsed = false;
            _dockCollapse.Text = "Thu gọn";
            if (!_documentReady) { _openingText.Text = _feedback.Text; _openingText.ForeColor = Theme.Fail; }
            UpdateOpeningVisibility();
            PlaceOfficeDock();
        }
        finally
        {
            _savingProject = false;
            if (!IsDisposed) { UseWaitCursor = false; _dockBody.Enabled = true; UpdateOpeningVisibility(); }
        }
    }

    private void UpdateOpeningVisibility()
    {
        if (!_dockWithOffice || _openingPanel == null) return;
        _dockBody.Visible = _documentReady && !_collapsed;
        _openingPanel.Visible = !_documentReady;
        _dockCollapse.Enabled = _documentReady && !_savingProject;
        if (_dockExpand != null) _dockExpand.Enabled = _documentReady && !_savingProject;
        if (_reset != null) _reset.Enabled = _documentReady && !_savingProject;
        if (_mockExam != null) _project.Enabled = !_openingDocument && !_savingProject;
        if (_saveProject != null) _saveProject.Enabled = _automaticOpeningReady && !_openingDocument && !_savingProject;
        _check.Visible = _documentReady;
        _check.Enabled = _documentReady && !_overview && _questions.SelectedIndex >= 0 && !_savingProject;
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _practiceSession?.Dispose();
            _imageTab.Dispose();
        }
        base.Dispose(disposing);
    }
}
