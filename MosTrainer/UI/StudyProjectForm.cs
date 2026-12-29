using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.Grading;

namespace MosTrainer.UI;

/// <summary>Đọc nguyên đề, thực hành trên bản sao và đối chiếu hướng dẫn của giáo trình.</summary>
public sealed partial class StudyProjectForm : Form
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
    private readonly ComboBox _project = new() { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, DisplayMember = "NumberedTitle", AccessibleName = L("Project trong bộ đề", "Exam project") };
    private readonly ListBox _questions = new() { Dock = DockStyle.Fill, IntegralHeight = false, BorderStyle = BorderStyle.None, AccessibleName = L("Câu hỏi trong project", "Project questions") };
    private readonly RichTextBox _text = new() { Dock = DockStyle.Fill, ReadOnly = true, BorderStyle = BorderStyle.None, BackColor = Color.White, Font = new Font("Segoe UI", 11F), ScrollBars = RichTextBoxScrollBars.Vertical, DetectUrls = false, AccessibleName = L("Đề bài và hướng dẫn giáo trình", "Exam instructions and guidance") };
    private readonly Label _questionTitle = Theme.Label("", 11, true);
    private readonly TableLayoutPanel _questionLayout = new() { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Margin = Padding.Empty, AccessibleName = L("Vùng đề bài", "Instructions area") };
    private bool _layingOutQuestion;
    private readonly Panel _status = new() { Dock = DockStyle.Fill, Margin = Padding.Empty };
    private readonly Label _reference = Theme.Label("", 9, color: Theme.Muted);
    private readonly Label _progress = Theme.Label("", 9, color: Theme.Muted);
    private readonly TabControl _contentTabs = new() { Dock = DockStyle.Fill, AccessibleName = L("Nội dung và hình mẫu đề gốc", "Instructions and reference images") };
    private readonly TabPage _imageTab = new(L("Mẫu đề gốc", "Reference images"));
    private readonly ReferenceImageView _images = new();
    private readonly Button _check = Theme.Button(L("Chấm câu này", "Check question"), true);
    private readonly Label _feedback = new() { Dock = DockStyle.Fill, AutoSize = false, AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft, UseMnemonic = false, Font = new Font("Segoe UI", 9F), Margin = Padding.Empty, BackColor = Color.Transparent, Visible = false, AccessibleName = L("Kết quả kiểm tra câu", "Question feedback") };
    private readonly Button _hint = Theme.Button(L("Xem hướng dẫn", "Show guidance"));
    private readonly Button _mark = Theme.Button(L("Đánh dấu hoàn thành", "Mark complete"));
    private readonly Button _exportFolder = Theme.Button(L("Thư mục lưu…", "Save folder…"));
    private readonly Button _finish = Theme.Button(L("Hoàn thành", "Finish"), true);
    private readonly Dictionary<string, bool[]> _completed = new();
    private readonly Dictionary<string, QuestionCheckResult[]> _questionChecks = new();
    private readonly Dictionary<string, int> _selectedQuestions = new();
    private bool _changingProject;
    private bool _answersUnlocked, _showHint;
    public bool EnglishQuestions { get; }
    private Exam Current => (Exam)_project.SelectedItem;

    public StudyProjectForm(IReadOnlyList<Exam> projects, Exam selected, bool training, Exam combinedExam = null, StudyLaunchOptions launchOptions = null, bool previewOnly = false, bool startFresh = false, Exam mockExam = null, bool englishQuestions = false)
    {
        if (projects.Count == 0 || !projects.Contains(selected)) throw new ArgumentException("Bộ đề không có project được chọn.");
        _projects = projects;
        EnglishQuestions = englishQuestions && combinedExam == null && projects.All(project => project.SupportsEnglishQuestions);
        _combinedExam = combinedExam;
        _mockExam = mockExam;
        _training = training;
        DoubleBuffered = true;
        _check.AccessibleName = L("Chấm câu này", "Check question");
        _check.AccessibleDescription = L("Chấm riêng câu đang chọn và hiển thị kết quả ngay dưới nội dung câu hỏi.", "Check the selected question and see its result below the instructions.");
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
        if (previewOnly) headingText = L("Bài mẫu – ", "Exam preview – ") + (mockExam?.NumberedTitle ?? combinedExam?.NumberedTitle ?? selected.NumberedTitle);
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
        var note = Theme.Label(previewOnly ? L("Xem đề và hình mẫu. Bấm Làm bài ở danh sách đề để bắt đầu thực hành.", "Preview the instructions and reference images. Select Start in the exam list to practice.") : L("Chấm câu này kiểm tra câu đang mở. Hoàn thành lưu bài, đóng file và xem điểm; phần cần đối chiếu được nêu rõ.", "Select Check question to grade the current task. Select Finish to save and close your work and see your score."), 9.5F, color: Theme.Muted);
        note.Dock = DockStyle.Bottom;
        note.AutoSize = false;
        note.Height = 27;
        heading.Controls.Add(title); heading.Controls.Add(note);
        body.Controls.Add(heading, 0, 0);
        var projectRow = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, Margin = Padding.Empty };
        projectRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 80));
        projectRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        var projectLabel = Theme.Label(combinedExam == null ? "Project" : L("Phần thi", "Exam section"), 10, true);
        projectLabel.Dock = DockStyle.Fill;
        projectLabel.TextAlign = ContentAlignment.MiddleLeft;
        projectRow.Controls.Add(projectLabel, 0, 0);
        if (combinedExam == null) projectRow.Controls.Add(_project, 1, 0);
        else
        {
            _project.AccessibleName = L("Phần trong bộ đề CNTT", "IT exam section");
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
        var textTab = new TabPage(L("Nội dung", "Instructions")) { BackColor = Color.White };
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
            _mark.Text = L("Đánh dấu đã làm", "Mark as done");
        }
        _finish.Visible = true;
        _finish.AccessibleName = L("Hoàn thành", "Finish");
        _finish.AccessibleDescription = L("Lưu bài, đóng file làm bài và chấm điểm toàn bộ project ôn hoặc bài thi thử.", "Save and close the work, then grade the practice project or mock exam.");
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
        _exportFolder.AccessibleName = L("Đổi thư mục lưu MOSTrainer", "Change the MOSTrainer save folder");
        _exportFolder.Click += (_, _) => {
            var filename = SelectedExportFilename();
            if (filename == null) return;
            using var picker = new FolderBrowserDialog { Description = L($"Chọn thư mục lưu {filename}", $"Choose where to save {filename}"), SelectedPath = ExportFolderSettings.Folder, ShowNewFolderButton = true };
            if (picker.ShowDialog(this) == DialogResult.OK) {
                try { ExportFolderSettings.Folder = picker.SelectedPath; ShowQuestion(); }
                catch (Exception ex) { MessageBox.Show(this, ex.Message, L("Không đổi được thư mục lưu", "Could not change the save folder")); }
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
        _dockProjectTitle.AccessibleName = L("Tên bài đang làm", "Current exam");
        header.Controls.Add(_dockProjectTitle, 1, 0);
        if (_mockExam != null)
        {
            header.Controls.Remove(_dockProjectTitle);
            _dockProjectTitle.Dispose();
            _dockProjectTitle = null;
            _project.AccessibleName = L("Chuyển project trong bài thi thử", "Switch projects in the mock exam");
            _project.AccessibleDescription = L("Chọn project bất kỳ trong cùng bài thi; bài làm ở project khác được giữ nguyên.", "Choose another project in the same exam. Work on other projects is retained.");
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
        var back = Theme.Button(L("Lưu project", "Save project"), true);
        _saveProject = back;
        back.AccessibleName = L("Lưu project", "Save project");
        back.AccessibleDescription = _mockExam != null ? L("Lưu các project đang làm của bài thi, đóng các file của phiên làm bài rồi quay về danh sách.", "Save the exam projects, close the working files and return to the catalog.") : L("Lưu bài đang làm vào thư mục tạm, đóng các file của phiên làm bài và quay về danh sách để mở lại bài cũ hoặc làm bài mới.", "Save the current work, close the working files and return to the catalog to resume or start a new attempt.");
        back.Click += (_, _) => SaveProjectAndReturn();
        var collapse = Theme.Button(L("Thu gọn", "Collapse"), true);
        _dockCollapse = collapse;
        collapse.AccessibleName = L("Thu gọn thanh câu hỏi", "Collapse the question toolbar");
        collapse.Click += (_, _) =>
        {
            _collapsed = !_collapsed;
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
            _reset.AccessibleDescription = L("Mở bản làm mới từ file gốc, xóa kết quả chấm và dấu hoàn thành của project này. Bản làm trước được giữ nguyên.", "Open a new copy of the template and clear grading results and completion marks for this project. The previous copy is retained.");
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
            var expand = Theme.Button(L("Phóng to đề", "Enlarge instructions"), true);
            _dockExpand = expand;
            expand.AccessibleName = L("Phóng to vùng đề", "Enlarge the instructions area");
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
                expand.Text = _expanded ? L("Cỡ thường", "Normal size") : L("Phóng to đề", "Enlarge instructions");
                PlaceOfficeDock();
            };
            headerActions.Controls.Add(expand);
        }
        header.Controls.Add(headerActions, 2, 0);

        _dockBody = new BufferedPanel { Dock = DockStyle.Fill };
        _dockTabs = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 42, Padding = new Padding(14, 4, 14, 0), BackColor = Theme.Toolbar, WrapContents = false, AutoScroll = true, AccessibleName = _combinedExam == null ? L("Các câu hỏi MOS", "MOS questions") : L("Các phần thi và yêu cầu CNTT", "IT exam sections and requirements") };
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
        _openingPanel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(18, 10, 18, 8), AccessibleName = L("Trạng thái mở bài thực hành", "Practice file status") };
        _openingText = Theme.Label(L("Đang chuẩn bị tệp thực hành…", "Preparing the practice file…"), 10, color: Theme.Muted);
        _openingText.Dock = DockStyle.Fill;
        _openingText.AutoSize = false;
        _openingText.TextAlign = ContentAlignment.MiddleLeft;
        _retryOpen = Theme.Button(L("Thử mở lại", "Retry opening"), true);
        _retryOpen.Dock = DockStyle.Right;
        _retryOpen.AccessibleName = L("Thử mở tệp thực hành", "Retry opening the practice file");
        _retryOpen.Visible = false;
        _retryOpen.Click += (_, _) => OpenAutomaticPart();
        _openingPanel.Controls.Add(_openingText);
        _openingPanel.Controls.Add(_retryOpen);
        _openingProgress = new ProgressBar { Dock = DockStyle.Bottom, Height = 4, Style = ProgressBarStyle.Marquee, MarqueeAnimationSpeed = 0, AccessibleName = L("Tiến trình mở project", "Project opening progress") };
        _openingPanel.Controls.Add(_openingProgress);
        Controls.Add(_dockBody);
        Controls.Add(_openingPanel);
        Controls.Add(header);
        if (_combinedExam == null) ApplyMosDock(header, headerActions, questionBody);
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
            button.MinimumSize = Size.Empty;
            button.Size = new Size(UiScale.Pixels(this, IsMosDock ? Math.Min(width, 94) : width), UiScale.Pixels(this, IsMosDock ? 24 : 30));
            button.Margin = new Padding(0, 0, UiScale.Pixels(this, 4), 0);
            button.Padding = Padding.Empty;
            _dockTabs.Controls.Add(button);
        }
        _dockOverview = Theme.Button(L("Tổng quan", "Overview"));
        _dockOverview.AccessibleName = _combinedExam == null ? L("Tổng quan project MOS", "MOS project overview") : L("Tổng quan phần thi", "Section overview");
        _dockOverview.Click += (_, _) => ShowDockOverview();
        AddTab(_dockOverview, 96);
        for (int index = 0; index < Current.Tasks.Count; index++)
        {
            int question = index;
            var button = Theme.Button(DockQuestionLabel(index));
            button.AccessibleName = _combinedExam == null ? L($"Câu {index + 1}", $"Question {index + 1}") : L($"Yêu cầu {index + 1} – {Current.AppDisplay}", $"Requirement {index + 1} – {Current.AppDisplay}");
            button.Click += (_, _) => SelectDockQuestion(question);
            _dockQuestionButtons.Add(button);
            AddTab(button, _combinedExam == null ? 70 : 130);
        }
        _dockSummary.Text = _combinedExam == null ? $"{Current.AppVersionDisplay}  |  Project {_project.SelectedIndex + 1}/{_projects.Count}" : L($"{_combinedExam.ProgramDisplay}  |  Phần {_project.SelectedIndex + 1}/{_projects.Count}: {Current.AppDisplay}", $"{_combinedExam.ProgramDisplay}  |  Section {_project.SelectedIndex + 1}/{_projects.Count}: {Current.AppDisplay}");
        if (IsMosDock)
        {
            _dockSummary.Text = $"Project {_project.SelectedIndex + 1} / {_projects.Count}";
            FitMosQuestionTabs();
        }
        if (_dockProjectTitle != null) _dockProjectTitle.Text = _combinedExam?.NumberedTitle ?? Current.NumberedTitle;
    }

    private string DockQuestionLabel(int index) => _combinedExam == null ? L($"Câu {index + 1}", $"Question {index + 1}") : Current.Tasks.Count == 1 ? L("Yêu cầu đề gốc", "Original requirements") : L($"Mục {index + 1}", $"Item {index + 1}");

    private void SelectDockQuestion(int index)
    {
        _overview = false;
        _showHint = false;
        if (_questions.SelectedIndex == index) ShowQuestion();
        else _questions.SelectedIndex = index;
        PlaceOfficeDock();
    }

    private void FillQuestionList()
    {
        _questions.BeginUpdate();
        _questions.Items.Clear();
        foreach (var (task, index) in Current.Tasks.Select((item, i) => (item, i)))
        {
            var title = task.TitleFor(EnglishQuestions);
            _questions.Items.Add(_combinedExam == null ? L($"Câu {index + 1}. {title}", $"Question {index + 1}. {title}") : title);
        }
        _questions.EndUpdate();
    }

    private void ShowDockOverview()
    {
        _overview = true;
        _showHint = false;
        _questionTitle.Text = Current.NumberedTitle;
        _text.Text = Current.Description.Replace("Đối chiếu bài làm với hướng dẫn; chưa chấm điểm tự động.", L("Bấm Hoàn thành để lưu bài, chấm điểm và xem kết quả.", "Select Finish to save and grade your work and see the results.")) + "\n\n" + string.Join("\n", Current.Tasks.Select((task, index) => $"{DockQuestionLabel(index)}. {task.TitleFor(EnglishQuestions)}")) + (Current.Tasks.Count == 0 ? L("\n\nChưa có nội dung nguồn cho phần này.", "\n\nNo source material is available for this section.") : L("\n\nChọn tab yêu cầu và thực hiện trực tiếp trong cửa sổ làm bài phía trên.", "\n\nSelect a question tab and work in the window above."));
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
            button.BackColor = IsMosDock ? (active ? Color.FromArgb(183, 183, 183) : MosVisuals.Tab) : active ? Theme.Brand : Color.White;
            button.ForeColor = IsMosDock ? (active ? Color.FromArgb(40, 40, 40) : Color.White) : active ? Color.White : Theme.Ink;
            button.FlatAppearance.BorderColor = active ? Theme.Brand : Theme.Line;
        }
        Style(_dockOverview, _overview);
        bool[] reviewFlags = null;
        if (IsMosDock)
        {
            RefreshMosNavigation();
            _mosReview.TryGetValue(Current.Id, out reviewFlags);
        }
        for (int index = 0; index < _dockQuestionButtons.Count; index++)
        {
            var button = _dockQuestionButtons[index];
            bool done = _completed[Current.Id][index];
            bool review = reviewFlags?[index] == true;
            var result = _questionChecks[Current.Id][index];
            button.Text = DockQuestionLabel(index) + (result?.Passed == true ? " ✓" : result?.Passed == false ? " ✕" : !IsMosDock && done ? " ●" : result != null ? " ?" : "");
            button.AccessibleDescription = Current.Tasks[index].TitleFor(EnglishQuestions) +
                (done ? L(". Đã đánh dấu hoàn thành.", ". Marked complete.") : "") +
                (review ? L(". Đã đánh dấu xem lại.", ". Flagged for review.") : "") +
                (result != null ? ". " + result.Message : "");
            if (IsMosDock && button is MotionButton tab)
                tab.SetCornerMarkers(done ? MosVisuals.CompletedCorner : Color.Empty, review ? MosVisuals.ReviewCorner : Color.Empty);
            Style(button, !_overview && index == _questions.SelectedIndex);
        }
    }

    private void PlaceOfficeDock(bool activateOffice = false)
    {
        var area = Screen.FromControl(this).WorkingArea;
        int height = !_documentReady ? UiScale.Pixels(this, 112) : _collapsed ? UiScale.Pixels(this, 42)
            : _expanded ? Math.Min(UiScale.Pixels(this, 650), area.Height - UiScale.Pixels(this, 180))
            : IsMosDock ? Math.Min(UiScale.Pixels(this, 250), Math.Max(180, (int)(area.Height * .27))) : Math.Min(UiScale.Pixels(this, _combinedExam != null ? 420 : 260), area.Height / 2);
        Bounds = new Rectangle(area.Left, area.Bottom - height, area.Width, height);
        try { _practiceSession.Arrange(Current, new Rectangle(area.Left, area.Top, area.Width, Top - area.Top), UiScale.Dpi(this), activateOffice); }
        catch (Exception ex) { _reference.Text = L("Chưa sắp xếp được cửa sổ làm bài: ", "Could not position the work window: ") + ex.Message; }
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
        FillQuestionList();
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
            _text.Text = Current.Description + L("\n\nChưa có câu hỏi cho phần này trong bộ đề. Câu hỏi sẽ hiển thị khi được bổ sung.", "\n\nNo questions are available for this section.");
            HideReferenceImages();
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

    private string SelectedExportFilename()
    {
        int index = _questions.SelectedIndex;
        if (Current == null || index < 0 || index >= Current.Tasks.Count) return null;
        return Current.Tasks[index].Checks.Select(check => new CheckArgs(check))
            .FirstOrDefault(check => check.Type == "office.export" && check.Str("folder") == "MOSTrainer")
            ?.Str("filename");
    }

    private void HideReferenceImages()
    {
        if (!_contentTabs.TabPages.Contains(_imageTab)) return;
        _contentTabs.TabPages.Remove(_imageTab);
        _images.SetImages(Array.Empty<string>());
    }

    private void ShowQuestion()
    {
        int index = _questions.SelectedIndex;
        if (Current == null || index < 0) return;
        var task = Current.Tasks[index];
        bool chooseExportFolder = !string.IsNullOrEmpty(SelectedExportFilename());
        _exportFolder.Visible = chooseExportFolder;
        if (task.Images.Count > 0)
        {
            if (!_contentTabs.TabPages.Contains(_imageTab)) _contentTabs.TabPages.Add(_imageTab);
            _images.SetImages(task.Images.Select(path => Path.Combine(Current.Folder, path)));
            if (_combinedExam != null) _contentTabs.SelectedTab = _imageTab;
        }
        else HideReferenceImages();
        var title = task.TitleFor(EnglishQuestions);
        _questionTitle.Text = _combinedExam == null ? L($"Câu {index + 1}/{Current.Tasks.Count}: {title}", $"Question {index + 1}/{Current.Tasks.Count}: {title}") : Current.Title + L(": yêu cầu đề gốc", ": original requirements");
        _text.Text = task.PromptFor(EnglishQuestions);
        if (Current.OfficeVersionKey == OfficeVersions.Office2016 && Current.StudyOnly && !Current.HasTemplate)
            _text.Text = L("Đọc đề · Thiếu tệp Word gốc. ", "Reading only · Missing original Word file. ") + _text.Text;
        if (_answersUnlocked && _showHint && task.Guidance.Length > 0)
        {
            string heading = EnglishQuestions ? L("HƯỚNG DẪN (TIẾNG VIỆT)", "GUIDANCE (VIETNAMESE)") : L("HƯỚNG DẪN", "GUIDANCE");
            _text.AppendText("\n\n" + heading + "\n" + task.Guidance);
        }
        if (chooseExportFolder)
        {
            string folder = ExportFolderSettings.Folder;
            try { Directory.CreateDirectory(folder); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            _text.AppendText(L("\n\nThư mục lưu hiện tại: ", "\n\nCurrent save folder: ") + folder +
                L("\nBấm Thư mục lưu… để đổi đường dẫn.", "\nSelect Save folder… to change it."));
        }
        _hint.Enabled = _answersUnlocked && task.Guidance.Length > 0;
        _mark.Enabled = true;
        _check.Enabled = !_previewOnly && (!_dockWithOffice || _documentReady);
        _hint.Text = _showHint && _answersUnlocked ? L("Ẩn hướng dẫn", "Hide guidance") : L("Xem hướng dẫn", "Show guidance");
        _mark.Text = _combinedExam != null
            ? (_completed[Current.Id][index] ? L("Bỏ dấu đã làm", "Unmark as done") : L("Đánh dấu đã làm", "Mark as done"))
            : (_completed[Current.Id][index] ? L("Bỏ dấu hoàn thành", "Unmark complete") : L("Đánh dấu hoàn thành", "Mark complete"));
        string source = _combinedExam == null ? Current.SourceReference : _combinedExam.SourceReference;
        _reference.Text = L("Nguồn: ", "Source: ") + (_combinedExam == null ? $"{source} – {task.SourceReference}" : task.SourceReference) + "\n" +
            (Current.App == "windows" ? L("Thực hiện phần Windows trên máy theo yêu cầu đề; không mở một ứng dụng Office cho phần này.", "Complete the Windows tasks on your computer.") :
            Current.HasTemplate ? L("Có file thực hành đi kèm. Bài làm được mở từ bản sao riêng.", "A practice file is included and opens as a separate working copy.") : L("Chưa có file thực hành gốc cho phần này. Có thể đọc đề, xem hướng dẫn và chọn file bổ sung.", "The original practice file is unavailable. Review the instructions or select a replacement file."));
        if (_combinedExam != null) _reference.Text = L("Nguồn: ", "Source: ") + task.SourceReference;
        if (_previewOnly) _reference.Text = string.IsNullOrWhiteSpace(task.SourceReference) && string.IsNullOrWhiteSpace(source)
            ? L("Đang xem bài mẫu: ", "Previewing: ") + Current.NumberedTitle
            : L("Nguồn: ", "Source: ") + (string.IsNullOrWhiteSpace(task.SourceReference) ? source : task.SourceReference);
        if (_dockWithOffice)
        {
            _reference.Text = Current.App == "windows" ? L("Thực hành Windows trong thư mục bài làm phía trên. Tự luyện theo đề gốc, chưa chấm tự động.", "Practice the Windows tasks in the work folder above. Use the original exam instructions for self-review.")
                : Current.HasTemplate ? L("Bài làm là bản sao riêng; Ctrl+S để lưu. ", "You are working in a separate copy. Press Ctrl+S to save. ") + CriteriaLabel(task) : L("Phần này chưa có file đầu vào: đang dùng tài liệu trắng. Bổ sung file gốc để thực hiện các yêu cầu phụ thuộc dữ liệu có sẵn. ", "This section uses a blank document. Add the original file to complete tasks that require existing data. ") + CriteriaLabel(task);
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
                : _practiceSession?.CheckQuestion(Current, index) ?? new QuestionCheckResult(null, L("Bấm Làm bài ở danh sách đề để kết nối với bài thực hành trước khi kiểm tra.", "Select Start in the exam list to connect to the practice file before grading."), null);
        }
        catch (Exception ex) when (Com.IsBusy(ex)) { result = new(null, L("Ứng dụng đang bận. Đóng hộp thoại hoặc nhấn Enter rồi kiểm tra lại.", "The application is busy. Close the dialog or press Enter, then try again."), null); }
        catch (Exception ex) { result = new(null, L("Chưa kiểm tra được: ", "Could not check the question: ") + ex.Message, null); }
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
            _questionLayout.RowStyles[0].Height = IsMosDock ? 0 : titleHeight;
        }
        finally { _questionLayout.ResumeLayout(true); _layingOutQuestion = false; }
    }

    private static string CriteriaLabel(ExamTask task) => task.GradingStatus switch
    {
        "automatic" => L("Có tiêu chí chấm tự động cho câu này.", "This question can be graded automatically."),
        "partial" => L("Chấm tự động phần đủ dữ liệu; phần còn lại cần đối chiếu.", "Items with sufficient data are graded automatically. Other items require review."),
        "review" => L("Câu này cần đối chiếu mẫu hoặc dữ liệu bổ sung.", "Review this question against the sample or additional data."),
        _ => task.Checks.Count > 0 ? L("Có tiêu chí chấm cho câu này.", "Grading criteria are available for this question.") : L("Câu này chưa có tiêu chí chấm tự động.", "Automatic grading is unavailable for this question.")
    };

    private void UpdateProgress() => _progress.Text = L($"Đã tự đánh dấu {_completed.Values.Sum(values => values.Count(done => done))}/{_projects.Sum(p => p.Tasks.Count)} ", $"Marked complete: {_completed.Values.Sum(values => values.Count(done => done))}/{_projects.Sum(p => p.Tasks.Count)} ") + (_combinedExam == null ? "câu" : L("mục yêu cầu", "requirements")) + L($" trong {_projects.Count} ", $" across {_projects.Count} ") +
        (_combinedExam == null ? "project" : L("phần của cùng bộ đề", "sections of this exam")) + L(". Dấu hoàn thành không phải điểm chấm.", ". Completion marks record progress only.");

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
                _openingText.Text = _resetPending ? L("Đang mở bản làm mới từ file gốc…", "Opening a fresh copy of the template…") : Current.App == "windows" ? L("Đang mở thư mục làm bài Windows…", "Opening the Windows work folder…") : L($"Đang mở tệp Microsoft {Current.AppDisplay}…", $"Opening the Microsoft {Current.AppDisplay} file…");
                _retryOpen.Visible = false;
                _openingProgress.Visible = true;
                _openingProgress.MarqueeAnimationSpeed = !SystemInformation.HighContrast && SystemInformation.IsMenuAnimationEnabled ? 25 : 0;
                UpdateOpeningVisibility();
                PlaceOfficeDock();
                _openingPanel.Update();
            }
            _reference.ForeColor = Theme.Muted;
            _reference.Text = Current.App == "windows" ? L("Đang mở thư mục làm bài Windows…", "Opening the Windows work folder…") : L($"Đang mở Microsoft {Current.AppDisplay}…", $"Opening Microsoft {Current.AppDisplay}…");
            _reference.Refresh();
            bool wasReset = _resetPending;
            if (wasReset) _practiceSession.ResetProject(Current);
            else _practiceSession.Open(Current);
            if (IsDisposed || Disposing) return;
            if (wasReset)
            {
                RuntimeCompat.Clear(_completed[Current.Id]);
                if (IsMosDock) { RuntimeCompat.Clear(_mosReview[Current.Id]); RuntimeCompat.Clear(_mosViewed[Current.Id]); }
                RuntimeCompat.Clear(_questionChecks[Current.Id]);
                _answersUnlocked = _training;
                _showHint = _overview = _collapsed = false;
                _finish.Enabled = Current.Tasks.Count > 0;
                _resetPending = false;
                if (_questions.SelectedIndex != 0) _questions.SelectedIndex = 0;
                else ShowQuestion();
                _selectedQuestions[Current.Id] = 0;
                UpdateProgress();
            }
            _documentReady = true;
            _reference.Text = _combinedExam != null ? Current.App == "windows" ? L("Đã mở thư mục thực hành Windows phía trên. Các phần dùng chung thư mục của bộ đề.", "The Windows practice folder is open above. Exam sections use a shared folder.") : L("Đã mở ", "Opened ") + Current.AppDisplay + (Current.HasTemplate ? L(" trên bản sao riêng.", " as a separate working copy.") : L(" trắng vì phần này chưa có file đầu vào.", " with a blank file because the original is unavailable.")) + L(" Tự luyện theo đề gốc, chưa chấm tự động.", " Use the original exam instructions for self-review.")
                : _dockWithOffice
                ? Current.HasTemplate ? L("Đã mở ", "Opened ") + Current.AppDisplay + L(". Ctrl+S để lưu bài. Bấm Chấm câu này để kiểm tra bài đang mở.", ". Press Ctrl+S to save. Select Check question to check the open task.") : L("Đã mở ", "Opened ") + Current.AppDisplay + L(" trắng vì project chưa có file đầu vào. Các câu yêu cầu dữ liệu sẵn cần bổ sung file gốc.", " with a blank file. Add the original file for tasks that require existing data.")
                : L("Đang làm phần ", "Current section: ") + Current.AppDisplay + L(". Bài làm và tài nguyên được giữ trong cùng thư mục của bộ đề.", ". Your work and resources are saved in the exam folder.");
            if (wasReset) _reference.Text = L("Đã reset project và mở bản làm mới. Bản làm trước vẫn được giữ nguyên.", "A fresh copy of the project is open. The previous copy is retained.");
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
            _reference.Text = L("Chưa mở được ", "Could not open ") + Current.AppDisplay + ": " + ex.Message;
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
            _reference.Text = complete ? L("Đang lưu bài nộp và đóng file làm bài…", "Saving your submission and closing the work files…") : _mockExam != null ? L("Đang lưu các project của bài thi và đóng file làm bài…", "Saving the exam projects and closing the work files…") : L("Đang lưu project và đóng file làm bài…", "Saving the project and closing the work files…");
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
            SetFeedback(Com.IsBusy(ex) ? L("Office đang bận. Hãy đóng hộp thoại hoặc hoàn tất nhập dữ liệu rồi bấm Lưu project lại.", "Office is busy. Close the dialog or finish entering data, then select Save project again.") : L("Chưa lưu/đóng xong project: ", "Could not save or close the project: ") + ex.Message, Theme.Fail, true);
            _reference.Text = L("Project chưa đóng. Hãy kiểm tra thông báo và thử Lưu project lại.", "The project is still open. Check the message and try saving again.");
            _collapsed = false;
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
        if (IsMosDock) TickMosClock();
        _dockBody.Visible = _documentReady && !_collapsed;
        _openingPanel.Visible = !_documentReady;
        _dockCollapse.Enabled = _documentReady && !_savingProject;
        _dockCollapse.Text = _collapsed ? L("Hiện đề", "Show exam") : L("Thu gọn", "Collapse");
        _dockCollapse.AccessibleName = _collapsed
            ? L("Hiện thanh câu hỏi", "Show the question toolbar")
            : L("Thu gọn thanh câu hỏi", "Collapse the question toolbar");
        if (_dockExpand != null) _dockExpand.Enabled = _documentReady && !_savingProject;
        if (_reset != null) _reset.Enabled = _documentReady && !_savingProject;
        if (_mockExam != null) _project.Enabled = !_openingDocument && !_savingProject;
        if (_saveProject != null) _saveProject.Enabled = _automaticOpeningReady && !_openingDocument && !_savingProject;
        _check.Visible = _documentReady && (!IsMosDock || _training);
        _check.Enabled = _documentReady && !_overview && _questions.SelectedIndex >= 0 && !_savingProject;
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _mosTimer.Stop(); _mosTimer.Dispose();
            _practiceSession?.Dispose();
            _imageTab.Dispose();
        }
        base.Dispose(disposing);
    }
}
