using MosTrainer.Models;
using MosTrainer.Grading;
namespace MosTrainer.UI;

public sealed partial class StudyProjectForm
{
    private readonly Dictionary<string, bool[]> _mosReview = new(), _mosViewed = new();
    private readonly System.Windows.Forms.Timer _mosTimer = new() { Interval = 1000 };
    private bool _mosStarted;
    private Label _mosClock;
    private Button _mosPrevious, _mosNext, _mosReviewButton;
    private FlowLayoutPanel _mosActions;
    private bool IsMosDock => _dockWithOffice && _combinedExam == null;

    private void ApplyMosDock(TableLayoutPanel header, Control headerActions, Control questionBody)
    {
        foreach (var p in _projects) { _mosReview[p.Id] = new bool[p.Tasks.Count]; _mosViewed[p.Id] = new bool[p.Tasks.Count]; }
        header.BackColor = MosVisuals.Blue; header.Height = 32; header.Padding = new Padding(10, 2, 8, 1);
        header.Controls.Remove(_dockProjectTitle); if (_dockProjectTitle != null) _dockProjectTitle.Visible = false;
        header.Controls.Remove(_project); _project.Visible = false; Controls.Add(_project);
        header.Controls.Remove(_dockSummary);
        var identity = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = Padding.Empty };
        var logo = MosVisuals.Logo(84, 28); logo.Margin = new Padding(0, 0, 7, 0); identity.Controls.Add(logo);
        _dockSummary.Width = 180; _dockSummary.Dock = DockStyle.None; _dockSummary.Height = 28; _dockSummary.Font = new Font("Segoe UI", 9); identity.Controls.Add(_dockSummary);
        header.Controls.Add(identity, 0, 0);
        header.ColumnCount = 4;
        header.ColumnStyles.Clear();
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 20));
        var collapseColumn = new ColumnStyle(SizeType.Absolute, 82);
        var toolsColumn = new ColumnStyle(SizeType.Absolute, 430);
        header.ColumnStyles.Add(collapseColumn);
        header.ColumnStyles.Add(toolsColumn);

        void FitMosHeader()
        {
            int available = header.ClientSize.Width - header.Padding.Horizontal - (int)collapseColumn.Width;
            toolsColumn.Width = Math.Min(UiScale.Pixels(header, 430), Math.Max(0, available));
        }
        header.SizeChanged += (_, _) => FitMosHeader();
        _mosClock = Theme.Label("00:00:00", 12, color: Color.White); _mosClock.AutoSize = false; _mosClock.Dock = DockStyle.Fill; _mosClock.TextAlign = ContentAlignment.MiddleCenter; _mosClock.AccessibleName = L("Đồng hồ bài thi MOS", "MOS exam timer"); header.Controls.Add(_mosClock, 1, 0);
        header.Controls.Remove(headerActions);
        var tools = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, FlowDirection = FlowDirection.RightToLeft, Margin = Padding.Empty };
        Button Tool(string text, EventHandler action, int width)
        {
            var b = MosVisuals.Action(text, MosVisuals.Blue, action); b.Width = width; b.Height = 26; tools.Controls.Add(b); return b;
        }
        Tool(L("Chấm project", "Grade project"), (_, _) => GradeMosProject(), 110).AccessibleName = L("Chấm project MOS", "Grade MOS project");
        _saveProject.MinimumSize = Size.Empty; _saveProject.Parent = tools; _saveProject.Text = L("Lưu bài", "Save exam"); _saveProject.Width = 86; _saveProject.Height = 26; Theme.Solid(_saveProject, MosVisuals.Blue);
        Tool(L("Làm lại project", "Reset project"), (_, _) => { }, 118);
        Tool(L("Tổng hợp", "Summary"), (_, _) => ShowMosSummary(), 90).AccessibleName = L("Tổng hợp bài thi MOS", "MOS exam summary");
        _dockCollapse.MinimumSize = Size.Empty;
        _dockCollapse.Dock = DockStyle.Fill;
        _dockCollapse.Margin = new Padding(2, 0, 4, 2);
        _dockCollapse.Padding = Padding.Empty;
        Theme.Solid(_dockCollapse, Color.FromArgb(60, 103, 158));
        header.Controls.Add(_dockCollapse, 2, 0);
        _reset.Visible = false; Controls.Add(_reset); _reset.Hide();
        // PerformClick on an invisible button does not fire; wire the reset action directly.
        foreach (Button b in tools.Controls.OfType<Button>()) if (b.Text == L("Làm lại project", "Reset project")) b.Click += (_, _) => { if (!_openingDocument && _documentReady) { _resetPending = true; OpenAutomaticPart(); } };
        header.Controls.Add(tools, 3, 0);
        FitMosHeader();
        _dockTabs.BackColor = Color.FromArgb(240, 240, 240);
        _dockTabs.SizeChanged += (_, _) => FitMosQuestionTabs();
        FitMosQuestionTabs();
        questionBody.BackColor = Color.FromArgb(249, 249, 249); questionBody.Padding = new Padding(24, 5, 24, 0);
        questionBody.Resize += (_, _) => questionBody.Padding = new Padding(Math.Max(20, ClientSize.Width / 10), 5, Math.Max(20, ClientSize.Width / 10), 0);
        _questionTitle.Visible = false; _text.Font = new Font("Segoe UI", 10.5F); _text.BackColor = Color.FromArgb(249, 249, 249); _text.ForeColor = Color.FromArgb(62, 62, 62);
        // Reuse the existing controls and event handlers; change only their presentation.
        _mosActions = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 30, WrapContents = false, BackColor = Color.FromArgb(240, 240, 240), Padding = new Padding(0, 2, 0, 0), AutoScroll = true };
        _mosPrevious = MosVisuals.Action(L("Câu trước", "Previous"), Color.Gray, (_, _) => MoveMosQuestion(-1));
        _mosNext = MosVisuals.Action(L("Câu tiếp", "Next"), MosVisuals.Tab, (_, _) => MoveMosQuestion(1));
        _mosReviewButton = MosVisuals.Action(L("Đánh dấu xem lại", "Flag for review"), Color.FromArgb(238, 156, 34), (_, _) => { int i = _questions.SelectedIndex; if (i < 0 || _overview) return; _mosReview[Current.Id][i] = !_mosReview[Current.Id][i]; RefreshMosNavigation(); UpdateDockTabs(); });
        _mosActions.Controls.Add(_mosPrevious); _mosActions.Controls.Add(_mark); _mosActions.Controls.Add(_mosReviewButton); _mosActions.Controls.Add(_mosNext); _mosActions.Controls.Add(_hint); _mosActions.Controls.Add(_check); _mosActions.Controls.Add(_exportFolder);
        if (_projects.Any(p => p.OfficeVersionKey == OfficeVersions.Office2016 && p.StudyOnly))
            _mosActions.Controls.Add(MosVisuals.Action(L("Tài nguyên", "Resources"), MosVisuals.Blue, (_, _) => OpenPracticeFolder()));
        foreach (Button b in _mosActions.Controls) { b.AutoSize = false; b.MinimumSize = Size.Empty; b.Size = new Size(b == _mark || b == _mosReviewButton ? 154 : b == _exportFolder ? 135 : 104, 24); b.Margin = new Padding(2, 0, 2, 0); b.Padding = Padding.Empty; }
        Theme.Solid(_mark, Color.FromArgb(25, 174, 151)); Theme.Solid(_hint, Color.FromArgb(0, 120, 220)); Theme.Solid(_check, MosVisuals.Blue);
        Controls.Add(_finish); _finish.Hide();
        var oldActions = _dockBody.Controls.Cast<Control>().First(c => c is FlowLayoutPanel && c.Dock == DockStyle.Bottom); _dockBody.Controls.Remove(oldActions); oldActions.Dispose();
        _dockBody.Controls.Add(_mosActions); _dockBody.Controls.SetChildIndex(_mosActions, 2); _status.Height = 18; _reference.Text = "";
        _hint.Visible = _training; _check.Visible = _training;
        _questionLayout.RowStyles[0].Height = 0;
        _questions.SelectedIndexChanged += (_, _) => RefreshMosNavigation();
        _mark.Click += (_, _) => RefreshMosNavigation();
        void CenterActions() { int total = _mosActions.Controls.Cast<Control>().Where(c => c.Visible).Sum(c => c.Width + c.Margin.Horizontal); _mosActions.Padding = new Padding(Math.Max(4, (_mosActions.ClientSize.Width - total) / 2), 2, 0, 0); }
        _mosActions.Resize += (_, _) => CenterActions(); _mosActions.Layout += (_, _) => { if (_mosActions.Padding.Left != Math.Max(4, (_mosActions.ClientSize.Width - _mosActions.Controls.Cast<Control>().Where(c => c.Visible).Sum(c => c.Width + c.Margin.Horizontal)) / 2)) CenterActions(); };
        _elapsed.Reset();
        _mosTimer.Tick += (_, _) => TickMosClock(); _mosTimer.Start(); TickMosClock();
    }
    private void OpenPracticeFolder()
    {
        if (_openingDocument || _savingProject || Current == null) return;
        try
        {
            // Open the working copy so imported material and saved work stay together.
            var folder = _practiceSession.FilesFor(Current).Folder;
            if (!Directory.Exists(folder)) throw new DirectoryNotFoundException(folder);
            System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(folder) { UseShellExecute = true });
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception)
        {
            MessageBox.Show(this, ex.Message, L("Tài nguyên", "Resources"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private void FitMosQuestionTabs()
    {
        var tabs = _dockTabs.Controls.Cast<Control>().ToArray();
        int contentWidth = tabs.Sum(tab => tab.Width + tab.Margin.Horizontal);
        int contentHeight = tabs.Length == 0 ? UiScale.Pixels(this, 24) : tabs.Max(tab => tab.Height + tab.Margin.Vertical);
        int spacing = UiScale.Pixels(this, 2);
        int sidePadding = UiScale.Pixels(this, 8);
        bool needsScrollBar = contentWidth + sidePadding * 2 > _dockTabs.Width;
        int leftPadding = needsScrollBar ? sidePadding : (_dockTabs.Width - contentWidth) / 2;
        _dockTabs.Padding = new Padding(leftPadding, spacing, sidePadding, spacing);
        int scrollBarHeight = needsScrollBar ? Math.Max(SystemInformation.HorizontalScrollBarHeight, UiScale.Pixels(this, 18)) : 0;
        _dockTabs.Height = contentHeight + spacing * 2 + scrollBarHeight;
    }

    private void TickMosClock()
    {
        if (Current == null || _mosClock == null) return;
        if (!_mosStarted && _documentReady) { _mosStarted = true; _elapsed.Start(); }
        var duration = TimeSpan.FromMinutes((_mockExam ?? Current).TimeMinutes > 0 ? (_mockExam ?? Current).TimeMinutes : 50);
        var time = _training ? _elapsed.Elapsed : duration - _elapsed.Elapsed;
        if (time < TimeSpan.Zero) time = TimeSpan.Zero;
        _mosClock.Text = $"{(int)time.TotalHours:00}:{time.Minutes:00}:{time.Seconds:00}";
        _mosClock.ForeColor = !_training && time.TotalMinutes < 5 ? Color.FromArgb(255, 218, 110) : Color.White;
        if (!_training && time <= TimeSpan.Zero && !_savingProject && !_openingDocument) { _mosTimer.Stop(); SaveProjectAndReturn(complete: true); }
    }
    private void MoveMosQuestion(int direction)
    {
        int i = _questions.SelectedIndex;
        if (_overview) { SelectDockQuestion(0); return; }
        if (i + direction >= 0 && i + direction < Current.Tasks.Count) SelectDockQuestion(i + direction);
        else if (direction > 0 && _project.SelectedIndex + 1 < _projects.Count) { _project.SelectedIndex++; SelectDockQuestion(0); }
        else if (direction < 0 && _project.SelectedIndex > 0) { _project.SelectedIndex--; SelectDockQuestion(Current.Tasks.Count - 1); }
    }
    private void RefreshMosNavigation()
    {
        if (_mosPrevious == null || Current == null) return;
        TickMosClock();
        int i = _questions.SelectedIndex;
        _mosPrevious.Enabled = !_overview && (i > 0 || _project.SelectedIndex > 0);
        _mosNext.Enabled = _overview || i + 1 < Current.Tasks.Count || _project.SelectedIndex + 1 < _projects.Count;
        _mosReviewButton.Enabled = !_overview && i >= 0;
        if (i >= 0 && !_overview) { _mosViewed[Current.Id][i] = true; _mosReviewButton.Text = _mosReview[Current.Id][i] ? L("Bỏ dấu xem lại", "Remove flag") : L("Đánh dấu xem lại", "Flag for review"); }
    }
    private void ShowMosSummary()
    {
        if (_openingDocument || _savingProject || !_documentReady) return;
        using var dialog = new MosSummaryDialog(_projects, _mosViewed, _mosReview, _completed, EnglishQuestions);
        var result = dialog.ShowDialog(this);
        if (result == DialogResult.OK && dialog.SelectedProject != null) { _project.SelectedItem = dialog.SelectedProject; SelectDockQuestion(dialog.SelectedQuestion); }
        else if (result == DialogResult.Yes) SaveProjectAndReturn();
        else if (result == DialogResult.Retry) SaveProjectAndReturn(complete: true);
    }
    private void GradeMosProject()
    {
        if (!_documentReady || _openingDocument || _savingProject) return;
        UseWaitCursor = true;
        try
        {
            for (int i = 0; i < Current.Tasks.Count; i++) _questionChecks[Current.Id][i] = _practiceSession.CheckQuestion(Current, i);
            UpdateDockTabs(); ShowCheckFeedback();
            using var dialog = new Form { Text = L("Kết quả project – ", "Project results – ") + Current.NumberedTitle, Size = new Size(660, 430), StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false };
            var list = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true }; list.Columns.Add(L("Câu", "Question"), 75); list.Columns.Add(L("Kết quả", "Result"), 110); list.Columns.Add(L("Nhận xét", "Feedback"), 440);
            for (int i = 0; i < Current.Tasks.Count; i++) { var check = _questionChecks[Current.Id][i]; var row = new ListViewItem(L("Câu ", "Question ") + (i + 1)); row.SubItems.Add(check.Passed == true ? L("✓ Đúng", "✓ Correct") : check.Passed == false ? L("✕ Chưa đúng", "✕ Incorrect") : L("? Đối chiếu", "? Needs review")); row.SubItems.Add(check.Message); row.ForeColor = check.Passed == true ? Theme.Pass : check.Passed == false ? Theme.Fail : Theme.Muted; list.Items.Add(row); }
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 42, FlowDirection = FlowDirection.RightToLeft };
            buttons.Controls.Add(MosVisuals.Action(L("Tiếp tục", "Continue"), MosVisuals.Blue, (_, _) => dialog.Close()));
            if (_project.SelectedIndex + 1 < _projects.Count) buttons.Controls.Add(MosVisuals.Action(L("Project tiếp", "Next project"), MosVisuals.Blue, (_, _) => { dialog.DialogResult = DialogResult.Yes; }));
            dialog.Controls.Add(list); dialog.Controls.Add(buttons);
            if (Current.OfficeVersionKey == OfficeVersions.Office2016 && Current.Tasks.Any(Grader.NeedsDocument))
            {
                var rows = _questionChecks[Current.Id].Select((check, i) => check.Result ??
                    new TaskResult { Task = Current.Tasks[i], Index = i, RequiresReview = true }).ToArray();
                var score = ExamScoring.Evaluate(Current, rows);
                string summary = L($"{score.Score}/{score.Maximum} điểm    ·    Đúng {score.Correct}/{score.Total}    ·    Cần đối chiếu {score.Pending}",
                    $"{score.Score}/{score.Maximum} points    ·    Correct {score.Correct}/{score.Total}    ·    Pending review {score.Pending}");
                var label = Theme.Label(summary, 11);
                label.Dock = DockStyle.Top;
                label.AutoSize = false;
                label.Height = 38;
                label.TextAlign = ContentAlignment.MiddleCenter;
                dialog.Controls.Add(label);
            }
            if (dialog.ShowDialog(this) == DialogResult.Yes) { _project.SelectedIndex++; SelectDockQuestion(0); }
        }
        catch (Exception ex) { SetFeedback(L("Chưa chấm được project: ", "Could not grade the project: ") + ex.Message, Theme.Fail, true); }
        finally { UseWaitCursor = false; }
    }
}
