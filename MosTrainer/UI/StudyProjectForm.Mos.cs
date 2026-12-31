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
        header.Controls.Remove(_dockProjectTitle); if (_dockProjectTitle != null) _dockProjectTitle.Visible = false;
        header.Controls.Remove(_project); _project.Visible = false; Controls.Add(_project);
        header.Controls.Remove(_dockSummary);
        var identity = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = Padding.Empty };
        var logo = MosVisuals.Logo(84, 28); logo.Margin = new Padding(0, 0, 7, 0); identity.Controls.Add(logo);
        _dockSummary.Width = 180; _dockSummary.Dock = DockStyle.None; _dockSummary.Height = 28; _dockSummary.Font = Theme.TextFont(9); identity.Controls.Add(_dockSummary);
        header.Controls.Add(identity, 0, 0);
        header.ColumnCount = 4;
        header.ColumnStyles.Clear();
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 84));
        var collapseColumn = new ColumnStyle(SizeType.Absolute, 82);
        var toolsColumn = new ColumnStyle(SizeType.Absolute, 430);
        header.ColumnStyles.Add(collapseColumn);
        header.ColumnStyles.Add(toolsColumn);

        _mosClock = ExamToolbar.Clock();
        header.Controls.Add(_mosClock, 1, 0);
        header.Controls.Remove(headerActions);
        var tools = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, FlowDirection = FlowDirection.RightToLeft, Margin = Padding.Empty };
        Button Tool(string text, EventHandler action, int width)
        {
            var b = Theme.Action(text, Theme.Brand, action); b.Width = width; b.Height = 26; tools.Controls.Add(b); return b;
        }
        var grade = Tool(L("Chấm project", "Grade project"), (_, _) => GradeMosProject(), 110);
        grade.AccessibleName = L("Chấm project MOS", "Grade MOS project");
        _saveProject.MinimumSize = Size.Empty; _saveProject.Parent = tools; _saveProject.Text = L("Lưu bài", "Save exam"); _saveProject.Width = 86; _saveProject.Height = 26; Theme.Solid(_saveProject, Theme.Brand);
        var reset = Tool(L("Làm lại project", "Reset project"), (_, _) =>
        {
            if (!_openingDocument && _documentReady) { _resetPending = true; OpenAutomaticPart(); }
        }, 118);
        reset.AccessibleName = reset.Text;
        Tool(L("Tổng hợp", "Summary"), (_, _) => ShowMosSummary(), 90).AccessibleName = L("Tổng hợp bài thi MOS", "MOS exam summary");
        _dockCollapse.MinimumSize = Size.Empty;
        _dockCollapse.Dock = DockStyle.Fill;
        _dockCollapse.Margin = new Padding(2, 0, 4, 2);
        _dockCollapse.Padding = Padding.Empty;
        Theme.Solid(_dockCollapse, Theme.NavActive);
        header.Controls.Add(_dockCollapse, 2, 0);
        _reset.Visible = false; Controls.Add(_reset); _reset.Hide();
        header.Controls.Add(tools, 3, 0);
        void FitMosHeader()
        {
            bool narrow = header.ClientSize.Width < UiScale.Pixels(header, 640);
            int space = header.ClientSize.Width - header.Padding.Horizontal - (int)(collapseColumn.Width + header.ColumnStyles[1].Width);
            toolsColumn.Width = Math.Min(UiScale.Pixels(header, narrow ? 316 : 430), Math.Max(0, space));
            identity.Visible = space - toolsColumn.Width >= UiScale.Pixels(header, 90);
            logo.Visible = space - toolsColumn.Width >= UiScale.Pixels(header, 185);
            grade.Text = narrow ? L("Chấm", "Grade") : L("Chấm project", "Grade project");
            reset.Text = narrow ? L("Làm lại", "Reset") : L("Làm lại project", "Reset project");
            _saveProject.Text = narrow ? L("Lưu", "Save") : L("Lưu bài", "Save exam");
            grade.Width = UiScale.Pixels(header, narrow ? 66 : 110);
            reset.Width = UiScale.Pixels(header, narrow ? 72 : 118);
            _saveProject.Width = UiScale.Pixels(header, narrow ? 58 : 86);
        }
        header.SizeChanged += (_, _) => FitMosHeader();
        Shown += (_, _) => FitMosHeader();
        _dockTabs.SizeChanged += (_, _) => FitMosQuestionTabs();
        FitMosQuestionTabs();
        questionBody.BackColor = Theme.Surface; questionBody.Padding = new Padding(24, 5, 24, 0);
        questionBody.Resize += (_, _) => questionBody.Padding = new Padding(Math.Max(20, ClientSize.Width / 10), 5, Math.Max(20, ClientSize.Width / 10), 0);
        _questionTitle.Visible = false;
        // Reuse the existing controls and event handlers; change only their presentation.
        _mosActions = ExamToolbar.Actions(compact: true);
        _mosPrevious = Theme.Action(L("Câu trước", "Previous"), Theme.TaskTab, (_, _) => MoveMosQuestion(-1));
        _mosNext = Theme.Action(L("Câu tiếp", "Next"), Theme.TaskTab, (_, _) => MoveMosQuestion(1));
        _mosReviewButton = Theme.Action(L("Đánh dấu xem lại", "Flag for review"), Theme.Review, (_, _) => { int i = _questions.SelectedIndex; if (i < 0 || _overview) return; _mosReview[Current.Id][i] = !_mosReview[Current.Id][i]; RefreshMosNavigation(); UpdateDockTabs(); });
        _mosActions.Controls.Add(_mosPrevious); _mosActions.Controls.Add(_mark); _mosActions.Controls.Add(_mosReviewButton); _mosActions.Controls.Add(_mosNext); _mosActions.Controls.Add(_hint); _mosActions.Controls.Add(_check); _mosActions.Controls.Add(_exportFolder);
        if (_projects.Any(p => p.OfficeVersionKey == OfficeVersions.Office2016 && p.StudyOnly))
            _mosActions.Controls.Add(Theme.Action(L("Tài nguyên", "Resources"), Theme.Brand, (_, _) => OpenPracticeFolder()));
        foreach (Button b in _mosActions.Controls) { b.AutoSize = false; b.MinimumSize = Size.Empty; b.Size = new Size(b == _mark || b == _mosReviewButton ? 154 : b == _exportFolder ? 135 : 104, 24); b.Margin = new Padding(2, 0, 2, 0); b.Padding = Padding.Empty; }
        Theme.Solid(_mark, Theme.Pass); Theme.Solid(_hint, Theme.Brand); Theme.Solid(_check, Theme.Brand);
        Controls.Add(_finish); _finish.Hide();
        var oldActions = _dockBody.Controls.Cast<Control>().First(c => c is FlowLayoutPanel && c.Dock == DockStyle.Bottom); _dockBody.Controls.Remove(oldActions); oldActions.Dispose();
        _dockBody.Controls.Add(_mosActions); _dockBody.Controls.SetChildIndex(_mosActions, 2); _status.Height = 18; _reference.Text = "";
        _hint.Visible = _training; _check.Visible = _training;
        _questionLayout.RowStyles[0].Height = 0;
        _questions.SelectedIndexChanged += (_, _) => RefreshMosNavigation();
        _mark.Click += (_, _) => RefreshMosNavigation();
        void FitActions()
        {
            int width = _mosActions.Controls.Cast<Control>().Where(c => c.Visible).Sum(c => c.Width + c.Margin.Horizontal);
            int gap = UiScale.Pixels(this, 4);
            int left = Math.Max(gap, (_mosActions.Width - width) / 2);
            int height = UiScale.Pixels(this, 30) + (width + 2 * gap > _mosActions.Width ? SystemInformation.HorizontalScrollBarHeight : 0);
            if (_mosActions.Height != height) _mosActions.Height = height;
            if (_mosActions.Padding.Left != left) _mosActions.Padding = new Padding(left, UiScale.Pixels(this, 2), 0, 0);
        }
        _mosActions.Layout += (_, _) => FitActions();
        _mosActions.SizeChanged += (_, _) => FitActions();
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
        _mosClock.ForeColor = !_training && time.TotalMinutes < 5 ? Theme.TimerWarning : Theme.OnBrand;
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
            UseWaitCursor = false;
            using var dialog = new ProjectResultsDialog(Current, _questionChecks[Current.Id], _project.SelectedIndex + 1 < _projects.Count);
            if (dialog.ShowDialog(this) == DialogResult.Yes) { _project.SelectedIndex++; SelectDockQuestion(0); }
        }
        catch (Exception ex) { SetFeedback(L("Chưa chấm được project: ", "Could not grade the project: ") + ex.Message, Theme.Fail, true); }
        finally { UseWaitCursor = false; }
    }
}
