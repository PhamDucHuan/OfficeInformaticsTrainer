using MosTrainer.Models;
using MosTrainer.Grading;
namespace MosTrainer.UI;

public sealed partial class StudyProjectForm
{
    private readonly Dictionary<string, bool[]> _mosReview = new(), _mosViewed = new();
    private readonly System.Windows.Forms.Timer _mosTimer = new() { Interval = 1000 };
    private Label _mosClock;
    private Button _mosPrevious, _mosNext, _mosReviewButton;
    private FlowLayoutPanel _mosActions;
    private bool IsMosDock => _dockWithOffice && _combinedExam == null;

    private void ApplyMosDock(TableLayoutPanel header, Control headerActions, Control questionBody)
    {
        foreach (var p in _projects) { _mosReview[p.Id] = new bool[p.Tasks.Count]; _mosViewed[p.Id] = new bool[p.Tasks.Count]; }
        header.BackColor = MosVisuals.Blue; header.Height = 38;
        header.Controls.Remove(_dockProjectTitle); if (_dockProjectTitle != null) _dockProjectTitle.Visible = false;
        header.Controls.Remove(_project); _project.Visible = false; Controls.Add(_project);
        header.Controls.Remove(_dockSummary);
        var identity = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = Padding.Empty };
        var logo = MosVisuals.Logo(84, 28); logo.Margin = new Padding(0, 0, 7, 0); identity.Controls.Add(logo);
        _dockSummary.Width = 205; _dockSummary.Dock = DockStyle.None; _dockSummary.Height = 28; identity.Controls.Add(_dockSummary);
        header.Controls.Add(identity, 0, 0);
        header.ColumnStyles.Clear(); header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40)); header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 20)); header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 540));
        _mosClock = Theme.Label("00:00:00", 12, color: Color.White); _mosClock.AutoSize = false; _mosClock.Dock = DockStyle.Fill; _mosClock.TextAlign = ContentAlignment.MiddleCenter; _mosClock.AccessibleName = "Đồng hồ bài thi MOS"; header.Controls.Add(_mosClock, 1, 0);
        header.Controls.Remove(headerActions);
        var tools = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, FlowDirection = FlowDirection.RightToLeft, Margin = Padding.Empty };
        Button Tool(string text, EventHandler action, int width)
        {
            var b = MosVisuals.Action(text, MosVisuals.Blue, action); b.Width = width; tools.Controls.Add(b); return b;
        }
        Tool("Chấm project", (_, _) => GradeMosProject(), 110).AccessibleName = "Chấm project MOS";
        _saveProject.Parent = tools; _saveProject.Text = "Lưu bài"; _saveProject.Width = 86; _saveProject.Height = 30; Theme.Solid(_saveProject, MosVisuals.Blue);
        Tool("Làm lại project", (_, _) => _reset.PerformClick(), 118);
        Tool("Tổng hợp", (_, _) => ShowMosSummary(), 90).AccessibleName = "Tổng hợp bài thi MOS";
        tools.Controls.Add(_dockCollapse); _dockCollapse.Text = "Ẩn/hiện"; _dockCollapse.Width = 80; Theme.Solid(_dockCollapse, MosVisuals.Blue);
        _reset.Visible = false; Controls.Add(_reset); _reset.Hide();
        // PerformClick on an invisible button does not fire; wire the reset action directly.
        foreach (Button b in tools.Controls.OfType<Button>()) if (b.Text == "Làm lại project") b.Click += (_, _) => { if (!_openingDocument && _documentReady) { _resetPending = true; OpenAutomaticPart(); } };
        header.Controls.Add(tools, 2, 0);
        _dockTabs.Height = 30; _dockTabs.BackColor = Color.FromArgb(240, 240, 240); _dockTabs.Padding = Padding.Empty;
        void CenterTabs() { int total = _dockTabs.Controls.Cast<Control>().Sum(c => c.Width + c.Margin.Horizontal); _dockTabs.Padding = new Padding(Math.Max(8, (_dockTabs.ClientSize.Width - total) / 2), 1, 0, 0); }
        _dockTabs.SizeChanged += (_, _) => CenterTabs(); _dockTabs.ControlAdded += (_, _) => CenterTabs();
        questionBody.BackColor = Color.FromArgb(249, 249, 249); questionBody.Padding = new Padding(24, 5, 24, 0);
        questionBody.Resize += (_, _) => questionBody.Padding = new Padding(Math.Max(20, ClientSize.Width / 10), 5, Math.Max(20, ClientSize.Width / 10), 0);
        _questionTitle.Visible = false; _text.Font = new Font("Segoe UI", 10.5F); _text.BackColor = Color.FromArgb(249, 249, 249); _text.ForeColor = Color.FromArgb(62, 62, 62);
        // Reuse the existing controls and event handlers; change only their presentation.
        _mosActions = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 34, WrapContents = false, BackColor = Color.FromArgb(240, 240, 240), Padding = new Padding(0, 2, 0, 0), AutoScroll = true };
        _mosPrevious = MosVisuals.Action("Câu trước", Color.Gray, (_, _) => MoveMosQuestion(-1));
        _mosNext = MosVisuals.Action("Câu tiếp", MosVisuals.Tab, (_, _) => MoveMosQuestion(1));
        _mosReviewButton = MosVisuals.Action("Đánh dấu xem lại", Color.FromArgb(238, 156, 34), (_, _) => { int i = _questions.SelectedIndex; if (i < 0 || _overview) return; _mosReview[Current.Id][i] = !_mosReview[Current.Id][i]; RefreshMosNavigation(); UpdateDockTabs(); });
        _mosActions.Controls.Add(_mosPrevious); _mosActions.Controls.Add(_mark); _mosActions.Controls.Add(_mosReviewButton); _mosActions.Controls.Add(_mosNext); _mosActions.Controls.Add(_hint); _mosActions.Controls.Add(_check); _mosActions.Controls.Add(_exportFolder);
        foreach (Button b in _mosActions.Controls) { b.AutoSize = false; b.MinimumSize = Size.Empty; b.Size = new Size(b == _mark || b == _mosReviewButton ? 154 : b == _exportFolder ? 135 : 104, 28); b.Margin = new Padding(2, 0, 2, 0); b.Padding = Padding.Empty; }
        Theme.Solid(_mark, Color.FromArgb(25, 174, 151)); Theme.Solid(_hint, Color.FromArgb(0, 120, 220)); Theme.Solid(_check, MosVisuals.Blue);
        var oldActions = _dockBody.Controls.Cast<Control>().First(c => c is FlowLayoutPanel && c.Dock == DockStyle.Bottom); _dockBody.Controls.Remove(oldActions); oldActions.Dispose();
        _dockBody.Controls.Add(_mosActions); _mosActions.BringToFront(); _status.Height = 22; _reference.Text = "";
        _hint.Visible = _training; _check.Visible = _training;
        _questions.SelectedIndexChanged += (_, _) => RefreshMosNavigation();
        _mark.Click += (_, _) => RefreshMosNavigation();
        void CenterActions() { int total = _mosActions.Controls.Cast<Control>().Where(c => c.Visible).Sum(c => c.Width + c.Margin.Horizontal); _mosActions.Padding = new Padding(Math.Max(4, (_mosActions.ClientSize.Width - total) / 2), 2, 0, 0); }
        _mosActions.Resize += (_, _) => CenterActions(); _mosActions.Layout += (_, _) => { if (_mosActions.Padding.Left != Math.Max(4, (_mosActions.ClientSize.Width - _mosActions.Controls.Cast<Control>().Where(c => c.Visible).Sum(c => c.Width + c.Margin.Horizontal)) / 2)) CenterActions(); };
        _mosTimer.Tick += (_, _) => TickMosClock(); _mosTimer.Start(); TickMosClock();
    }
    private void TickMosClock()
    {
        var duration = TimeSpan.FromMinutes((_mockExam ?? Current).TimeMinutes > 0 ? (_mockExam ?? Current).TimeMinutes : 50);
        var time = _training ? _elapsed.Elapsed : duration - _elapsed.Elapsed;
        _mosClock.Text = Theme.Clock(time < TimeSpan.Zero ? TimeSpan.Zero : time);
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
        int i = _questions.SelectedIndex;
        _mosPrevious.Enabled = !_overview && (i > 0 || _project.SelectedIndex > 0);
        _mosNext.Enabled = _overview || i + 1 < Current.Tasks.Count || _project.SelectedIndex + 1 < _projects.Count;
        _mosReviewButton.Enabled = !_overview && i >= 0;
        if (i >= 0 && !_overview) { _mosViewed[Current.Id][i] = true; _mosReviewButton.Text = _mosReview[Current.Id][i] ? "Bỏ dấu xem lại" : "Đánh dấu xem lại"; }
    }
    private void ShowMosSummary()
    {
        using var dialog = new MosSummaryDialog(_projects, _mosViewed, _mosReview, _completed);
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
            using var dialog = new Form { Text = "Kết quả project – " + Current.NumberedTitle, Size = new Size(660, 430), StartPosition = FormStartPosition.CenterParent, MinimizeBox = false, MaximizeBox = false };
            var list = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true }; list.Columns.Add("Câu", 75); list.Columns.Add("Kết quả", 110); list.Columns.Add("Nhận xét", 440);
            for (int i = 0; i < Current.Tasks.Count; i++) { var check = _questionChecks[Current.Id][i]; var row = new ListViewItem("Câu " + (i + 1)); row.SubItems.Add(check.Passed == true ? "✓ Đúng" : check.Passed == false ? "✕ Chưa đúng" : "? Đối chiếu"); row.SubItems.Add(check.Message); row.ForeColor = check.Passed == true ? Theme.Pass : check.Passed == false ? Theme.Fail : Theme.Muted; list.Items.Add(row); }
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 42, FlowDirection = FlowDirection.RightToLeft };
            buttons.Controls.Add(MosVisuals.Action("Tiếp tục", MosVisuals.Blue, (_, _) => dialog.Close()));
            if (_project.SelectedIndex + 1 < _projects.Count) buttons.Controls.Add(MosVisuals.Action("Project tiếp", MosVisuals.Blue, (_, _) => { dialog.DialogResult = DialogResult.Yes; }));
            dialog.Controls.Add(list); dialog.Controls.Add(buttons);
            if (dialog.ShowDialog(this) == DialogResult.Yes) { _project.SelectedIndex++; SelectDockQuestion(0); }
        }
        catch (Exception ex) { SetFeedback("Chưa chấm được project: " + ex.Message, Theme.Fail, true); }
        finally { UseWaitCursor = false; }
    }
}
