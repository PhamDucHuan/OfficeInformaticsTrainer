using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;

namespace MosTrainer.UI;

/// <summary>Thanh dự án và câu hỏi ở dưới Office, theo bố cục GMetrix SMS.</summary>
public class TaskBarForm : Form
{
    public event EventHandler<ExamCompletedEventArgs> ExamCompleted;
    private readonly Exam _exam;
    private readonly OfficeSession _session;
    private readonly bool _training;
    private readonly string _student;
    private readonly TaskResult[] _checks;
    private readonly QuestionCheckResult[] _checkFeedback;
    private readonly bool[] _marked, _completed;
    private DateTime _startedAt = DateTime.Now;
    private readonly System.Windows.Forms.Timer _timer = new() { Interval = 1000 };
    private readonly List<Button> _taskButtons = new();
    private readonly Button _overviewButton = Theme.Button(L("Tổng quan", "Overview"));
    private readonly Label _taskTitle = new() { Dock = DockStyle.Top, Height = 27, Font = new Font("Segoe UI", 11F, FontStyle.Bold), ForeColor = Theme.Ink };
    private readonly RichTextBox _taskText = new() { Dock = DockStyle.Fill, ReadOnly = true, BorderStyle = BorderStyle.None, BackColor = Color.White, ForeColor = Theme.Ink, Font = new Font("Segoe UI", 11F), DetectUrls = false, ScrollBars = RichTextBoxScrollBars.Vertical, AccessibleName = L("Yêu cầu câu hỏi", "Question instructions") };
    private readonly TextBox _feedback = new() { Dock = DockStyle.Bottom, Height = 42, Multiline = true, ReadOnly = true, BorderStyle = BorderStyle.None, BackColor = Color.White, ScrollBars = ScrollBars.Vertical, TabStop = false, AccessibleName = L("Kết quả kiểm tra câu", "Question feedback") };
    private readonly Label _clock = new() { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter, ForeColor = Color.White, Font = new Font("Consolas", 13F), AccessibleDescription = L("Thời gian làm bài", "Exam time") };
    private readonly Label _status = new() { Dock = DockStyle.Bottom, Height = 23, AutoEllipsis = true, ForeColor = Theme.Muted, Font = new Font("Segoe UI", 8.5F), TextAlign = ContentAlignment.MiddleLeft };
    private Button _complete, _review, _check, _hint;
    private int _current;
    private bool _finished, _overview, _showHint;

    public TaskBarForm(Exam exam, OfficeSession session, bool training, string student)
    {
        if (exam.Tasks.Count == 0) throw new ArgumentException("Dự án chưa có câu hỏi.");
        SuspendLayout();
        DoubleBuffered = true;
        _exam = exam;
        _session = session;
        _training = training;
        _student = student;
        _checks = new TaskResult[exam.Tasks.Count];
        _checkFeedback = new QuestionCheckResult[exam.Tasks.Count];
        _marked = new bool[exam.Tasks.Count];
        _completed = new bool[exam.Tasks.Count];
        Text = $"MOS Trainer – {exam.Title}";
        Font = new Font("Segoe UI", 10F);
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        FormBorderStyle = FormBorderStyle.None;
        TopMost = true;
        StartPosition = FormStartPosition.Manual;
        BackColor = Color.White;
        var wa = Screen.PrimaryScreen.WorkingArea;
        int height = Math.Min(UiScale.Pixels(this, 300), wa.Height / 2);
        Bounds = new Rectangle(wa.Left, wa.Bottom - height, wa.Width, height);

        var header = new TableLayoutPanel { Dock = DockStyle.Top, Height = 42, ColumnCount = 3, BackColor = Theme.Brand, Padding = new Padding(14, 3, 8, 3) };
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 20));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40));
        var project = Theme.Label(L($"{exam.ProgramDisplay} · {exam.AppVersionDisplay}  |  Dự án 1 / 1", $"{exam.ProgramDisplay} · {exam.AppVersionDisplay}  |  Project 1 / 1"), 10, true, Color.White);
        project.Dock = DockStyle.Fill;
        project.AutoSize = false;
        project.TextAlign = ContentAlignment.MiddleLeft;
        project.AutoEllipsis = true;
        header.Controls.Add(project, 0, 0);
        header.Controls.Add(_clock, 1, 0);
        var actions = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Right, WrapContents = false, Margin = new Padding(0) };
        void HeaderAction(string text, EventHandler action)
        {
            var button = Theme.Button(text, true);
            button.AccessibleName = text;
            button.MinimumSize = new Size(65, 30);
            button.Padding = new Padding(8, 0, 8, 0);
            button.Margin = new Padding(0, 0, 2, 0);
            button.Click += action;
            actions.Controls.Add(button);
        }
        HeaderAction(L("Tổng quan", "Overview"), (_, _) => ShowOverview());
        HeaderAction("Reset project", (_, _) => RestartProject());
        HeaderAction(L("Hoàn thành", "Finish"), (_, _) => Submit(auto: false));
        HeaderAction(L("Thoát", "Exit"), (_, _) => Close());
        header.Controls.Add(actions, 2, 0);
        var tabs = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 52, BackColor = Theme.Toolbar, Padding = new Padding(18, 4, 18, 0), WrapContents = false, AutoScroll = true, AccessibleName = L("Các câu hỏi", "Questions") };
        void AddTab(Button button)
        {
            button.AutoSize = false;
            button.Size = new Size(104, 30);
            button.MinimumSize = Size.Empty;
            button.Margin = new Padding(0, 0, 4, 0);
            button.Padding = Padding.Empty;
            tabs.Controls.Add(button);
        }
        _overviewButton.Click += (_, _) => ShowOverview();
        AddTab(_overviewButton);
        for (int i = 0; i < exam.Tasks.Count; i++)
        {
            int index = i;
            var button = Theme.Button(L($"Câu {i + 1}", $"Question {i + 1}"));
            button.Click += (_, _) => ShowTask(index);
            _taskButtons.Add(button);
            AddTab(button);
        }
        var content = new Panel { Dock = DockStyle.Fill, BackColor = Color.White, Padding = new Padding(28, 6, 28, 4) };
        content.Controls.Add(_taskText);
        content.Controls.Add(_feedback);
        content.Controls.Add(_taskTitle);
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 48, Padding = new Padding(18, 6, 0, 4), BackColor = Theme.Toolbar, WrapContents = false, AutoScroll = true };
        _complete = AddButton(buttons, "Đánh dấu hoàn thành", (_, _) => { _completed[_current] = !_completed[_current]; UpdateNavigation(); });
        Theme.Solid(_complete, Theme.Pass);
        _review = AddButton(buttons, L("Đánh dấu xem lại", "Flag for review"), (_, _) => { _marked[_current] = !_marked[_current]; UpdateNavigation(); });
        Theme.Solid(_review, Theme.Review, Theme.Ink);
        if (_training)
        {
            _hint = AddButton(buttons, L("Gợi ý  ?", "Hint  ?"), (_, _) => ToggleHint());
            Theme.Solid(_hint, Theme.Brand);
        }
        _check = AddButton(buttons, L("Chấm câu này", "Check question"), (_, _) => CheckCurrent());
        _check.AccessibleName = L("Chấm câu này", "Check question");
        _check.AccessibleDescription = L("Chấm riêng câu đang chọn và hiển thị kết quả ngay dưới nội dung câu hỏi.", "Check the selected question and see its result below the instructions.");
        Theme.Solid(_check, Theme.Brand);
        _status.Padding = new Padding(20, 0, 12, 0);
        Controls.Add(content);
        Controls.Add(buttons);
        Controls.Add(_status);
        Controls.Add(tabs);
        Controls.Add(header);
        _timer.Tick += (_, _) => Tick();
        Shown += (_, _) => { PlaceTaskBar(); PlaceOfficeWindow(); _timer.Start(); Tick(); };
        FormClosing += (_, e) =>
        {
            if (!_finished && e.CloseReason == CloseReason.UserClosing && !Confirm(L("Thoát mà không nộp bài? Kết quả sẽ không được lưu.", "Exit without submitting? Your results will not be saved."))) e.Cancel = true;
        };
        if (_training) ShowTask(0);
        else ShowOverview();
        ResumeLayout(true);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) _timer.Dispose();
        base.Dispose(disposing);
    }

    private void PlaceTaskBar()
    {
        var area = Screen.FromControl(this).WorkingArea;
        int height = Math.Min(UiScale.Pixels(this, _showHint ? 390 : 300), area.Height / 2);
        Bounds = new Rectangle(area.Left, area.Bottom - height, area.Width, height);
    }

    private static Button AddButton(Control parent, string text, EventHandler onClick)
    {
        var button = Theme.Button(text);
        button.MinimumSize = new Size(90, 32);
        button.Padding = new Padding(10, 0, 10, 0);
        button.Click += onClick;
        parent.Controls.Add(button);
        return button;
    }

    private void ShowTask(int index)
    {
        bool resize = _showHint;
        _current = index;
        _overview = false;
        _showHint = false;
        if (_hint != null) _hint.Text = L("Gợi ý  ?", "Hint  ?");
        var task = _exam.Tasks[index];
        _taskTitle.Text = L($"Câu {index + 1}/{_exam.Tasks.Count}: {task.Title}", $"Question {index + 1}/{_exam.Tasks.Count}: {task.Title}");
        _taskText.Text = task.Prompt;
        ShowFeedback();
        UpdateNavigation();
        if (resize) { PlaceTaskBar(); PlaceOfficeWindow(false); }
    }

    private void ShowOverview()
    {
        bool resize = _showHint;
        _overview = true;
        _showHint = false;
        _taskTitle.Text = _exam.Title;
        _taskText.Text = $"{_exam.Description}\n\n" + string.Join("\n", _exam.Tasks.Select((t, i) => L($"Câu {i + 1}. {t.Title}", $"Question {i + 1}. {t.Title}"))) + L("\n\nChọn một tab câu hỏi để làm bài. Đánh dấu hoàn thành chỉ ghi nhận tiến độ; điểm được chấm từ nội dung trong Office.", "\n\nChoose a question tab to begin. Completion marks record progress. Your score comes from your work in Office.");
        ShowFeedback();
        UpdateNavigation();
        if (resize) { PlaceTaskBar(); PlaceOfficeWindow(false); }
    }

    private void ShowFeedback()
    {
        var result = _overview ? null : _checkFeedback[_current];
        _feedback.Visible = result != null;
        _feedback.Text = result?.Message ?? "";
        _feedback.ForeColor = result?.Passed switch { true => Theme.Pass, false => Theme.Fail, _ => Theme.Muted };
    }

    private void UpdateNavigation()
    {
        void Style(Button button, bool active, Color? border = null)
        {
            button.BackColor = active ? Color.White : Theme.TaskTab;
            button.ForeColor = active ? Theme.Ink : Color.White;
            button.FlatAppearance.BorderSize = active || border != null ? 2 : 0;
            button.FlatAppearance.BorderColor = active ? Theme.Brand : border ?? Theme.TaskTab;
            button.FlatAppearance.MouseOverBackColor = active ? Theme.BrandLight : Color.FromArgb(91, 101, 115);
        }
        Style(_overviewButton, _overview);
        for (int i = 0; i < _taskButtons.Count; i++)
        {
            var result = _checks[i];
            string state = result != null ? result.Passed ? " ✓" : " ✕" : _completed[i] ? " ●" : _checkFeedback[i] != null ? " ?" : "";
            _taskButtons[i].Text = L($"Câu {i + 1}{state}{(_marked[i] ? " ⚑" : "")}", $"Question {i + 1}{state}{(_marked[i] ? " ⚑" : "")}");
            _taskButtons[i].AccessibleName = _taskButtons[i].Text;
            _taskButtons[i].AccessibleDescription = $"{_exam.Tasks[i].Title}. {(_completed[i] ? "Đã đánh dấu hoàn thành. " : "")}{(_marked[i] ? "Cần xem lại." : "")}";
            Style(_taskButtons[i], !_overview && _current == i, _marked[i] ? Theme.Review : result == null ? null : result.Passed ? Theme.Pass : Theme.Fail);
        }
        _complete.Enabled = _review.Enabled = !_overview;
        _complete.Text = !_overview && _completed[_current] ? "Bỏ dấu hoàn thành" : L("Đánh dấu hoàn thành", "Mark complete");
        _review.Text = !_overview && _marked[_current] ? L("Bỏ dấu xem lại", "Remove flag") : L("Đánh dấu xem lại", "Flag for review");
        _check.Enabled = !_overview;
        if (_hint != null) _hint.Enabled = !_overview;
        _status.Text = $"{(_training ? L("Luyện tập", "Practice") : L("Thi thử", "Mock exam"))}  ·  {_student}   |   Hoàn thành {_completed.Count(x => x)}/{_completed.Length}   ·   Xem lại {_marked.Count(x => x)}";
    }

    private void ToggleHint()
    {
        if (!_training || _overview) return;
        _showHint = !_showHint;
        var task = _exam.Tasks[_current];
        _taskText.Text = task.Prompt + (_showHint ? "\n\nGỢI Ý\n" + (string.IsNullOrWhiteSpace(task.Guidance) ? L("Câu này chưa có gợi ý.", "No hint is available for this question.") : task.Guidance) : "");
        _hint.Text = _showHint ? L("Ẩn gợi ý", "Hide hint") : L("Gợi ý  ?", "Hint  ?");
        PlaceTaskBar();
        PlaceOfficeWindow(false);
    }

    private void Tick()
    {
        var elapsed = DateTime.Now - _startedAt;
        if (_training) { _clock.Text = elapsed.ToString(@"hh\:mm\:ss"); return; }
        var remain = TimeSpan.FromMinutes(_exam.TimeMinutes) - elapsed;
        if (remain <= TimeSpan.Zero) { _timer.Stop(); _clock.Text = L("Hết giờ", "Time expired"); Submit(auto: true); return; }
        _clock.Text = remain.ToString(@"hh\:mm\:ss");
        _clock.ForeColor = remain.TotalMinutes < 5 ? Color.FromArgb(255, 215, 142) : Color.White;
    }


    private void PlaceOfficeWindow(bool activate = true)
    {
        try
        {
            var wa = Screen.FromControl(this).WorkingArea;
            _session.Arrange(new Rectangle(wa.Left, wa.Top, wa.Width, Top - wa.Top), UiScale.Dpi(this), activate);
        }
        catch
        {
            // Không đặt được vị trí cũng không ảnh hưởng việc làm bài
        }
    }

    private bool OfficeReady()
    {
        try
        {
            _session.Ping();
            return true;
        }
        catch (Exception ex) when (Com.IsBusy(ex))
        {
            Warn(L("Office đang bận (có hộp thoại đang mở hoặc đang nhập dữ liệu trong ô).\nHãy đóng hộp thoại / nhấn Enter rồi thử lại.", "Office is busy. Close the open dialog or press Enter to finish editing a cell, then try again."));
        }
        catch (Exception)
        {
            Warn(L("Không kết nối được với cửa sổ Office.\nHãy quay về danh sách đề và mở lại bài thực hành.", "Could not connect to Office. Return to the exam list and reopen the practice file."));
        }
        return false;
    }

    private void CheckCurrent()
    {
        if (_overview) return;
        if (Grader.NeedsDocument(_exam.Tasks[_current]) && !OfficeReady()) return;
        UseWaitCursor = true;
        try
        {
            var result = Grader.CheckQuestion(_current, _exam.Tasks[_current], (object)_session.Doc);
            _checkFeedback[_current] = result;
            _checks[_current] = result.Passed.HasValue ? result.Result : null;
        }
        catch (Exception ex) when (Com.IsBusy(ex))
        {
            Warn(L("Office đang bận, hãy thử lại.", "Office is busy. Try again."));
        }
        finally
        {
            UseWaitCursor = false;
        }
        ShowFeedback();
        UpdateNavigation();
    }

    private void RestartProject()
    {
        if (!Confirm(L("Làm lại dự án từ đầu? Mọi thay đổi trong file hiện tại sẽ bị hủy.", "Restart this project? Changes in the current file will be discarded."))) return;
        UseWaitCursor = true;
        try
        {
            _session.Restart();
            RuntimeCompat.Clear(_checks);
            RuntimeCompat.Clear(_checkFeedback);
            RuntimeCompat.Clear(_completed);
            RuntimeCompat.Clear(_marked);
            _startedAt = DateTime.Now;
            _showHint = false;
            PlaceOfficeWindow();
            ShowTask(0);
            Tick();
        }
        catch (Exception ex)
        {
            Warn(L("Không mở lại được file: ", "Could not reopen the file: ") + ex.Message);
        }
        finally
        {
            UseWaitCursor = false;
        }
    }

    private void Submit(bool auto)
    {
        if (!auto && !OfficeReady()) return;

        _timer.Stop();
        var elapsed = DateTime.Now - _startedAt;
        List<TaskResult> results;
        UseWaitCursor = true;
        try
        {
            results = Grader.GradeAll(_exam, (object)_session.Doc);
        }
        catch (Exception ex) when (Com.IsBusy(ex))
        {
            if (!auto)
            {
                Warn(L("Office đang bận, hãy đóng hộp thoại rồi nộp lại.", "Office is busy. Close the dialog and submit again."));
                _timer.Start();
                return;
            }
            results = _exam.Tasks.Select((t, i) =>
            {
                var r = new TaskResult { Index = i, Task = t, Passed = false };
                r.Messages.Add(L("Office đang bận khi hết giờ nên không chấm được.", "Office was busy when time ran out. The exam could not be graded."));
                return r;
            }).ToList();
        }
        finally
        {
            UseWaitCursor = false;
        }

        try
        {
            ResultStore.Save(_exam, _student, _training, results, elapsed);
        }
        catch (Exception ex)
        {
            Warn(L("Không lưu được lịch sử điểm: ", "Could not save score history: ") + ex.Message);
        }

        _finished = true;
        ExamCompleted?.Invoke(this, new ExamCompletedEventArgs(_exam, _student, results, elapsed));
        Close();
    }

    protected virtual bool Confirm(string message) =>
        MessageBox.Show(this, message, "MOS Trainer", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;

    private void Warn(string message) =>
        MessageBox.Show(this, message, "MOS Trainer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
}
