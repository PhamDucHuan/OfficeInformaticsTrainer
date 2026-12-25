using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;

namespace MosTrainer.UI;

/// <summary>
/// Thanh đề bài gắn ở đáy màn hình (luôn nằm trên), cửa sổ Office chiếm phần còn lại phía trên.
/// </summary>
public class TaskBarForm : Form
{
    private readonly Exam _exam;
    private readonly OfficeSession _session;
    private readonly bool _training;
    private readonly string _student;
    private readonly TaskResult[] _checks;
    private readonly bool[] _marked;
    private readonly DateTime _startedAt = DateTime.Now;
    private readonly System.Windows.Forms.Timer _timer = new() { Interval = 1000 };

    private readonly ListBox _taskList = new()
    {
        Dock = DockStyle.Left,
        DrawMode = DrawMode.OwnerDrawFixed,
        IntegralHeight = false,
        BorderStyle = BorderStyle.None,
        BackColor = Color.White
    };
    private readonly Label _taskTitle = new() { Dock = DockStyle.Top, AutoSize = false, Font = new Font("Segoe UI", 11F, FontStyle.Bold), ForeColor = Theme.Brand };
    private readonly Label _taskText = new() { Dock = DockStyle.Fill, AutoSize = false, Font = new Font("Segoe UI", 12F) };
    private readonly Label _feedback = new() { Dock = DockStyle.Bottom, AutoSize = false, AutoEllipsis = true, Font = new Font("Segoe UI", 10F, FontStyle.Bold) };
    private readonly Label _clock = new() { Dock = DockStyle.Right, AutoSize = false, TextAlign = ContentAlignment.MiddleRight, ForeColor = Color.White, Font = new Font("Segoe UI", 11F, FontStyle.Bold) };

    private int _current;
    private bool _finished;

    public TaskBarForm(Exam exam, OfficeSession session, bool training, string student)
    {
        _exam = exam;
        _session = session;
        _training = training;
        _student = student;
        _checks = new TaskResult[exam.Tasks.Count];
        _marked = new bool[exam.Tasks.Count];

        Text = $"MOS Trainer – {exam.Title}";
        Font = new Font("Segoe UI", 10F);
        FormBorderStyle = FormBorderStyle.None;
        TopMost = true;
        StartPosition = FormStartPosition.Manual;
        BackColor = Color.White;

        var wa = Screen.PrimaryScreen.WorkingArea;
        int height = LogicalToDeviceUnits(250);
        Bounds = new Rectangle(wa.Left, wa.Bottom - height, wa.Width, height);

        // Thanh tiêu đề
        var header = new Panel { Dock = DockStyle.Top, Height = LogicalToDeviceUnits(34), BackColor = Theme.Brand };
        _clock.Width = LogicalToDeviceUnits(240);
        header.Controls.Add(new Label
        {
            Dock = DockStyle.Fill,
            ForeColor = Color.White,
            TextAlign = ContentAlignment.MiddleLeft,
            Font = new Font("Segoe UI", 10.5F, FontStyle.Bold),
            Text = $"   {exam.AppDisplay} · {exam.Title}     |     Học viên: {student}     |     {(training ? "Luyện tập" : "Thi thử")}"
        });
        header.Controls.Add(_clock);

        // Danh sách câu
        _taskList.Width = LogicalToDeviceUnits(260);
        _taskList.ItemHeight = LogicalToDeviceUnits(26);
        for (int i = 0; i < exam.Tasks.Count; i++) _taskList.Items.Add($"Câu {i + 1}");
        _taskList.DrawItem += DrawTaskItem;
        _taskList.SelectedIndexChanged += (_, _) =>
        {
            if (_taskList.SelectedIndex >= 0 && _taskList.SelectedIndex != _current) ShowTask(_taskList.SelectedIndex);
        };

        // Nội dung câu hỏi
        _taskTitle.Height = LogicalToDeviceUnits(30);
        _feedback.Height = LogicalToDeviceUnits(28);
        var content = new Panel { Dock = DockStyle.Fill, Padding = new Padding(LogicalToDeviceUnits(16), LogicalToDeviceUnits(8), LogicalToDeviceUnits(16), LogicalToDeviceUnits(4)) };
        content.Controls.Add(_taskText);
        content.Controls.Add(_feedback);
        content.Controls.Add(_taskTitle);

        // Thanh nút
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = LogicalToDeviceUnits(46), Padding = new Padding(LogicalToDeviceUnits(6)), BackColor = Theme.Toolbar };
        AddButton(buttons, "◀  Câu trước", (_, _) => ShowTask(Math.Max(0, _current - 1)));
        AddButton(buttons, "Câu tiếp  ▶", (_, _) => ShowTask(Math.Min(_exam.Tasks.Count - 1, _current + 1)));
        AddButton(buttons, "⚑  Đánh dấu xem lại", (_, _) => { _marked[_current] = !_marked[_current]; _taskList.Invalidate(); });
        if (_training)
        {
            AddButton(buttons, "✔  Kiểm tra câu này", (_, _) => CheckCurrent());
            AddButton(buttons, "Gợi ý", (_, _) => ShowHint());
        }
        AddButton(buttons, "↺  Làm lại dự án", (_, _) => RestartProject());
        var submit = AddButton(buttons, "Nộp bài", (_, _) => Submit(auto: false));
        submit.BackColor = Theme.Brand;
        submit.ForeColor = Color.White;
        submit.FlatStyle = FlatStyle.Flat;
        AddButton(buttons, "Thoát", (_, _) => Close());

        // Thứ tự Add: Fill trước, các cạnh sau (control thêm sau được dock trước)
        Controls.Add(content);
        Controls.Add(_taskList);
        Controls.Add(buttons);
        Controls.Add(header);

        _timer.Tick += (_, _) => Tick();
        Shown += (_, _) =>
        {
            PlaceOfficeWindow();
            _timer.Start();
            Tick();
        };
        FormClosing += (_, e) =>
        {
            if (!_finished && e.CloseReason == CloseReason.UserClosing &&
                !Confirm("Thoát mà không nộp bài? Kết quả sẽ không được lưu."))
                e.Cancel = true;
        };

        ShowTask(0);
    }

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        _timer.Dispose();
        base.OnFormClosed(e);
    }

    private static Button AddButton(Control parent, string text, EventHandler onClick)
    {
        var b = new Button { Text = text, AutoSize = true, Padding = new Padding(6, 2, 6, 2), Margin = new Padding(4, 2, 4, 2) };
        b.Click += onClick;
        parent.Controls.Add(b);
        return b;
    }

    private void ShowTask(int index)
    {
        _current = index;
        var task = _exam.Tasks[index];
        _taskTitle.Text = $"Câu {index + 1}/{_exam.Tasks.Count}: {task.Title}";
        _taskText.Text = task.Text;
        ShowFeedback();
        if (_taskList.SelectedIndex != index) _taskList.SelectedIndex = index;
        _taskList.Invalidate();
    }

    private void ShowFeedback()
    {
        var r = _checks[_current];
        if (r == null)
        {
            _feedback.Text = "";
            return;
        }
        _feedback.ForeColor = r.Passed ? Theme.Pass : Theme.Fail;
        _feedback.Text = r.Passed ? "✔ Câu này đã làm đúng." : "✘ Chưa đúng: " + string.Join(" · ", r.Messages);
    }

    private void DrawTaskItem(object sender, DrawItemEventArgs e)
    {
        if (e.Index < 0) return;
        bool selected = (e.State & DrawItemState.Selected) != 0;
        using (var bg = new SolidBrush(selected ? Theme.BrandLight : Color.White))
            e.Graphics.FillRectangle(bg, e.Bounds);

        var r = _checks[e.Index];
        string prefix = r == null ? "     " : r.Passed ? "✔  " : "✘  ";
        Color color = r == null ? Color.Black : r.Passed ? Theme.Pass : Theme.Fail;
        string text = $"{prefix}Câu {e.Index + 1}: {_exam.Tasks[e.Index].Title}{(_marked[e.Index] ? "  ⚑" : "")}";

        var bounds = new Rectangle(e.Bounds.X + LogicalToDeviceUnits(8), e.Bounds.Y, e.Bounds.Width - LogicalToDeviceUnits(8), e.Bounds.Height);
        TextRenderer.DrawText(e.Graphics, text, e.Font, bounds, color,
            TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
    }

    private void Tick()
    {
        var elapsed = DateTime.Now - _startedAt;
        if (_training)
        {
            _clock.Text = $"Thời gian: {Theme.Clock(elapsed)}   ";
            return;
        }

        var remain = TimeSpan.FromMinutes(_exam.TimeMinutes) - elapsed;
        if (remain <= TimeSpan.Zero)
        {
            _timer.Stop();
            _clock.Text = "Hết giờ   ";
            Submit(auto: true);
            return;
        }
        _clock.Text = $"Còn lại: {Theme.Clock(remain)}   ";
        _clock.ForeColor = remain.TotalMinutes < 5 ? Color.FromArgb(255, 200, 120) : Color.White;
    }

    /// <summary>Đặt cửa sổ Office chiếm phần màn hình phía trên thanh đề bài.</summary>
    private void PlaceOfficeWindow()
    {
        try
        {
            var hwnd = _session.GetWindowHandle();
            if (hwnd == IntPtr.Zero) return;
            var wa = Screen.FromControl(this).WorkingArea;
            Win32.ShowWindow(hwnd, Win32.SW_RESTORE);
            Win32.SetWindowPos(hwnd, IntPtr.Zero, wa.Left, wa.Top, wa.Width, Top - wa.Top, Win32.SWP_NOZORDER | Win32.SWP_SHOWWINDOW);
            Win32.SetForegroundWindow(hwnd);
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
            Warn("Office đang bận (có hộp thoại đang mở hoặc đang nhập dữ liệu trong ô).\nHãy đóng hộp thoại / nhấn Enter rồi thử lại.");
        }
        catch (Exception)
        {
            Warn("Không kết nối được với cửa sổ Office (có thể đã bị đóng).\nBấm \"Làm lại dự án\" để mở lại file.");
        }
        return false;
    }

    private void CheckCurrent()
    {
        if (!OfficeReady()) return;
        UseWaitCursor = true;
        try
        {
            _checks[_current] = Grader.GradeTask(_current, _exam.Tasks[_current], (object)_session.Doc);
        }
        catch (Exception ex) when (Com.IsBusy(ex))
        {
            Warn("Office đang bận, hãy thử lại.");
        }
        finally
        {
            UseWaitCursor = false;
        }
        ShowFeedback();
        _taskList.Invalidate();
    }

    private void ShowHint()
    {
        string hint = _exam.Tasks[_current].Hint;
        MessageBox.Show(this, string.IsNullOrWhiteSpace(hint) ? "Câu này chưa có gợi ý." : hint,
            $"Gợi ý – Câu {_current + 1}", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private void RestartProject()
    {
        if (!Confirm("Làm lại dự án từ đầu? Mọi thay đổi trong file hiện tại sẽ bị hủy.")) return;
        UseWaitCursor = true;
        try
        {
            _session.Restart();
            Array.Clear(_checks);
            PlaceOfficeWindow();
            ShowTask(_current);
        }
        catch (Exception ex)
        {
            Warn("Không mở lại được file: " + ex.Message);
        }
        finally
        {
            UseWaitCursor = false;
        }
    }

    private void Submit(bool auto)
    {
        if (!auto && !Confirm("Nộp bài và kết thúc dự án?")) return;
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
                Warn("Office đang bận, hãy đóng hộp thoại rồi nộp lại.");
                _timer.Start();
                return;
            }
            results = _exam.Tasks.Select((t, i) =>
            {
                var r = new TaskResult { Index = i, Task = t, Passed = false };
                r.Messages.Add("Office đang bận khi hết giờ nên không chấm được.");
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
            Warn("Không lưu được lịch sử điểm: " + ex.Message);
        }

        _finished = true;
        using (var form = new ResultForm(_exam, _student, results, elapsed))
            form.ShowDialog(this);
        Close();
    }

    private bool Confirm(string message) =>
        MessageBox.Show(this, message, "MOS Trainer", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;

    private void Warn(string message) =>
        MessageBox.Show(this, message, "MOS Trainer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
}
