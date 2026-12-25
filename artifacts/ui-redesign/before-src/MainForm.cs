using System.Diagnostics;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;

namespace MosTrainer.UI;

/// <summary>Màn hình chọn dự án, nhập họ tên và chế độ làm bài.</summary>
public class MainForm : Form
{
    private readonly ListView _list = new()
    {
        Dock = DockStyle.Fill,
        View = View.Details,
        FullRowSelect = true,
        MultiSelect = false,
        HideSelection = false
    };

    private readonly TextBox _name = new() { Width = 300 };
    private readonly RadioButton _training = new() { Text = "Luyện tập – được kiểm tra từng câu và xem gợi ý", AutoSize = true, Checked = true };
    private readonly RadioButton _testing = new() { Text = "Thi thử – tính giờ, chỉ xem kết quả khi nộp bài", AutoSize = true };

    public MainForm()
    {
        Text = "MOS Trainer – Luyện thi Word, Excel, PowerPoint";
        Font = new Font("Segoe UI", 10F);
        StartPosition = FormStartPosition.CenterScreen;
        Size = new Size(920, 620);
        MinimumSize = new Size(720, 480);

        var header = new Panel { Dock = DockStyle.Top, Height = LogicalToDeviceUnits(76), BackColor = Theme.Brand };
        header.Controls.Add(new Label
        {
            Text = "MOS Trainer",
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 18F, FontStyle.Bold),
            AutoSize = true,
            Location = new Point(LogicalToDeviceUnits(16), LogicalToDeviceUnits(8))
        });
        header.Controls.Add(new Label
        {
            Text = "Chọn dự án, nhập họ tên rồi bấm Bắt đầu. Office sẽ được mở và bài làm được chấm tự động khi nộp.",
            ForeColor = Color.FromArgb(220, 230, 240),
            AutoSize = true,
            Location = new Point(LogicalToDeviceUnits(18), LogicalToDeviceUnits(46))
        });

        _list.Columns.Add("Môn", LogicalToDeviceUnits(110));
        _list.Columns.Add("Dự án", LogicalToDeviceUnits(430));
        _list.Columns.Add("Số câu", LogicalToDeviceUnits(80));
        _list.Columns.Add("Thời gian", LogicalToDeviceUnits(100));
        _list.DoubleClick += (_, _) => StartExam();

        var start = new Button { Text = "Bắt đầu làm bài", AutoSize = true, BackColor = Theme.Brand, ForeColor = Color.White, FlatStyle = FlatStyle.Flat, Padding = new Padding(10, 4, 10, 4) };
        start.Click += (_, _) => StartExam();
        var history = new Button { Text = "Xem lịch sử điểm", AutoSize = true, Padding = new Padding(10, 4, 10, 4) };
        history.Click += (_, _) => OpenHistory();
        AcceptButton = start;

        var modes = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, AutoSize = true, Margin = new Padding(0) };
        modes.Controls.AddRange(new Control[] { _training, _testing });
        var actions = new FlowLayoutPanel { AutoSize = true, Margin = new Padding(0, 8, 0, 0) };
        actions.Controls.AddRange(new Control[] { start, history });

        var form = new TableLayoutPanel
        {
            Dock = DockStyle.Bottom,
            AutoSize = true,
            ColumnCount = 2,
            Padding = new Padding(LogicalToDeviceUnits(16), LogicalToDeviceUnits(10), LogicalToDeviceUnits(16), LogicalToDeviceUnits(14))
        };
        form.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        form.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        form.Controls.Add(new Label { Text = "Họ tên học viên:", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 0);
        form.Controls.Add(_name, 1, 0);
        form.Controls.Add(new Label { Text = "Chế độ:", AutoSize = true, Anchor = AnchorStyles.Left | AnchorStyles.Top, Margin = new Padding(3, 6, 3, 3) }, 0, 1);
        form.Controls.Add(modes, 1, 1);
        form.Controls.Add(actions, 1, 2);

        Controls.Add(_list);
        Controls.Add(form);
        Controls.Add(header);

        Load += (_, _) => LoadExams();
    }

    private void LoadExams()
    {
        var errors = new List<string>();
        var exams = ExamLoader.LoadAll(Path.Combine(AppContext.BaseDirectory, "Exams"), errors);

        _list.Items.Clear();
        foreach (var exam in exams)
        {
            _list.Items.Add(new ListViewItem(new[]
            {
                exam.AppDisplay, exam.Title, exam.Tasks.Count.ToString(), $"{exam.TimeMinutes} phút"
            }) { Tag = exam });
        }
        if (_list.Items.Count > 0) _list.Items[0].Selected = true;

        if (errors.Count > 0)
            MessageBox.Show(this, string.Join(Environment.NewLine, errors), "Một số đề bị lỗi", MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    private void StartExam()
    {
        if (_list.SelectedItems.Count == 0)
        {
            MessageBox.Show(this, "Hãy chọn một dự án.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        string student = _name.Text.Trim();
        if (student.Length == 0)
        {
            MessageBox.Show(this, "Vui lòng nhập họ tên học viên.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            _name.Focus();
            return;
        }

        var exam = (Exam)_list.SelectedItems[0].Tag;
        OfficeSession session = null;
        UseWaitCursor = true;
        try
        {
            session = OfficeSession.Create(exam.App, exam.TemplatePath);
            session.Start();
        }
        catch (Exception ex)
        {
            session?.Dispose();
            MessageBox.Show(this, "Không mở được Microsoft Office:" + Environment.NewLine + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }
        finally
        {
            UseWaitCursor = false;
        }

        var bar = new TaskBarForm(exam, session, _training.Checked, student);
        bar.FormClosed += (_, _) =>
        {
            session.Dispose();
            Show();
            Activate();
        };
        Hide();
        bar.Show();
    }

    private void OpenHistory()
    {
        if (!File.Exists(ResultStore.FilePath))
        {
            MessageBox.Show(this, "Chưa có kết quả nào được lưu.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        Process.Start(new ProcessStartInfo(ResultStore.FilePath) { UseShellExecute = true });
    }
}
