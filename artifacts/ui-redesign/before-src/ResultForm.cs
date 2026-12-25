using MosTrainer.Grading;
using MosTrainer.Models;

namespace MosTrainer.UI;

/// <summary>Bảng điểm sau khi nộp bài: điểm /1000, đạt từ 700, chi tiết từng câu.</summary>
public class ResultForm : Form
{
    public ResultForm(Exam exam, string student, List<TaskResult> results, TimeSpan elapsed)
    {
        int score = Grader.Score(results);
        bool passed = score >= Grader.PassScore;

        Text = "Kết quả bài làm";
        Font = new Font("Segoe UI", 10F);
        StartPosition = FormStartPosition.CenterScreen;
        Size = new Size(960, 600);
        TopMost = true;

        var header = new Panel { Dock = DockStyle.Top, Height = LogicalToDeviceUnits(104), BackColor = passed ? Theme.Pass : Theme.Fail };
        header.Controls.Add(new Label
        {
            Text = $"{(passed ? "ĐẠT" : "CHƯA ĐẠT")}  –  {score} / {Grader.MaxScore}",
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 22F, FontStyle.Bold),
            AutoSize = true,
            Location = new Point(LogicalToDeviceUnits(18), LogicalToDeviceUnits(10))
        });
        header.Controls.Add(new Label
        {
            Text = $"{student}  ·  {exam.AppDisplay} – {exam.Title}  ·  Đúng {results.Count(r => r.Passed)}/{results.Count} câu  ·  Thời gian {Theme.Clock(elapsed)}  ·  Điểm đạt: {Grader.PassScore}",
            ForeColor = Color.White,
            AutoSize = true,
            Location = new Point(LogicalToDeviceUnits(20), LogicalToDeviceUnits(64))
        });

        var list = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true };
        list.Columns.Add("Câu", LogicalToDeviceUnits(60));
        list.Columns.Add("Yêu cầu", LogicalToDeviceUnits(300));
        list.Columns.Add("Kết quả", LogicalToDeviceUnits(100));
        list.Columns.Add("Ghi chú", LogicalToDeviceUnits(460));
        foreach (var r in results)
        {
            list.Items.Add(new ListViewItem(new[]
            {
                (r.Index + 1).ToString(),
                r.Task.Title,
                r.Passed ? "✔ Đạt" : "✘ Sai",
                string.Join(" · ", r.Messages)
            }) { ForeColor = r.Passed ? Theme.Pass : Theme.Fail, ToolTipText = r.Task.Text });
        }
        list.ShowItemToolTips = true;

        var close = new Button { Text = "Đóng", AutoSize = true, Padding = new Padding(16, 4, 16, 4), DialogResult = DialogResult.OK };
        var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Padding = new Padding(LogicalToDeviceUnits(10)) };
        bottom.Controls.Add(close);
        AcceptButton = close;

        Controls.Add(list);
        Controls.Add(bottom);
        Controls.Add(header);
    }
}
