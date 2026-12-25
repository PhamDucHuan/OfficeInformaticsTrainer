using MosTrainer.Grading;
using MosTrainer.Models;

namespace MosTrainer.UI;

public class ResultView : UserControl
{
    public event EventHandler BackRequested;
    public Button ReturnButton { get; private set; }

    public ResultView(Exam exam, string student, List<TaskResult> results, TimeSpan elapsed, bool englishQuestions = false)
    {
        var assessment = ExamScoring.Evaluate(exam, results);
        int score = assessment.Score;
        int correct = assessment.Correct;
        Color verdictColor = assessment.Passed == true ? Theme.Pass : assessment.Passed == false ? Theme.Fail : Theme.Muted;
        Theme.ConfigureView(this);
        AutoScroll = true;
        var root = new Panel { Dock = DockStyle.Top, Height = 620, Padding = new Padding(26, 22, 26, 16) };
        void FitPageHeight() => root.Height = Math.Max(ClientSize.Height, UiScale.Pixels(this, 620));
        Resize += (_, _) => FitPageHeight();
        var heading = new Panel { Dock = DockStyle.Top, Height = 82 };
        var title = Theme.Label(L("Kết quả bài kiểm tra", "Exam results"), 22, true);
        title.Dock = DockStyle.Top;
        var description = Theme.Label($"{student}  ·  {exam.ProgramDisplay}  ·  Microsoft {exam.AppVersionDisplay}  ·  {exam.Title}", 9.5F, color: Theme.Muted);
        description.Dock = DockStyle.Bottom;
        description.AutoSize = false;
        description.Height = 30;
        description.AutoEllipsis = true;
        heading.Controls.Add(description);
        heading.Controls.Add(title);
        var summary = new TableLayoutPanel { Dock = DockStyle.Top, Height = 158, ColumnCount = 2, Margin = Padding.Empty };
        summary.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35));
        summary.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 65));
        var scoreCard = new CardPanel { Dock = DockStyle.Fill, Padding = new Padding(18, 14, 18, 14), Margin = new Padding(0, 0, 14, 10) };
        var badge = Theme.Label(assessment.Verdict.ToUpperInvariant(), 10, true, verdictColor);
        badge.Dock = DockStyle.Top;
        badge.AutoSize = false;
        badge.Height = 26;
        var scoreText = Theme.Label($"{score} / {assessment.Maximum}", 27, true);
        scoreText.Dock = DockStyle.Fill;
        scoreText.AutoSize = false;
        void FitScoreText()
        {
            if (scoreText.ClientSize.Width < 100) return;
            Font fitted = null;
            for (float size = 27; size >= 12; size--)
            {
                fitted?.Dispose();
                fitted = new Font("Segoe UI", size, FontStyle.Bold);
                if (TextRenderer.MeasureText($"{assessment.Maximum} / {assessment.Maximum}", fitted).Width <= scoreText.ClientSize.Width) break;
            }
            if (Math.Abs(scoreText.Font.SizeInPoints - fitted.SizeInPoints) < 0.1F) fitted.Dispose();
            else { var old = scoreText.Font; scoreText.Font = fitted; old.Dispose(); }
        }
        // Fit after the form layout has settled; changing a font from the label's
        // Resize event would re-enter the parent TableLayoutPanel calculation.
        Resize += (_, _) =>
        {
            if (IsHandleCreated) BeginInvoke((Action)(() => { if (!IsDisposed) FitScoreText(); }));
        };
        var meter = new ScoreBar { Score = score, Maximum = assessment.Maximum, Threshold = assessment.Threshold, BarColor = verdictColor, Dock = DockStyle.Bottom, AccessibleName = L($"Điểm {score} trên {assessment.Maximum}, mức đạt {assessment.Threshold} (70%)", $"Score: {score} of {assessment.Maximum}. Passing score: {assessment.Threshold} (70%)") };
        scoreCard.Controls.Add(scoreText);
        scoreCard.Controls.Add(meter);
        scoreCard.Controls.Add(badge);
        var metrics = new CardPanel { Dock = DockStyle.Fill, Padding = new Padding(18, 14, 18, 14), Margin = new Padding(0, 0, 0, 10) };
        var numbers = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 3 };
        for (int i = 0; i < 3; i++) numbers.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / 3));
        numbers.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
        numbers.RowStyles.Add(new RowStyle(SizeType.Absolute, 54));
        numbers.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        void Metric(int column, string caption, string value)
        {
            var label = Theme.Label(caption, 9, color: Theme.Muted);
            label.Dock = DockStyle.Fill;
            label.AutoSize = false;
            var number = Theme.Label(value, 21, true);
            number.Dock = DockStyle.Fill;
            number.AutoSize = false;
            number.TextAlign = ContentAlignment.MiddleLeft;
            numbers.Controls.Add(label, column, 0);
            numbers.Controls.Add(number, column, 1);
        }
        Metric(0, L("CÂU LÀM ĐÚNG", "CORRECT ANSWERS"), $"{correct} / {assessment.Total}");
        Metric(1, L("THỜI GIAN", "TIME"), Theme.Clock(elapsed));
        Metric(2, L("ĐIỂM ĐẠT · 70%", "PASSING SCORE · 70%"), assessment.Threshold.ToString());
        var message = Theme.Label(assessment.Pending > 0 ? L($"Điểm đã chấm: {score}/{assessment.Maximum}. Còn {assessment.Pending} câu cần đối chiếu; chưa cộng điểm cho phần chưa xác minh.", $"Graded score: {score}/{assessment.Maximum}. {assessment.Pending} questions need review and have not been scored.") : correct == assessment.Total && assessment.Total > 0 ? L("Bạn đã hoàn thành đúng tất cả yêu cầu.", "You completed all requirements correctly.") : L($"Còn {assessment.Total - correct} câu cần ôn lại. Chọn một câu bên dưới để xem chi tiết.", $"Review {assessment.Total - correct} questions. Select a question below for details."), 9.5F, color: Theme.Muted);
        message.Dock = DockStyle.Fill;
        message.AutoSize = false;
        numbers.Controls.Add(message, 0, 2);
        numbers.SetColumnSpan(message, 3);
        metrics.Controls.Add(numbers);
        summary.Controls.Add(scoreCard, 0, 0);
        summary.Controls.Add(metrics, 1, 0);
        var list = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true, HideSelection = false, BorderStyle = BorderStyle.None, ShowItemToolTips = true };
        list.Columns.Add(L("Câu", "Question"), 58);
        list.Columns.Add(L("Yêu cầu", "Requirement"), 290);
        list.Columns.Add(L("Kết quả", "Result"), 100);
        list.Columns.Add(L("Nhận xét", "Feedback"), 420);
        foreach (var result in results)
        {
            bool pending = ExamScoring.IsPending(result);
            string number = exam.IsMosMock ? $"P{result.ProjectNumber}.C{result.LocalIndex + 1}" : (result.Index + 1).ToString();
            var item = new ListViewItem(new[] { number, result.Task.TitleFor(englishQuestions), result.Passed ? L("✓ Đạt", "✓ Pass") : pending ? L("? Cần đối chiếu", "? Needs review") : L("✕ Chưa đạt", "✕ Fail"), string.Join(" · ", result.Messages) })
            {
                Tag = result, UseItemStyleForSubItems = false, ToolTipText = result.Task.Prompt
            };
            item.SubItems[2].ForeColor = result.Passed ? Theme.Pass : pending ? Theme.Muted : Theme.Fail;
            list.Items.Add(item);
        }
        void FitColumns()
        {
            list.Columns[0].Width = UiScale.Pixels(this, exam.IsMosMock ? 82 : 60);
            list.Columns[2].Width = UiScale.Pixels(this, 132);
            list.Columns[1].Width = RuntimeCompat.Clamp(list.ClientSize.Width / 3, UiScale.Pixels(this, 220), UiScale.Pixels(this, 420));
            list.Columns[3].Width = Math.Max(UiScale.Pixels(this, 180), list.ClientSize.Width - list.Columns[0].Width - list.Columns[1].Width - list.Columns[2].Width - 8);
        }
        list.Resize += (_, _) => FitColumns();
        var detail = new RichTextBox { Dock = DockStyle.Bottom, Height = 88, ReadOnly = true, BorderStyle = BorderStyle.None, BackColor = Theme.BrandLight, ForeColor = Theme.Ink, Font = new Font("Segoe UI", 9.5F), DetectUrls = false, ScrollBars = RichTextBoxScrollBars.Vertical, AccessibleName = L("Chi tiết kết quả câu hỏi", "Question result details") };
        list.SelectedIndexChanged += (_, _) =>
        {
            if (list.SelectedItems.Count == 0) return;
            var result = (TaskResult)list.SelectedItems[0].Tag;
            string number = exam.IsMosMock ? L($"Project {result.ProjectNumber} · Câu {result.LocalIndex + 1}", $"Project {result.ProjectNumber} · Question {result.LocalIndex + 1}") : L($"Câu {result.Index + 1}", $"Question {result.Index + 1}");
            detail.Text = $"{number}: {result.Task.PromptFor(englishQuestions)}\n\n" + (result.Passed ? L("Đạt đầy đủ yêu cầu của câu này.", "All requirements for this question were met.") : string.Join("\n", result.Messages));
            if (result.Task.Guidance.Length > 0) detail.Text += L("\n\nHƯỚNG DẪN\n", "\n\nGUIDANCE\n") + result.Task.Guidance;
        };
        var details = new CardPanel { Dock = DockStyle.Fill, Padding = new Padding(1), Margin = Padding.Empty };
        details.Controls.Add(list);
        details.Controls.Add(detail);
        var section = Theme.Label(L("CHI TIẾT TỪNG CÂU", "QUESTION DETAILS"), 9, true, Theme.Muted);
        section.Dock = DockStyle.Top;
        section.AutoSize = false;
        section.Height = 32;
        var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 56, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(0, 14, 0, 0) };
        var close = Theme.Button(L("Về danh sách bài thi", "Back to exams"), true);
        ReturnButton = close;
        close.Click += (_, _) => BackRequested?.Invoke(this, EventArgs.Empty);
        bottom.Controls.Add(close);
        root.Controls.Add(details);
        root.Controls.Add(bottom);
        root.Controls.Add(section);
        root.Controls.Add(summary);
        root.Controls.Add(heading);
        Controls.Add(root);
        Load += (_, _) => { FitPageHeight(); FitScoreText(); FitColumns(); if (list.Items.Count > 0) list.Items[0].Selected = true; };
        ResumeLayout(true);
    }
}

// Host used by standalone previews; submitted exams show ResultView in MainForm.
public class ResultForm : Form
{
    public ResultForm(Exam exam, string student, List<TaskResult> results, TimeSpan elapsed)
    {
        Theme.Configure(this, L("MOS Trainer – Kết quả bài làm", "MOS Trainer – Exam results"), new Size(1120, 760), new Size(900, 620));
        var view = new ResultView(exam, student, results, elapsed) { Dock = DockStyle.Fill };
        view.BackRequested += (_, _) => Close();
        Controls.Add(view);
        AcceptButton = CancelButton = view.ReturnButton;
        ResumeLayout(true);
    }
}
