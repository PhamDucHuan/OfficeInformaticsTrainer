using MosTrainer.Grading;
using MosTrainer.Models;

namespace MosTrainer.UI;

public class ResultView : UserControl
{
    private readonly string _sectionTitle = L("CHI TIẾT TỪNG CÂU", "QUESTION DETAILS");
    private readonly Label _section = Theme.Label("", 9, true, Theme.Muted);
    internal void ShowSyncStatus(string message) =>
        _section.Text = _sectionTitle + "   ·   " + message;

    public event EventHandler BackRequested;
    public Button ReturnButton { get; private set; }

    public ResultView(Exam exam, string student, List<TaskResult> results, TimeSpan elapsed, bool englishQuestions = false)
    {
        var assessment = ExamScoring.Evaluate(exam, results);
        int score = assessment.Score;
        int correct = assessment.Correct;
        Color verdictColor = Theme.VerdictColor(assessment.Passed);
        Theme.ConfigureView(this);
        AutoScroll = true;
        var root = new Panel { Dock = DockStyle.Top, Height = 520, Padding = new Padding(20, 12, 20, 10) };
        void FitPageHeight() => root.Height = Math.Max(ClientSize.Height, UiScale.Pixels(this, 490));
        Resize += (_, _) => FitPageHeight();
        var heading = new Panel { Dock = DockStyle.Top, Height = 66 };
        var title = Theme.Label(L("Kết quả bài kiểm tra", "Exam results"), 22, true);
        title.AutoSize = false;
        title.Dock = DockStyle.Fill;
        title.TextAlign = ContentAlignment.MiddleLeft;
        var description = Theme.Label($"{student}  ·  {exam.ProgramDisplay}  ·  {exam.AppVersionDisplay}  ·  {exam.Title}", 9.5F, color: Theme.Muted);
        description.Dock = DockStyle.Bottom;
        description.AutoSize = false;
        description.Height = 23;
        description.AutoEllipsis = true;
        heading.Controls.Add(title);
        heading.Controls.Add(description);
        var summary = new TableLayoutPanel { Dock = DockStyle.Top, Height = 144, ColumnCount = 2, Margin = Padding.Empty };
        summary.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35));
        summary.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 65));
        var scoreCard = new CardPanel { Dock = DockStyle.Fill, Padding = new Padding(12, 10, 12, 10), Margin = new Padding(0, 0, 14, 10) };
        string verdict = L(assessment.Verdict, assessment.Passed == true ? "Pass" : assessment.Passed == false ? "Fail" : "Needs review");
        var badge = Theme.Label(verdict.ToUpperInvariant(), 10, true, verdictColor);
        badge.Dock = DockStyle.Top;
        badge.AutoSize = false;
        badge.Height = 26;
        var scoreText = Theme.Label($"{score} / {assessment.Maximum}", 27, true, verdictColor);
        scoreText.Dock = DockStyle.Fill;
        scoreText.AutoSize = false;
        void FitScoreText()
        {
            if (scoreText.ClientSize.Width < 100) return;
            Font fitted = null;
            for (float size = 27; size >= 12; size--)
            {
                fitted?.Dispose();
                fitted = Theme.TextFont(size, FontStyle.Bold);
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
        var metrics = new CardPanel { Dock = DockStyle.Fill, Padding = new Padding(12, 10, 12, 10), Margin = new Padding(0, 0, 0, 10) };
        var numbers = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 3 };
        for (int i = 0; i < 3; i++) numbers.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / 3));
        numbers.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
        numbers.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
        numbers.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        void Metric(int column, string caption, string value)
        {
            var label = Theme.Label(caption, 9, color: Theme.Muted);
            label.Dock = DockStyle.Fill;
            label.AutoSize = false;
            var number = Theme.Label(value, 16, true);
            number.Dock = DockStyle.Fill;
            number.AutoSize = false;
            number.TextAlign = ContentAlignment.MiddleLeft;
            numbers.Controls.Add(label, column, 0);
            numbers.Controls.Add(number, column, 1);
        }
        Metric(0, L("Câu đúng", "Correct"), $"{correct} / {assessment.Total}");
        Metric(1, L("Thời gian", "Time"), Theme.Clock(elapsed));
        Metric(2, L("Mức đạt (70%)", "Pass (70%)"), assessment.Threshold.ToString());
        var message = Theme.Label(assessment.Pending > 0 ? L($"Còn {assessment.Pending} câu cần đối chiếu, chưa được tính điểm.", $"Questions awaiting review and scoring: {assessment.Pending}.") : correct == assessment.Total && assessment.Total > 0 ? L("Bạn đã hoàn thành đúng tất cả yêu cầu.", "You completed all requirements correctly.") : L($"Còn {assessment.Total - correct} câu cần ôn lại. Chọn một câu bên dưới để xem chi tiết.", $"Review {assessment.Total - correct} questions. Select a question below for details."), 9.5F, color: Theme.Muted);
        message.Dock = DockStyle.Fill;
        message.AutoSize = false;
        numbers.Controls.Add(message, 0, 2);
        numbers.SetColumnSpan(message, 3);
        metrics.Controls.Add(numbers);
        summary.Controls.Add(scoreCard, 0, 0);
        summary.Controls.Add(metrics, 1, 0);
        var list = ReviewUi.Questions(showRequirement: true, includeProject: exam.IsMosMock);
        foreach (var result in results)
        {
            bool pending = ExamScoring.IsPending(result);
            string number = exam.IsMosMock ? $"P{result.ProjectNumber}.C{result.LocalIndex + 1}" : (result.Index + 1).ToString();
            var item = new ListViewItem(new[] { number, result.Task.TitleFor(englishQuestions), result.Passed ? L("✓ Đạt", "✓ Pass") : pending ? L("? Cần đối chiếu", "? Needs review") : L("✕ Chưa đạt", "✕ Fail"), string.Join(" · ", result.Messages) })
            {
                Tag = result, UseItemStyleForSubItems = false, ToolTipText = result.Task.PromptFor(englishQuestions)
            };
            item.SubItems[2].ForeColor = result.Passed ? Theme.Pass : pending ? Theme.Muted : Theme.Fail;
            list.Items.Add(item);
        }
        var detail = ReviewUi.Detail(L("Chi tiết kết quả câu hỏi", "Question result details"));
        var details = ReviewUi.Table(list, detail, selected =>
        {
            var result = (TaskResult)selected.Tag;
            string number = exam.IsMosMock ? L($"Project {result.ProjectNumber} · Câu {result.LocalIndex + 1}", $"Project {result.ProjectNumber} · Question {result.LocalIndex + 1}") : L($"Câu {result.Index + 1}", $"Question {result.Index + 1}");
            string text = $"{number}: {result.Task.PromptFor(englishQuestions)}\n\n" + (result.Passed ? L("Đạt đầy đủ yêu cầu của câu này.", "All requirements for this question were met.") : string.Join("\n", result.Messages));
            if (result.Task.Guidance.Length > 0) text += L("\n\nHƯỚNG DẪN\n", "\n\nGUIDANCE\n") + result.Task.Guidance;
            return text;
        });
        var section = _section;
        section.Text = _sectionTitle;
        section.AutoEllipsis = true;
        section.Dock = DockStyle.Top;
        section.AutoSize = false;
        section.Height = 26;
        ReturnButton = ReviewUi.Back((_, _) => BackRequested?.Invoke(this, EventArgs.Empty));
        var bottom = ReviewUi.Footer(ReturnButton);
        root.Controls.Add(details);
        root.Controls.Add(bottom);
        root.Controls.Add(section);
        root.Controls.Add(summary);
        root.Controls.Add(heading);
        Controls.Add(root);
        Load += (_, _) => { FitPageHeight(); FitScoreText(); ReviewUi.SelectFirst(list); };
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
