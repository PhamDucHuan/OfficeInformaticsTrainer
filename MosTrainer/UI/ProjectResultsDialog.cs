using MosTrainer.Grading;
using MosTrainer.Models;

namespace MosTrainer.UI;

internal sealed class ProjectResultsDialog : Form
{
    public ProjectResultsDialog(Exam project, IReadOnlyList<QuestionCheckResult> checks, bool hasNext)
    {
        Theme.Configure(this, L("Kết quả project – ", "Project results – ") + project.NumberedTitle,
            new Size(740, 490), new Size(540, 370));
        StartPosition = FormStartPosition.CenterParent;
        Padding = new Padding(16);
        MinimizeBox = false;
        var list = ReviewUi.Questions(showRequirement: false);
        for (int i = 0; i < checks.Count; i++)
        {
            var check = checks[i];
            string verdict = check.Passed == true ? L("✓ Đúng", "✓ Correct")
                : check.Passed == false ? L("✕ Chưa đúng", "✕ Incorrect") : L("? Đối chiếu", "? Needs review");
            var row = new ListViewItem(new[] { L($"Câu {i + 1}", $"Question {i + 1}"), verdict, check.Message })
                { UseItemStyleForSubItems = false, ToolTipText = check.Message };
            row.SubItems[1].ForeColor = Theme.VerdictColor(check.Passed);
            list.Items.Add(row);
        }
        var detail = ReviewUi.Detail(L("Nhận xét đầy đủ", "Full feedback"));
        var table = ReviewUi.Table(list, detail, selected =>
            $"{selected.Text} · {selected.SubItems[1].Text}\n{selected.SubItems[2].Text}");
        var resume = Theme.Button(L("Tiếp tục", "Continue"), true);
        resume.DialogResult = DialogResult.Cancel;
        AcceptButton = CancelButton = resume;
        var buttons = ReviewUi.Footer(resume);
        if (hasNext)
        {
            var next = Theme.Button(L("Project tiếp", "Next project"));
            next.DialogResult = DialogResult.Yes;
            buttons.Controls.Add(next);
        }
        Controls.Add(table);
        Controls.Add(buttons);
        if (project.OfficeVersionKey == OfficeVersions.Office2016 && project.Tasks.Any(Grader.NeedsDocument))
        {
            var rows = checks.Select((check, i) => check.Result ??
                new TaskResult { Task = project.Tasks[i], Index = i, RequiresReview = true }).ToArray();
            var score = ExamScoring.Evaluate(project, rows);
            string summary = L($"{score.Score}/{score.Maximum} điểm    ·    Đúng {score.Correct}/{score.Total}    ·    Cần đối chiếu {score.Pending}",
                $"{score.Score}/{score.Maximum} points    ·    Correct {score.Correct}/{score.Total}    ·    Pending review {score.Pending}");
            var label = Theme.Label(summary, 11, true);
            label.Dock = DockStyle.Top;
            label.AutoSize = false;
            label.Height = 42;
            Controls.Add(label);
        }
        Load += (_, _) => ReviewUi.SelectFirst(list);
        ResumeLayout(true);
    }
}
