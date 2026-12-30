using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;

namespace MosTrainer.UI;

public partial class MainForm
{
    private async void GradeSubmission(StudySubmission submission, bool englishQuestions = false)
    {
        if (_gradingSubmission) return;
        _gradingSubmission = true;
        var page = new UserControl { Dock = DockStyle.Fill, Padding = new Padding(28) };
        var status = Theme.Label(L("Đang chấm bài đã lưu…", "Grading the saved exam…"), 16, true);
        status.Dock = DockStyle.Top;
        var progress = new ProgressBar { Dock = DockStyle.Top, Height = 18, Maximum = Math.Max(1, submission.Exam.QuestionCount) };
        var note = Theme.Label(L("Bài làm đã được lưu. Kết quả sẽ hiện tại đây khi chấm xong.", "Your submission was saved. Results will appear when grading finishes."), 10, color: Theme.Muted);
        note.Dock = DockStyle.Top;
        var back = Theme.Button(L("Về danh sách bài thi", "Back to exams"));
        back.Dock = DockStyle.Bottom; back.Enabled = false;
        back.Click += (_, _) => ReturnToCatalog();
        page.Controls.Add(note); page.Controls.Add(progress); page.Controls.Add(status); page.Controls.Add(back);
        ShowPage(page, back, L("Đang chấm bài", "Grading"));
        Enabled = false; UseWaitCursor = true;
        string student = string.IsNullOrWhiteSpace(_name.Text) ? L("Học viên", "Student") : _name.Text.Trim();
        void OnUi(Action action)
        {
            if (IsDisposed || !IsHandleCreated) return;
            try { BeginInvoke((Action)(() => { if (!IsDisposed) action(); })); }
            catch (InvalidOperationException) { }
        }
        void Finish(List<TaskResult> results, Exception failure)
        {
            try
            {
                if (failure != null) throw failure;
                string historyError = "";
                try { ResultStore.Save(submission.Exam, student, submission.Exam.Category == ExamCollections.Practice, results, submission.Elapsed, _accounts?.Profile.HistoryPath(submission.Exam.ProgramKey) ?? _studyLaunchOptions.HistoryPath); }
                catch (Exception ex) { historyError = ex.Message; }
                ShowExamResult(submission.Exam, student, results, submission.Elapsed, englishQuestions);
                if (historyError.Length > 0) _breadcrumb.Text = L("Đã chấm bài; chưa lưu được lịch sử: ", "Graded, but could not save score history: ") + historyError;
            }
            catch (Exception ex)
            {
                status.Text = L("Chưa chấm được bài: ", "Could not grade the exam: ") + ex.Message;
                note.Text = L("Bài nộp vẫn được giữ tại: ", "Your submission is retained at: ") + submission.Folder;
                back.Enabled = true;
            }
            finally { Enabled = true; UseWaitCursor = false; _gradingSubmission = false; Activate(); }
        }

        try
        {
            var results = await SubmissionGradingService.GradeAsync(submission, (done, total) =>
                OnUi(() =>
                {
                    if (!progress.IsDisposed)
                    {
                        progress.Value = Math.Min(progress.Maximum, done);
                        status.Text = L($"Đang chấm câu {done}/{total}…", $"Grading question {done}/{total}…");
                    }
                }));
            // Modal windows can leave the continuation without a WinForms synchronization context.
            OnUi(() => Finish(results, null));
        }
        catch (Exception error) { OnUi(() => Finish(null, error)); }
    }
}
