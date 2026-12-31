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
        bool training = _training.Checked;
        var page = new UserControl { Dock = DockStyle.Fill, Padding = new Padding(28) };
        var status = Theme.Label(L("Đang chấm bài đã lưu…", "Grading the saved exam…"), 16, true);
        status.Dock = DockStyle.Top;
        var progress = new ProgressBar { Dock = DockStyle.Top, Height = 18, Maximum = Math.Max(1, submission.Exam.QuestionCount) };
        var note = Theme.Label(L("Bài làm đã được lưu. Kết quả sẽ hiện tại đây khi chấm xong.", "Your submission was saved. Results will appear when grading finishes."), 10, color: Theme.Muted);
        note.Dock = DockStyle.Top;
        var failureDetails = new RichTextBox { Dock = DockStyle.Fill, ReadOnly = true, Visible = false, DetectUrls = false,
            AccessibleName = L("Lỗi chấm bài và thư mục bài nộp", "Grading error and submission folder") };
        page.Controls.Add(failureDetails);
        var back = ReviewUi.Back((_, _) => ReturnToCatalog());
        back.Dock = DockStyle.Bottom; back.Enabled = false;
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
                try { ResultStore.Save(submission.Exam, student, training, results, submission.Elapsed, _accounts?.Profile.HistoryPath(submission.Exam.ProgramKey) ?? _studyLaunchOptions.HistoryPath); }
                catch (Exception ex) { historyError = ex.Message; }
                ShowSubmittedResult(submission.Exam, student, results, submission.Elapsed, training, englishQuestions);
                while (submission.CanRetryCleanup)
                {
                    var choice = MessageBox.Show(this,
                        L("Đóng các tệp của bài tập còn mở rồi bấm Thử lại. Bấm Hủy để giữ tệp còn lại.", "Close open practice files and retry. Cancel to keep the remaining files.")
                        + "\n\n" + submission.CleanupWarning, L("Dọn thư mục làm bài", "Clean practice folder"),
                        MessageBoxButtons.RetryCancel, MessageBoxIcon.Warning);
                    if (choice != DialogResult.Retry) break;
                    submission.RetryCleanup();
                }
                if (!submission.CanRetryCleanup && submission.CleanupWarning.Length > 0)
                    MessageBox.Show(this, submission.CleanupWarning, L("Chưa dọn hết thư mục làm bài", "Some practice files were retained"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                if (historyError.Length > 0) _breadcrumb.Text = L("Đã chấm bài; chưa lưu được lịch sử: ", "Graded, but could not save score history: ") + historyError;
            }
            catch (Exception ex)
            {
                status.Text = L("Chưa chấm được bài", "Could not grade the exam");
                progress.Visible = note.Visible = false;
                failureDetails.Text = ex.Message + "\n\n" + L("Bài nộp vẫn được giữ tại\n", "Your submission is retained at\n") + submission.Folder;
                failureDetails.Visible = true;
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
