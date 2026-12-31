using MosTrainer.Grading;
using MosTrainer.Models;

namespace MosTrainer.Office;

public interface ISubmissionDocumentReader : IDisposable
{
    object Open(Exam project, string path);
#if NETFRAMEWORK
    void PrepareQuestion(Exam project, ExamTask task, object document);
#else
    void PrepareQuestion(Exam project, ExamTask task, object document) { }
#endif
}

public sealed record SubmittedProject(Exam Project, string Path);

/// <summary>A fixed set of saved answers; no live practice document is used after submission.</summary>
public sealed class StudySubmission
{
    public Exam Exam { get; }
    public string Folder { get; }
    public TimeSpan Elapsed { get; }
    public IReadOnlyList<SubmittedProject> Projects { get; }
    internal IReadOnlyDictionary<ExamTask, TaskResult> LiveResults { get; init; } = new Dictionary<ExamTask, TaskResult>();
    internal Mos2016Workspace Workspace { get; init; }
    public string CleanupWarning { get; private set; } = "";
    internal bool CanRetryCleanup { get; private set; }

    internal void RetryCleanup()
    {
        if (!CanRetryCleanup) return;
        CleanupWarning = Workspace.Cleanup();
        CanRetryCleanup = CleanupWarning.Length > 0;
    }
    private readonly Func<ISubmissionDocumentReader> _readerFactory;
    public StudySubmission(Exam exam, string folder, TimeSpan elapsed, IReadOnlyList<SubmittedProject> projects, Func<ISubmissionDocumentReader> readerFactory)
    { Exam = exam; Folder = folder; Elapsed = elapsed; Projects = projects; _readerFactory = readerFactory; }

    public List<TaskResult> Grade(Action<int, int> progress = null)
    {
        CanRetryCleanup = false;
        var results = new List<TaskResult>();
        bool readFailed = false;
        int total = Projects.Sum(p => p.Project.Tasks.Count);
        foreach (var saved in Projects)
        {
            using var reader = _readerFactory();
            object document = null; string openError = "";
            bool attempted = saved.Path != null;
            if (attempted && saved.Project.Tasks.Any(Grader.NeedsDocument) && saved.Project.App != "windows")
                try { document = reader.Open(saved.Project, saved.Path); }
                catch (Exception ex) { readFailed = true; openError = ex.Message; }
            for (int local = 0; local < saved.Project.Tasks.Count; local++)
            {
                var task = saved.Project.Tasks[local]; TaskResult result;
                if (!attempted) result = Unchecked(results.Count, task, "Project chưa được mở làm bài.", false);
                else if (LiveResults.TryGetValue(task, out var liveResult))
                    result = liveResult ?? Unchecked(results.Count, task, "Chưa đọc được trạng thái Office lúc nộp bài. Cần đối chiếu.", true);
                else if (task.Checks.Count == 0) result = Unchecked(results.Count, task, "Câu này chưa có đủ tiêu chí để chấm; cần đối chiếu.", true);
                else if (openError.Length > 0 && Grader.NeedsDocument(task)) result = Unchecked(results.Count, task, "Chưa mở được bản bài nộp để chấm: " + openError, true);
                else
                {
                    try
                    {
                        reader.PrepareQuestion(saved.Project, task, document);
                        result = Grader.GradeTask(results.Count, task, document);
                    }
                    catch (Exception ex) { readFailed = true; result = Unchecked(results.Count, task, "Chưa chấm được câu này: " + ex.Message, true); }
                }
                result.ProjectId = saved.Project.Id; result.ProjectNumber = saved.Project.ProjectNumber; result.LocalIndex = local;
                results.Add(result); progress?.Invoke(results.Count, total);
            }
        }
        // Readers have released their Office handles. Never clean on save, cancellation or failed grading.
        if (Workspace != null && results.Count == total && total > 0)
        {
            if (readFailed)
                CleanupWarning = L("Giữ lại tệp vì không đọc được một phần bài nộp.", "Files retained because some answers could not be read.");
            else
            {
                CanRetryCleanup = true;
                RetryCleanup();
            }
        }
        return results;
    }
    private static TaskResult Unchecked(int index, ExamTask task, string message, bool pending)
    {
        var result = new TaskResult { Index = index, Task = task, Passed = false, RequiresReview = pending, HasAutomaticFailure = !pending };
        result.Messages.Add(message); return result;
    }
}

/// <summary>Reads an owned answer without showing another Office window or saving grading side effects.</summary>
public sealed class OfficeSubmissionReader : ISubmissionDocumentReader
{
    private object _application, _document;
    private string _app;
    public object Open(Exam project, string path)
    {
        _app = project.App;
        string progId = _app switch { "word" => "Word.Application", "excel" => "Excel.Application", "powerpoint" => "PowerPoint.Application", _ => throw new NotSupportedException("Không có ứng dụng chấm phần này.") };
        _application = Activator.CreateInstance(Type.GetTypeFromProgID(progId) ?? throw new InvalidOperationException("Chưa có Microsoft " + project.AppDisplay));
        dynamic app = _application;
        // Word needs an internal document window to expose drawing XML reliably.
        // Visible:false on Documents.Open can break image checks; hide the owned application instead.
        _document = _app switch
        {
            "word" => app.Documents.Open(path, false, true, false),
            "excel" => app.Workbooks.Open(path, 0, true),
            _ => app.Presentations.Open(path, -1, 0, 0)
        };
        if (_app == "word" && Com.Int((object)app.Documents.Count) == 1) app.Visible = false;
        return _document;
    }
    public void PrepareQuestion(Exam project, ExamTask task, object document)
    {
        // A saved workbook stores view settings per sheet. Only the grading copy is navigated.
        if (project.App != "excel" || document == null) return;
        foreach (var check in task.Checks)
        {
            var args = new CheckArgs(check);
            if (args.Type == "excel.view_rule" && args.Str("sheet") is string sheet) ((dynamic)document).Worksheets[sheet].Activate();
        }
    }
    public void Dispose()
    {
        dynamic doc = _document, app = _application;
        try { if (doc != null) { if (_app == "word") doc.Close(0); else if (_app == "excel") doc.Close(false); else { doc.Saved = -1; doc.Close(); } } } catch { }
        try
        {
            if (app != null)
            {
                int count = _app == "word" ? Com.Int((object)app.Documents.Count) : _app == "excel" ? Com.Int((object)app.Workbooks.Count) : Com.Int((object)app.Presentations.Count);
                if (count == 0) { if (_app == "word") app.Quit(0); else app.Quit(); }
            }
        }
        catch { }
        Com.Release(_document); Com.Release(_application); _document = _application = null;
    }
}
