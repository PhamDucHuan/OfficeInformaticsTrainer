using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Encodings.Web;
using System.Text.Json;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;

internal static class Program
{
    static readonly JsonSerializerOptions Json = new() { WriteIndented = true, Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping };
    static readonly List<QuestionRow> Rows = new();
    static readonly List<object> Projects = new();
    static string Root, Output;
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Root = Path.GetFullPath(args[0]); Output = Path.GetFullPath(args[1]); Directory.CreateDirectory(Output);
        var errors = new List<string>();
        var bank = ExamLoader.LoadAll(Path.Combine(Root, "MosTrainer", "Exams"), errors).Where(e => e.ProgramKey == ExamPrograms.Mos && e.OfficeVersionKey == "2019").OrderBy(e => e.App).ThenBy(e => e.Category).ThenBy(e => e.ProjectNumber).ToList();
        foreach (var exam in bank)
        {
            for (int i = 0; i < exam.Tasks.Count; i++)
            {
                var task = exam.Tasks[i];
                var row = new QuestionRow { ExamId = exam.Id, App = exam.App, Category = exam.Category, Project = exam.ProjectNumber, Question = i + 1, Prompt = task.Prompt, Hint = task.Guidance, Source = task.SourceReference, GradingStatus = task.GradingStatus, HasTemplate = exam.HasTemplate, Template = exam.Template, Checks = task.Checks, ManualReasons = task.Checks.Where(c => c.GetProperty("type").GetString() == "manual.review").Select(c => c.GetProperty("reason").GetString()).ToList() };
                if (string.IsNullOrWhiteSpace(task.Prompt)) row.StaticIssues.Add("EMPTY_PROMPT");
                if (task.Checks.Count == 0) row.StaticIssues.Add("NO_CRITERIA");
                foreach (var check in task.Checks) if (!Grader.KnownChecks.Contains(check.GetProperty("type").GetString())) row.StaticIssues.Add("UNKNOWN_CRITERION");
                foreach (string image in task.Images) if (!File.Exists(Path.Combine(exam.Folder, image))) row.StaticIssues.Add("MISSING_QUESTION_IMAGE:" + image);
                if (!exam.HasTemplate) row.BlockedReason = "Thiếu file thực hành gốc; không xác nhận đúng/sai trên file trắng.";
                Rows.Add(row);
            }
        }
        Persist(errors);
        foreach (var exam in bank)
        {
            var rows = Rows.Where(r => r.ExamId == exam.Id).ToList();
            if (!exam.HasTemplate)
            {
                for (int i = 0; i < exam.Tasks.Count; i++)
                    if (!Grader.NeedsDocument(exam.Tasks[i])) { var r = Grader.CheckQuestion(i, exam.Tasks[i], null); rows[i].NeutralOnlyChecked = true; rows[i].Message = r.Message; }
                Persist(errors); continue;
            }
            var watch = Stopwatch.StartNew();
            string originalHash = Hash(exam.TemplatePath), version = "", build = "", failure = "";
            bool stable = false;
            using var launcher = new OfficeStudyApplicationLauncher();
            try
            {
                var files = StudyWorkspace.Create(exam, outputRoot: Path.Combine(Output, "work"));
                launcher.Open(exam, files.Folder, files.Document);
                dynamic doc = launcher.GetDocument(exam, files.Document);
                version = Com.Str((object)doc.Application.Version); try { build = Com.Str((object)doc.Application.Build); } catch { }
                string identity = Com.Str((object)doc.FullName), structure = Structure(exam.App, doc), saved = Com.Str((object)doc.Saved);
                for (int i = 0; i < exam.Tasks.Count; i++)
                {
                    var row = rows[i]; var timer = Stopwatch.StartNew();
                    try
                    {
                        var result = Retry(() => Grader.CheckQuestion(i, exam.Tasks[i], (object)doc));
                        row.NativeChecked = true; row.BaselinePassed = result.Passed; row.Message = result.Message;
                        row.AutomaticPassed = result.Result?.AutomaticPassed ?? 0; row.AutomaticallyChecked = result.Result?.AutomaticallyChecked ?? 0;
                        row.RequiresReview = result.Result?.RequiresReview ?? false;
                        row.ApiIssue = result.Message.Contains("Không kiểm tra được bằng Office:") || result.Message.Contains("Office chưa cung cấp thuộc tính") || result.Message.Contains("Chưa xác định được đối tượng đích:") || result.Message.Contains("Object doesn't support");
                    }
                    catch (Exception ex) { row.ExecutionException = ex.ToString(); }
                    row.ElapsedMs = timer.ElapsedMilliseconds;
                    Console.WriteLine($"QUESTION {exam.Id} Q{i+1} native={row.NativeChecked} baseline={row.BaselinePassed?.ToString() ?? "review"} api={row.ApiIssue}");
                    Persist(errors);
                }
                stable = identity == Com.Str((object)doc.FullName) && structure == Structure(exam.App, doc) && saved == Com.Str((object)doc.Saved);
            }
            catch (Exception ex) { failure = ex.ToString(); foreach (var row in rows.Where(r => !r.NativeChecked)) row.ExecutionException = failure; }
            finally { try { launcher.CloseDocuments(); } catch (Exception ex) { failure += "\nClose: " + ex; } }
            Projects.Add(new { exam.Id, exam.App, Version = version, Build = build, SourceUnchanged = originalHash == Hash(exam.TemplatePath), GradingPreservesDocument = stable, ElapsedMs = watch.ElapsedMilliseconds, Error = failure });
            Console.WriteLine($"PROJECT {exam.Id} unchanged={originalHash == Hash(exam.TemplatePath)} stable={stable} error={failure.Length > 0}");
            Persist(errors);
        }
        Console.WriteLine($"DONE {Rows.Count} questions; {Rows.Count(r => r.NativeChecked)} native; {Rows.Count(r => r.ApiIssue)} API issues; {Rows.Count(r => r.ExecutionException.Length > 0)} exceptions.");
        return 0;
    }
    static string Hash(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));
    static string Structure(string app, dynamic doc) => app == "word" ? Com.Str((object)doc.Content.End) : app == "excel" ? Com.Str((object)doc.Worksheets.Count) : Com.Str((object)doc.Slides.Count);
    static QuestionCheckResult Retry(Func<QuestionCheckResult> action)
    {
        for (int attempt = 0; ; attempt++) try { return action(); } catch (Exception ex) when (Com.IsBusy(ex) && attempt < 2) { Thread.Sleep(500); }
    }
    static void Persist(List<string> errors) => File.WriteAllText(Path.Combine(Output, "audit.json"), JsonSerializer.Serialize(new { GeneratedAt = DateTimeOffset.Now, BankErrors = errors, Total = Rows.Count, Native = Rows.Count(r => r.NativeChecked), Projects, Questions = Rows }, Json));
    sealed class QuestionRow
    {
        public string ExamId { get; init; }
        public string App { get; init; }
        public string Category { get; init; }
        public int Project { get; init; }
        public int Question { get; init; }
        public string Prompt { get; init; }
        public string Hint { get; init; }
        public string Source { get; init; }
        public string GradingStatus { get; init; }
        public bool HasTemplate { get; init; }
        public string Template { get; init; }
        public List<JsonElement> Checks { get; init; }
        public List<string> ManualReasons { get; init; }
        public List<string> StaticIssues { get; } = new();
        public string BlockedReason { get; set; } = "";
        public bool NeutralOnlyChecked { get; set; }
        public bool NativeChecked { get; set; }
        public bool? BaselinePassed { get; set; }
        public string Message { get; set; } = "";
        public int AutomaticPassed { get; set; }
        public int AutomaticallyChecked { get; set; }
        public bool RequiresReview { get; set; }
        public bool ApiIssue { get; set; }
        public string ExecutionException { get; set; } = "";
        public long ElapsedMs { get; set; }
    }
}
