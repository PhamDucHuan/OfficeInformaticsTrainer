using MosTrainer.Accounts;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.UI;
using System.Reflection;

// Launched by tools/test_scores.py with an isolated local server and database.
internal static class Program
{
    [STAThread]
    static void Main(string[] args)
    {
        Application.EnableVisualStyles();
        string config = args[0], endpoint = args[1];
        if (!new Uri(endpoint).IsLoopback) throw new InvalidOperationException("Local test server required");
        string password = Environment.GetEnvironmentVariable("MOS_FIXTURE_PASSWORD");
        var exam = new Exam { Id = "practice-01", Title = "Bài ôn 1 – Định dạng văn bản", App = "word",
            OfficeVersion = "2016", Tasks = Enumerable.Range(0, 8).Select(i => new ExamTask { Title = $"Câu {i+1}" }).ToList() };
        var results = exam.Tasks.Select((t, i) => new TaskResult { Task = t, Index = i, Passed = i < 5, RequiresReview = i == 5 }).ToList();
        void PointTo(string path) => File.WriteAllText(Path.Combine(config, AccountClient.EndpointFileName), endpoint + path);
        PointTo("/offline.php");
        using (var offline = new AccountClient(config))
        {
            offline.Login("word.user", password).GetAwaiter().GetResult();
            if (offline.SubmitScoreAsync(exam, results, TimeSpan.FromSeconds(929), true).GetAwaiter().GetResult() != ScoreSyncState.Queued)
                throw new Exception("Expected offline queue");
            offline.Logout().GetAwaiter().GetResult();
        }
        PointTo("/api.php");
        using var client = new AccountClient(config);
        client.Login("word.user", password).GetAwaiter().GetResult();
        client.RetryScoresAsync().GetAwaiter().GetResult();
        client.RetryScoresAsync().GetAwaiter().GetResult();
        // Submit one synthetic result per catalog entry through the actual desktop serializer.
        using (var all = new AccountClient(config))
        {
            all.Login("all.user", password).GetAwaiter().GetResult();
            var errors = new List<string>();
            var bank = MosMockExams.ForCatalog(ExamLoader.LoadAll(args[2], errors));
            if (errors.Count > 0 || bank.Count == 0) throw new Exception("Could not load exam catalog");
            var expected = new List<object>();
            foreach (var paper in bank)
            {
                if (paper.QuestionCount == 0) continue;
                var grades = Enumerable.Range(0, paper.QuestionCount)
                    .Select(i => new TaskResult { Passed = i % 4 != 0, RequiresReview = i == 0 }).ToList();
                var grade = ExamScoring.Evaluate(paper, grades);
                if (all.SubmitScoreAsync(paper, grades, TimeSpan.FromMinutes(7), true).GetAwaiter().GetResult() != ScoreSyncState.Sent)
                    throw new Exception("Could not send " + paper.Id);
                expected.Add(new { paper.Id, grade.Score, grade.Maximum, grade.Passed });
            }
            File.WriteAllText(Path.Combine(config, "expected.json"), System.Text.Json.JsonSerializer.Serialize(expected));
        }
        using var form = new MainForm(args[2], initialOfficeVersion: "2016", accounts: client, studyLaunchOptions: client.Profile.StudyOptions())
            { Opacity = 0, ShowInTaskbar = false };
        form.Show();
        Application.DoEvents();
        var elapsed = TimeSpan.FromMinutes(21);
        form.ShowExamResult(exam, "Demo", results, elapsed);
        results[5].Passed = true;
        results[5].RequiresReview = false;
        typeof(MainForm).GetMethod("ShowSubmittedResult", BindingFlags.NonPublic | BindingFlags.Instance)
            .Invoke(form, new object[] { exam, "Demo", results, elapsed, false, false });
        var timer = System.Diagnostics.Stopwatch.StartNew();
        while (timer.ElapsedMilliseconds < 6000)
        {
            Application.DoEvents();
            if (All(form).Any(c => c.Visible && (c.Text.Contains("Đã gửi điểm") || c.Text.Contains("Score sent"))))
            {
                Console.WriteLine("Desktop queue, retry, preview and submission OK");
                return;
            }
            Thread.Sleep(15);
        }
        throw new TimeoutException("No receipt displayed");
    }
    static IEnumerable<Control> All(Control root)
    {
        foreach (Control control in root.Controls)
        {
            yield return control;
            foreach (var nested in All(control)) yield return nested;
        }
    }
}
