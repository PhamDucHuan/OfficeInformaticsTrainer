using System.Text.Json;
using System.Text.Encodings.Web;
using System.Text.Json.Nodes;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.Grading;

internal static class Program
{
    static List<Exam> Bank;
    static string Output;
    static readonly List<object> Results = new();
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Output = Path.GetFullPath(args[1]); Directory.CreateDirectory(Output);
        var errors = new List<string>(); Bank = ExamLoader.LoadAll(Path.Combine(args[0], "MosTrainer", "Exams"), errors);
        if (args.Contains("--read-checks"))
        {
            Run("Read-only grading", ReadOnlyChecks);
            File.WriteAllText(Path.Combine(Output, "read-only-tests.json"), JsonSerializer.Serialize(Results, new JsonSerializerOptions { WriteIndented = true, Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping }));
            return 0;
        }
        foreach (var pair in new[] { (1, 7, "Fee Chart"), (4, 3, "Informatics Exam"), (6, 8, "Living Online Chart") }) Run("Excel chart " + pair.Item1, () => Chart(pair.Item1, pair.Item2, pair.Item3));
        foreach (var pair in new[] { (2, 2, "Informatics Technology", "Basic Informatics"), (6, 5, "community", "connectivity"), (7, 6, "TinHocCanTho", "THCT") }) Run("Word replacement " + pair.Item1, () => Replacement(pair.Item1, pair.Item2, pair.Item3, pair.Item4));
        Run("Initial Word answers", InitialAnswers);
        File.WriteAllText(Path.Combine(Output, "edge-tests.json"), JsonSerializer.Serialize(Results, new JsonSerializerOptions { WriteIndented = true, Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping }));
        Console.WriteLine($"DONE {Results.Count} evidence rows; mismatches are reported, not repaired."); return 0;
    }
    static void Run(string name, Action action) { try { action(); } catch (Exception ex) { Results.Add(new { Name = name, InfrastructureError = ex.ToString() }); Console.WriteLine("ERROR " + name + ": " + ex.Message); } }
    static Exam Exam(string app, int n) => Bank.Single(e => e.Id == $"mos-2019-{app}-practice-{n:00}");
    sealed class Owned : IDisposable
    {
        readonly OfficeStudyApplicationLauncher launcher = new();
        public dynamic Doc;
        public Owned(Exam exam, string suffix)
        {
            var files = StudyWorkspace.Create(exam, outputRoot: Path.Combine(Output, "edge-work", suffix));
            launcher.Open(exam, files.Folder, files.Document); Doc = launcher.GetDocument(exam, files.Document);
        }
        public void Dispose() { launcher.CloseDocuments(); launcher.Dispose(); }
    }
    static dynamic Find(dynamic doc, string text)
    {
        dynamic r = doc.Content.Duplicate; r.Find.ClearFormatting(); r.Find.Text = text; r.Find.Wrap = 0;
        if (!Com.True(r.Find.Execute())) throw new InvalidOperationException("Missing source text: " + text);
        return r;
    }
    static void Chart(int project, int question, string name)
    {
        var exam = Exam("excel", project); using var owned = new Owned(exam, "chart-" + project); dynamic book = owned.Doc;
        dynamic chart = null;
        foreach (dynamic item in book.Charts) if (Com.Str((object)item.Name) == name) { chart = item; break; }
        if (chart == null)
            foreach (dynamic sheet in book.Worksheets)
            {
                if (Com.Int((object)sheet.ChartObjects().Count) == 0) continue;
                chart = sheet.ChartObjects(1).Chart.Location(1, name); break;
            }
        if (chart == null) throw new InvalidOperationException("No source chart.");
        if (project == 4)
        {
            chart.HasLegend = false;
            foreach (dynamic series in chart.SeriesCollection())
            {
                series.ApplyDataLabels(2);
                foreach (dynamic label in series.DataLabels()) { label.ShowValue = true; label.ShowSeriesName = false; label.ShowCategoryName = false; label.ShowPercentage = false; label.ShowLegendKey = false; }
            }
        }
        int embedded = 0; foreach (dynamic sheet in book.Worksheets) embedded += Com.Int((object)sheet.ChartObjects().Count);
        var result = Grader.CheckQuestion(question - 1, exam.Tasks[question - 1], (object)book);
        var check = JsonNode.Parse(exam.Tasks[question - 1].Checks[0].GetRawText()).AsObject();
        check["target"] = JsonSerializer.SerializeToNode(new { kind = "root", path = "Charts[" + name + "]" });
        var exact = new ExamTask { Checks = new() { JsonSerializer.SerializeToElement(check) } };
        var contrast = Grader.CheckQuestion(0, exact, (object)book);
        Results.Add(new { Kind = "grading", exam.Id, Question = question, Scenario = "Correct named chart sheet with unrelated embedded charts retained", ExpectedPassed = true, ActualPassed = result.Passed, result.Message, EmbeddedChartsRemaining = embedded, ActualChartSheet = Com.Str((object)chart.Name), ExactTargetControlPassed = contrast.Passed, ControlMessage = contrast.Message, Mismatch = result.Passed != true && contrast.Passed == true });
        Console.WriteLine($"CHART {project}: actual={result.Passed?.ToString() ?? "review"} exact-target={contrast.Passed} other-charts={embedded}");
    }
    static void Replacement(int project, int question, string oldText, string newText)
    {
        var exam = Exam("word", project); using var owned = new Owned(exam, "replacement-" + project); dynamic doc = owned.Doc;
        // A correct Replace All preserves every replacement's original location.
        dynamic found = Find(doc, oldText); int originalAt = Com.Int((object)found.Start);
        dynamic range = doc.Content.Duplicate; range.Find.ClearFormatting(); range.Find.Replacement.ClearFormatting();
        range.Find.Execute(FindText: oldText, MatchCase: false, MatchWholeWord: false, MatchWildcards: false, Forward: true, Wrap: 0, ReplaceWith: newText, Replace: 2);
        var correct = Grader.CheckQuestion(question - 1, exam.Tasks[question - 1], (object)doc);
        // Move every new token away from its sentence. This is not Replace All.
        range = doc.Content.Duplicate;
        range.Find.Execute(FindText: newText, MatchCase: false, MatchWholeWord: false, MatchWildcards: false, Forward: true, Wrap: 0, ReplaceWith: "", Replace: 2);
        doc.Content.InsertAfter("\r" + newText + "\r");
        bool inPlace = Com.Str((object)doc.Range(originalAt, Math.Min(originalAt + newText.Length, Com.Int((object)doc.Content.End) - 1)).Text).StartsWith(newText, StringComparison.OrdinalIgnoreCase);
        var incorrect = Grader.CheckQuestion(question - 1, exam.Tasks[question - 1], (object)doc);
        Results.Add(new { Kind = "grading", exam.Id, Question = question, Scenario = "Delete original text and append replacement at document end", CorrectReplaceAllPassed = correct.Passed, ReplacementStillAtOriginalLocation = inPlace, ExpectedPassed = false, ActualPassed = incorrect.Passed, incorrect.Message, Mismatch = correct.Passed == true && !inPlace && incorrect.Passed == true });
        Console.WriteLine($"REPLACE {project}: correct={correct.Passed} wrong-location={incorrect.Passed} in-place={inPlace}");
    }
    static void InitialAnswers()
    {
        var p4 = Exam("word", 4);
        using (var owned = new Owned(p4, "initial-4"))
        {
            dynamic doc = owned.Doc, heading = Find(doc, "MOS 2019"); int at = Com.Int((object)heading.Paragraphs[1].Range.Start);
            var sections = new List<object>(); bool confirmed = false;
            foreach (dynamic section in doc.Sections)
            {
                int start = Com.Int((object)section.Range.Start), type = Com.Int((object)section.PageSetup.SectionStart);
                sections.Add(new { Start = start, Type = type }); if (Math.Abs(start - at) <= 1 && type == 0 && start > 0) confirmed = true;
            }
            var result = Grader.CheckQuestion(4, p4.Tasks[4], (object)doc);
            Results.Add(new { Kind = "starter", p4.Id, Question = 5, AlreadyCorrect = result.Passed, IndependentlyConfirmed = confirmed, HeadingStart = at, Sections = sections });
        }
        var p5 = Exam("word", 5);
        using (var owned = new Owned(p5, "initial-5"))
        {
            dynamic doc = owned.Doc, anchor = Find(doc, "Informatics Technology");
            int start = Com.Int((object)anchor.Start); var values = new List<int>();
            foreach (dynamic p in doc.Range(start, doc.Content.End).Paragraphs) { if (string.IsNullOrWhiteSpace(Com.Str((object)p.Range.Text))) continue; values.Add(Com.Int((object)p.Range.ListFormat.ListValue)); if (values.Count == 6) break; }
            var result = Grader.CheckQuestion(1, p5.Tasks[1], (object)doc);
            Results.Add(new { Kind = "starter", p5.Id, Question = 2, AlreadyCorrect = result.Passed, IndependentlyConfirmed = values.SequenceEqual(Enumerable.Range(1, 6)), ListValues = values });
            dynamic heading = Find(doc, "Founder Information"); bool keep = Com.True((object)heading.ParagraphFormat.KeepWithNext);
            result = Grader.CheckQuestion(3, p5.Tasks[3], (object)doc); heading.ParagraphFormat.KeepWithNext = 0;
            var wrong = Grader.CheckQuestion(3, p5.Tasks[3], (object)doc);
            Results.Add(new { Kind = "starter", p5.Id, Question = 4, AlreadyCorrect = result.Passed, IndependentlyConfirmed = keep && wrong.Passed == false, KeepWithNext = keep, AfterRemovingFlag = wrong.Passed });
        }
    }
    static void ReadOnlyChecks()
    {
        foreach (int project in new[] { 3, 6 })
        {
            var exam = Exam("word", project); using var owned = new Owned(exam, "read-only-" + project); dynamic doc = owned.Doc;
            doc.Repaginate();
            for (int repetition = 0; repetition < 2; repetition++)
            for (int i = 0; i < exam.Tasks.Count; i++)
            {
                string beforePath = Com.Str((object)doc.FullName), beforeSaved = Com.Str((object)doc.Saved);
                int beforeEnd = Com.Int((object)doc.Content.End);
                var result = Grader.CheckQuestion(i, exam.Tasks[i], (object)doc);
                string afterPath = Com.Str((object)doc.FullName), afterSaved = Com.Str((object)doc.Saved); int afterEnd = Com.Int((object)doc.Content.End);
                Results.Add(new { exam.Id, Question = i + 1, Repetition = repetition + 1, BeforePath = beforePath, AfterPath = afterPath, BeforeSaved = beforeSaved, AfterSaved = afterSaved, BeforeEnd = beforeEnd, AfterEnd = afterEnd, Changed = beforePath != afterPath || beforeSaved != afterSaved || beforeEnd != afterEnd, result.Message });
            }
        }
        Console.WriteLine("DONE read-only grading probes");
    }
}
