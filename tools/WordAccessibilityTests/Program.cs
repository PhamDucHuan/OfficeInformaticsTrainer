using System.Security.Cryptography;
using System.Text.Json;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.UI;

internal static class Program
{
    static readonly List<object> Results = new();
    static int Failures;
    static Exam Exam;
    static string Output;
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2); Application.EnableVisualStyles();
        string root = Path.GetFullPath(args[0]); Output = Path.Combine(root, "artifacts", "word-accessibility"); Directory.CreateDirectory(Output);
        var errors = new List<string>(); Exam = ExamLoader.LoadAll(Path.Combine(root, "MosTrainer", "Exams"), errors).Single(e => e.Id == "mos-2019-word-practice-03");
        Check("Question has complete automatic criteria", errors.Count == 0 && Exam.Tasks[0].GradingStatus == "automatic");
        byte[] source = SHA256.HashData(File.ReadAllBytes(Exam.TemplatePath));
        string path = Path.Combine(Output, "Word - Project 03.docx"); File.Copy(Exam.TemplatePath, path, true);
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        if (Com.Int(app.Documents.Count) != 0) throw new InvalidOperationException("Separate empty Word instance required; existing work left untouched.");
        app.DisplayAlerts = 0; dynamic doc = null;
        try
        {
            doc = app.Documents.Open(path, false, false, false);
            Check("Starter matches screenshot: five tables with no header flags", Com.Int(doc.Tables.Count) == 5 && Tables((object)doc).All(t => !Com.True(((dynamic)t).ApplyStyleHeadingRows) && !Com.True(((dynamic)t).Rows[1].HeadingFormat)));
            Grade("Unmodified starter reports all five missing headers", false, (object)doc, "5/5");
            doc.Tables[1].Rows[1].HeadingFormat = -1;
            Grade("Fixing only the displayed first table leaves four issues", false, (object)doc, "4/5");
            foreach (dynamic table in Tables((object)doc)) table.Rows[1].HeadingFormat = -1;
            Grade("All five first-row header fixes pass while unsaved", true, (object)doc);
            Clear((object)doc);
            // Imported custom style "a" has no name. Word rejects setting its
            // style-option flags; use built-in Table Grid for style-only tests.
            foreach (dynamic table in Tables((object)doc)) { table.Style = -155; table.ApplyStyleHeadingRows = 0; table.ApplyStyleFirstColumn = -1; table.Title = "Header"; table.Rows[1].Range.Font.Bold = -1; }
            Grade("First Column, Alt Text and bold text cannot replace first-row headers", false, (object)doc);
            Clear((object)doc);
            foreach (dynamic table in Tables((object)doc)) table.ApplyStyleHeadingRows = -1;
            Grade("Header Row flags on valid Word table styles are accepted", true, (object)doc);
            Clear((object)doc);
            foreach (dynamic table in Tables((object)doc)) table.Rows[1].HeadingFormat = -1;
            Grade("Word 2019 first-row Repeat Header Rows is accepted", true, (object)doc);
            Clear((object)doc);
            for (int index = 1; index <= 5; index++)
                if (index <= 3) doc.Tables[index].ApplyStyleHeadingRows = -1;
                else doc.Tables[index].Rows[1].HeadingFormat = -1;
            Grade("Mixed supported header methods pass for all tables", true, (object)doc);
            doc.Tables[5].Rows[1].HeadingFormat = 0;
            Grade("Feedback identifies the remaining fifth table", false, (object)doc, "bảng 5");
            doc.Tables[5].ApplyStyleHeadingRows = -1;
            Grade("Completing the final missing table passes", true, (object)doc);
            var repeatTask = new ExamTask { Checks = new() { JsonSerializer.SerializeToElement(new { type = "word.table_rule", mosRequirement = true, target = new { kind = "word.table" }, all = true, repeat_header = true }) } };
            Check("Existing repeat-header criteria remain stricter than Header Row", Grader.CheckQuestion(0, repeatTask, (object)doc).Passed == false);
            doc.Save(); doc.Close(0); Com.Release((object)doc);
            doc = app.Documents.Open(path, false, false, false);
            Grade("Saved and reopened header fixes still pass", true, (object)doc);
            Ui((object)doc);
            doc.Tables[5].Delete();
            Grade("Deleting an unresolved table cannot bypass grading", false, (object)doc, "5 bảng");
        }
        finally
        {
            if (doc != null) { doc.Close(0); Com.Release((object)doc); }
            app.Quit(0); Com.Release((object)app);
        }
        Check("Original project file is unchanged", source.SequenceEqual(SHA256.HashData(File.ReadAllBytes(Exam.TemplatePath))));
        File.WriteAllText(Path.Combine(Output, "results.json"), JsonSerializer.Serialize(new { checks = Results.Count, failures = Failures, results = Results }, new JsonSerializerOptions { WriteIndented = true }));
        Console.WriteLine($"DONE {Results.Count} checks, {Failures} failures."); return Failures == 0 ? 0 : 1;
    }
    static IEnumerable<object> Tables(object doc) { dynamic document = doc; for (int i = 1; i <= Com.Int(document.Tables.Count); i++) yield return document.Tables[i]; }
    static void Clear(object doc) { foreach (dynamic table in Tables(doc)) { if (Com.True(table.ApplyStyleHeadingRows)) table.ApplyStyleHeadingRows = 0; if (Com.True(table.ApplyStyleFirstColumn)) table.ApplyStyleFirstColumn = 0; table.Rows[1].HeadingFormat = 0; } }
    static void Check(string name, bool pass) { Results.Add(new { name, pass }); if (!pass) Failures++; Console.WriteLine((pass ? "OK " : "FAIL ") + name); }
    static void Grade(string name, bool expected, object doc, string contains = null)
    {
        var r = Grader.CheckQuestion(0, Exam.Tasks[0], doc); bool pass = r.Passed == expected && (contains == null || r.Message.Contains(contains));
        Results.Add(new { name, pass, expected, actual = r.Passed, r.Message }); if (!pass) Failures++;
        Console.WriteLine((pass ? "OK " : "FAIL ") + name + ": " + r.Message);
    }
    static IEnumerable<Control> Controls(Control root) { foreach (Control c in root.Controls) { yield return c; foreach (var child in Controls(c)) yield return child; } }
    static void Ui(object doc)
    {
        string path = Com.Str((object)((dynamic)doc).FullName);
        using var form = new StudyProjectForm(new[] { Exam }, Exam, true, launchOptions: new StudyLaunchOptions { LauncherFactory = () => new Launcher(doc), ResumeDocuments = new Dictionary<string, string> { [Exam.Id] = path } });
        form.Show(); Application.DoEvents();
        var check = Controls(form).OfType<Button>().Single(b => b.AccessibleName == "Chấm câu này");
        var content = Controls(form).OfType<RichTextBox>().Single(); var feedback = Controls(form).OfType<Label>().Single(c => c.AccessibleName == "Kết quả kiểm tra câu");
        Check("Practice question names Missing table header and first recommended action", content.Text.Contains("Missing table header") && content.Text.Contains("Use first row as header"));
        Controls(form).OfType<Button>().Single(b => b.Text == "Xem hướng dẫn").PerformClick();
        Check("Displayed hint provides the fix instead of claiming the file is missing", content.Text.Contains("5 bảng") && !content.Text.Contains("chưa được đính kèm"));
        check.PerformClick(); Application.DoEvents(); Check("Practice Check button accepts the corrected tables", feedback.Visible && feedback.Text.Contains("Câu này đã làm đúng"));
        ((dynamic)doc).Tables[5].ApplyStyleHeadingRows = 0;
        check.PerformClick(); Application.DoEvents(); Check("Practice Check button lists the exact remaining table", feedback.Visible && feedback.Text.Contains("1/5") && feedback.Text.Contains("bảng 5"));
        ((dynamic)doc).Tables[5].ApplyStyleHeadingRows = -1;
        check.PerformClick(); Application.DoEvents();
        using var bitmap = new Bitmap(form.Width, form.Height); form.DrawToBitmap(bitmap, new Rectangle(Point.Empty, form.Size)); bitmap.Save(Path.Combine(Output, "practice-question-1.png"));
        form.Close();
    }
    sealed class Launcher(object document) : IStudyApplicationLauncher
    {
        public void Open(Exam part, string folder, string path) { if (path != Com.Str((object)((dynamic)document).FullName)) throw new InvalidOperationException("Unexpected fixture path."); }
        public object GetDocument(Exam part, string path) => document;
        public void Dispose() { }
    }
}
