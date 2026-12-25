using System.Diagnostics;
using System.Reflection;
using System.Security.Cryptography;
using System.Text.Json;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.UI;

internal static class Program
{
    static readonly List<object> Results = new();
    static string Output;
    static int Failures;

    [STAThread]
    static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        string root = Path.GetFullPath(args[0]);
        Output = Path.Combine(root, "artifacts", "project-reset", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Output);
        var errors = new List<string>();
        var bank = ExamLoader.LoadAll(Path.Combine(root, "MosTrainer", "Exams"), errors);
        Check("Bank loads", errors.Count == 0);
        try
        {
            if (args.Contains("--office")) NativeOffice(bank);
            else
            {
                SessionReset(bank);
                foreach (string app in new[] { "word", "excel", "powerpoint" })
                foreach (bool training in new[] { true, false })
                    StudyReset(bank.First(e => e.OfficeVersionKey == "2019" && e.App == app && e.Category == (training ? "practice" : "mock-1")), training);
                Scope(bank);
                GradedReset(bank.Single(e => e.Id == "word-01"));
                Motion(root);
            }
        }
        catch (Exception ex) { Check("Run completes", false); Console.WriteLine(ex); }
        File.WriteAllText(Path.Combine(Output, "results.json"), JsonSerializer.Serialize(new { observations = Results.Count, failures = Failures, results = Results }, new JsonSerializerOptions { WriteIndented = true }));
        Console.WriteLine($"DONE {Results.Count} checks, {Failures} failures. {Output}");
        return Failures == 0 ? 0 : 1;
    }

    static void Check(string name, bool pass) { Results.Add(new { name, pass }); if (!pass) Failures++; Console.WriteLine($"{(pass ? "OK" : "FAIL")} {name}"); }
    static IEnumerable<Control> All(Control parent) { foreach (Control c in parent.Controls) { yield return c; foreach (var child in All(c)) yield return child; } }
    static Button Button(Control parent, string name) => All(parent).OfType<Button>().Single(b => b.AccessibleName == name);
    static bool NoQuestions(Control form) => All(form).OfType<RichTextBox>().All(c => !c.Visible) && All(form).OfType<PictureBox>().All(c => !c.Visible);
    static byte[] Hash(string path) => SHA256.HashData(File.ReadAllBytes(path));
    static StudyLaunchOptions Options(RecordingLauncher launcher) => new() { LauncherFactory = () => launcher, WorkspaceRoot = Output };

    static void SessionReset(List<Exam> bank)
    {
        var first = bank.Single(e => e.Id == "mos-2019-word-practice-01");
        var other = bank.Single(e => e.Id == "mos-2019-word-practice-02");
        var launcher = new RecordingLauncher();
        using var session = new StudyPracticeSession(first, Options(launcher));
        session.Open(first); session.Open(other);
        var old = session.FilesFor(first); var otherFiles = session.FilesFor(other);
        byte[] source = Hash(first.TemplatePath);
        File.WriteAllText(old.Document, "STUDENT OLD WORK");
        session.ResetProject(first);
        var fresh = session.FilesFor(first);
        Check("Reset opens a different workspace with pristine source", fresh != old && Hash(fresh.Document).SequenceEqual(source));
        Check("Reset retains prior work and leaves source untouched", File.ReadAllText(old.Document) == "STUDENT OLD WORK" && Hash(first.TemplatePath).SequenceEqual(source));
        Check("Reset does not replace another project's work", session.FilesFor(other) == otherFiles);
        Check("Reset copies companions and uses the prepared exercise starter", Directory.EnumerateFiles(first.ResourcesPath, "*", SearchOption.AllDirectories).All(path => { string copy = Path.Combine(fresh.Folder, Path.GetRelativePath(first.ResourcesPath, path)); return File.Exists(copy) && Hash(copy).SequenceEqual(Hash(copy == fresh.Document ? first.TemplatePath : path)); }));
        launcher.FailNext = true;
        bool failed = false;
        try { session.ResetProject(first); } catch (IOException) { failed = true; }
        Check("Failed reset retains the previously active workspace", failed && session.FilesFor(first) == fresh);
        using var resumed = new StudyPracticeSession(first, new StudyLaunchOptions { LauncherFactory = () => launcher, WorkspaceRoot = Output, ResumeDocuments = new Dictionary<string, string> { [first.Id] = old.Document } });
        resumed.Open(first); resumed.ResetProject(first);
        Check("Reset bypasses resume mapping and opens a fresh source", resumed.FilesFor(first) != old && Hash(resumed.FilesFor(first).Document).SequenceEqual(source));
    }

    static void StudyReset(Exam exam, bool training)
    {
        string name = exam.App + (training ? "/practice" : "/mock");
        var launcher = new RecordingLauncher();
        using var form = new StudyProjectForm(new[] { exam }, exam, training, launchOptions: Options(launcher));
        launcher.BeforeOpen = () => Check(name + ": questions hidden throughout open/reset", NoQuestions(form));
        form.Show(); Application.DoEvents();
        var reset = Button(form, "Reset project");
        Check(name + $": reset is visible and fits its header ({reset.Bounds} in {reset.Parent.ClientRectangle})", reset.Visible && reset.Enabled && reset.Parent.ClientRectangle.Contains(reset.Bounds));
        string old = launcher.LastDocument;
        File.WriteAllText(old, "KEEP OLD WORK");
        Button(form, "Câu 2").PerformClick();
        var mark = All(form).OfType<Button>().Single(b => b.Text == "Đánh dấu hoàn thành");
        mark.PerformClick();
        Button(form, "Chấm câu này").PerformClick();
        Check(name + ": completed question and grading feedback exist before reset", Button(form, "Câu 2").Text.Contains("●") && All(form).OfType<Label>().Single(c => c.AccessibleName == "Kết quả kiểm tra câu").Visible);
        Check(name + ": Complete is available before reset", All(form).OfType<Button>().Single(b => b.AccessibleName == "Hoàn thành").Visible);
        launcher.FailNext = true; reset.PerformClick();
        Check(name + ": failed reset hides questions and preserves prior status", NoQuestions(form) && !reset.Enabled && mark.Text == "Bỏ dấu hoàn thành" && File.ReadAllText(old) == "KEEP OLD WORK");
        Button(form, "Thử mở tệp thực hành").PerformClick();
        Check(name + ": retry starts a fresh project at question one", launcher.LastDocument != old && All(form).OfType<RichTextBox>().Single().Visible && All(form).OfType<Label>().Any(c => c.Text.StartsWith("Câu 1/")));
        Check(name + ": reset clears marks, feedback and revealed hints", mark.Text == "Đánh dấu hoàn thành" && !Button(form, "Câu 2").Text.Contains("●") && !All(form).OfType<Label>().Single(c => c.AccessibleName == "Kết quả kiểm tra câu").Visible && !All(form).OfType<RichTextBox>().Single().Text.Contains("HƯỚNG DẪN"));
        var hint = All(form).OfType<Button>().Single(b => b.Text == "Xem hướng dẫn");
        Check(name + ": original training/testing hint rules remain", hint.Enabled == training && reset.Enabled && Button(form, "Chấm câu này").Enabled);
        Check(name + ": previous work remains available", File.ReadAllText(old) == "KEEP OLD WORK");
        int width = form.Width;
        foreach (int testWidth in new[] { 960, 1180 })
        {
            form.Width = testWidth; Application.DoEvents();
            Check(name + $": reset fits at width {testWidth}", FitsAncestors(reset));
        }
        form.Width = width; Application.DoEvents();
        using var bitmap = new Bitmap(form.Width, form.Height); form.DrawToBitmap(bitmap, new Rectangle(Point.Empty, form.Size)); bitmap.Save(Path.Combine(Output, exam.App + "-" + training + ".png"));
        form.Close();
    }

    static void Scope(List<Exam> bank)
    {
        var exam = bank.Single(e => e.Id == "mos-2019-word-practice-01");
        using (var preview = new StudyProjectForm(new[] { exam }, exam, true, previewOnly: true))
        { preview.Show(); Application.DoEvents(); Check("Sample preview has no reset action", !All(preview).Any(c => c.AccessibleName == "Reset project")); preview.Close(); }
        foreach (string program in new[] { ExamPrograms.Basic, ExamPrograms.Advanced })
        {
            var combined = bank.First(e => e.ProgramKey == program);
            var parts = combined.Sections.Select((s, i) => s.ToStudyExam(combined, i)).ToList();
            using var form = new StudyProjectForm(parts, parts[0], true, combined, Options(new RecordingLauncher()));
            form.Show(); Application.DoEvents();
            Check(program + ": MOS reset does not appear in CNTT", !All(form).Any(c => c.AccessibleName == "Reset project"));
            form.Close();
        }
    }

    static void GradedReset(Exam exam)
    {
        using var session = new FakeSession(exam.TemplatePath); session.Start();
        using var form = new ConfirmedTaskBar(exam, session); form.Show(); Application.DoEvents();
        All(form).OfType<Button>().Single(b => b.Text == "Câu 2").PerformClick();
        All(form).OfType<Button>().Single(b => b.Text == "Đánh dấu hoàn thành").PerformClick();
        typeof(TaskBarForm).GetField("_startedAt", BindingFlags.NonPublic | BindingFlags.Instance).SetValue(form, DateTime.Now.AddMinutes(-10));
        string old = session.WorkPath; Button(form, "Reset project").PerformClick();
        Check("Office 365 reset opens pristine new copy and resets time/question/status", session.WorkPath != old && Hash(session.WorkPath).SequenceEqual(Hash(exam.TemplatePath)) && All(form).OfType<Label>().Any(c => c.AccessibleDescription == "Thời gian làm bài" && c.Text == "00:00:00") && All(form).OfType<Label>().Any(c => c.Text.StartsWith("Câu 1")) && All(form).OfType<Button>().Any(b => b.Text == "Đánh dấu hoàn thành"));
        Check("Office 365 reset action fits its header", Button(form, "Reset project").Parent.ClientRectangle.Contains(Button(form, "Reset project").Bounds));
        form.Close();
    }

    static void Motion(string root)
    {
        using var form = new MainForm(Path.Combine(root, "MosTrainer", "Exams")); form.Show(); Application.DoEvents();
        var start = Button(form, "Làm bài"); Color semantic = start.BackColor;
        using var before = new Bitmap(start.Width, start.Height); start.DrawToBitmap(before, start.ClientRectangle);
        typeof(Control).GetMethod("OnMouseEnter", BindingFlags.NonPublic | BindingFlags.Instance).Invoke(start, new object[] { EventArgs.Empty });
        Pump(220);
        using var after = new Bitmap(start.Width, start.Height); start.DrawToBitmap(after, start.ClientRectangle);
        Check("Button hover animates without changing selected state or layout", start.BackColor == semantic && before.Size == after.Size && before.GetPixel(6, 6) != after.GetPixel(6, 6));
        var tiles = All(form).OfType<Button>().Where(b => b.GetType().Name == "ExamTile").ToList();
        for (int i = 0; i < 20; i++) tiles[i % tiles.Count].PerformClick();
        var last = tiles[19 % tiles.Count]; Pump(220);
        Check("Rapid card selection remains responsive and selects the latest exam", All(form).OfType<Label>().Any(c => c.Text == ((Exam)last.GetType().GetProperty("Exam").GetValue(last)).NumberedTitle) && start.Enabled);
        form.Close();
    }
    static void Pump(int milliseconds) { var clock = Stopwatch.StartNew(); while (clock.ElapsedMilliseconds < milliseconds) { Application.DoEvents(); Thread.Sleep(8); } }
    static bool FitsAncestors(Control control)
    {
        Rectangle bounds = control.Bounds;
        for (Control parent = control.Parent; parent != null; parent = parent.Parent)
        {
            if (!parent.ClientRectangle.Contains(bounds)) return false;
            bounds.Offset(parent.Left, parent.Top);
        }
        return true;
    }

    static void NativeOffice(List<Exam> bank)
    {
        using var launcher = new OfficeStudyApplicationLauncher();
        try
        {
            foreach (string id in new[] { "mos-2019-word-practice-01", "mos-2019-excel-practice-01", "mos-2019-powerpoint-practice-02" })
            {
                var exam = bank.Single(e => e.Id == id); var hash = Hash(exam.TemplatePath);
                using var session = new StudyPracticeSession(exam, new StudyLaunchOptions { LauncherFactory = () => launcher, WorkspaceRoot = Output });
                session.Open(exam); var old = session.FilesFor(exam); dynamic prior = launcher.GetDocument(exam, old.Document);
                var previousApp = launcher.OpenedDocuments.Single(d => d.Path == old.Document).Application;
                string marker = "RESET TEST UNSAVED";
                if (exam.App == "word") prior.Content.InsertAfter(marker);
                else if (exam.App == "excel") prior.Worksheets[1].Cells[100, 30].Value2 = marker;
                else prior.Slides[1].NotesPage.Shapes[2].TextFrame.TextRange.Text = marker;
                session.ResetProject(exam); var fresh = session.FilesFor(exam); dynamic current = launcher.GetDocument(exam, fresh.Document);
                bool oldIntact = exam.App == "word" ? Com.Str(prior.Content.Text).Contains(marker) : exam.App == "excel" ? Com.Str(prior.Worksheets[1].Cells[100, 30].Value2) == marker : Com.Str(prior.Slides[1].NotesPage.Shapes[2].TextFrame.TextRange.Text).Contains(marker);
                bool clean = exam.App == "word" ? !Com.Str(current.Content.Text).Contains(marker) : exam.App == "excel" ? Com.Str(current.Worksheets[1].Cells[100, 30].Value2) != marker : !Com.Str(current.Slides[1].NotesPage.Shapes[2].TextFrame.TextRange.Text).Contains(marker);
                Check(exam.App + ": native reset opens a clean document and retains prior unsaved work", fresh != old && clean && oldIntact && !Com.True(prior.Saved));
                Check(exam.App + ": previous Office application connection remains usable", Com.Int(exam.App == "word" ? ((dynamic)previousApp).Documents.Count : exam.App == "excel" ? ((dynamic)previousApp).Workbooks.Count : ((dynamic)previousApp).Presentations.Count) > 0);
                Check(exam.App + ": native reset preserves source and copies resources", Hash(exam.TemplatePath).SequenceEqual(hash) && File.Exists(fresh.Document));
                Cleanup(launcher);
            }
        }
        finally { Cleanup(launcher); }
    }
    static void Cleanup(OfficeStudyApplicationLauncher launcher)
    {
        foreach (var opened in launcher.OpenedDocuments)
        {
            if (!Path.GetFullPath(opened.Path).StartsWith(Path.GetFullPath(Output) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Cleanup outside test workspace refused.");
            try
            {
                dynamic doc = opened.Document, app = opened.Application;
                if (opened.App == "word") { doc.Close(0); if (Com.Int(app.Documents.Count) == 0) app.Quit(0); }
                else if (opened.App == "excel") { doc.Close(false); if (Com.Int(app.Workbooks.Count) == 0) app.Quit(); }
                else { doc.Saved = -1; doc.Close(); if (Com.Int(app.Presentations.Count) == 0) app.Quit(); }
            }
            catch (Exception ex) { Console.WriteLine("CLEANUP " + ex.Message); }
        }
    }
    sealed class RecordingLauncher : IStudyApplicationLauncher
    {
        public Action BeforeOpen; public bool FailNext; public string LastDocument;
        public void Open(Exam exam, string folder, string document) { BeforeOpen?.Invoke(); if (FailNext) { FailNext = false; throw new IOException("Test open failure"); } LastDocument = document; }
        public void Dispose() { }
    }
    sealed class FakeSession : OfficeSession
    {
        public FakeSession(string path) : base(path) { App = new object(); }
        protected override string ProgId => ""; protected override string AppName => "";
        protected override dynamic OpenDocument(string path) => new object(); protected override void CloseDocument() { } protected override void QuitApp() { }
        public override IntPtr GetWindowHandle() => IntPtr.Zero;
    }
    sealed class ConfirmedTaskBar : TaskBarForm
    {
        public ConfirmedTaskBar(Exam exam, OfficeSession session) : base(exam, session, true, "RESET TEST") { }
        protected override bool Confirm(string message) => true;
    }
}
