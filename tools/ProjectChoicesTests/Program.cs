using System.Text.Json;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.UI;

internal static class Program
{
    static string Root, Output;
    static List<Exam> Bank;
    static readonly List<object> Results = new();
    static int Failures;
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2); Application.EnableVisualStyles();
        Root = Path.GetFullPath(args[0]); Output = Path.Combine(Root, "artifacts", "project-choices", Guid.NewGuid().ToString("N")); Directory.CreateDirectory(Output);
        var errors = new List<string>(); Bank = ExamLoader.LoadAll(Path.Combine(Root, "MosTrainer", "Exams"), errors); Check("Bank loads", errors.Count == 0);
        try { if (args.Contains("--office")) Native(); else { Core(); Header(); Menu(); } }
        catch (Exception ex) { Check("Run completes", false); Console.WriteLine(ex); }
        File.WriteAllText(Path.Combine(Output, "results.json"), JsonSerializer.Serialize(new { checks = Results.Count, failures = Failures, results = Results }, new JsonSerializerOptions { WriteIndented = true }));
        Console.WriteLine($"DONE {Results.Count} checks, {Failures} failures. {Output}"); return Failures == 0 ? 0 : 1;
    }
    static Exam Word => Bank.Single(e => e.Id == "mos-2019-word-practice-03");
    static void Check(string name, bool pass) { Results.Add(new { name, pass }); if (!pass) Failures++; Console.WriteLine((pass ? "OK " : "FAIL ") + name); }
    static IEnumerable<Control> All(Control parent) { foreach (Control c in parent.Controls) { yield return c; foreach (var child in All(c)) yield return child; } }
    static Button Button(Control form, string name) => All(form).OfType<Button>().Single(b => b.AccessibleName == name);
    static StudyLaunchOptions Options(string name, Func<IStudyApplicationLauncher> factory) => new() { LauncherFactory = factory, WorkspaceRoot = Path.Combine(Output, name, "work"), CheckpointRoot = Path.Combine(Output, name, "saved") };
    static void Core()
    {
        var options = Options("core", () => new Fake()); Check("No resume option before any saved project", !StudyPracticeSession.HasSavedProject(Word, options));
        using (var initial = new StudyPracticeSession(Word, options)) { initial.Open(Word); initial.SaveProject(); }
        string saved = options.ResumeDocuments[Word.Id]; byte[] old = File.ReadAllBytes(saved);
        Check("A saved project becomes available", StudyPracticeSession.HasSavedProject(Word, options));
        using (var resume = new StudyPracticeSession(Word, options)) Check("Resume selects the saved file", resume.FilesFor(Word).Document == saved);
        using (var fresh = new StudyPracticeSession(Word, options, startFresh: true))
        {
            var files = fresh.FilesFor(Word); Check("New project bypasses both checkpoint and explicit resume path", files.Document != saved && File.ReadAllBytes(files.Document).SequenceEqual(File.ReadAllBytes(Word.TemplatePath)));
        }
        Check("Starting fresh leaves the old saved answer intact", File.ReadAllBytes(saved).SequenceEqual(old));
        var combined = Bank.First(e => e.ProgramKey == ExamPrograms.Basic); var parts = combined.Sections.Select((s, i) => s.ToStudyExam(combined, i)).ToList();
        var launcher = new Fake { RenameWord = true }; var combinedOptions = Options("combined", () => launcher);
        using (var initial = new StudyPracticeSession(combined, combinedOptions)) { foreach (var part in parts) initial.Open(part); initial.SaveProject(); }
        var word = parts.Single(p => p.App == "word"); string wordPath = combinedOptions.ResumeDocuments[word.Id];
        Check("CNTT checkpoint keeps the student's renamed Word file", Path.GetFileName(wordPath) == "Answer.docx");
        using (var resume = new StudyPracticeSession(combined, combinedOptions)) Check("CNTT resume uses the exact saved filename", resume.FilesFor(word).Document == wordPath);
        using (var fresh = new StudyPracticeSession(combined, combinedOptions, startFresh: true)) Check("CNTT new project creates another shared workspace", parts.All(p => fresh.FilesFor(p).Folder != Path.GetDirectoryName(wordPath)) && fresh.FilesFor(word).Document != wordPath);
    }
    static bool Fits(Control control)
    {
        var bounds = control.Bounds;
        for (Control parent = control.Parent; parent != null; parent = parent.Parent) { if (!parent.ClientRectangle.Contains(bounds)) return false; bounds.Offset(parent.Left, parent.Top); }
        return true;
    }
    static void Header()
    {
        foreach (string program in new[] { ExamPrograms.Mos, ExamPrograms.Basic, ExamPrograms.Advanced })
        {
            var exam = program == ExamPrograms.Mos ? Word : Bank.First(e => e.ProgramKey == program);
            var projects = exam.IsCombined ? exam.Sections.Select((s, i) => s.ToStudyExam(exam, i)).ToList() : new List<Exam> { exam };
            var launcher = new Fake(); StudyProjectForm form = null;
            launcher.BeforeOpen = () => Check(program + ": header grading stays hidden before the file opens", !Button(form, "Chấm câu này").Visible && !Button(form, "Chấm câu này").Enabled);
            using (form = new StudyProjectForm(projects, projects[0], true, exam.IsCombined ? exam : null, Options("header-" + program, () => launcher)))
            {
                form.Show(); Application.DoEvents();
                var grade = Button(form, "Chấm câu này"); var save = Button(form, "Lưu project");
                Check(program + ": exactly one grading button directly follows Save project", All(form).OfType<Button>().Count(b => b.AccessibleName == "Chấm câu này") == 1 && grade.Parent == save.Parent && grade.Left >= save.Right && grade.Top == save.Top);
                foreach (int width in new[] { 960, 1180, 1600 }) { form.Width = width; Application.DoEvents(); Check(program + $": header actions fit at width {width}", Fits(grade) && Fits(save)); }
                using var image = new Bitmap(form.Width, form.Height); form.DrawToBitmap(image, new Rectangle(Point.Empty, form.Size)); image.Save(Path.Combine(Output, program + "-header.png")); form.Close();
            }
        }
    }
    static void RunDialog(Button action, Action<StudyProjectForm> inspect)
    {
        int ticks = 0; using var timer = new System.Windows.Forms.Timer { Interval = 50 };
        Exception failure = null;
        timer.Tick += (_, _) =>
        {
            var form = Application.OpenForms.OfType<StudyProjectForm>().FirstOrDefault(f => f.Visible);
            if (++ticks > 100)
            {
                timer.Stop(); failure = new TimeoutException("Project did not finish opening."); form?.Close(); return;
            }
            if (form == null) return;
            if (!Button(form, "Lưu project").Enabled) return;
            timer.Stop(); try { inspect(form); } catch (Exception ex) { failure = ex; form.Close(); }
        };
        timer.Start(); action.PerformClick(); timer.Stop(); if (failure != null) throw failure;
    }
    static void Menu()
    {
        var launchers = new List<Fake>(); var options = Options("menu", () => { var fake = new Fake(); launchers.Add(fake); return fake; });
        using var main = new MainForm(Path.Combine(Root, "MosTrainer", "Exams"), initialOfficeVersion: "2019", studyLaunchOptions: options); main.Show(); Application.DoEvents();
        All(main).OfType<Button>().Single(b => b.GetType().Name == "ExamTile" && ((Exam)b.GetType().GetProperty("Exam").GetValue(b)).Id == Word.Id).PerformClick();
        Check("Unsaved project keeps the original sample/start choices", Button(main, "Mở bài mẫu").Visible && Button(main, "Làm bài").Visible && !All(main).Any(c => c.AccessibleName == "Mở lại bài cũ" && c.Visible));
        RunDialog(Button(main, "Làm bài"), form => Button(form, "Lưu project").PerformClick());
        string saved = options.ResumeDocuments[Word.Id]; byte[] bytes = File.ReadAllBytes(saved);
        Check("Saving returns to visible old/new choices on the selected project", main.Visible && Button(main, "Mở lại bài cũ").Visible && Button(main, "Làm bài mới").Visible);
        Check("Enter defaults to reopening old work", main.AcceptButton == Button(main, "Mở lại bài cũ"));
        foreach (var size in new[] { new Size(960, 620), new Size(1180, 760) })
        {
            main.MinimumSize = Size.Empty; main.Size = size; Application.DoEvents();
            foreach (string name in new[] { "Mở bài mẫu", "Mở lại bài cũ", "Làm bài mới" })
            {
                var button = Button(main, name); Check(name + $": visible and label fits at {size.Width}", button.Visible && Fits(button) && TextRenderer.MeasureText(button.Text, button.Font).Width + button.Padding.Horizontal <= button.Width);
            }
        }
        RunDialog(Button(main, "Mở lại bài cũ"), form => { Check("Old-work button opens the saved file", launchers[^1].LastDocument == saved); form.Close(); });
        RunDialog(Button(main, "Làm bài mới"), form => { Check("New-work button opens an untouched starter", launchers[^1].LastDocument != saved && File.ReadAllBytes(launchers[^1].LastDocument).SequenceEqual(File.ReadAllBytes(Word.TemplatePath))); form.Close(); });
        Check("Trying a new project does not overwrite old work", File.ReadAllBytes(saved).SequenceEqual(bytes));
        using var image = new Bitmap(main.Width, main.Height); main.DrawToBitmap(image, new Rectangle(Point.Empty, main.Size)); image.Save(Path.Combine(Output, "saved-project-choices.png")); main.Close();
    }
    static void Native()
    {
        using var launcher = new OfficeStudyApplicationLauncher();
        var options = Options("native", () => launcher);
        using (var initial = new StudyPracticeSession(Word, options))
        {
            initial.Open(Word); dynamic doc = launcher.GetDocument(Word, initial.FilesFor(Word).Document);
            foreach (dynamic table in doc.Tables) table.Rows[1].HeadingFormat = -1;
            initial.SaveProject();
        }
        string saved = options.ResumeDocuments[Word.Id]; byte[] before = File.ReadAllBytes(saved);
        using (var resumeLauncher = new OfficeStudyApplicationLauncher())
        using (var resumed = new StudyPracticeSession(Word, Options("native", () => resumeLauncher)))
        {
            resumed.Open(Word); Check("Native Word old work retains completed Accessibility fixes", resumed.FilesFor(Word).Document == saved && resumed.CheckQuestion(Word, 0).Passed == true); resumeLauncher.CloseDocuments();
        }
        using (var freshLauncher = new OfficeStudyApplicationLauncher())
        using (var fresh = new StudyPracticeSession(Word, Options("native", () => freshLauncher), startFresh: true))
        {
            fresh.Open(Word); Check("Native Word new work starts with unfixed source tables", fresh.FilesFor(Word).Document != saved && fresh.CheckQuestion(Word, 0).Passed == false); freshLauncher.CloseDocuments();
        }
        Check("Native new-work flow preserves the old saved file", File.ReadAllBytes(saved).SequenceEqual(before));
    }
    sealed class Fake : IStudyApplicationLauncher
    {
        public Action BeforeOpen; public string LastDocument; public bool RenameWord;
        public Dictionary<string, string> Opened = new();
        public IReadOnlyList<string> OpenDocumentPaths => Opened.Keys.ToList();
        public string DocumentFileName(string path) => RenameWord && path.EndsWith(".docx") ? "Answer.docx" : Path.GetFileName(path);
        public void Open(Exam exam, string folder, string document) { BeforeOpen?.Invoke(); LastDocument = document; if (document.Length > 0) { if (!File.Exists(document)) File.WriteAllText(document, "BLANK"); Opened[document] = "SAVED USER ANSWER"; } }
        public void SaveDocuments(IReadOnlyDictionary<string, string> destinations) { foreach (var pair in destinations) File.WriteAllText(pair.Value, Opened[pair.Key]); }
        public void CloseDocuments() => Opened.Clear();
        public void Dispose() { }
    }
}
