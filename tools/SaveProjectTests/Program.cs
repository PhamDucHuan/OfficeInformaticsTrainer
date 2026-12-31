using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.UI;

internal static class Program
{
    static string Output;
    static List<Exam> Bank;
    static readonly List<object> Results = new();
    static int Failures;
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2); Application.EnableVisualStyles();
        typeof(MainForm).Assembly.GetType("MosTrainer.UiLanguage").GetProperty("English").SetValue(null, false);
        string root = Path.GetFullPath(args[0]); Output = Path.Combine(root, "artifacts", "save-project", Guid.NewGuid().ToString("N")); Directory.CreateDirectory(Output);
        var errors = new List<string>(); Bank = ExamLoader.LoadAll(Path.Combine(root, "MosTrainer", "Exams"), errors);
        Check("Bank loads", errors.Count == 0);
        try { if (args.Contains("--office")) Native(args.Contains("--word-only")); else if (args.Contains("--folders")) Folders(); else { Core(); Combined(); Ui(); } }
        catch (Exception ex) { Check("Run completes", false); Console.WriteLine(ex); }
        File.WriteAllText(Path.Combine(Output, "results.json"), JsonSerializer.Serialize(new { checks = Results.Count, failures = Failures, results = Results }, new JsonSerializerOptions { WriteIndented = true }));
        Console.WriteLine($"DONE {Results.Count} checks, {Failures} failures. {Output}"); return Failures == 0 ? 0 : 1;
    }
    static Exam Word => Bank.Single(e => e.Id == "mos-2019-word-practice-03");
    static void Check(string name, bool pass) { Results.Add(new { name, pass }); if (!pass) Failures++; Console.WriteLine((pass ? "OK " : "FAIL ") + name); }
    static StudyLaunchOptions Options(Fake launcher, string name) => new() { LauncherFactory = () => launcher, WorkspaceRoot = Path.Combine(Output, name, "work"), CheckpointRoot = Path.Combine(Output, name, "checkpoints") };
    static void Core()
    {
        var launcher = new Fake(); var options = Options(launcher, "core"); launcher.IndexPath = Path.Combine(options.CheckpointRoot, "projects.json");
        byte[] source = SHA256.HashData(File.ReadAllBytes(Word.TemplatePath));
        using var session = new StudyPracticeSession(Word, options); session.Open(Word); var old = session.FilesFor(Word);
        launcher.Content[old.Document] = "OLDER UNSAVED"; session.ResetProject(Word); var current = session.FilesFor(Word); launcher.Content[current.Document] = "LATEST UNSAVED";
        Directory.CreateDirectory(Path.Combine(current.Folder, "Empty folder")); File.WriteAllText(Path.Combine(current.Folder, "Companion.txt"), "KEEP COMPANION");
        File.SetAttributes(Path.Combine(current.Folder, "Companion.txt"), FileAttributes.Hidden | FileAttributes.Archive);
        string saved = session.SaveProject(); string path = options.ResumeDocuments[Word.Id];
        Check("Live edits are saved inside the configured temporary folder", path.StartsWith(options.CheckpointRoot + Path.DirectorySeparatorChar) && File.ReadAllText(path) == "LATEST UNSAVED");
        Check("Reset's older open document is also saved before closing", Directory.EnumerateFiles(Path.Combine(saved, "PreviousVersions"), "*.docx", SearchOption.AllDirectories).Any(p => File.ReadAllText(p) == "OLDER UNSAVED"));
        Check("Companions and empty Windows folders are retained", File.ReadAllText(Path.Combine(Path.GetDirectoryName(path), "Companion.txt")) == "KEEP COMPANION" && Directory.Exists(Path.Combine(Path.GetDirectoryName(path), "Empty folder")));
        Check("Windows practice file attributes are retained", File.GetAttributes(Path.Combine(Path.GetDirectoryName(path), "Companion.txt")).HasFlag(FileAttributes.Hidden));
        Check("The current session also points to its saved file", session.FilesFor(Word).Document == path);
        Check("All session files close only after the resume index is committed", launcher.Closed && launcher.IndexExistedOnClose && launcher.Content.Count == 0);
        using (var resumed = new StudyPracticeSession(Word, new StudyLaunchOptions { LauncherFactory = () => new Fake(), WorkspaceRoot = options.WorkspaceRoot, CheckpointRoot = options.CheckpointRoot }))
        {
            var files = resumed.FilesFor(Word); Check("A new app session restores the saved project", files.Document == path && File.ReadAllText(files.Document) == "LATEST UNSAVED");
        }
        Check("Original starter stays unchanged", source.SequenceEqual(SHA256.HashData(File.ReadAllBytes(Word.TemplatePath))));
        var failed = new Fake { FailSave = true }; var failureOptions = Options(failed, "failure");
        using var retry = new StudyPracticeSession(Word, failureOptions); retry.Open(Word); var previous = retry.FilesFor(Word); bool threw = false;
        try { retry.SaveProject(); } catch (IOException) { threw = true; }
        Check("Failed save does not close files or commit a stale checkpoint", threw && !failed.Closed && retry.FilesFor(Word) == previous && !File.Exists(Path.Combine(failureOptions.CheckpointRoot, "projects.json")));
        failed.FailSave = false; retry.SaveProject(); Check("Successful retry saves and closes normally", failed.Closed);
        var closeFailure = new Fake { FailClose = true }; var closeOptions = Options(closeFailure, "close-failure");
        using var closing = new StudyPracticeSession(Word, closeOptions); closing.Open(Word); bool closeThrew = false;
        try { closing.SaveProject(); } catch (IOException) { closeThrew = true; }
        Check("A close error still retains the committed saved file", closeThrew && !closeFailure.Closed && File.Exists(closeOptions.ResumeDocuments[Word.Id]));
        closeFailure.FailClose = false; closing.SaveProject(); Check("Retry after a close error completes safely", closeFailure.Closed);
    }
    static void Combined()
    {
        var exam = Bank.First(e => e.ProgramKey == ExamPrograms.Basic); var parts = exam.Sections.Select((s, i) => s.ToStudyExam(exam, i)).ToList();
        var launcher = new Fake(); var options = Options(launcher, "combined");
        using var session = new StudyPracticeSession(exam, options);
        foreach (var part in parts) { session.Open(part); var files = session.FilesFor(part); if (files.Document.Length > 0) launcher.Content[files.Document] = "UNSAVED " + part.App; }
        string saved = session.SaveProject();
        Check("CNTT saves all open Word, Excel and PowerPoint files together", launcher.Closed && launcher.Saved.Count == 3 && launcher.Saved.Values.All(p => File.ReadAllText(p).StartsWith("UNSAVED ")));
        using var resumed = new StudyPracticeSession(exam, new StudyLaunchOptions { LauncherFactory = () => new Fake(), WorkspaceRoot = options.WorkspaceRoot, CheckpointRoot = options.CheckpointRoot });
        Check("CNTT resumes all four parts from the shared saved folder", parts.All(part => resumed.FilesFor(part).Folder == saved) && parts.Where(p => p.App != "windows").All(part => File.ReadAllText(resumed.FilesFor(part).Document) == "UNSAVED " + part.App));
    }
    static IEnumerable<Control> Controls(Control parent) { foreach (Control c in parent.Controls) { yield return c; foreach (var child in Controls(c)) yield return child; } }
    static void Ui()
    {
        var launcher = new Fake { FailSave = true }; var options = Options(launcher, "ui");
        using var form = new StudyProjectForm(new[] { Word }, Word, true, launchOptions: options); form.Show(); Application.DoEvents();
        var save = Controls(form).OfType<Button>().Single(b => b.AccessibleName == "Lưu project");
        Check("Save project replaces the old return button and fits the header", save.Visible && save.Enabled && save.Parent.ClientRectangle.Contains(save.Bounds) && !Controls(form).OfType<Button>().Any(b => b.AccessibleName == "Về danh sách bài thi"));
        save.PerformClick(); Application.DoEvents();
        Check("UI save failure leaves the project and files open with retry available", form.Visible && save.Enabled && !launcher.Closed && Controls(form).OfType<Label>().Any(c => c.Visible && c.AccessibleName == "Kết quả kiểm tra câu" && c.Text.Contains("Chưa lưu/đóng xong project")));
        launcher.FailSave = false;
        using (var bitmap = new Bitmap(form.Width, form.Height)) { form.DrawToBitmap(bitmap, new Rectangle(Point.Empty, form.Size)); bitmap.Save(Path.Combine(Output, "save-button.png")); }
        save.PerformClick(); Application.DoEvents();
        Check("UI saves, closes files, and returns from the project window", !form.Visible && launcher.Closed && Directory.Exists(form.SavedProjectFolder));
    }
    static string PackageText(string path)
    {
        using var zip = ZipFile.OpenRead(path); return string.Join("\n", zip.Entries.Where(e => e.FullName.EndsWith(".xml")).Select(e => { using var stream = e.Open(); return string.Concat(XDocument.Load(stream).Descendants().Where(n => n.Name.LocalName is "t" or "v").Select(n => n.Value)); }));
    }
    static void Native(bool wordOnly)
    {
        foreach (string id in new[] { "mos-2019-word-practice-03", "mos-2019-excel-practice-01", "mos-2019-powerpoint-practice-02" })
        {
            var exam = Bank.Single(e => e.Id == id); var originalHash = SHA256.HashData(File.ReadAllBytes(exam.TemplatePath));
            if (wordOnly && exam.App != "word") continue;
            using var launcher = new OfficeStudyApplicationLauncher();
            var options = new StudyLaunchOptions { LauncherFactory = () => launcher, WorkspaceRoot = Path.Combine(Output, exam.App, "work"), CheckpointRoot = Path.Combine(Output, exam.App, "checkpoints") };
            using var session = new StudyPracticeSession(exam, options); object unrelated = null;
            try
            {
                session.Open(exam); var old = session.FilesFor(exam); dynamic doc = launcher.GetDocument(exam, old.Document);
                if (exam.App == "word")
                {
                    doc.Content.InsertAfter("OLDER_UNSAVED_WORD");
                    dynamic other = ((dynamic)launcher.OpenedDocuments[0].Application).Documents.Add(); other.Content.Text = "UNRELATED_UNSAVED_WORD"; unrelated = other;
                    session.ResetProject(exam); var fresh = session.FilesFor(exam); doc = launcher.GetDocument(exam, fresh.Document);
                    foreach (dynamic table in doc.Tables) table.Rows[1].HeadingFormat = -1;
                    doc.SaveAs2(Path.Combine(fresh.Folder, "Answer.dotx"), 14);
                    doc.Content.InsertAfter("CURRENT_UNSAVED_WORD");
                }
                else if (exam.App == "excel") doc.Worksheets[1].Cells[100, 30].Value2 = "CURRENT_UNSAVED_EXCEL";
                else doc.Slides[1].NotesPage.Shapes[2].TextFrame.TextRange.Text = "CURRENT_UNSAVED_POWERPOINT";
                string saved = session.SaveProject(); string file = options.ResumeDocuments[exam.Id];
                Check(exam.App + ": unsaved edits survive in a valid saved Office file", PackageText(file).Contains("CURRENT_UNSAVED_" + exam.App.ToUpperInvariant()));
                Check(exam.App + ": session Office documents are closed after saving", launcher.OpenedDocuments.Count == 0);
                Check(exam.App + ": original exercise template is preserved", originalHash.SequenceEqual(SHA256.HashData(File.ReadAllBytes(exam.TemplatePath))));
                if (exam.App == "word")
                {
                    Check("Save project preserves a changed Word filename and DOTX format", Path.GetFileName(file) == "Answer.dotx");
                    Check("Word reset's earlier unsaved file is also archived", Directory.EnumerateFiles(Path.Combine(saved, "PreviousVersions"), "*.docx", SearchOption.AllDirectories).Any(p => PackageText(p).Contains("OLDER_UNSAVED_WORD")));
                    Check("Other documents in the same Word instance remain open and unsaved", Com.Str(((dynamic)unrelated).Content.Text).Contains("UNRELATED_UNSAVED_WORD") && !Com.True(((dynamic)unrelated).Saved));
                }
                using var resumedLauncher = new OfficeStudyApplicationLauncher();
                using var resumed = new StudyPracticeSession(exam, new StudyLaunchOptions { LauncherFactory = () => resumedLauncher, WorkspaceRoot = options.WorkspaceRoot, CheckpointRoot = options.CheckpointRoot });
                resumed.Open(exam); var restored = resumed.FilesFor(exam);
                Check(exam.App + ": reopening the project uses its saved temporary file", restored.Document == file);
                if (exam.App == "word") Check("Accessibility fixes survive Save project and reopen", resumed.CheckQuestion(exam, 0).Passed == true);
                resumedLauncher.CloseDocuments();
            }
            finally
            {
                try { launcher.CloseDocuments(); } catch { }
                if (unrelated != null)
                {
                    dynamic other = unrelated; dynamic app = other.Application; other.Close(0); if (Com.Int(app.Documents.Count) == 0) app.Quit(0); Com.Release(unrelated);
                }
            }
        }
    }
    static object FolderWindow(dynamic shell, string path)
    {
        dynamic windows = shell.Windows();
        for (int i = 0; i < Com.Int(windows.Count); i++)
        {
            dynamic window = windows.Item(i);
            try { if (Uri.TryCreate(Com.Str((object)window.LocationURL), UriKind.Absolute, out var uri) && uri.IsFile && Path.GetFullPath(uri.LocalPath).TrimEnd('\\') == Path.GetFullPath(path).TrimEnd('\\')) return window; }
            catch { }
        }
        return null;
    }
    static void Pump() { Application.DoEvents(); Thread.Sleep(100); }
    static void Folders()
    {
        var exam = new Exam { Id = "folder-save-test", App = "combined", Program = ExamPrograms.Basic, Sections = new() { new() { App = "windows" }, new() { App = "word" }, new() { App = "excel" }, new() { App = "powerpoint" } } };
        var part = exam.Sections[0].ToStudyExam(exam, 0);
        using var launcher = new OfficeStudyApplicationLauncher();
        var options = new StudyLaunchOptions { LauncherFactory = () => launcher, WorkspaceRoot = Path.Combine(Output, "folders", "work"), CheckpointRoot = Path.Combine(Output, "folders", "checkpoints") };
        using var session = new StudyPracticeSession(exam, options); session.Open(part); var work = session.FilesFor(part);
        File.WriteAllText(Path.Combine(work.Folder, "Windows task.txt"), "WINDOWS WORK");
        dynamic shell = Activator.CreateInstance(Type.GetTypeFromProgID("Shell.Application"));
        string controlFolder = Path.Combine(Output, "other-test-folder"); Directory.CreateDirectory(controlFolder); shell.Explore(controlFolder); object control = null;
        try
        {
            for (int i = 0; i < 60 && (launcher.OpenedFolders[0].Window == null || control == null); i++) { Pump(); control = FolderWindow(shell, controlFolder); }
            Check("Windows test and separate control folder both open", launcher.OpenedFolders[0].Window != null && control != null);
            string saved = session.SaveProject();
            for (int i = 0; i < 30 && FolderWindow(shell, work.Folder) != null; i++) Pump();
            Check("Windows files are saved and its practice Explorer window closes", File.ReadAllText(Path.Combine(saved, "Windows task.txt")) == "WINDOWS WORK" && FolderWindow(shell, work.Folder) == null);
            Check("Other Explorer windows stay open", FolderWindow(shell, controlFolder) != null);
        }
        finally { if (control != null) { try { ((dynamic)control).Quit(); } catch { } } }
    }
    sealed class Fake : IStudyApplicationLauncher
    {
        public Dictionary<string, string> Content = new(StringComparer.OrdinalIgnoreCase);
        public Dictionary<string, string> Saved = new(StringComparer.OrdinalIgnoreCase);
        public bool Closed, FailSave, FailClose, IndexExistedOnClose;
        public string IndexPath;
        public IReadOnlyList<string> OpenDocumentPaths => Content.Keys.ToList();
        public void Open(Exam part, string folder, string document) { if (document.Length > 0) { if (!File.Exists(document)) File.WriteAllText(document, "BLANK"); Content[document] = "LIVE " + part.App; } }
        public void SaveDocuments(IReadOnlyDictionary<string, string> destinations) { if (FailSave) throw new IOException("Fixture save failure"); foreach (var pair in destinations) { if (Content.TryGetValue(pair.Key, out string text)) File.WriteAllText(pair.Value, text); Saved[pair.Key] = pair.Value; } }
        public void CloseDocuments() { if (FailClose) throw new IOException("Fixture close failure"); IndexExistedOnClose = IndexPath == null || File.Exists(IndexPath); Closed = true; Content.Clear(); }
        public void Dispose() { }
    }
}
