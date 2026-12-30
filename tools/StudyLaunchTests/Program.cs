using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Runtime.InteropServices;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.Grading;
using MosTrainer.UI;

internal static class Program
{
    private static readonly List<object> Results = new();
    private static int _failures;
    private static string _output;

    [STAThread]
    private static int Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        string root = Path.GetFullPath(args[0]);
        _output = Path.Combine(root, "artifacts", "study-launch-tests");
        Directory.CreateDirectory(_output);
        var errors = new List<string>();
        var exams = ExamLoader.LoadAll(Path.Combine(root, "MosTrainer", "Exams"), errors);
        if (errors.Count > 0) throw new InvalidDataException(string.Join("\n", errors));
        try
        {
            if (args.Contains("--mos-2016")) RunMos2016(root, exams);
            else if (args.Contains("--question-check-office")) RunQuestionCheckOffice(exams);
            else if (args.Contains("--graded-office")) RunGradedOffice(exams);
            else if (args.Contains("--cntt-office")) RunCnttOffice(exams);
            else if (args.Contains("--mos-office")) RunMosOffice(exams);
            else if (args.Contains("--office")) RunOffice(exams);
            else RunUi(root, exams);
        }
        catch (Exception ex)
        {
            Check("Test run completes without an unexpected error", false);
            Console.WriteLine(ex);
        }
        string report = args.Contains("--question-check-office") ? "question-check-office-results.json" : args.Contains("--graded-office") ? "graded-office-results.json" : args.Contains("--cntt-office") ? "cntt-office-results.json" : args.Contains("--mos-office") ? "mos-office-results.json" : args.Contains("--office") ? "office-results.json" : "ui-results.json";
        if (args.Contains("--mos-2016")) report = "mos2016-results.json";
        File.WriteAllText(Path.Combine(_output, report), JsonSerializer.Serialize(new { Total = Results.Count, Failures = _failures, Results }, new JsonSerializerOptions { WriteIndented = true }), new UTF8Encoding(false));
        Console.WriteLine($"DONE {Results.Count} checks; {_failures} failures.");
        return _failures == 0 ? 0 : 1;
    }

    private static void RunUi(string root, List<Exam> exams)
    {
        foreach (string program in new[] { ExamPrograms.Basic, ExamPrograms.Advanced })
        {
            var exam = exams.First(e => e.ProgramKey == program);
            var parts = exam.Sections.Select((s, i) => s.ToStudyExam(exam, i)).ToList();
            var launcher = new RecordingLauncher();
            using var study = new StudyProjectForm(parts, parts[0], true, exam, new StudyLaunchOptions { LauncherFactory = () => launcher, WorkspaceRoot = Path.Combine(_output, "ui-workspaces") });
            study.Show(); Application.DoEvents();
            Check($"{program}: first section opens automatically", launcher.Calls.Count == 1 && launcher.Calls[0].App == parts[0].App);
            var area = Screen.FromControl(study).WorkingArea;
            Check($"{program}: CNTT uses the same bottom question bar as MOS", study.FormBorderStyle == FormBorderStyle.None && study.TopMost && study.Bottom == area.Bottom && study.Width == area.Width && launcher.Arrangements[^1].Bounds.Bottom == study.Top);
            var launched = new List<(string App, string Folder, string Document)>();
            foreach (var part in parts)
            {
                All(study).OfType<Button>().Single(b => b.AccessibleName == part.Title).PerformClick(); Application.DoEvents();
                var call = launcher.Calls[^1];
                launched.Add(call);
                Check($"{program}/{part.App}: section change opens the requested application", call.App == part.App && Directory.Exists(call.Folder));
                Check($"{program}/{part.App}: original reference image remains readable below the application", All(study).OfType<PictureBox>().Any(p => p.Visible && p.Image != null && p.Parent.ClientSize.Height >= 120));
                All(study).OfType<Button>().Single(b => b.AccessibleName == "Chấm câu này").PerformClick();
                Check($"{program}/{part.App}: checking an ungraded source requirement gives an honest neutral response", Feedback(study).Visible && Feedback(study).Text.Contains("Chưa có tiêu chí") && launcher.DocumentRequests == 0);
                if (part.App == "windows") Check("Windows opens the work folder without an Office document", call.Document.Length == 0);
                else Check($"{program}/{part.App}: an editable file path is ready without a picker", call.Document.Length > 0 && Path.GetExtension(call.Document) == (part.HasTemplate ? Path.GetExtension(part.Template) : part.App switch { "word" => ".docx", "excel" => ".xlsx", _ => ".pptx" }));
            }
            Check($"{program}: all sections share the same exam workspace", launched.Select(c => c.Folder).Distinct(StringComparer.OrdinalIgnoreCase).Count() == 1);
            All(study).OfType<Button>().Single(b => b.AccessibleName == parts[0].Title).PerformClick(); Application.DoEvents();
            Check($"{program}: returning to a section preserves its document path", launcher.Calls[^1].Document == launched[0].Document && launcher.Calls[^1].Folder == launched[0].Folder);
            int calls = launcher.Calls.Count;
            All(study).OfType<Button>().Single(b => b.AccessibleName == parts[0].Title).PerformClick();
            Check($"{program}: reselecting a section reuses existing work without a file menu", launcher.Calls.Count == calls + 1 && launcher.Calls[^1].Folder == launched[0].Folder && !All(study).Any(c => c.AccessibleName == "Tệp bài làm"));
            int normalHeight = study.Height;
            var expand = All(study).OfType<Button>().Single(b => b.AccessibleName == "Phóng to vùng đề");
            expand.PerformClick();
            bool enlarged = study.Height > normalHeight && launcher.Arrangements[^1].Bounds.Bottom == study.Top;
            expand.PerformClick();
            Check($"{program}: enlarging the source image resizes the work area and restores cleanly", enlarged && study.Height == normalHeight);
            calls = launcher.Calls.Count;
            All(study).OfType<Button>().Single(b => b.AccessibleName == "Tổng quan phần thi").PerformClick();
            bool overview = All(study).OfType<TabControl>().Single().SelectedTab.Text == "Nội dung";
            All(study).OfType<Button>().Single(b => b.AccessibleName == "Yêu cầu 1 – " + parts[0].AppDisplay).PerformClick();
            Check($"{program}: overview and source-image tabs never reopen the application", overview && launcher.Calls.Count == calls && All(study).OfType<TabControl>().Single().SelectedTab.Text == "Mẫu đề gốc");
            using var bitmap = new Bitmap(study.Width, study.Height);
            study.DrawToBitmap(bitmap, new Rectangle(Point.Empty, study.Size));
            bitmap.Save(Path.Combine(_output, $"cntt-dock-{program}.png"));
        }

        foreach (var size in new[] { new Size(960, 620), new Size(1180, 760) })
        foreach (var bank in new[] { (ExamPrograms.Basic, OfficeVersions.Office365), (ExamPrograms.Advanced, OfficeVersions.Office365), (ExamPrograms.Mos, OfficeVersions.Office365), (ExamPrograms.Mos, OfficeVersions.Office2019) })
            RunCatalog(root, bank.Item1, bank.Item2, size);

        RunMos2016(root, exams);

        var parent = exams.Single(e => e.Id == "cntt-basic-de-01");
        var word = parent.Sections.Single(s => s.AppKey == "word").ToStudyExam(parent, 1);
        byte[] before = SHA256.HashData(File.ReadAllBytes(word.TemplatePath));
        using (var session = new StudyPracticeSession(parent, new StudyLaunchOptions { LauncherFactory = () => new RecordingLauncher(), WorkspaceRoot = Path.Combine(_output, "preservation") }))
        {
            var first = session.FilesFor(word);
            File.WriteAllText(first.Document, "TEST EDIT");
            session.Open(word);
            var again = session.FilesFor(word);
            Check("Reopening never recopies over the student's modified file", first == again && File.ReadAllText(again.Document) == "TEST EDIT");
            Check("Original input remains unchanged", SHA256.HashData(File.ReadAllBytes(word.TemplatePath)).SequenceEqual(before));
        }
        RunMosDockUi(exams);
        var missing = exams.Single(e => e.Id == "cntt-basic-de-05");
        var missingParts = missing.Sections.Select((s, i) => s.ToStudyExam(missing, i)).ToList();
        var missingLauncher = new RecordingLauncher();
        using (var study = new StudyProjectForm(missingParts, missingParts[1], true, missing, new StudyLaunchOptions { LauncherFactory = () => missingLauncher, WorkspaceRoot = Path.Combine(_output, "missing-windows") }))
        {
            study.Show(); Application.DoEvents();
            All(study).OfType<Button>().Single(b => b.AccessibleName == missingParts[0].Title).PerformClick();
            Check("CNTT empty Windows section stays honest without launching an application", missingLauncher.Calls.Count == 1 && All(study).OfType<RichTextBox>().Single().Text.Contains("Chưa có câu hỏi") && !All(study).OfType<Button>().Single(b => b.AccessibleName == "Chấm câu này").Enabled);
        }
    }

    private static void RunCnttOffice(List<Exam> exams)
    {
        string root = Path.Combine(_output, "cntt-real-office", Guid.NewGuid().ToString("N"));
        foreach (string program in new[] { ExamPrograms.Basic, ExamPrograms.Advanced })
        {
            var exam = exams.First(e => e.ProgramKey == program);
            var parts = exam.Sections.Select((s, i) => s.ToStudyExam(exam, i)).ToList();
            var sourceHashes = parts.Where(p => p.HasTemplate).ToDictionary(p => p.TemplatePath, p => SHA256.HashData(File.ReadAllBytes(p.TemplatePath)));
            using var launcher = new OfficeStudyApplicationLauncher();
            using var study = new StudyProjectForm(parts, parts[0], true, exam, new StudyLaunchOptions { LauncherFactory = () => launcher, WorkspaceRoot = root });
            try
            {
                study.Show(); Application.DoEvents();
                foreach (var part in parts)
                {
                    All(study).OfType<Button>().Single(b => b.AccessibleName == part.Title).PerformClick(); Application.DoEvents();
                    if (part.App == "windows")
                    {
                        WaitFor(() => launcher.OpenedFolders.Any(f => f.WindowHandle != IntPtr.Zero));
                        var folder = launcher.OpenedFolders.Single();
                        GetWindowRect(folder.WindowHandle, out var rect);
                        Check("CNTT real Windows: Explorer shows the exam workspace above the question bar", folder.WindowHandle != IntPtr.Zero && rect.Bottom <= study.Top + 12 && rect.Bottom >= study.Top - 12 && folder.Path.StartsWith(root));
                        int windows = launcher.OpenedFolders.Count;
                        IntPtr handle = folder.WindowHandle;
                        All(study).OfType<Button>().Single(b => b.AccessibleName == part.Title).PerformClick(); Application.DoEvents();
                        Check("CNTT real Windows: reopening reuses the same Explorer window", launcher.OpenedFolders.Count == windows && launcher.OpenedFolders.Single().WindowHandle == handle);
                        continue;
                    }
                    var opened = launcher.OpenedDocuments.Last(d => d.App == part.App);
                    dynamic doc = opened.Document;
                    Check($"{program}/real {part.App}: correct native application opens a work copy", HasVisibleWindow(opened) && File.Exists(opened.Path) && opened.Path.StartsWith(root));
                    bool fits;
                    if (opened.WindowHandle != IntPtr.Zero)
                    {
                        GetWindowRect(opened.WindowHandle, out var rect);
                        fits = Math.Abs(rect.Bottom - study.Top) <= 12;
                    }
                    else
                    {
                        dynamic office = opened.Application;
                        fits = Math.Abs(Com.Dbl(office.Height) * study.DeviceDpi / 72.0 - (study.Top - Screen.FromControl(study).WorkingArea.Top)) < 30;
                    }
                    Check($"{program}/real {part.App}: work window fits above the source-image panel", fits);
                    const string marker = "KEEP CNTT UNSAVED EDIT";
                    if (part.App == "word") doc.Content.InsertAfter(marker);
                    else if (part.App == "excel") Com.Item(doc.Worksheets, 1).Cells[1000, 1].Value2 = marker;
                    else doc.Slides[1].NotesPage.Shapes[2].TextFrame.TextRange.Text = marker;
                }
                foreach (var part in parts.Where(p => p.App != "windows"))
                {
                    All(study).OfType<Button>().Single(b => b.AccessibleName == part.Title).PerformClick(); Application.DoEvents();
                    var opened = launcher.OpenedDocuments.Single(d => d.App == part.App);
                    dynamic doc = opened.Document;
                    bool kept = part.App == "word" ? Com.Str(doc.Content.Text).Contains("KEEP CNTT UNSAVED EDIT") : part.App == "excel" ? Com.Str(Com.Item(doc.Worksheets, 1).Cells[1000, 1].Value2) == "KEEP CNTT UNSAVED EDIT" : Com.Str(doc.Slides[1].NotesPage.Shapes[2].TextFrame.TextRange.Text) == "KEEP CNTT UNSAVED EDIT";
                    Check($"{program}/real {part.App}: section switching preserves unsaved edits", kept && !Com.True(doc.Saved));
                }
                Check($"{program}/real: Office files and Windows use the same exam folder", launcher.OpenedDocuments.Select(d => Path.GetDirectoryName(d.Path)).Concat(launcher.OpenedFolders.Select(f => f.Path)).Distinct(StringComparer.OrdinalIgnoreCase).Count() == 1);
                Check($"{program}/real: original inputs remain unchanged", sourceHashes.All(pair => SHA256.HashData(File.ReadAllBytes(pair.Key)).SequenceEqual(pair.Value)));
            }
            finally
            {
                foreach (var opened in launcher.OpenedDocuments)
                {
                    if (!Path.GetFullPath(opened.Path).StartsWith(Path.GetFullPath(root) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Test document is outside its workspace.");
                    dynamic doc = opened.Document, office = opened.Application;
                    if (opened.App == "word") { doc.Close(0); if (Com.Int(office.Documents.Count) == 0) office.Quit(0); }
                    else if (opened.App == "excel") { doc.Close(false); if (Com.Int(office.Workbooks.Count) == 0) office.Quit(); }
                    else { doc.Saved = -1; doc.Close(); if (Com.Int(office.Presentations.Count) == 0) office.Quit(); }
                }
                foreach (var folder in launcher.OpenedFolders)
                {
                    if (!Path.GetFullPath(folder.Path).StartsWith(Path.GetFullPath(root) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Test folder is outside its workspace.");
                    if (folder.Window != null) { dynamic window = folder.Window; window.Quit(); }
                }
            }
        }
    }

    private static void RunGradedOffice(List<Exam> exams)
    {
        foreach (string id in new[] { "word-01", "excel-01", "ppt-01" })
        {
            var exam = exams.Single(e => e.Id == id);
            byte[] sourceHash = SHA256.HashData(File.ReadAllBytes(exam.TemplatePath));
            using var session = OfficeSession.Create(exam.App, exam.TemplatePath);
            session.Start();
            using var bar = new TaskBarForm(exam, session, true, "TEST LAYOUT ONLY");
            bar.Show(); Application.DoEvents();
            var area = Screen.FromControl(bar).WorkingArea;
            bool fits;
            if (exam.App == "powerpoint")
            {
                dynamic app = session.Doc.Application;
                fits = Math.Abs(Com.Dbl(app.Height) * bar.DeviceDpi / 72.0 - (bar.Top - area.Top)) < 30;
            }
            else
            {
                GetWindowRect(session.GetWindowHandle(), out var rect);
                fits = Math.Abs(rect.Bottom - bar.Top) <= 12;
            }
            Check($"Graded MOS real {exam.App}: Office stays above the bottom question bar", fits && bar.TopMost && bar.Bottom == area.Bottom);
            object document = session.Doc;
            All(bar).OfType<Button>().Single(b => b.Text == "Câu 2").PerformClick();
            Check($"Graded MOS real {exam.App}: question navigation retains the same live document", ReferenceEquals(document, (object)session.Doc) && All(bar).OfType<RichTextBox>().Single().Text == exam.Tasks[1].Text);
            Check($"Graded MOS real {exam.App}: input remains unchanged and no score is submitted", SHA256.HashData(File.ReadAllBytes(exam.TemplatePath)).SequenceEqual(sourceHash));
        }
    }

    private const string LiveCheckMarker = "LIVE QUESTION CHECK MARKER";

    private static void RunQuestionCheckOffice(List<Exam> exams)
    {
        string root = Path.Combine(_output, "question-check-office", Guid.NewGuid().ToString("N"));
        foreach (string id in new[] { "word-01", "excel-01", "ppt-01" })
        {
            var source = exams.Single(e => e.Id == id);
            byte[] sourceHash = SHA256.HashData(File.ReadAllBytes(source.TemplatePath));
            string json = source.App switch
            {
                "word" => "{\"type\":\"word.text_exists\",\"text\":\"" + LiveCheckMarker + "\"}",
                "excel" => "{\"type\":\"excel.cell_value\",\"cell\":\"A1000\",\"value\":\"" + LiveCheckMarker + "\"}",
                _ => "{\"type\":\"ppt.notes\",\"slide\":1,\"text\":\"" + LiveCheckMarker + "\"}"
            };
            var exam = new Exam
            {
                Id = "test-question-check-" + source.App, App = source.App, Program = ExamPrograms.Mos,
                Title = "Native question checking fixture", StudyOnly = true, Folder = source.Folder, Template = source.Template,
                Tasks = new() { new ExamTask { Title = "Live Office content", Text = "Insert the test marker into the work copy.", Checks = new() { JsonSerializer.Deserialize<JsonElement>(json) } }, new ExamTask { Title = "No automatic criteria", Text = "This fixture deliberately has no criteria." } }
            };
            using (var launcher = new OfficeStudyApplicationLauncher())
            using (var study = new StudyProjectForm(new[] { exam }, exam, true, launchOptions: new StudyLaunchOptions { LauncherFactory = () => launcher, WorkspaceRoot = root }))
            {
                try
                {
                    study.Show(); Application.DoEvents();
                    dynamic doc = launcher.OpenedDocuments.Single().Document;
                    var check = All(study).OfType<Button>().Single(b => b.AccessibleName == "Chấm câu này");
                    check.PerformClick();
                    Check($"Study real {source.App}: checking missing content gives a failing result", Feedback(study).Text.StartsWith("✘"));
                    WriteCheckMarker(source.App, doc);
                    check.PerformClick();
                    Check($"Study real {source.App}: checking reads unsaved live content", Feedback(study).Text.StartsWith("✔") && !Com.True(doc.Saved));
                    All(study).OfType<Button>().Single(b => b.AccessibleName == "Câu 2").PerformClick();
                    check.PerformClick();
                    Check($"Study real {source.App}: missing criteria remain neutral", Feedback(study).Text.Contains("Chưa có tiêu chí") && !All(study).OfType<Button>().Single(b => b.AccessibleName == "Câu 2").Text.Contains('✓') && !All(study).OfType<Button>().Single(b => b.AccessibleName == "Câu 2").Text.Contains('✕'));
                    All(study).OfType<Button>().Single(b => b.AccessibleName == "Câu 1").PerformClick();
                    Check($"Study real {source.App}: per-question result is retained when switching tabs", Feedback(study).Text.StartsWith("✔"));
                    Check($"Study real {source.App}: removed file actions do not leave a dropdown", !All(study).Any(c => c.AccessibleName == "Tệp bài làm"));
                    Check($"Study real {source.App}: question navigation retains the same unsaved document", launcher.OpenedDocuments.Count == 1 && ReferenceEquals((object)doc, launcher.OpenedDocuments.Single().Document) && !Com.True(doc.Saved));
                    SaveBar(study, "question-check-study-" + source.App + ".png");
                }
                finally
                {
                    foreach (var opened in launcher.OpenedDocuments)
                    {
                        if (!Path.GetFullPath(opened.Path).StartsWith(Path.GetFullPath(root) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Unexpected native test path.");
                        dynamic doc = opened.Document, app = opened.Application;
                        if (source.App == "word") { doc.Close(0); if (Com.Int(app.Documents.Count) == 0) app.Quit(0); }
                        else if (source.App == "excel") { doc.Close(false); if (Com.Int(app.Workbooks.Count) == 0) app.Quit(); }
                        else { doc.Saved = -1; doc.Close(); if (Com.Int(app.Presentations.Count) == 0) app.Quit(); }
                    }
                }
            }
            using (var session = OfficeSession.Create(source.App, source.TemplatePath))
            {
                session.Start();
                exam.StudyOnly = false;
                using var bar = new TaskBarForm(exam, session, false, "TEST QUESTION CHECK ONLY");
                bar.Show(); Application.DoEvents();
                All(bar).OfType<Button>().Single(b => b.Text == "Câu 1").PerformClick();
                var check = All(bar).OfType<Button>().Single(b => b.AccessibleName == "Chấm câu này");
                check.PerformClick();
                Check($"Graded real {source.App}: question checking works in testing mode", Feedback(bar).Text.StartsWith("✘"));
                WriteCheckMarker(source.App, session.Doc);
                check.PerformClick();
                Check($"Graded real {source.App}: live unsaved content changes the result to pass", Feedback(bar).Text.StartsWith("✔") && !Com.True(session.Doc.Saved));
                string path = session.WorkPath;
                Check($"Graded real {source.App}: checking retains work without a file dropdown", session.WorkPath == path && !Com.True(session.Doc.Saved) && !All(bar).Any(c => c.AccessibleName == "Tệp bài làm"));
                session.Doc.Save();
                if (source.App == "word") session.Doc.Close(0);
                else if (source.App == "excel") session.Doc.Close(false);
                else session.Doc.Close();
                session.Reopen();
                check.PerformClick();
                Check($"Graded real {source.App}: reopening a closed document uses the saved working copy", session.WorkPath == path && Feedback(bar).Text.StartsWith("✔"));
                All(bar).OfType<Button>().Single(b => b.Text == "Câu 2").PerformClick();
                check.PerformClick();
                Check($"Graded real {source.App}: no criteria never becomes a failing grade", Feedback(bar).Text.Contains("Chưa có tiêu chí"));
                SaveBar(bar, "question-check-graded-" + source.App + ".png");
            }
            Check($"Real {source.App}: question checking and menu actions leave the source unchanged", SHA256.HashData(File.ReadAllBytes(source.TemplatePath)).SequenceEqual(sourceHash));
        }
    }

    private static Label Feedback(Control form) => All(form).OfType<Label>().Single(t => t.AccessibleName == "Kết quả kiểm tra câu");
    private static void WriteCheckMarker(string app, dynamic doc)
    {
        if (app == "word") doc.Content.InsertAfter(LiveCheckMarker);
        else if (app == "excel") Com.Item(doc.Worksheets, 1).Cells[1000, 1].Value2 = LiveCheckMarker;
        else doc.Slides[1].NotesPage.Shapes[2].TextFrame.TextRange.Text = LiveCheckMarker;
    }
    private static void SaveBar(Form form, string file)
    {
        using var image = new Bitmap(form.Width, form.Height);
        form.DrawToBitmap(image, new Rectangle(Point.Empty, form.Size));
        image.Save(Path.Combine(_output, file));
    }

    private static void WaitFor(Func<bool> predicate)
    {
        var deadline = DateTime.UtcNow.AddSeconds(8);
        while (!predicate() && DateTime.UtcNow < deadline) { Application.DoEvents(); Thread.Sleep(50); }
    }

    private static void RunMosDockUi(List<Exam> exams)
    {
        foreach (string app in new[] { "word", "excel", "powerpoint" })
        foreach (bool training in new[] { true, false })
        {
            string label = $"MOS/{app}/{(training ? "practice" : "mock")}";
            var projects = exams.Where(e => e.ProgramKey == ExamPrograms.Mos && e.OfficeVersionKey == OfficeVersions.Office2019 && e.App == app && e.Category == (training ? ExamCollections.Practice : ExamCollections.Mock1)).OrderBy(e => e.ProjectNumber).ToList();
            var launcher = new RecordingLauncher();
            using var study = new StudyProjectForm(projects, projects[0], training, launchOptions: new StudyLaunchOptions { LauncherFactory = () => launcher, WorkspaceRoot = Path.Combine(_output, "mos-workspaces") });
            study.Show(); Application.DoEvents();
            var area = Screen.FromControl(study).WorkingArea;
            var picker = All(study).OfType<ComboBox>().Single();
            var text = All(study).OfType<RichTextBox>().Single();
            Check($"{label}: Lam bai opens the matching application immediately", launcher.Calls.Count == 1 && launcher.Calls[0].App == app);
            Check($"{label}: question bar sits below Office with no overlap", study.FormBorderStyle == FormBorderStyle.None && study.TopMost && study.Left == area.Left && study.Right == area.Right && study.Bottom == area.Bottom && launcher.Arrangements[^1].Bounds.Bottom == study.Top);
            Check($"{label}: all question tabs and overview are present", All(study).OfType<Button>().Count(b => b.AccessibleName?.StartsWith("Câu ") == true) == projects[0].Tasks.Count && All(study).OfType<Button>().Any(b => b.AccessibleName == "Tổng quan project MOS"));
            var summary = All(study).OfType<Label>().Single(l => l.Text.StartsWith(projects[0].AppVersionDisplay));
            Check($"{label}: application summary fits and the project picker is hidden", summary.Height >= summary.Font.Height && summary.Parent.ClientRectangle.Contains(summary.Bounds) && !picker.Visible && !All(study).Any(b => b.AccessibleName is "Project trước" or "Project tiếp"));
            string firstPath = launcher.Calls[0].Document;
            foreach (int index in Enumerable.Range(0, projects[0].Tasks.Count))
                All(study).OfType<Button>().Single(b => b.AccessibleName == $"Câu {index + 1}").PerformClick();
            Check($"{label}: changing questions never reopens or replaces the working document", launcher.Calls.Count == 1 && text.Text == projects[0].Tasks[^1].Prompt);
            var gradeButton = All(study).OfType<Button>().Single(b => b.AccessibleName == "Chấm câu này");
            var saveButton = All(study).OfType<Button>().Single(b => b.AccessibleName == "Lưu project");
            Check($"{label}: file actions are removed and grading follows Save project", All(study).OfType<Button>().All(b => !b.Text.Contains("Câu trước") && !b.Text.Contains("Câu tiếp") && !b.Text.StartsWith("Mở lại") && b.Text != "Thư mục bài làm" && b.AccessibleName != "Tệp bài làm") && gradeButton.Parent == saveButton.Parent && gradeButton.Left >= saveButton.Right);
            All(study).OfType<Button>().Single(b => b.AccessibleName == "Chấm câu này").PerformClick();
            var feedback = All(study).OfType<Label>().Single(b => b.AccessibleName == "Kết quả kiểm tra câu");
            bool needsDocument = Grader.NeedsDocument(projects[0].Tasks[^1]);
            Check($"{label}: criteria request the live document when needed and keep missing connections neutral", feedback.Visible && (needsDocument ? feedback.Text.Contains("Không kết nối") && launcher.DocumentRequests == 1 : feedback.Text.Contains("Cần đối chiếu") && launcher.DocumentRequests == 0) && All(study).OfType<Button>().Where(b => b.AccessibleName?.StartsWith("Câu ") == true).All(b => !b.Text.Contains('✓') && !b.Text.Contains('✕')));
            var hint = All(study).OfType<Button>().Single(b => b.Text == "Xem hướng dẫn");
            Check($"{label}: hints follow practice and mock-test mode", hint.Enabled == training);
            if (training) hint.PerformClick();
            Check($"{label}: guide remains readable in training, mock offers Complete", text.Height >= 60 && (training ? text.Text.Contains(projects[0].Tasks[^1].Guidance) : !hint.Enabled && All(study).OfType<Button>().Any(b => b.AccessibleName == "Hoàn thành" && b.Visible)));
            All(study).OfType<Button>().Single(b => b.Text == "Đánh dấu hoàn thành").PerformClick();
            File.WriteAllText(firstPath, "KEEP MOS WORK");
            picker.SelectedIndex = 1; Application.DoEvents();
            string secondPath = launcher.Calls[^1].Document;
            Check($"{label}: next project gets a separate workspace", launcher.Calls.Count == 2 && firstPath != secondPath && Path.GetDirectoryName(firstPath) != Path.GetDirectoryName(secondPath));
            picker.SelectedIndex = 0; Application.DoEvents();
            Check($"{label}: returning to a project preserves its work", launcher.Calls[^1].Document == firstPath && File.ReadAllText(firstPath) == "KEEP MOS WORK");
            All(study).OfType<Button>().Single(b => b.AccessibleName == $"Câu {projects[0].Tasks.Count}").PerformClick();
            Check($"{label}: completion mark survives project switching", All(study).OfType<Button>().Single(b => b.AccessibleName == $"Câu {projects[0].Tasks.Count}").Text.Contains('●'));
            var collapse = All(study).OfType<Button>().Single(b => b.AccessibleName == "Thu gọn thanh câu hỏi");
            int normalHeight = study.Height;
            collapse.PerformClick();
            bool collapsed = study.Height < normalHeight && launcher.Arrangements[^1].Bounds.Bottom == study.Top;
            collapse.PerformClick();
            Check($"{label}: collapsing and restoring changes the space available to Office", collapsed && study.Height == normalHeight && text.Visible);
            All(study).OfType<Button>().Single(b => b.AccessibleName == "Tổng quan project MOS").PerformClick();
            Check($"{label}: overview lists the selected project's questions", text.Text.Contains(projects[0].Tasks[0].Title) && text.Text.Contains(projects[0].Tasks[^1].Title));
            All(study).OfType<Button>().Single(b => b.AccessibleName == "Câu 1").PerformClick();
            Check($"{label}: selecting a tab from overview returns to the first question", text.Text == projects[0].Tasks[0].Text && launcher.Calls.Count == 3);
            using var bitmap = new Bitmap(study.Width, study.Height);
            study.DrawToBitmap(bitmap, new Rectangle(Point.Empty, study.Size));
            bitmap.Save(Path.Combine(_output, $"mos-dock-{app}-{(training ? "practice" : "mock")}.png"));
            study.Close();
            Check($"{label}: closing the question bar retains the working file", File.Exists(firstPath));
        }
    }

    private static void RunMosOffice(List<Exam> exams)
    {
        string root = Path.Combine(_output, "mos-real-office", Guid.NewGuid().ToString("N"));
        foreach (string app in new[] { "word", "excel", "powerpoint" })
        {
            var projects = exams.Where(e => e.ProgramKey == ExamPrograms.Mos && e.OfficeVersionKey == OfficeVersions.Office2019 && e.App == app && e.Category == ExamCollections.Practice).OrderBy(e => e.ProjectNumber).ToList();
            var selected = projects.First(e => e.HasTemplate);
            byte[] sourceHash = SHA256.HashData(File.ReadAllBytes(selected.TemplatePath));
            using var launcher = new OfficeStudyApplicationLauncher();
            using var study = new StudyProjectForm(projects, selected, true, launchOptions: new StudyLaunchOptions { LauncherFactory = () => launcher, WorkspaceRoot = root });
            try
            {
                study.Show(); Application.DoEvents();
                var opened = launcher.OpenedDocuments.Single();
                Check($"MOS real {app}: selected 2019 starter opens automatically in Office", HasVisibleWindow(opened) && File.Exists(opened.Path) && opened.Path != selected.TemplatePath);
                var area = Screen.FromControl(study).WorkingArea;
                bool positioned;
                if (opened.WindowHandle != IntPtr.Zero)
                {
                    GetWindowRect(opened.WindowHandle, out var rect);
                    positioned = Math.Abs(rect.Top - area.Top) <= 12 && Math.Abs(rect.Bottom - study.Top) <= 12 && rect.Right - rect.Left > area.Width - 30;
                }
                else
                {
                    dynamic office = opened.Application;
                    positioned = Math.Abs(Com.Dbl(office.Height) * study.DeviceDpi / 72.0 - (study.Top - area.Top)) < 30;
                }
                Check($"MOS real {app}: Office fits above the question panel", positioned && !All(study).Any(c => c.Text.StartsWith("Office đã mở; chưa sắp xếp")));
                dynamic doc = opened.Document;
                const string marker = "KEEP UNSAVED MOS EDIT";
                if (app == "word") doc.Content.InsertAfter(marker);
                else if (app == "excel") Com.Item(doc.Worksheets, 1).Cells[1000, 1].Value2 = marker;
                else doc.Slides[1].NotesPage.Shapes[2].TextFrame.TextRange.Text = marker;
                All(study).OfType<Button>().Single(b => b.AccessibleName == "Câu 2").PerformClick();
                Check($"MOS real {app}: changing question uses the same live document", launcher.OpenedDocuments.Count == 1 && !Com.True(doc.Saved));
                var picker = All(study).OfType<ComboBox>().Single();
                int initial = picker.SelectedIndex;
                picker.SelectedIndex = initial + 1; Application.DoEvents();
                picker.SelectedIndex = initial; Application.DoEvents();
                bool kept = app == "word" ? Com.Str(doc.Content.Text).Contains(marker) : app == "excel" ? Com.Str(Com.Item(doc.Worksheets, 1).Cells[1000, 1].Value2) == marker : Com.Str(doc.Slides[1].NotesPage.Shapes[2].TextFrame.TextRange.Text) == marker;
                Check($"MOS real {app}: returning to the project retains unsaved changes", launcher.OpenedDocuments.Count == 2 && kept && !Com.True(doc.Saved));
                Check($"MOS real {app}: original 2019 starter is unchanged", SHA256.HashData(File.ReadAllBytes(selected.TemplatePath)).SequenceEqual(sourceHash));
                using var bitmap = new Bitmap(study.Width, study.Height);
                study.DrawToBitmap(bitmap, new Rectangle(Point.Empty, study.Size));
                bitmap.Save(Path.Combine(_output, $"mos-real-{app}-question-bar.png"));
            }
            finally
            {
                // Close only native documents created by this run, before releasing their COM references.
                foreach (var opened in launcher.OpenedDocuments)
                {
                    if (!Path.GetFullPath(opened.Path).StartsWith(Path.GetFullPath(root) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Test cleanup path is outside its workspace.");
                    dynamic doc = opened.Document, office = opened.Application;
                    if (app == "word") { doc.Close(0); if (Com.Int(office.Documents.Count) == 0) office.Quit(0); }
                    else if (app == "excel") { doc.Close(false); if (Com.Int(office.Workbooks.Count) == 0) office.Quit(); }
                    else { doc.Saved = -1; doc.Close(); if (Com.Int(office.Presentations.Count) == 0) office.Quit(); }
                }
            }
        }
    }

    [StructLayout(LayoutKind.Sequential)] private struct NativeRect { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr window, out NativeRect rect);

    private static void RunMos2016(string root, List<Exam> exams)
    {
        var bank = exams.Where(e => e.OfficeVersionKey == OfficeVersions.Office2016 && e.ProgramKey == ExamPrograms.Mos).ToList();
        Check("2016: IDs are unique and separate from other banks", bank.Count == 110 && exams.Select(e => e.Id).Distinct().Count() == exams.Count);
        Check("2016: every question has a source, valid checks and consistent coverage", bank.All(e => e.StudyOnly && e.Tasks.Count > 0 &&
            e.Tasks.All(t => t.Text.Length > 0 && t.SourceReference.Length > 0 && t.Images.All(i => File.Exists(Path.Combine(e.Folder, i))) &&
                t.Checks.Count > 0 && t.Checks.All(c => Grader.KnownChecks.Contains(new CheckArgs(c).Type)) &&
                t.GradingStatus == (!Grader.NeedsDocument(t) ? "review" : t.Checks.Any(c => new CheckArgs(c).Type == "manual.review") ? "partial" : "automatic"))));
        Check("2016: 1475 prompts with practice files and three graded subjects",
            bank.Sum(e => e.Tasks.Count) == 1475 && bank.All(e => e.HasTemplate) &&
            bank.GroupBy(e => e.App).Count(g => g.Any(e => e.Tasks.Any(t => t.GradingStatus == "automatic"))) == 3);
        Check("2016: every question has a graded requirement", bank.SelectMany(e => e.Tasks).All(Grader.NeedsDocument));
        foreach (var app in new[] { "word", "excel", "powerpoint" })
        {
            var exam = bank.First(e => e.App == app);
            var scores = exam.Tasks.Select((t, index) => new TaskResult { Index = index, Task = t, Passed = true }).ToArray();
            var result = ExamScoring.Evaluate(exam, scores);
            Check("2016: practice scoring " + app, result.Maximum == 100 && result.Threshold == 70 && result.Score == 100 && result.Passed == true);
            foreach (var row in scores) { row.Passed = false; row.RequiresReview = true; }
            result = ExamScoring.Evaluate(exam, scores);
            Check("2016: pending items earn no points and keep the verdict open " + app,
                result.Score == 0 && result.Pending == scores.Length && result.Passed == null);
            foreach (var row in scores) row.HasAutomaticFailure = true;
            Check("2016: failure outweighs review " + app, ExamScoring.Evaluate(exam, scores).Passed == false);
        }
        var simulated = bank.Where(e => e.App == "word" && e.ProjectNumber >= 64).ToList();
        Check("2016: labelled Word simulations retain the source lists", simulated.Sum(e=>e.Tasks.Count)==130 &&
            simulated.All(e=>Directory.GetFiles(e.ResourcesPath,"*.xlsx").Length==1 && File.Exists(e.TemplatePath) &&
                e.Tasks.All(t=>t.GradingStatus=="automatic" && t.Text.StartsWith("Mô phỏng · "))));
        using var main = new MainForm(Path.Combine(root, "MosTrainer", "Exams"), initialOfficeVersion: OfficeVersions.Office2016);
        main.Show(); Application.DoEvents();
        Check("2016: all exercises appear in the catalog", All(main).Count(c => c.GetType().Name == "ExamTile") == bank.Count);
        Check("2016: practice and preview enabled", All(main).OfType<Button>().Count(b => b.AccessibleName is "Mở bài mẫu" or "Làm bài" && b.Enabled) == 2);
        main.Hide();
        foreach (var (app, count) in new[] { ("word", 67), ("excel", 40), ("powerpoint", 3) })
        {
            var projects = bank.Where(e => e.App == app).OrderBy(e => e.ProjectNumber).ToList();
            Check("2016: project numbering " + app, projects.Select(p => p.ProjectNumber).SequenceEqual(Enumerable.Range(1, count)));
            var first = projects.Where(e => e.HasTemplate).OrderByDescending(e => e.Tasks.Count(t => t.Images.Count > 0)).ThenByDescending(e => e.Tasks.Count).First();
            var launcher = new RecordingLauncher();
            using var study = new StudyProjectForm(projects, first, true, launchOptions: new StudyLaunchOptions {
                LauncherFactory = () => launcher, WorkspaceRoot = Path.Combine(_output, "mos2016")
            }, startFresh: true);
            study.Show(); Application.DoEvents();
            var call = launcher.Calls.Single();
            Check("2016: opens a working copy with resources " + app, call.App == app && File.Exists(call.Document) && call.Document != first.TemplatePath &&
                All(study).OfType<Button>().Any(b => b.Visible && b.Text == "Tài nguyên"));
            if (app != "excel")
            {
                var tabs = All(study).OfType<TabControl>().Single();
                tabs.SelectedTab = tabs.TabPages.Cast<TabPage>().Single(p => p.Text == "Mẫu đề gốc");
                Application.DoEvents();
                Check("2016: original question image loads " + app, All(tabs).OfType<PictureBox>().Any(p => p.Visible && p.Image != null));
                tabs.SelectedIndex = 0;
            }
            All(study).OfType<Button>().Single(b => b.AccessibleName == "Câu " + first.Tasks.Count).PerformClick();
            Application.DoEvents();
            Check("2016: last prompt accessible " + app, All(study).OfType<RichTextBox>().Single().Text.Contains(first.Tasks[^1].Text));
            study.Close();
        }
    }

    private static void RunCatalog(string root, string program, string version, Size size)
    {
        string label = $"{program}/{version}/{size.Width}";
        var recording = new RecordingLauncher();
        string workspace = Path.Combine(_output, "catalog-workspaces", Guid.NewGuid().ToString("N"));
        using var main = new MainForm(Path.Combine(root, "MosTrainer", "Exams"), program, version, new StudyLaunchOptions { LauncherFactory = () => recording, WorkspaceRoot = workspace });
        main.Show(); main.MinimumSize = Size.Empty; main.Size = size; Application.DoEvents();
        var tiles = All(main).Where(c => c.GetType().Name == "ExamTile").Cast<Button>().ToList();
        var sample = All(main).OfType<Button>().Single(b => b.AccessibleName == "Mở bài mẫu");
        var start = All(main).OfType<Button>().Single(b => b.AccessibleName == "Làm bài");
        int forms = Application.OpenForms.Count;
        foreach (var tile in new[] { tiles[^1], tiles[0], tiles[^1] })
        {
            tile.PerformClick(); Application.DoEvents();
            var exam = (Exam)tile.GetType().GetProperty("Exam").GetValue(tile);
            Check($"{label}/{exam.Id}: card selection never opens a form or an application", Application.OpenForms.Count == forms && recording.Calls.Count == 0 && !Directory.Exists(workspace));
            Check($"{label}/{exam.Id}: lower actions describe the selected exam", sample.Enabled && start.Enabled && sample.AccessibleDescription.EndsWith(exam.NumberedTitle) && start.AccessibleDescription.EndsWith(exam.NumberedTitle) && All(main).OfType<Label>().Any(l => l.Text == exam.NumberedTitle));
        }
        var selected = (Exam)tiles[^1].GetType().GetProperty("Exam").GetValue(tiles[^1]);
        bool buttonsFit = new[] { sample, start }.All(b =>
        {
            Rectangle bounds = main.RectangleToClient(b.RectangleToScreen(b.ClientRectangle));
            return b.Visible && main.ClientRectangle.Contains(bounds) && b.Parent.ClientRectangle.Contains(b.Bounds) && b.GetPreferredSize(Size.Empty).Width <= b.Width;
        });
        Check($"{label}: both lower actions remain visible and their labels fit", buttonsFit);
        if (!buttonsFit) Console.WriteLine(string.Join("; ", new[] { sample, start }.Select(b => $"{b.Text}: {b.Bounds}, parent {b.Parent.ClientSize}, preferred {b.GetPreferredSize(Size.Empty)}")));
        var catalog = All(main).OfType<Panel>().Single(p => p.AutoScroll && p.Padding.Left > 0);
        catalog.AutoScrollPosition = new Point(0, 10000); Application.DoEvents();
        Check($"{label}: scrolling the list keeps the actions visible", new[] { sample, start }.All(b => main.ClientRectangle.Contains(main.RectangleToClient(b.RectangleToScreen(b.ClientRectangle)))));

        bool previewMatches = false, previewHasNoPracticeActions = false;
        using (var closer = new System.Windows.Forms.Timer { Interval = 100 })
        {
            closer.Tick += (_, _) =>
            {
                var preview = Application.OpenForms.OfType<StudyProjectForm>().FirstOrDefault();
                if (preview == null) return;
                closer.Stop();
                var selector = All(preview).OfType<ComboBox>().Single(c => c.AccessibleName is "Project trong bộ đề" or "Phần trong bộ đề CNTT");
                var first = selected.IsCombined ? selected.Sections.First(s => s.Tasks.Count > 0).Tasks[0] : selected.Tasks[0];
                previewMatches = All(preview).OfType<RichTextBox>().Single().Text == first.Text && selector.Items.Count == (selected.IsCombined ? selected.Sections.Count : 1);
                if (first.Images.Count > 0) previewMatches &= All(preview).OfType<PictureBox>().Any(p => p.Visible && p.Image != null);
                previewHasNoPracticeActions = All(preview).OfType<Button>().Where(b => b.Text.StartsWith("Đánh dấu") || b.AccessibleName is "Tệp bài làm" or "Chấm câu này").All(b => !b.Visible);
                if (selected.IsCombined)
                {
                    var last = selected.Sections[^1];
                    All(preview).OfType<Button>().Single(b => b.AccessibleName?.EndsWith(last.AppDisplay) == true).PerformClick(); Application.DoEvents();
                    previewMatches &= All(preview).OfType<RichTextBox>().Single().Text == last.Tasks[0].Text;
                }
                preview.Close();
            };
            closer.Start(); sample.PerformClick();
        }
        Check($"{label}: Mo bai mau displays the selected source and images inside the app", previewMatches);
        Check($"{label}: preview has no practice actions and never launches Office or creates work files", previewHasNoPracticeActions && recording.Calls.Count == 0 && !Directory.Exists(workspace));
        Check($"{label}: closing preview preserves the selected exam", start.Enabled && start.AccessibleDescription.EndsWith(selected.NumberedTitle) && Application.OpenForms.Count == forms);

        if (selected.StudyOnly)
        {
            bool startedSelected = false;
            bool checkOnScreen = false;
            using var closer = new System.Windows.Forms.Timer { Interval = 100 };
            closer.Tick += (_, _) =>
            {
                var study = Application.OpenForms.OfType<StudyProjectForm>().FirstOrDefault();
                if (study == null) return;
                closer.Stop();
                var selector = All(study).OfType<ComboBox>().Single(c => c.AccessibleName is "Project trong bộ đề" or "Phần trong bộ đề CNTT");
                startedSelected = selected.IsCombined ? selector.Items.Count == selected.Sections.Count && recording.Calls.Count == 1 && recording.Calls[0].App == selected.Sections.First(s => s.Tasks.Count > 0).AppKey : ((Exam)selector.SelectedItem).Id == selected.Id && selector.Items.Count == 8 && recording.Calls.Count == 1 && recording.Calls[0].App == selected.App;
                var check = All(study).OfType<Button>().Single(b => b.AccessibleName == "Chấm câu này");
                checkOnScreen = check.Visible && check.Enabled && check.Parent.ClientRectangle.Contains(check.Bounds) && Screen.FromControl(study).WorkingArea.Contains(check.RectangleToScreen(check.ClientRectangle));
                study.Close();
            };
            closer.Start(); start.PerformClick();
            Check($"{label}: only Lam bai starts the selected practice exam", startedSelected);
            Check($"{label}: training opens with Cham cau nay visible and enabled without scrolling", checkOnScreen);
        }
        using var bitmap = new Bitmap(main.Width, main.Height);
        main.DrawToBitmap(bitmap, new Rectangle(Point.Empty, main.Size));
        bitmap.Save(Path.Combine(_output, $"selection-{program}-{version}-{size.Width}.png"));
    }

    private static void RunOffice(List<Exam> exams)
    {
        using var launcher = new OfficeStudyApplicationLauncher();
        string folder = Path.Combine(_output, "real-office", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            foreach (string app in new[] { "word", "excel", "powerpoint" })
            {
                string ext = app switch { "word" => ".docx", "excel" => ".xlsx", _ => ".pptx" };
                string target = Path.Combine(folder, "blank-" + app + ext);
                var part = new Exam { Id = "test-" + app, App = app, Program = ExamPrograms.Advanced };
                launcher.Open(part, folder, target);
                var opened = launcher.OpenedDocuments.Single(d => d.Path == target);
                Check($"Real {app}: blank document is created and has a visible window", File.Exists(target) && opened.CreatedBlank && HasVisibleWindow(opened));
                using (var stream = new FileStream(target, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Read)) Check($"Real {app}: saved Office package is valid", zip.Entries.Count > 0 && zip.GetEntry("[Content_Types].xml") != null);
                dynamic doc = opened.Document;
                if (app == "word") doc.Content.Text = "KEEP UNSAVED WORD EDIT";
                else if (app == "excel") doc.Worksheets[1].Cells[1, 1].Value2 = "KEEP UNSAVED EXCEL EDIT";
                else doc.Slides[1].NotesPage.Shapes[2].TextFrame.TextRange.Text = "KEEP UNSAVED PPT EDIT";
                int count = launcher.OpenedDocuments.Count;
                launcher.Open(part, folder, target);
                Check($"Real {app}: returning activates the same document", launcher.OpenedDocuments.Count == count && ReferenceEquals(opened.Document, launcher.OpenedDocuments.Single(d => d.Path == target).Document));
                bool kept = app == "word" ? Com.Str(doc.Content.Text).Contains("KEEP UNSAVED WORD EDIT") : app == "excel" ? Com.Str(doc.Worksheets[1].Cells[1, 1].Value2) == "KEEP UNSAVED EXCEL EDIT" : Com.Str(doc.Slides[1].NotesPage.Shapes[2].TextFrame.TextRange.Text).Contains("KEEP UNSAVED PPT EDIT");
                Check($"Real {app}: unsaved changes are retained", kept);
                doc.Save();
            }
            foreach (string id in new[] { "word-01", "excel-01", "ppt-01" })
            {
                var source = exams.Single(e => e.Id == id);
                string destination = Path.Combine(folder, "input-" + Path.GetFileName(source.TemplatePath));
                File.Copy(source.TemplatePath, destination);
                byte[] before = SHA256.HashData(File.ReadAllBytes(source.TemplatePath));
                launcher.Open(source, folder, destination);
                Check($"Real {source.App}: input copy opens in its matching application", launcher.OpenedDocuments.Any(d => d.Path == destination && !d.CreatedBlank && HasVisibleWindow(d)));
                Check($"Real {source.App}: source file is preserved", SHA256.HashData(File.ReadAllBytes(source.TemplatePath)).SequenceEqual(before));
            }
        }
        finally
        {
            foreach (var opened in launcher.OpenedDocuments)
            {
                if (!Path.GetFullPath(opened.Path).StartsWith(Path.GetFullPath(folder) + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Unexpected test document outside workspace.");
                try
                {
                    dynamic doc = opened.Document, app = opened.Application;
                    if (opened.App == "word") { doc.Close(0); if (Com.Int(app.Documents.Count) == 0) app.Quit(0); }
                    else if (opened.App == "excel") { doc.Close(false); if (Com.Int(app.Workbooks.Count) == 0) app.Quit(); }
                    else { doc.Saved = -1; doc.Close(); if (Com.Int(app.Presentations.Count) == 0) app.Quit(); }
                }
                catch (Exception ex) { Console.WriteLine("TEST CLEANUP: " + ex.Message); }
            }
        }
    }

    private static bool HasVisibleWindow(StudyOpenedDocument opened)
    {
        if (opened.App != "powerpoint") return opened.WindowHandle != IntPtr.Zero;
        dynamic doc = opened.Document;
        dynamic window = Com.Item(doc.Windows, 1);
        return Com.True(window.Active) && Com.Int(window.WindowState) != 2;
    }


    private static IEnumerable<Control> All(Control parent) { foreach (Control child in parent.Controls) { yield return child; foreach (var nested in All(child)) yield return nested; } }
    private static void Check(string name, bool pass) { Results.Add(new { name, pass }); if (!pass) _failures++; Console.WriteLine($"{(pass ? "OK" : "FAIL")} {name}"); }
    private sealed class RecordingLauncher : IStudyApplicationLauncher
    {
        public List<(string App, string Folder, string Document)> Calls { get; } = new();
        public List<(string Document, Rectangle Bounds)> Arrangements { get; } = new();
        public int DocumentRequests { get; private set; }
        public object GetDocument(Exam part, string document) { DocumentRequests++; return null; }
        public void Open(Exam part, string folder, string document) => Calls.Add((part.App, folder, document));
        public void Arrange(Exam part, string document, Rectangle bounds, int dpi, bool activate) => Arrangements.Add((document, bounds));
        public void Dispose() { }
    }
}
