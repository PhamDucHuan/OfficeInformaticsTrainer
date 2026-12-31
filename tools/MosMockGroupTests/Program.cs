using System.Text.Json;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.UI;

internal static class Program
{
    static List<Exam> Bank, Groups;
    static string Root, Output;
    static readonly List<object> Results = new();
    static int Failures;
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2); Application.EnableVisualStyles();
        // Pin the fixture language in this process only.
        typeof(MainForm).Assembly.GetType("MosTrainer.UiLanguage").GetProperty("English").SetValue(null, false);
        Root = Path.GetFullPath(args[0]);
        string reports = Environment.GetEnvironmentVariable("MOS_BUILD_ROOT") ?? Path.Combine(Root, "artifacts");
        Output = Path.Combine(reports, "mock-groups", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Output);
        var errors = new List<string>(); Bank = ExamLoader.LoadAll(Path.Combine(Root, "MosTrainer", "Exams"), errors); Check("Source bank loads", errors.Count == 0);
        Groups = MosMockExams.ForCatalog(Bank).Where(e => e.IsMosMock).ToList();
        try { if (args.Contains("--office")) Native(); else { Model(); Sessions(); Ui(); Catalog(); SearchAndSetup(); } }
        catch (Exception ex) { Check("Run completes: " + ex, false); }
        File.WriteAllText(Path.Combine(Output, "results.json"), JsonSerializer.Serialize(new { checks = Results.Count, failures = Failures, results = Results }, new JsonSerializerOptions { WriteIndented = true }));
        Console.WriteLine($"DONE {Results.Count} checks; {Failures} failures. {Output}"); return Failures == 0 ? 0 : 1;
    }
    static void Check(string name, bool pass) { Results.Add(new { name, pass }); if (!pass) Failures++; Console.WriteLine((pass ? "OK " : "FAIL ") + name); }
    static IEnumerable<Control> All(Control p) { foreach (Control c in p.Controls) { yield return c; foreach (var nested in All(c)) yield return nested; } }
    static Button Button(Control p, string name) => All(p).OfType<Button>().Single(b => b.AccessibleName == name);
    static StudyLaunchOptions Options(string name, Func<IStudyApplicationLauncher> factory) => new() { LauncherFactory = factory, WorkspaceRoot = Path.Combine(Output, name, "work"), CheckpointRoot = Path.Combine(Output, name, "saved") };
    static Exam Word => Groups.Single(e => e.App == "word" && e.Category == "mock-1");
    static void Model()
    {
        var catalog = MosMockExams.ForCatalog(Bank);
        Check("Grouping leaves all 66 raw projects and 402 original questions intact", Bank.Count(e => e.OfficeVersionKey == "2019") == 66 && Bank.Where(e => e.OfficeVersionKey == "2019").Sum(e => e.QuestionCount) == 402);
        Check("Six mock exams replace 42 project cards", Groups.Count == 6 && Groups.Sum(g => g.MosProjects.Count) == 42 && Groups.Sum(g => g.QuestionCount) == 210);
        Check("All 24 practice projects remain independent", catalog.Count(e => e.OfficeVersionKey == "2019" && e.Category == "practice") == 24);
        Check("Original three Office 365 exams stay independent", catalog.Count(e => e.ProgramKey == "mos" && e.OfficeVersionKey == "365") == 3 && !catalog.Any(e => e.OfficeVersionKey == "365" && e.IsMosMock));
        foreach (var group in Groups)
            Check(group.Id + ": seven ordered projects / 35 questions in one module", group.MosProjects.Select(p => p.ProjectNumber).SequenceEqual(Enumerable.Range(1, 7)) && group.QuestionCount == 35 && group.MosProjects.All(p => p.App == group.App && p.Category == group.Category && p.OfficeVersionKey == group.OfficeVersionKey));
    }
    static void Sessions()
    {
        var group = Word; var parts = group.MosProjects; Fake fake = null;
        var options = Options("session", () => fake = new Fake());
        Check("Unsaved mock has no continue option", !StudyPracticeSession.HasSavedProject(group, options));
        using (var session = new StudyPracticeSession(group, options, startFresh: true))
        {
            session.Open(parts[0]); string one = session.FilesFor(parts[0]).Document; fake.Content[one] = "FIRST UNSAVED";
            session.Open(parts[1]); string two = session.FilesFor(parts[1]).Document; fake.Content[two] = "SECOND UNSAVED";
            session.Open(parts[0]); Check("Switching back retains the first live answer and file", session.FilesFor(parts[0]).Document == one && fake.Content[one] == "FIRST UNSAVED");
            session.Open(parts[1]); session.SaveProject(); Check("One save closes every opened project", fake.Closed && fake.Content.Count == 0);
        }
        string firstSaved = options.ResumeDocuments[parts[0].Id], secondSaved = options.ResumeDocuments[parts[1].Id];
        Check("Saved mock becomes resumable with the last active project", StudyPracticeSession.HasSavedProject(group, options) && StudyPracticeSession.SavedProjectId(group, options) == parts[1].Id);
        using (var resumed = new StudyPracticeSession(group, options))
        {
            Check("Both saved projects restore their exact files", resumed.FilesFor(parts[0]).Document == firstSaved && resumed.FilesFor(parts[1]).Document == secondSaved);
            resumed.Open(parts[0]); fake.Content[firstSaved] = "FIRST UPDATED"; resumed.SaveProject();
        }
        Check("Saving a resumed exam preserves its unopened saved project", File.ReadAllText(options.ResumeDocuments[parts[0].Id]) == "FIRST UPDATED" && File.ReadAllText(options.ResumeDocuments[parts[1].Id]) == "SECOND UNSAVED");
        string oldFirst = options.ResumeDocuments[parts[0].Id], oldSecond = options.ResumeDocuments[parts[1].Id];
        using (var fresh = new StudyPracticeSession(group, options, startFresh: true))
        {
            fresh.Open(parts[0]); Check("New exam starts another first-project file", fresh.FilesFor(parts[0]).Document != oldFirst && fake.Content[fresh.FilesFor(parts[0]).Document] == "PRISTINE"); fresh.SaveProject();
        }
        using (var resumedFresh = new StudyPracticeSession(group, options))
        {
            resumedFresh.Open(parts[1]); string path = resumedFresh.FilesFor(parts[1]).Document;
            Check("Resuming a new exam cannot revive an old unvisited project", path != oldSecond && fake.Content[path] == "PRISTINE");
        }
        Check("Starting a new exam never overwrites old saved files", File.ReadAllText(oldFirst) == "FIRST UPDATED" && File.ReadAllText(oldSecond) == "SECOND UNSAVED");
        var legacy = Options("legacy", () => fake = new Fake());
        using (var old = new StudyPracticeSession(parts[2], legacy)) { old.Open(parts[2]); fake.Content[old.FilesFor(parts[2]).Document] = "LEGACY"; old.SaveProject(); }
        Check("Previously saved individual mock projects remain discoverable", StudyPracticeSession.HasSavedProject(group, legacy) && StudyPracticeSession.SavedProjectId(group, legacy) == parts[2].Id);
        using var migrated = new StudyPracticeSession(group, legacy);
        Check("Grouped exam can continue an individual legacy save", File.ReadAllText(migrated.FilesFor(parts[2]).Document) == "LEGACY");
    }
    static void Ui()
    {
        foreach (var group in Groups)
        {
            var fake = new Fake(); var options = Options(group.Id, () => fake);
            using var form = new StudyProjectForm(group.MosProjects, group.MosProjects[0], true, launchOptions: options, startFresh: true, mockExam: group);
            form.Show(); Application.DoEvents(); var picker = All(form).OfType<ComboBox>().Single();
            Check(group.Id + ": summary navigation has seven projects", Button(form, "Tổng hợp bài thi MOS").Visible && picker.Enabled && picker.Items.Count == 7);
            Button(form, "Câu 3").PerformClick(); All(form).OfType<Button>().Single(b => b.Text == "Đánh dấu hoàn thành").PerformClick(); Button(form, "Chấm câu này").PerformClick();
            string feedbackBefore = All(form).OfType<Label>().Single(b => b.AccessibleName == "Kết quả kiểm tra câu").Text;
            string firstPath = fake.LastPath;
            bool allQuestions = true;
            for (int i = 1; i < 7; i++)
            {
                picker.SelectedIndex = i; Application.DoEvents();
                allQuestions &= All(form).OfType<Button>().Count(b => b.AccessibleName?.StartsWith("Câu ") == true) == 5 && All(form).OfType<RichTextBox>().Single().Text == group.MosProjects[i].Tasks[0].Prompt;
            }
            Check(group.Id + ": all projects show their own five questions", allQuestions && fake.Content.Count == 7);
            picker.SelectedIndex = 0; Application.DoEvents();
            var feedback = All(form).OfType<Label>().Single(b => b.AccessibleName == "Kết quả kiểm tra câu");
            Check(group.Id + ": question, mark, feedback and live file survive switching", fake.LastPath == firstPath && All(form).OfType<RichTextBox>().Single().Text == group.MosProjects[0].Tasks[2].Prompt && feedback.Visible && feedback.Text.Length > 0 && feedback.Text == feedbackBefore && All(form).OfType<Button>().Any(b => b.Text == "Bỏ dấu hoàn thành"));
            foreach (int width in new[] { 960, 1180, 1600 })
            {
                form.Width = width; Application.DoEvents(); var save = Button(form, "Lưu project"); var grade = Button(form, "Chấm câu này");
                Check(group.Id + $": selector and header fit at {width}", Button(form, "Tổng hợp bài thi MOS").Parent.ClientRectangle.Contains(Button(form, "Tổng hợp bài thi MOS").Bounds) && save.Parent.ClientRectangle.Contains(save.Bounds) && grade.Parent.ClientRectangle.Contains(grade.Bounds));
            }
            if (group.App == "word") { using var image = new Bitmap(form.Width, form.Height); form.DrawToBitmap(image, new Rectangle(Point.Empty, form.Size)); image.Save(Path.Combine(Output, group.Category + "-dock.png")); }
            Button(form, "Lưu project").PerformClick();
            Check(group.Id + ": Save project saves all seven live projects", fake.Closed && group.MosProjects.All(p => File.Exists(options.ResumeDocuments[p.Id])));
        }
    }
    static void Modal(Button action, Action<StudyProjectForm> inspect, bool resume = false)
    {
        using var timer = new System.Windows.Forms.Timer { Interval = 50 }; int ticks = 0; bool setupAccepted = false; Exception failure = null;
        timer.Tick += (_, _) =>
        {
            var setup = Application.OpenForms.OfType<MosSetupDialog>().FirstOrDefault(f => f.Visible);
            if (setup != null && !setupAccepted) {
                setupAccepted = true;
                var start = resume ? All(setup).OfType<Button>().Single(b => b.Text == "Mở lại bài đã lưu") : (Button)setup.AcceptButton;
                start.PerformClick(); return;
            }
            var form = Application.OpenForms.OfType<StudyProjectForm>().FirstOrDefault(f => f.Visible);
            if (++ticks > 100) { timer.Stop(); failure = new TimeoutException(); form?.Close(); return; }
            if (form == null || !Button(form, "Lưu project").Enabled || !Button(form, "Chấm câu này").Visible) return;
            timer.Stop(); try { inspect(form); } catch (Exception ex) { failure = ex; form.Close(); }
        };
        timer.Start(); action.PerformClick(); if (failure != null) throw failure;
    }
    static void Catalog()
    {
        Fake fake = null; var options = Options("catalog", () => fake = new Fake());
        using var main = new MainForm(Path.Combine(Root, "MosTrainer", "Exams"), initialOfficeVersion: "2019", studyLaunchOptions: options);
        main.Show(); Application.DoEvents();
        All(main).OfType<Button>().Single(b => b.Name == "mos-word-2019").PerformClick();
        All(main).OfType<Button>().Single(b => (string)b.Tag == "mock-1").PerformClick();
        var tiles = All(main).OfType<Button>().Where(b => b.GetType().Name == "ExamTile").ToList();
        Check("Word catalog shows a seven-project mock exam",tiles.Count==1 && tiles[0].AccessibleName.Contains("7 project, 35 câu"));
        Modal(tiles[0], form => { All(form).OfType<ComboBox>().Single().SelectedIndex = 4; Button(form, "Lưu project").PerformClick(); });
        Check("Saved mock offers resume data for the setup dialog",StudyPracticeSession.HasSavedProject(Word,options));
        Modal(tiles[0], form => { Check("Resume opens the last active project", ((Exam)All(form).OfType<ComboBox>().Single().SelectedItem).ProjectNumber == 5); form.Close(); }, resume:true);
        using var image = new Bitmap(main.Width, main.Height); main.DrawToBitmap(image, new Rectangle(Point.Empty, main.Size)); image.Save(Path.Combine(Output, "catalog-word-mock.png")); main.Close();
    }
    static void SearchAndSetup()
    {
        using var main = new MainForm(Path.Combine(Root, "MosTrainer", "Exams"), initialOfficeVersion: "2016");
        main.Show();
        Application.DoEvents();
        var search = All(main).OfType<TextBox>().Single(t => t.AccessibleName == "Tìm kiếm bài thi MOS");
        var clear = All(main).OfType<Button>().Single(t => t.Text == "Xóa tìm kiếm");
        List<Button> VisibleTiles() => All(main).OfType<Button>().Where(c => c.Visible && c.GetType().Name == "ExamTile").ToList();
        void Find(string query)
        {
            search.Focus();
            search.Text = query;
            Application.DoEvents();
        }
        void CheckMatch(string total)
        {
            var tiles = VisibleTiles();
            Check("One matching Word project " + total, tiles.Count == 1 && tiles[0].AccessibleName.Contains("Bài ôn 67"));
            Check("Search summary matches " + total, All(main).Any(c => c.Visible && c.Text.Contains(total + " bài phù hợp")));
            Check("Result remains on screen " + total, tiles.Count == 1 &&
                main.ClientRectangle.Contains(main.RectangleToClient(tiles[0].RectangleToScreen(tiles[0].ClientRectangle))));
            Check("Search keeps keyboard focus", search.Focused);
        }

        Find("Excel 2019");
        Check("Search a specific subject and version", All(main).Single(c => c.Visible && c.GetType().Name == "MosAppCard").Name == "mos-excel-2019");
        Find("67");
        CheckMatch("1/143");
        clear.PerformClick();
        Check("Clear returns to all nine cards", All(main).Count(c => c.Visible && c.GetType().Name == "MosAppCard") == 9 && search.Focused);
        All(main).OfType<Button>().Single(b => b.Visible && b.Name == "mos-word-2016").PerformClick();
        Check("Word has 67 exams", VisibleTiles().Count == 67);
        foreach (int width in new[] { 960, 1180, 1366, 1920 })
        {
            main.Size = new Size(width, width == 960 ? 620 : 760);
            Find(" Project 67 ");
            CheckMatch("1/67");
            Check("Clear button fits at " + width, clear.Visible && clear.Parent.ClientRectangle.Contains(clear.Bounds));
            Find("zzzz-no-result");
            Check("Zero results are explained", VisibleTiles().Count == 0 && All(main).Any(c => c.Visible && c.Text.StartsWith("Không có bài phù hợp")));
            clear.PerformClick();
            Application.DoEvents();
            Check("Clear restores the list at " + width, VisibleTiles().Count == 67 && search.Focused);
        }
        Find("Tuần 15");
        Check("Week filter", VisibleTiles().Count > 0 && VisibleTiles().All(t => t.AccessibleName.Contains("Tuần 15")));
        Find("67");
        All(main).OfType<Button>().Single(b => b.Visible && (string)b.Tag == "excel").PerformClick();
        Check("Switch respects search and subject", VisibleTiles().Count == 0);
        clear.PerformClick();
        Check("Excel has 40 exams", VisibleTiles().Count == 40);
        All(main).OfType<Button>().Single(b => b.Visible && (string)b.Tag == "powerpoint").PerformClick();
        Check("PowerPoint has three exams", VisibleTiles().Count == 3);
        var exam = Bank.Single(e => e.OfficeVersionKey == "2016" && e.App == "word" && e.ProjectNumber == 67);
        foreach (bool saved in new[] { false, true })
        {
            using var setup = new MosSetupDialog(exam, true, "TEST", saved);
            setup.Show();
            setup.Size = setup.MinimumSize;
            Application.DoEvents();
            var start = (Button)setup.AcceptButton;
            Check("Practice uses elapsed time and practice action", start.Text == (saved ? "Luyện tập mới" : "Bắt đầu luyện tập") &&
                start.AccessibleName == start.Text + " MOS" && All(setup).Any(c => c.Text == "Không giới hạn"));
            All(setup).OfType<ComboBox>().Single(c => c.AccessibleName == "Chế độ thi MOS").SelectedIndex = 1;
            Check("Test shows countdown limit and exam action", start.Text == (saved ? "Kiểm tra mới" : "Bắt đầu kiểm tra") &&
                start.AccessibleName == start.Text + " MOS" && All(setup).Any(c => c.Text == "Phút") && !setup.Training);
            Check("Setup actions fit", All(setup).OfType<Button>().All(b => b.Parent.ClientRectangle.Contains(b.Bounds)));
            setup.CancelButton.PerformClick();
            Check("Cancel returns without opening Office", setup.DialogResult == DialogResult.Cancel);
        }
    }

    static void Native()
    {
        foreach (string app in new[] { "word", "excel", "powerpoint" })
        {
            var group = Groups.Single(g => g.App == app && g.Category == "mock-1"); var first = group.MosProjects[0]; var second = group.MosProjects[1];
            using var launcher = new OfficeStudyApplicationLauncher(); var options = Options("native-" + app, () => launcher);
            using (var session = new StudyPracticeSession(group, options, startFresh: true))
            {
                session.Open(first); string path = session.FilesFor(first).Document; dynamic doc = launcher.GetDocument(first, path); Put(app, doc, "FIRST PROJECT UNSAVED");
                session.Open(second); dynamic doc2 = launcher.GetDocument(second, session.FilesFor(second).Document); Put(app, doc2, "SECOND PROJECT UNSAVED"); session.Open(first);
                Check(app + ": switching retains the original live document and unsaved work", ReferenceEquals((object)doc, launcher.GetDocument(first, path)) && Get(app, doc).Contains("FIRST PROJECT UNSAVED"));
                session.SaveProject(); Check(app + ": save closes owned documents for both projects", launcher.OpenedDocuments.Count == 0);
            }
            using var resumeLauncher = new OfficeStudyApplicationLauncher(); var resumedOptions = Options("native-" + app, () => resumeLauncher);
            using (var resumed = new StudyPracticeSession(group, resumedOptions))
            {
                resumed.Open(second); dynamic doc = resumeLauncher.GetDocument(second, resumed.FilesFor(second).Document);
                Check(app + ": saved second project reopens with its answer", Get(app, doc).Contains("SECOND PROJECT UNSAVED")); resumed.SaveProject();
            }
            using var finalLauncher = new OfficeStudyApplicationLauncher();
            using var final = new StudyPracticeSession(group, Options("native-" + app, () => finalLauncher));
            final.Open(first); Check(app + ": save while visiting project 2 retains unopened project 1", Get(app, (dynamic)finalLauncher.GetDocument(first, final.FilesFor(first).Document)).Contains("FIRST PROJECT UNSAVED")); finalLauncher.CloseDocuments();
        }
    }
    static void Put(string app, dynamic doc, string marker) { if (app == "word") doc.Content.Text = marker; else if (app == "excel") doc.Worksheets[1].Range["A1"].Value2 = marker; else { dynamic slide = doc.Slides.Add(1, 12); slide.Shapes.AddTextbox(1, 10, 10, 300, 100).TextFrame.TextRange.Text = marker; } }
    static string Get(string app, dynamic doc) => app == "word" ? Com.Str((object)doc.Content.Text) : app == "excel" ? Com.Str((object)doc.Worksheets[1].Range["A1"].Value2) : Com.Str((object)doc.Slides[1].Shapes[1].TextFrame.TextRange.Text);
    sealed class Fake : IStudyApplicationLauncher
    {
        public readonly Dictionary<string, string> Content = new(); public string LastPath; public bool Closed;
        public IReadOnlyList<string> OpenDocumentPaths => Content.Keys.ToList();
        public void Open(Exam exam, string folder, string document) { LastPath = document; if (!Content.ContainsKey(document)) { if (!File.Exists(document)) File.WriteAllText(document, "PRISTINE"); Content[document] = File.ReadAllText(document); } }
        public void SaveDocuments(IReadOnlyDictionary<string,string> destinations) { foreach (var pair in destinations) if (Content.TryGetValue(pair.Key, out string text)) File.WriteAllText(pair.Value, text); }
        public void CloseDocuments() { Closed = true; Content.Clear(); }
        public void Dispose() { }
    }
}
