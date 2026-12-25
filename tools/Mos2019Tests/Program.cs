using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;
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
        string root = Path.GetFullPath(args[0]), source = Path.GetFullPath(args[1]), resources = Path.GetFullPath(args[2]);
        _output = Path.Combine(root, "artifacts", "mos-2019-import");
        Directory.CreateDirectory(_output);
        var errors = new List<string>();
        var all = ExamLoader.LoadAll(Path.Combine(root, "MosTrainer", "Exams"), errors);
        var bank = all.Where(e => e.OfficeVersionKey == OfficeVersions.Office2019).ToList();
        Check("All imported exams load without errors", errors.Count == 0 && bank.Count == 66);
        Check("Exactly 402 questions with guides, source references and reviewed criteria", bank.Sum(e => e.Tasks.Count) == 402 && bank.All(e => e.StudyOnly && e.TimeMinutes == 0 && e.Tasks.All(t => t.Text.Length > 0 && t.Hint.Length > 0 && t.SourceReference.Length > 0 && t.Checks.Count > 0 && new[]{"automatic","partial","review"}.Contains(t.GradingStatus))));
        Check("Original Office 365 exams remain graded and available", all.Count(e => e.OfficeVersionKey == OfficeVersions.Office365 && !e.StudyOnly && e.HasTemplate) == 3);
        foreach (string app in new[] { "word", "excel", "powerpoint" })
        foreach (string group in ExamCollections.All)
        {
            var projects = bank.Where(e => e.App == app && e.Category == group).OrderBy(e => e.ProjectNumber).ToList();
            int count = group == ExamCollections.Practice ? 8 : 7, questions = group == ExamCollections.Practice ? 8 : 5;
            Check($"{app}/{group}: complete project and question numbering", projects.Count == count && projects.Select(e => e.ProjectNumber).SequenceEqual(Enumerable.Range(1, count)) && projects.All(e => e.Tasks.Count == questions));
        }
        Check("Resource inventory: 22 practice starters and no guessed mock-test starter", bank.Count(e => e.HasTemplate) == 22 && bank.Where(e => e.Category != ExamCollections.Practice).All(e => !e.HasTemplate));
        Check("Missing PowerPoint 1 and 8 remain readable", bank.Where(e => e.App == "powerpoint" && e.Category == ExamCollections.Practice && !e.HasTemplate).Select(e => e.ProjectNumber).Order().SequenceEqual(new[] { 1, 8 }));
        CheckSource(bank, source);
        foreach (var exam in bank.Where(e => e.Category == ExamCollections.Practice))
        {
            string appName = exam.AppDisplay;
            string originalFolder = Path.Combine(resources, $"MOS {appName} 2019", $"Project {exam.ProjectNumber} MOS {appName} 2019");
            bool matches = Directory.EnumerateFiles(originalFolder, "*", SearchOption.AllDirectories).Where(f => !Path.GetFileName(f).StartsWith("~$")).All(f =>
            {
                string copy = Path.Combine(exam.ResourcesPath, Path.GetRelativePath(originalFolder, f));
                return File.Exists(copy) && SHA256.HashData(File.ReadAllBytes(f)).SequenceEqual(SHA256.HashData(File.ReadAllBytes(copy)));
            });
            Check($"{exam.Id}: all companion files match originals", matches);
        }
        var word4 = bank.Single(e => e.App == "word" && e.Category == ExamCollections.Practice && e.ProjectNumber == 4);
        var working = StudyWorkspace.Create(word4, outputRoot: Path.Combine(_output, "workspaces"));
        Check("Practice copy retains 3D companion and preserves starter", File.Exists(Path.Combine(working.Folder, "3D Objects", "Glasses.obj")) && working.Document != word4.TemplatePath && File.ReadAllBytes(working.Document).SequenceEqual(File.ReadAllBytes(word4.TemplatePath)));
        bool gradingRejected = false, savingRejected = false;
        try { Grader.GradeAll(word4, null); } catch (InvalidOperationException) { gradingRejected = true; }
        try { ResultStore.Save(word4, "TEST", true, new(), TimeSpan.Zero); } catch (InvalidOperationException) { savingRejected = true; }
        Check("Self-study cannot generate or save misleading scores", gradingRejected && savingRejected);

        foreach (var size in new[] { new Size(1000, 680), new Size(1180, 760) })
        {
            using var form = new MainForm(Path.Combine(root, "MosTrainer", "Exams"), studyLaunchOptions: new StudyLaunchOptions { LauncherFactory = () => new PreviewLauncher(), WorkspaceRoot = Path.Combine(_output, "preview-workspaces") });
            form.Show(); form.MinimumSize = Size.Empty; form.Size = size; Application.DoEvents();
            var versions = All(form).OfType<ComboBox>().Single(c => c.AccessibleName == "Phiên bản Office");
            var collectionButtons = All(form).OfType<Button>().Where(b => b.AccessibleName?.StartsWith("Lọc ") == true).ToList();
            versions.SelectedValue = OfficeVersions.Office2019; Application.DoEvents();
            Check($"Catalog/{size}: 2019 opens 24 practice projects", collectionButtons.Count == 3 && collectionButtons.All(b => b.Visible) && Tiles(form).Count == 24);
            foreach (string app in new[] { "word", "excel", "powerpoint" })
            foreach (string category in ExamCollections.All)
            {
                All(form).OfType<Button>().Single(b => (string)b.Tag == app).PerformClick();
                collectionButtons.Single(b => (string)b.Tag == category).PerformClick(); Application.DoEvents();
                var displayed = Tiles(form).Select(ExamOf).ToList();
                int expected = category == ExamCollections.Practice ? 8 : 1;
                Check($"Catalog/{size}/{app}/{category}: no other module or group leaks", displayed.Count == expected && displayed.All(e => e.App == app && e.Category == category && e.OfficeVersionKey == OfficeVersions.Office2019 && (category == ExamCollections.Practice || e.IsMosMock && e.MosProjects.Count == 7 && e.QuestionCount == 35)));
            }
            collectionButtons.Single(b => (string)b.Tag == ExamCollections.Practice).PerformClick();
            All(form).OfType<Button>().Single(b => (string)b.Tag == "word").PerformClick(); Application.DoEvents();
            SavePreview(form, $"catalog-word-{size.Width}.png");
            bool openedStudy = false;
            using (var closeStudy = new System.Windows.Forms.Timer { Interval = 100 })
            {
                closeStudy.Tick += (_, _) =>
                {
                    var modal = Application.OpenForms.OfType<StudyProjectForm>().FirstOrDefault();
                    if (modal == null) return;
                    openedStudy = All(modal).OfType<ComboBox>().Single().Items.Count == 8;
                    closeStudy.Stop(); modal.Close();
                };
                closeStudy.Start();
                ((Button)Tiles(form)[0]).PerformClick();
                All(form).OfType<Button>().Single(b => b.AccessibleName == "Làm bài").PerformClick();
            }
            Check($"Catalog/{size}: choosing a card then clicking Lam bai opens its full 8-project module", openedStudy);
            versions.SelectedValue = OfficeVersions.Office365;
            All(form).OfType<Button>().Single(b => (string)b.Tag == "all").PerformClick(); Application.DoEvents();
            Check($"Catalog/{size}: Office 365 keeps the three original cards", collectionButtons.All(b => !b.Visible) && Tiles(form).Count == 3 && Tiles(form).All(c => !ExamOf(c).StudyOnly));

            foreach (bool training in new[] { true, false })
            {
                var projects = bank.Where(e => e.App == "word" && e.Category == (training ? ExamCollections.Practice : ExamCollections.Mock1)).OrderBy(e => e.ProjectNumber).ToList();
                using var study = new StudyProjectForm(projects, projects[0], training);
                study.Show(); study.MinimumSize = Size.Empty; study.Size = size; Application.DoEvents();
                var controls = All(study).ToList();
                var project = controls.OfType<ComboBox>().Single();
                var questions = controls.OfType<ListBox>().Single();
                var text = controls.OfType<RichTextBox>().Single();
                var hint = controls.OfType<Button>().Single(b => b.Text == "Xem hướng dẫn");
                Check($"Study/{size}/training={training}: correct 8 or 7-project structure", project.Items.Count == projects.Count && questions.Items.Count == projects[0].Tasks.Count && text.Text == projects[0].Tasks[0].Text);
                Check($"Study/{size}/training={training}: hints follow mode", hint.Enabled == training);
                if (!training) controls.OfType<Button>().Single(b => b.Text == "Hoàn thành").PerformClick();
                else hint.PerformClick();
                Application.DoEvents();
                Check($"Study/{size}/training={training}: full guide available after request or finish", text.Text.Contains(projects[0].Tasks[0].Hint));
                project.SelectedIndex = projects.Count - 1; Application.DoEvents();
                questions.SelectedIndex = questions.Items.Count - 1; Application.DoEvents();
                Check($"Study/{size}/training={training}: last question of last project is reachable", text.Text.StartsWith(projects[^1].Tasks[^1].Text));
                Check($"Study/{size}/training={training}: question content remains usable", text.Height >= 100 && text.Width >= 350);
                SavePreview(study, $"study-word-{(training ? "practice" : "mock-1")}-{size.Width}.png");
            }
        }
        var missing = bank.Where(e => e.App == "powerpoint" && e.Category == ExamCollections.Practice).OrderBy(e => e.ProjectNumber).ToList();
        using (var study = new StudyProjectForm(missing, missing[0], true))
        {
            study.Show(); Application.DoEvents();
            Check("Missing starter keeps source questions available without a file-actions dropdown", !All(study).Any(c => c.AccessibleName == "Tệp bài làm") && All(study).OfType<ListBox>().Single().Items.Count == 8);
        }
        File.WriteAllText(Path.Combine(_output, "test-results.json"), JsonSerializer.Serialize(new { Total = Results.Count, Failures = _failures, Results }, new JsonSerializerOptions { WriteIndented = true }), new UTF8Encoding(false));
        Console.WriteLine($"DONE {Results.Count} checks, {_failures} failures.");
        return _failures == 0 ? 0 : 1;
    }

    private static void CheckSource(List<Exam> bank, string source)
    {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        using var zip = ZipFile.OpenRead(source);
        using var stream = zip.GetEntry("word/document.xml").Open();
        var paragraphs = XDocument.Load(stream).Descendants(w + "body").Single().Descendants(w + "p").Select(p => string.Concat(p.Descendants(w + "t").Select(t => t.Value)).Trim()).ToList();
        using var manifest = JsonDocument.Parse(File.ReadAllText(Path.Combine(_output, "import-manifest.json")));
        int checkedQuestions = 0;
        bool exact = true;
        foreach (var project in manifest.RootElement.GetProperty("sourceProjects").EnumerateArray())
        {
            string id = $"mos-2019-{project.GetProperty("App").GetString()}-{project.GetProperty("Category").GetString()}-{project.GetProperty("Number").GetInt32():00}";
            var exam = bank.Single(e => e.Id == id);
            foreach (var question in project.GetProperty("Tasks").EnumerateArray())
            {
                int index = question.GetProperty("Paragraph").GetInt32(), number = question.GetProperty("Number").GetInt32();
                string sourceText = paragraphs[index];
                if (!sourceText.Contains("Đề bài:")) sourceText = paragraphs[index + 1];
                sourceText = sourceText[(sourceText.IndexOf("Đề bài:", StringComparison.Ordinal) + 7)..].Trim();
                string guide = paragraphs.Skip(index + 1).First(p => p.StartsWith("Hướng dẫn:"))[10..].Trim();
                exact &= exam.Tasks[number - 1].Text == sourceText && exam.Tasks[number - 1].Hint.StartsWith(guide, StringComparison.Ordinal);
                checkedQuestions++;
            }
        }
        Check("All 402 question texts match the DOCX directly and guides retain source wording", exact && checkedQuestions == 402);
    }

    private static List<Control> Tiles(Control parent) => All(parent).Where(c => c.GetType().Name == "ExamTile").ToList();
    private static Exam ExamOf(Control tile) => (Exam)tile.GetType().GetProperty("Exam").GetValue(tile);
    private static IEnumerable<Control> All(Control parent)
    {
        foreach (Control child in parent.Controls) { yield return child; foreach (var nested in All(child)) yield return nested; }
    }
    private static void SavePreview(Form form, string name)
    {
        using var bitmap = new Bitmap(form.Width, form.Height);
        form.DrawToBitmap(bitmap, new Rectangle(Point.Empty, form.Size));
        bitmap.Save(Path.Combine(_output, name), System.Drawing.Imaging.ImageFormat.Png);
    }
    private static void Check(string name, bool pass)
    {
        Results.Add(new { name, pass }); if (!pass) _failures++;
        Console.WriteLine($"{(pass ? "OK" : "FAIL")} {name}");
    }
    private sealed class PreviewLauncher : IStudyApplicationLauncher
    {
        public void Open(Exam part, string folder, string document) { }
        public void Dispose() { }
    }
}
