using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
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
        string root = Path.GetFullPath(args[0]);
        _output = Path.Combine(root, "artifacts", "cntt-import");
        var errors = new List<string>();
        var exams = ExamLoader.LoadAll(Path.Combine(root, "MosTrainer", "Exams"), errors);
        Check("All exam sets load without errors", errors.Count == 0);
        Check("MOS keeps its 69 projects", exams.Count(e => e.ProgramKey == ExamPrograms.Mos) == 69);
        foreach (string program in new[] { ExamPrograms.Basic, ExamPrograms.Advanced })
        {
            var bank = exams.Where(e => e.ProgramKey == program).ToList();
            Check($"{program}: expected combined-set count", bank.Count == (program == ExamPrograms.Basic ? 5 : 24));
            Check($"{program}: exact section order and no separate Office project", bank.All(e => e.IsCombined && e.App == "combined" && e.Sections.Select(s => s.AppKey).SequenceEqual(CnttExamStructure.RequiredApps(program))));
            Check($"{program}: no unsupported automatic score", bank.All(e => e.StudyOnly));
            Check($"{program}: every supplied section has readable source text and existing image references", bank.SelectMany(e => e.Sections.SelectMany(s => s.Tasks.Select(t => (exam: e, task: t)))).All(pair => pair.task.Text.Length > 0 && pair.task.Images.Count > 0 && pair.task.Images.All(image => File.Exists(Path.Combine(pair.exam.Folder, image)))));
        }
        var basic5 = exams.Single(e => e.Id == "cntt-basic-de-05");
        Check("Basic test without Windows source marks that section empty", basic5.Sections[0].AppKey == "windows" && basic5.Sections[0].Tasks.Count == 0 && basic5.Sections.Skip(1).All(s => s.Tasks.Count > 0));
        using (var manifest = JsonDocument.Parse(File.ReadAllText(Path.Combine(_output, "import-manifest.json"))))
        {
            foreach (var set in manifest.RootElement.GetProperty("sets").EnumerateArray())
            {
                string id = set.GetProperty("id").GetString();
                var exam = exams.Single(e => e.Id == id);
                string source = set.GetProperty("source").GetString();
                string copy = Path.Combine(exam.ResourcesPath, Path.GetFileName(source));
                Check($"{id}: original PDF copy is byte-for-byte identical", File.Exists(copy) && SHA256.HashData(File.ReadAllBytes(source)).SequenceEqual(SHA256.HashData(File.ReadAllBytes(copy))));
            }
        }
        Check("Advanced supplementary scanned PDFs are preserved", Directory.GetFiles(Path.Combine(root, "MosTrainer", "Exams", "cntt-advanced", "tai-lieu-trac-nghiem"), "*.pdf").Length == 8);
        foreach (var size in new[] { new Size(1000, 680), new Size(1180, 760) })
        foreach (string program in new[] { ExamPrograms.Basic, ExamPrograms.Advanced })
        {
            using var main = new MainForm(Path.Combine(root, "MosTrainer", "Exams"), program, studyLaunchOptions: new StudyLaunchOptions { LauncherFactory = () => new PreviewLauncher(), WorkspaceRoot = Path.Combine(_output, "preview-workspaces") });
            main.Show(); main.MinimumSize = Size.Empty; main.Size = size; Application.DoEvents();
            var controls = All(main).ToList();
            var tiles = Tiles(main);
            Check($"{size}/{program}: catalog lists complete sets", tiles.Count == (program == ExamPrograms.Basic ? 5 : 24) && tiles.All(tile => ExamOf(tile).IsCombined));
            Check($"{size}/{program}: individual application and version filters are hidden", controls.OfType<Button>().Where(b => b.Tag is string key && key is "word" or "excel" or "powerpoint").All(b => !b.Visible) && controls.OfType<ComboBox>().All(c => !c.Visible));
            Check($"{size}/{program}: Windows appears only for Basic", controls.Any(c => c.Visible && c.Text == "⊞   Windows") == (program == ExamPrograms.Basic));
            SavePreview(main, $"catalog-{program}-{size.Width}.png");
            bool opened = false;
            using (var closer = new System.Windows.Forms.Timer { Interval = 100 })
            {
                closer.Tick += (_, _) =>
                {
                    var study = Application.OpenForms.OfType<StudyProjectForm>().FirstOrDefault();
                    if (study == null) return;
                    var selector = All(study).OfType<ComboBox>().Single(c => c.AccessibleName == "Phần trong bộ đề CNTT");
                    opened = selector.Items.Count == CnttExamStructure.RequiredApps(program).Count;
                    closer.Stop(); study.Close();
                };
                closer.Start(); ((Button)tiles[0]).PerformClick();
                All(main).OfType<Button>().Single(b => b.AccessibleName == "Làm bài").PerformClick();
            }
            Check($"{size}/{program}: one set opens all required sections together", opened);

            var selected = exams.First(e => e.ProgramKey == program);
            var parts = selected.Sections.Select((s, i) => s.ToStudyExam(selected, i)).ToList();
            using var suite = new StudyProjectForm(parts, parts[0], true, selected);
            suite.Show(); suite.MinimumSize = Size.Empty; suite.Size = size; Application.DoEvents();
            foreach (var part in parts)
            {
                var tab = All(suite).OfType<Button>().Single(b => b.AccessibleName == part.Title);
                tab.PerformClick(); Application.DoEvents();
                Check($"{size}/{program}/{part.App}: section switch changes the actual requirements", All(suite).OfType<RichTextBox>().Single().Text.StartsWith(part.Tasks[0].Text) && All(suite).OfType<ListBox>().Single().Items.Count > 0);
                Check($"{size}/{program}/{part.App}: authoritative source image is shown", All(suite).OfType<PictureBox>().Any(p => p.Visible && p.Image != null) && All(suite).OfType<TabControl>().Single().SelectedTab.Text == "Mẫu đề gốc");
                Check($"{size}/{program}/{part.App}: image reading viewport has usable height", All(suite).OfType<PictureBox>().Single(p => p.Visible && p.Image != null).Parent.ClientSize.Height >= 160);
                if (part.App == "windows") Check($"{size}: Windows does not launch an Office application", All(suite).OfType<Button>().Where(b => b.Text is "Mở file thực hành" or "Chọn file thực hành…" or "Chọn file bài làm…").All(b => !b.Visible));
            }
            SavePreview(suite, $"suite-{program}-{size.Width}.png");
            Check($"{size}/{program}: action buttons remain inside their containers", All(suite).OfType<Button>().Where(b => b.Visible).All(b => b.Parent.ClientRectangle.Contains(b.Bounds)));
            All(suite).OfType<Button>().Single(b => b.Text == "Đánh dấu đã làm").PerformClick();
            var first = All(suite).OfType<Button>().Single(b => b.AccessibleName == parts[0].Title);
            first.PerformClick(); Application.DoEvents();
            All(suite).OfType<Button>().Single(b => b.AccessibleName == parts[^1].Title).PerformClick(); Application.DoEvents();
            Check($"{size}/{program}: progress survives section switching", All(suite).OfType<Button>().Any(b => b.Text == "Bỏ dấu đã làm"));
        }
        var missingParts = basic5.Sections.Select((s, i) => s.ToStudyExam(basic5, i)).ToList();
        using (var missing = new StudyProjectForm(missingParts, missingParts[0], true, basic5))
        {
            missing.Show(); Application.DoEvents();
            Check("Missing Windows source has an honest empty state and no fake questions", All(missing).OfType<RichTextBox>().Single().Text.Contains("Chưa có câu hỏi") && All(missing).OfType<ListBox>().Single().Items.Count == 0);
            All(missing).OfType<Button>().Single(b => b.AccessibleName == missingParts[1].Title).PerformClick(); Application.DoEvents();
            Check("A missing section does not block the supplied Word section", All(missing).OfType<PictureBox>().Any(p => p.Image != null));
        }
        var legacySource = exams.Single(e => e.Id == "word-01");
        var legacy = new Exam { Id = "legacy-cntt", Program = ExamPrograms.Basic, App = "word", Title = "Đề CNTT cũ", Tasks = legacySource.Tasks, Folder = legacySource.Folder, Template = legacySource.Template };
        CnttExamStructure.Prepare(legacy);
        var legacyParts = legacy.Sections.Select((section, index) => section.ToStudyExam(legacy, index)).ToList();
        using (var study = new StudyProjectForm(legacyParts, legacyParts[1], true, legacy))
        {
            study.Show(); Application.DoEvents();
            var list = All(study).OfType<ListBox>().Single();
            list.SelectedIndex = list.Items.Count - 1; Application.DoEvents();
            Check("Legacy CNTT questions remain selectable through the last original question", list.Visible && list.Items.Count == 7 && All(study).OfType<RichTextBox>().Single().Text.StartsWith(legacySource.Tasks[^1].Text));
            Check("Legacy CNTT guides remain available in the combined reader", All(study).OfType<Button>().Any(button => button.Visible && button.Enabled && button.Text == "Xem hướng dẫn"));
        }
        File.WriteAllText(Path.Combine(_output, "test-results.json"), JsonSerializer.Serialize(new { Total = Results.Count, Failures = _failures, Results }, new JsonSerializerOptions { WriteIndented = true }), new UTF8Encoding(false));
        Console.WriteLine($"DONE {Results.Count} checks; {_failures} failures.");
        return _failures == 0 ? 0 : 1;
    }
    private static IEnumerable<Control> All(Control parent) { foreach (Control child in parent.Controls) { yield return child; foreach (var nested in All(child)) yield return nested; } }
    private static List<Control> Tiles(Control parent) => All(parent).Where(c => c.GetType().Name == "ExamTile").ToList();
    private static Exam ExamOf(Control tile) => (Exam)tile.GetType().GetProperty("Exam").GetValue(tile);
    private static void SavePreview(Form form, string name) { using var image = new Bitmap(form.Width, form.Height); form.DrawToBitmap(image, new Rectangle(Point.Empty, form.Size)); image.Save(Path.Combine(_output, name), System.Drawing.Imaging.ImageFormat.Png); }
    private static void Check(string name, bool pass) { Results.Add(new { name, pass }); if (!pass) _failures++; Console.WriteLine($"{(pass ? "OK" : "FAIL")} {name}"); }
    private sealed class PreviewLauncher : IStudyApplicationLauncher
    {
        public void Open(Exam part, string folder, string document) { }
        public void Dispose() { }
    }
}
