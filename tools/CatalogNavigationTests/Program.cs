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
        _output = Path.Combine(root, "artifacts", "catalog-navigation-tests");
        Directory.CreateDirectory(_output);
        var errors = new List<string>();
        var exams = ExamLoader.LoadAll(Path.Combine(root, "MosTrainer", "Exams"), errors);
        if (errors.Count > 0) throw new InvalidDataException(string.Join("\n", errors));
        var gradedExam = exams.Single(e => e.Id == "word-01");
        var scores = gradedExam.Tasks.Select((task, index) => new TaskResult { Task = task, Index = index, Passed = index < 5 }).ToList();
        string history = Path.Combine(_output, "history.csv");
        File.WriteAllText(history, "Thời điểm,Học viên,Môn,Dự án,Chế độ,Điểm,Kết quả,Thời gian làm bài,Chi tiết\n\"2026-12-04\",\"TEST UI\",\"Word\",\"Bài kiểm tra mẫu\",\"Thi thử\",\"714\",\"Đạt\",\"12:30\",\"C1:Đ\"\n", new UTF8Encoding(true));

        foreach (var size in new[] { new Size(1000, 680), new Size(1180, 760), new Size(1366, 768) })
        {
            using var main = new MainForm(Path.Combine(root, "MosTrainer", "Exams"), initialOfficeVersion: OfficeVersions.Office2019, studyLaunchOptions: new StudyLaunchOptions { LauncherFactory = () => new PreviewLauncher(), WorkspaceRoot = Path.Combine(_output, "preview-workspaces") });
            main.Show(); main.MinimumSize = Size.Empty; main.Size = size; Application.DoEvents();
            int formsBefore = Application.OpenForms.Count;
            foreach (string app in new[] { "word", "excel", "powerpoint" })
            {
                All(main).OfType<Button>().Single(b => (string)b.Tag == app).PerformClick();
                string previousId = null;
                foreach (string category in new[] { ExamCollections.Practice, ExamCollections.Mock1, ExamCollections.Mock2, ExamCollections.Practice })
                {
                    var button = All(main).OfType<Button>().Single(b => b.AccessibleName == "Lọc " + ExamCollections.Display(category));
                    button.PerformClick(); Application.DoEvents();
                    var visible = Tiles(main).Select(ExamOf).ToList();
                    int expected = category == ExamCollections.Practice ? 8 : 1;
                    Check($"{size}/{app}/{category}: clicking filter changes actual project IDs", visible.Count == expected && visible.All(e => e.App == app && e.Category == category) && visible[0].Id != previousId);
                    previousId = visible[0].Id;
                    string prefix = category == ExamCollections.Practice ? "Bài ôn " : ExamCollections.Display(category) + " – Project ";
                    Check($"{size}/{app}/{category}: numbered cards and visible group heading", (category == ExamCollections.Practice ? visible.Select((e, i) => e.NumberedTitle.StartsWith(prefix + (i + 1))).All(valid => valid) : visible.All(e => e.IsMosMock && e.MosProjects.Count == 7 && e.QuestionCount == 35)) && All(main).OfType<Label>().Any(l => l.Visible && l.Text.Contains(ExamCollections.Display(category) + ": " + expected)));
                    if (app == "word" && category != ExamCollections.Practice) SavePreview(main, $"filter-{category}-{size.Width}.png");
                }
            }
            var selectedIds = Tiles(main).Select(c => ExamOf(c).Id).ToList();
            All(main).OfType<Button>().Single(b => b.Text.StartsWith("◷")).PerformClick(); Application.DoEvents();
            Check($"{size}: history navigation stays inside the main window", Application.OpenForms.Count == formsBefore && All(main).OfType<HistoryView>().Single().FindForm() == main);
            All(main).OfType<HistoryView>().Single().ReturnButton.PerformClick(); Application.DoEvents();
            Check($"{size}: history back restores the same filters", Tiles(main).Select(c => ExamOf(c).Id).SequenceEqual(selectedIds) && !All(main).OfType<HistoryView>().Any());
            main.ShowHistory(history); Application.DoEvents();
            Check($"{size}: embedded history reads existing scores", All(main).OfType<HistoryView>().Single().Controls.Count > 0 && All(main).OfType<ListView>().Single(l => l.Visible).Items.Count == 1 && Application.OpenForms.Count == formsBefore);
            var historyList = All(main).OfType<ListView>().Single(l => l.Visible);
            Check($"{size}: history prioritizes visible score and pass status", historyList.Columns[5].DisplayIndex <= 3 && historyList.Columns[6].DisplayIndex <= 3);
            SavePreview(main, $"history-inline-{size.Width}.png");
            main.ShowExamResult(gradedExam, "TEST UI", scores, TimeSpan.FromMinutes(12.5)); Application.DoEvents();
            Check($"{size}: result replaces history without any new Form", Application.OpenForms.Count == formsBefore && !All(main).OfType<HistoryView>().Any() && All(main).OfType<ResultView>().Single().FindForm() == main && All(main).Any(c => c.Visible && c.Text == "71 / 100"));
            var resultScore = All(main).OfType<Label>().Single(l => l.Text == "71 / 100");
            Check($"{size}: embedded score fits the available width", TextRenderer.MeasureText("100 / 100", resultScore.Font).Width <= resultScore.ClientSize.Width);
            Check($"{size}: result question list has room and the page can scroll", All(main).OfType<ListView>().Single().Height >= 100 && All(main).OfType<ResultView>().Single().AutoScroll);
            SavePreview(main, $"result-inline-{size.Width}.png");
            All(main).OfType<ResultView>().Single().ReturnButton.PerformClick(); Application.DoEvents();
            Check($"{size}: result back restores catalog without closing the app", !main.IsDisposed && Application.OpenForms.Count == formsBefore && Tiles(main).Select(c => ExamOf(c).Id).SequenceEqual(selectedIds));

            All(main).OfType<Button>().Single(b => (string)b.Tag == "word").PerformClick();
            All(main).OfType<Button>().Single(b => (string)b.Tag == ExamCollections.Mock1).PerformClick(); Application.DoEvents();
            bool mockModeCorrect = false;
            using (var closeModal = new System.Windows.Forms.Timer { Interval = 100 })
            {
                closeModal.Tick += (_, _) =>
                {
                    var study = Application.OpenForms.OfType<StudyProjectForm>().FirstOrDefault();
                    if (study == null) return;
                    var project = All(study).OfType<ComboBox>().Single();
                    mockModeCorrect = project.Items.Count == 7 && ((Exam)project.SelectedItem).NumberedTitle == "Bài thi thử 1 – Project 1" && !All(study).OfType<Button>().Single(b => b.Text == "Xem hướng dẫn").Enabled;
                    closeModal.Stop(); study.Close();
                };
                closeModal.Start();
                ((Button)Tiles(main)[0]).PerformClick();
                All(main).OfType<Button>().Single(b => b.AccessibleName == "Làm bài").PerformClick();
            }
            Check($"{size}: Lam bai opens selected mock projects with answers initially hidden", mockModeCorrect);
        }
        File.WriteAllText(Path.Combine(_output, "results.json"), JsonSerializer.Serialize(new { Total = Results.Count, Failures = _failures, Results }, new JsonSerializerOptions { WriteIndented = true }), new UTF8Encoding(false));
        Console.WriteLine($"DONE {Results.Count} checks; {_failures} failures.");
        return _failures == 0 ? 0 : 1;
    }

    private static IEnumerable<Control> All(Control parent)
    {
        foreach (Control child in parent.Controls) { yield return child; foreach (var nested in All(child)) yield return nested; }
    }
    private static List<Control> Tiles(Control parent) => All(parent).Where(c => c.GetType().Name == "ExamTile").ToList();
    private static Exam ExamOf(Control tile) => (Exam)tile.GetType().GetProperty("Exam").GetValue(tile);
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
