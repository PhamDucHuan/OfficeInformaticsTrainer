using System.Text.Json;
using System.Text.Encodings.Web;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.UI;

internal static class Program
{
    static IEnumerable<Control> All(Control root) { foreach (Control c in root.Controls) { yield return c; foreach (var item in All(c)) yield return item; } }
    static Button Button(Control root, string name) => All(root).OfType<Button>().Single(b => b.AccessibleName == name);
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2); Application.EnableVisualStyles();
        string root = Path.GetFullPath(args[0]), output = Path.GetFullPath(args[1]); Directory.CreateDirectory(output);
        var errors = new List<string>(); var rows = new List<object>(); int failures = 0;
        var bank = ExamLoader.LoadAll(Path.Combine(root, "MosTrainer", "Exams"), errors).Where(e => e.ProgramKey == "mos" && e.OfficeVersionKey == "2019").OrderBy(e => e.Id).ToList();
        foreach (var exam in bank)
        {
            bool hiddenDuringOpen = false;
            StudyProjectForm form = null;
            var fake = new Fake();
            fake.BeforeOpen = () => hiddenDuringOpen = !Button(form, "Chấm câu này").Visible && !All(form).OfType<RichTextBox>().Any(c => c.Visible);
            using (form = new StudyProjectForm(new[] { exam }, exam, exam.Category == "practice", launchOptions: new StudyLaunchOptions { LauncherFactory = () => fake, WorkspaceRoot = Path.Combine(output, "ui-work"), CheckpointRoot = Path.Combine(output, "ui-saved") }, startFresh: true))
            {
                form.Show(); Application.DoEvents();
                foreach (int i in Enumerable.Range(0, exam.Tasks.Count))
                {
                    try
                    {
                        Button(form, $"Câu {i+1}").PerformClick(); Application.DoEvents();
                        var check = Button(form, "Chấm câu này"); var save = Button(form, "Lưu project");
                        bool prompt = All(form).OfType<RichTextBox>().Any(c => c.Visible && c.Text == exam.Tasks[i].Prompt);
                        bool buttons = check.Visible && check.Enabled && save.Visible && check.Parent == save.Parent && check.Left >= save.Right;
                        bool passed = prompt && buttons && hiddenDuringOpen;
                        rows.Add(new { exam.Id, Question = i + 1, Passed = passed, PromptCorrect = prompt, HeaderCheckAvailable = buttons, HiddenBeforeOpen = hiddenDuringOpen, Mode = exam.Category == "practice" ? "training" : "testing", Method = "WinForms integration test; fake Office launcher, not desktop mouse/keyboard" });
                        if (!passed) failures++;
                    }
                    catch (Exception ex) { failures++; rows.Add(new { exam.Id, Question = i + 1, Passed = false, Error = ex.ToString() }); }
                }
                form.Close();
            }
            Console.WriteLine("UI PROJECT " + exam.Id);
        }
        File.WriteAllText(Path.Combine(output, "ui-audit.json"), JsonSerializer.Serialize(new { Total = rows.Count, Failures = failures, BankErrors = errors, Results = rows }, new JsonSerializerOptions { WriteIndented = true, Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping }));
        Console.WriteLine($"DONE {rows.Count} questions; {failures} UI failures"); return failures == 0 ? 0 : 1;
    }
    sealed class Fake : IStudyApplicationLauncher
    {
        public Action BeforeOpen;
        public void Open(Exam exam, string folder, string document) => BeforeOpen?.Invoke();
        public void Dispose() { }
    }
}
