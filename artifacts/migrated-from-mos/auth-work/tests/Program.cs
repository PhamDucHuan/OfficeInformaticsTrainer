using MosTrainer.Accounts;
using MosTrainer.Models;
using MosTrainer.UI;
using System.Reflection;

internal static class Program
{
    private static int checks;

    [STAThread]
    private static void Main(string[] args)
    {
        Application.EnableVisualStyles();
        using var account = new AccountClient();
        account.Login(args[1], "word.only", Environment.GetEnvironmentVariable("MOS_TEST_PASSWORD")).GetAwaiter().GetResult();
        Check(account.Profile.Permissions.SequenceEqual(new[] { "mos-word" }), "Desktop receives the exact Webadmin permissions");
        var exams = ExamLoader.LoadAll(Path.Combine(args[0], "MosTrainer", "Exams"), new List<string>());
        foreach (string app in new[] { "word", "excel", "powerpoint" })
        {
            var exam = exams.First(e => e.ProgramKey == ExamPrograms.Mos && e.App == app);
            var access = account.Authorize(exam).GetAwaiter().GetResult();
            Check(access == (app == "word" ? AccessResult.Allowed : AccessResult.Denied), "Desktop start authorization for " + app);
        }
        foreach (string program in new[] { ExamPrograms.Basic, ExamPrograms.Advanced })
        {
            var exam = exams.First(e => e.ProgramKey == program);
            Check(account.Authorize(exam).GetAwaiter().GetResult() == AccessResult.Denied, "Desktop start denies " + program);
        }
        using var other = new AccountClient();
        other.Login(args[1], "mixed.user", Environment.GetEnvironmentVariable("MOS_TEST_PASSWORD")).GetAwaiter().GetResult();
        Check(other.Profile.StudyOptions().CheckpointRoot != account.Profile.StudyOptions().CheckpointRoot, "Separate checkpoints for sign-ins on the same machine");
        Check(other.Profile.HistoryPath(ExamPrograms.Mos) != account.Profile.HistoryPath(ExamPrograms.Mos), "Separate score history per account");
        using var form = new MainForm(Path.Combine(args[0], "MosTrainer", "Exams"), initialProgram: ExamPrograms.Advanced,
            initialOfficeVersion: "2019", studyLaunchOptions: account.Profile.StudyOptions(), accounts: account);
        form.Show();
        Application.DoEvents();
        var controls = All(form).ToList();
        Check(controls.Any(c => c.AccessibleName == "Chọn môn Word" && c.Visible), "Word card visible after signing in");
        Check(controls.Where(c => c.AccessibleName is "Chọn môn Excel" or "Chọn môn PowerPoint").All(c => !c.Visible), "Other MOS cards hidden");
        Check(controls.OfType<Button>().Where(b => b.Text.Contains("Thi CNTT")).All(b => !b.Visible), "CNTT navigation hidden for a Word-only account");
        typeof(MainForm).GetMethod("Filter", BindingFlags.NonPublic | BindingFlags.Instance).Invoke(form, new object[] { "excel" });
        Application.DoEvents();
        Check(!All(form).Any(c => c.Visible && c.AccessibleName?.StartsWith("Excel · Office") == true), "Direct navigation cannot reveal denied Excel papers");
        bool returnToLogin = false;
        form.FormClosed += (_, _) => returnToLogin = (bool)typeof(MainForm).GetProperty("SignOutRequested", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(form);
        controls.OfType<Button>().Single(c => c.Text == "Đăng xuất").PerformClick();
        Check(returnToLogin, "Sign-out requests return to login");
        account.Logout().GetAwaiter().GetResult();
        other.Logout().GetAwaiter().GetResult();
        Console.WriteLine($"{checks} desktop checks passed.");
    }

    private static IEnumerable<Control> All(Control root)
    {
        foreach (Control child in root.Controls)
        {
            yield return child;
            foreach (var nested in All(child)) yield return nested;
        }
    }

    private static void Check(bool condition, string label)
    {
        if (!condition) throw new InvalidOperationException(label);
        checks++;
        Console.WriteLine("OK " + label);
    }
}
