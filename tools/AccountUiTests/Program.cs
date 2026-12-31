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
        typeof(MainForm).Assembly.GetType("MosTrainer.UiLanguage").GetProperty("English").SetValue(null, false);
        string configuration = Path.Combine(Path.GetTempPath(), "MosLoginTest-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(configuration);
        string endpointFile = Path.Combine(configuration, AccountClient.EndpointFileName);
        File.WriteAllText(endpointFile, args[1]);
        using var account = new AccountClient(configuration);
        VerifyLoginForm(account);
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
        using var other = new AccountClient(configuration);
        other.Login("mixed.user", Environment.GetEnvironmentVariable("MOS_TEST_PASSWORD")).GetAwaiter().GetResult();
        Check(other.Profile.StudyOptions().CheckpointRoot != account.Profile.StudyOptions().CheckpointRoot, "Separate checkpoints for sign-ins on the same machine");
        Check(other.Profile.HistoryPath(ExamPrograms.Mos) != account.Profile.HistoryPath(ExamPrograms.Mos), "Separate score history per account");
        using var form = new MainForm(Path.Combine(args[0], "MosTrainer", "Exams"), initialProgram: ExamPrograms.Advanced,
            initialOfficeVersion: "2019", studyLaunchOptions: account.Profile.StudyOptions(), accounts: account);
        form.Show();
        Application.DoEvents();
        var controls = All(form).ToList();
        var cards = controls.Where(c => c.Visible && c.GetType().Name == "MosAppCard").ToList();
        Check(cards.Count == 3 && cards.All(c => c.AccessibleName.StartsWith("Chọn môn Word ")), "Word cards visible for all three versions");
        Check(controls.Where(c => c.Name.StartsWith("mos-excel-") || c.Name.StartsWith("mos-powerpoint-")).All(c => !c.Visible), "Other MOS cards hidden");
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
        File.Delete(endpointFile);
        Directory.Delete(configuration);
        Console.WriteLine($"{checks} desktop checks passed.");
    }

    private static void VerifyLoginForm(AccountClient account)
    {
        var loginType = typeof(MainForm).Assembly.GetType("MosTrainer.UI.LoginForm");
        using var form = (Form)Activator.CreateInstance(loginType, account);
        var fields = All(form).OfType<TextBox>().ToList();
        Check(fields.Count == 2 && fields.Any(f => f.AccessibleName == "Tên đăng nhập") &&
            fields.Any(f => f.AccessibleName == "Mật khẩu" && f.UseSystemPasswordChar), "Login form contains only username and masked password");
        Check(!All(form).Any(c => c.Text.IndexOf("Webadmin", StringComparison.OrdinalIgnoreCase) >= 0), "Login form does not expose the admin site");
        using var timeout = new System.Windows.Forms.Timer { Interval = 5000 };
        timeout.Tick += (_, _) => { timeout.Stop(); form.Close(); };
        form.Shown += (_, _) =>
        {
            fields.Single(f => f.AccessibleName == "Tên đăng nhập").Text = "word.only";
            fields.Single(f => f.AccessibleName == "Mật khẩu").Text = Environment.GetEnvironmentVariable("MOS_TEST_PASSWORD");
            ((Button)form.AcceptButton).PerformClick();
            timeout.Start();
        };
        Check(form.ShowDialog() == DialogResult.OK, "Student signs in through the preconfigured learner endpoint");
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
