namespace MosTrainer;

internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
#if NETFRAMEWORK
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
#else
        ApplicationConfiguration.Initialize();
#endif
        string ReadOption(string flag, string fallback)
        {
            int index = Array.IndexOf(args, flag);
            return index >= 0 && index + 1 < args.Length ? args[index + 1] : fallback;
        }
        string requestedVersion = ReadOption("--office-version", Models.OfficeVersions.Office365);
        string version = Models.OfficeVersions.IsKnown(requestedVersion) ? Models.OfficeVersions.Normalize(requestedVersion) : Models.OfficeVersions.Office365;
        string requestedProgram = ReadOption("--program", Models.ExamPrograms.Mos);
        string program = Models.ExamPrograms.IsKnown(requestedProgram) ? Models.ExamPrograms.Normalize(requestedProgram) : Models.ExamPrograms.Mos;
        while (true)
        {
            using var accounts = new Accounts.AccountClient();
            using var login = new UI.LoginForm(accounts);
            if (login.ShowDialog() != DialogResult.OK) return;
            _ = accounts.RetryScoresAsync();
            var selection = (Program: program, Office: version, App: "all", Collection: Models.ExamCollections.Practice);
            FormWindowState windowState = FormWindowState.Normal;
            Rectangle windowBounds = Rectangle.Empty;
            while (true)
            {
                using var main = new UI.MainForm(initialProgram: selection.Program, initialOfficeVersion: selection.Office,
                    studyLaunchOptions: accounts.Profile.StudyOptions(), accounts: accounts);
                var previousSelection = selection;
                main.Load += (_, _) => main.RestoreCatalog(previousSelection.App, previousSelection.Collection);
                if (!windowBounds.IsEmpty)
                {
                    main.StartPosition = FormStartPosition.Manual;
                    main.Bounds = windowBounds;
                    main.WindowState = windowState;
                }
                main.FormClosing += (_, _) =>
                {
                    windowState = main.WindowState;
                    windowBounds = windowState == FormWindowState.Normal ? main.Bounds : main.RestoreBounds;
                };
                Application.Run(main);
                if (main.LanguageChanged)
                {
                    selection = main.CatalogSelection;
                    continue;
                }
                accounts.Logout().GetAwaiter().GetResult();
                if (!main.SignOutRequested) return;
                break;
            }
        }
    }
}
