using MosTrainer.UI;
using MosTrainer.Models;
using MosTrainer.Grading;
using MosTrainer.Office;
using System.Text;

internal static class Program
{
    static int checks, failed;
    static string output, lang;
    static IEnumerable<Control> All(Control root)
    {
        foreach (Control child in root.Controls)
        {
            yield return child;
            foreach (var nested in All(child)) yield return nested;
        }
    }
    static void Check(string name, bool pass)
    {
        checks++;
        if (!pass) { failed++; Console.WriteLine($"FAIL {lang} {name}"); }
    }
    static void Snap(Form form, string name)
    {
        Application.DoEvents();
        using var image = new Bitmap(form.Width, form.Height);
        form.DrawToBitmap(image, new Rectangle(Point.Empty, form.Size));
        image.Save(Path.Combine(output, lang + "-" + name + ".png"));
    }
    [STAThread]
    static int Main(string[] args)
    {
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
        Application.EnableVisualStyles();
        string root = Path.GetFullPath(args[0]);
        output = Path.Combine(Environment.GetEnvironmentVariable("MOS_BUILD_ROOT") ?? Path.Combine(root, "artifacts"), "review-ui", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(output);
        string folder = Path.Combine(root, "MosTrainer", "Exams");
        string css = File.ReadAllText(Path.Combine(root, "Webadmin", "public", "theme.css"));
        using (var theme = new StreamReader(typeof(MainForm).Assembly.GetManifestResourceStream("MosTrainer.theme.css")))
            Check("Windows embeds the Webadmin theme", theme.ReadToEnd() == css);
        Color Shared(string name) => ColorTranslator.FromHtml(System.Text.RegularExpressions.Regex.Match(
            css, "--" + name + @"\s*:\s*(#[a-fA-F0-9]{6})").Groups[1].Value);
        var errors = new List<string>();
        var bank = ExamLoader.LoadAll(folder, errors);
        Check("load", errors.Count == 0);
        foreach (bool en in new[]{false, true})
        {
            typeof(MainForm).Assembly.GetType("MosTrainer.UiLanguage").GetProperty("English").SetValue(null, en);
            lang = en ? "en" : "vi";
            var exam = bank.First(e => e.OfficeVersionKey == "2016" && e.App == "word" && e.Tasks.Count >= 20);
            var results = exam.Tasks.Select((t,i) => new TaskResult { Index = i, Task = t, Passed = i > 2, RequiresReview = i == 1,
                Messages = { i == 0 ? "Chưa tìm thấy ngắt phần Next Page trước đoạn được yêu cầu. Kiểm tra vị trí ngắt phần trên trang đầu tiên của tài liệu." :
                    i == 1 ? "Đối chiếu bố cục trang đầu với tệp PDF mẫu. Kiểm tra lề trang, vị trí tiêu đề và khoảng cách giữa các đoạn." :
                    i == 2 ? "Kiểm tra lại định dạng trên trang đầu." : "Đã đáp ứng yêu cầu." } }).ToList();
            using var main = new MainForm(folder, initialOfficeVersion:"2016") { ShowInTaskbar = false, Opacity = 0, Size = new Size(960,620) };
            using (var login = (Form)Activator.CreateInstance(typeof(MainForm).Assembly.GetType("MosTrainer.UI.LoginForm"), new object[] { null }))
            {
                login.ShowInTaskbar = false;
                login.Opacity = 0;
                login.Show();
                Snap(login, "login");
                var fields = All(login).OfType<TextBox>().ToArray();
                var secret = fields.Single(f => f.UseSystemPasswordChar);
                var reveal = All(login).OfType<CheckBox>().Single();
                reveal.Checked = true;
                Check("login reveals only on request", !secret.UseSystemPasswordChar);
                reveal.Checked = false;
                login.Size = login.MinimumSize;
                Snap(login, "login-small");
                Check("compact login fits", fields.Length == 2 && secret.UseSystemPasswordChar &&
                    All(login).Where(c => c.Visible && c is Button).All(c => login.ClientRectangle.Contains(login.RectangleToClient(c.RectangleToScreen(c.ClientRectangle)))));
            }
            using (var settings = (Form)Activator.CreateInstance(typeof(MainForm).Assembly.GetType("MosTrainer.UI.Mos2016SettingsDialog")))
            {
                settings.Opacity = 0;
                settings.ShowInTaskbar = false;
                settings.Show();
                Snap(settings, "settings");
                var path = All(settings).OfType<TextBox>().Single();
                Check("MOS 2016 settings show the selected root", path.ReadOnly && path.Text == Mos2016FolderSettings.Folder);
                Check("settings actions fit", All(settings).OfType<Button>().Count(b => b.Visible &&
                    b.Parent.ClientRectangle.Contains(b.Bounds)) == 4);
            }
            main.Show();
            Snap(main, "home");
            var query = All(main).OfType<TextBox>().Single(t => t.AccessibleName == (en ? "Search MOS exams" : "Tìm kiếm bài thi MOS"));
            Check("home search usable", query.Visible && query.Width >= 120 && query.Height > 10 &&
                main.ClientRectangle.Contains(main.RectangleToClient(query.Parent.RectangleToScreen(query.Parent.ClientRectangle))));
            var subjects = All(main).OfType<Button>().Where(b => b.Visible && b.GetType().Name == "MosAppCard").ToList();
            Check("three versions with three applications each", subjects.Count == 9 && subjects.Select(b => b.Name).Distinct().Count() == 9 &&
                subjects.All(b => b.Left >= 0 && b.Right <= b.Parent.Width) && subjects.GroupBy(b => b.Top).All(row => row.Count() == 3));
            Check("no version combo", !All(main).OfType<ComboBox>().Any(c => c.AccessibleName is "Phiên bản Office" or "Office version"));
            Button Named(string name) => All(main).OfType<Button>().Single(b => b.Name == name && b.Visible);
            int TileCount() => All(main).Count(c => c.Visible && c.GetType().Name == "ExamTile");
            var banner = All(main).Single(c => c.GetType().Name == "WorkspaceBanner");
            var versions = All(main).OfType<Panel>().Single(c => c.Name == "mos-versions");
            Point bannerStart = banner.PointToScreen(Point.Empty);
            Point queryStart = query.PointToScreen(Point.Empty);
            Check("fixed banner above scrollable versions", banner.Visible && banner.Text == (en ? "MOS practice" : "Luyện thi MOS") &&
                bannerStart.Y + banner.Height <= queryStart.Y && versions.VerticalScroll.Visible && !versions.HorizontalScroll.Visible);
            versions.AutoScrollPosition = new Point(0, versions.VerticalScroll.Maximum);
            Snap(main, "home-scrolled");
            var last = Named("mos-powerpoint-2016");
            Check("scroll reaches 2016 without moving header", versions.AutoScrollPosition.Y < 0 &&
                versions.ClientRectangle.Contains(versions.RectangleToClient(last.RectangleToScreen(last.ClientRectangle))) &&
                query.PointToScreen(Point.Empty) == queryStart && banner.PointToScreen(Point.Empty) == bannerStart);
            Named("group-by-app").PerformClick();
            Check("grouping returns to top", versions.AutoScrollPosition.Y == 0);
            Check("grouping by subject", subjects.GroupBy(b => b.Tag).All(g => g.Select(b => b.Top).Distinct().Count() == 1));
            Snap(main, "by-subject");
            Named("group-by-version").PerformClick();
            Check("grouping by version", subjects.GroupBy(b => b.Name.Split('-').Last()).All(g => g.Select(b => b.Top).Distinct().Count() == 1));
            Named("word").PerformClick();
            Check("sidebar offers every Word version", subjects.Count(b => b.Visible) == 3 && subjects.Where(b => b.Visible).All(b => (string)b.Tag == "word"));
            Named("mos-word-365").PerformClick();
            Check("banner only on home", !banner.Visible && !versions.Visible);
            Check("365 opens from the home grid", TileCount() == 1 && query.TextLength == 0);
            Named("mos-home").PerformClick();
            Named("mos-excel-2019").PerformClick();
            Check("2019 practice and mock exams", TileCount() == 8 && All(main).OfType<Button>().Count(b => b.Visible && b.Tag is "mock-1" or "mock-2") == 2);
            Named("mos-home").PerformClick();
            main.Size = new Size(1500,900);
            Snap(main, "home-wide");
            main.Size = main.MinimumSize;
            Named("mos-word-2016").PerformClick();
            Check("2016 Word from the same grid", TileCount() == 67);
            Snap(main, "catalog");
            var file = Path.Combine(output, lang + ".csv");
            main.ShowHistory(file);
            var view = All(main).OfType<HistoryView>().Single();
            var list = All(view).OfType<ListView>().Single();
            Check("history uses shared action", view.ReturnButton.BackColor == Shared("brand"));
            Check("empty history", !list.Visible);
            const string header = "Date,Name,App,Project,Mode,Score,Result,Duration,Details\n";
            const string row = "2026-01-15 13:52,Nguyễn Minh Anh,PowerPoint,Bài ôn 8 – MOSWC 2020,Luyện tập,88 / 100,Đạt,00:18:53,C1:Đ C2:S\n";
            File.WriteAllText(file, header + row + "short,row\n", Encoding.UTF8);
            main.ShowHistory(file);
            view = All(main).OfType<HistoryView>().Single();
            list = All(view).OfType<ListView>().Single();
            var search = All(view).OfType<TextBox>().Single(t => !t.ReadOnly);
            Snap(main, "read-error");
            Check("malformed history never shows partial data", !list.Visible && !search.Enabled);
            File.WriteAllText(file, header + row + row.Replace("Minh Anh","Kim Ngân").Replace("Luyện tập","Thi thử").Replace("88 / 100,Đạt","640 / 1000,Không đạt"), Encoding.UTF8);
            var reload = All(view).OfType<Button>().FirstOrDefault(b => b.Text == (en ? "Reload" : "Tải lại"));
            reload?.PerformClick();
            Check("retry after repair", list.Items.Count == 2 && search.Enabled);
            Snap(main, "history");
            Check("search frame fits the filter bar", search.Parent.Parent.ClientRectangle.Contains(search.Parent.Bounds));
            Check("compact history date follows verdict", list.Columns[0].DisplayIndex > list.Columns[6].DisplayIndex);
            Check("student in first visible column", list.Columns[1].DisplayIndex == 0);
            main.Size = new Size(1620, 900);
            Snap(main, "history-wide");
            main.Size = main.MinimumSize;
            Snap(main, "history-compact");
            Check("full attempt details", All(view).OfType<RichTextBox>().Single().Text.Contains("00:18:53"));
            search.Text = en ? "Practice" : "Luyện tập";
            Check("search displayed mode", list.Items.Count == 1);
            search.Text = en ? "Fail" : "Không đạt";
            Check("search actual failed verdict", list.Items.Count == 1 && list.Items[0].SubItems[6].Text == search.Text);
            search.Text = "xyzxyz";
            Check("empty filter", !list.Visible);
            All(view).OfType<Button>().FirstOrDefault(b => b.Text == (en ? "Clear" : "Xóa lọc"))?.PerformClick();
            Check("clear restores rows", list.Items.Count == 2);
            main.ShowExamResult(exam, "Nguyễn Minh Anh", results, new TimeSpan(1,12,25));
            Snap(main, "results");
            var result = All(main).OfType<ResultView>().Single();
            list = All(result).OfType<ListView>().Single();
            Check("single result and readable feedback", !list.MultiSelect && All(result).OfType<RichTextBox>().Single().Text.Contains(results[0].Messages[0]));
            Check("exam uses shared action and detail", result.ReturnButton.BackColor == Shared("brand")
                && All(result).OfType<RichTextBox>().Single().BackColor == Shared("brand-light"));
            Check("translated score verdict", All(result).OfType<Label>().Any(c=>c.Text == (en ? "PASS" : "ĐẠT")));
            var title = All(result).OfType<Label>().Single(l=>l.Text == (en ? "Exam results" : "Kết quả bài kiểm tra"));
            Check("title clears exam description", !title.Bounds.IntersectsWith(title.Parent.Controls.OfType<Label>().Single(c=>c!=title).Bounds));
            Check("return fits without page scroll", !result.VerticalScroll.Visible);
            main.Size = new Size(1366,768);
            Snap(main, "wide");
            result.ReturnButton.PerformClick();
            Check("catalog returns", !result.Visible || result.IsDisposed);

            string retained = Path.Combine(output, new string('x', 90), "Bài nộp");
            var submission = new StudySubmission(exam, retained, TimeSpan.Zero,
                new[] { new SubmittedProject(exam, null) }, () => throw new IOException("UI fixture error"));
            typeof(MainForm).GetMethod("GradeSubmission", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)
                .Invoke(main, new object[] { submission, en });
            var timer = System.Diagnostics.Stopwatch.StartNew();
            while (!main.Enabled && timer.ElapsedMilliseconds < 5000) { Application.DoEvents(); Thread.Sleep(10); }
            var failure = All(main).OfType<RichTextBox>().FirstOrDefault(box=>box.Visible && box.Text.Contains("UI fixture error"));
            Check("grading error preserves copyable path", main.Enabled && failure != null && failure.ReadOnly && failure.Text.Contains(retained));
            Snap(main, "grading-error");
            ((Button)main.CancelButton).PerformClick();
            Check("retry navigation after grading error", failure?.IsDisposed == true);

            var checks = results.Select(r => new QuestionCheckResult(r.RequiresReview ? null : r.Passed, r.Messages[0], r)).ToArray();
            var type = typeof(MainForm).Assembly.GetType("MosTrainer.UI.ProjectResultsDialog");
            using var project = (Form)Activator.CreateInstance(type, exam, checks, true);
            project.ShowInTaskbar = false;
            project.Opacity = 0;
            project.Show();
            list = All(project).OfType<ListView>().Single();
            list.Items[1].Selected = true;
            Snap(project, "project");
            Check("project uses shared detail", All(project).OfType<RichTextBox>().Single().BackColor == Shared("brand-light"));
            Check("full selected feedback", All(project).OfType<RichTextBox>().Single().Text.Contains(results[1].Messages[0]));
            All(project).OfType<Button>().Single(b => b.DialogResult == DialogResult.Yes).PerformClick();
            Check("next project", project.DialogResult == DialogResult.Yes);

            var imageType = typeof(MainForm).Assembly.GetType("MosTrainer.UI.ReferenceImageView");
            using var images = (Control)Activator.CreateInstance(imageType);
            using var host = new Form { ClientSize = new Size(285, 320), ShowInTaskbar = false, Opacity = 0 };
            host.Controls.Add(images);
            host.Show();
            string source = Path.Combine(output, lang + "-project.png");
            imageType.GetMethod("SetImages").Invoke(images, new object[] { new[] {source, source} });
            var pages = All(host).OfType<ComboBox>().Single(c=>c.Items.Count == 2);
            var zoom = All(host).OfType<ComboBox>().Single(c=>c.Items.Count == 4);
            var picture = All(host).OfType<PictureBox>().Single();
            int originalWidth = picture.Width;
            pages.SelectedIndex = 1;
            zoom.SelectedIndex = 3;
            Check("reference page and language", picture.AccessibleName == (en ? "Image 2/2" : "Hình 2/2"));
            Check("reference zoom and narrow controls", picture.Width > originalWidth && zoom.Right <= zoom.Parent.ClientSize.Width);
            imageType.GetMethod("SetImages").Invoke(images, new object[] { Array.Empty<string>() });
            Check("no stale reference image", picture.Image == null);

            var demo = new Exam { Id = "demo", Title = "Bài ôn 8 – MOSWC 2020", Tasks = new() {
                new ExamTask { Title = "Chèn trang chiếu", Text = "Chèn các trang chiếu từ tệp Achievements sau trang chiếu số 2." },
                new ExamTask { Title = "Định dạng văn bản", Text = "Áp dụng kiểu chữ cho tiêu đề." } } };
            var flags = new Dictionary<string,bool[]> { ["demo"] = new[]{true,false} };
            using var summary = new MosSummaryDialog(new[]{demo}, flags, flags, flags) { ShowInTaskbar=false, Opacity=0, Size=new Size(520,440) };
            summary.Show();
            var tree = All(summary).OfType<TreeView>().Single();
            var go = All(summary).OfType<Button>().Single(b => b.Text == (en ? "Go to question" : "Đi đến câu"));
            tree.SelectedNode = tree.Nodes[0];
            Check("group is not a question", !go.Enabled);
            tree.SelectedNode = tree.Nodes[0].Nodes[0];
            Snap(summary,"summary");
            search = All(summary).OfType<TextBox>().Single(t => !t.ReadOnly);
            search.Text = "nomatch";
            Snap(summary, "no-matches");
            Check("empty search disables Go and explains why", !go.Enabled && All(summary).OfType<Label>().Any(l=>l.Visible && l.Text.Contains(en ? "No matching" : "Không tìm")));
            search.Text = "  achievements ";
            Check("search prompt and trim", tree.Nodes.Count == 1 && go.Enabled);
            var clear = All(summary).OfType<Button>().Single(b=>b.Text == (en ? "Clear" : "Xóa lọc"));
            clear.PerformClick();
            Check("shared search resets", search.Text.Length == 0 && !clear.Enabled && tree.Nodes[0].Nodes.Count == 2);
            search.Text = "achievements";
            go.PerformClick();
            Check("jump to matching question", summary.SelectedProject == demo && summary.SelectedQuestion == 0);
        }
        Console.WriteLine($"DONE {checks} checks, {failed} failures. {output}");
        return failed == 0 ? 0 : 1;
    }
}
