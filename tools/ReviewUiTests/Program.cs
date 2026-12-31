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
            main.Show();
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
