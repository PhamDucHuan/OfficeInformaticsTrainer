using System.Text;
using System.Text.Json;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.UI;

internal static class Program
{
    private static readonly List<object> Checks = new();
    private static int _failures;

    [STAThread]
    private static int Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        string root = Path.GetFullPath(args.Length > 0 ? args[0] : ".");
        string output = Path.Combine(root, "artifacts", "ui-redesign");
        Directory.CreateDirectory(output);
        var errors = new List<string>();
        var exam = ExamLoader.LoadAll(Path.Combine(root, "MosTrainer", "Exams"), errors).Single(e => e.Id == "word-01");
        if (errors.Count > 0) throw new InvalidOperationException(string.Join("\n", errors));
        var results = exam.Tasks.Select((task, index) => new TaskResult { Task = task, Index = index, Passed = index < 5 }).ToList();
        foreach (var result in results.Where(r => !r.Passed)) result.Messages.Add("Bài làm chưa đáp ứng đủ yêu cầu. Hãy kiểm tra lại nội dung và định dạng theo đề.");
        string fixture = Path.Combine(output, "history-fixture.csv");
        File.WriteAllText(fixture, """"
            Thời điểm,Học viên,Môn,Dự án,Chế độ,Điểm,Kết quả,Thời gian làm bài,Chi tiết
            "2026-12-03 19:00","KIỂM THỬ, GIAO DIỆN","Word","Dự án có dấu phẩy, và ""nội dung""","Luyện tập","714","Đạt","12:34","C1:Đ C2:S"
            """" + Environment.NewLine, new UTF8Encoding(true));
        if (args.Contains("--preview-result")) { Application.Run(new ResultForm(exam, "KIỂM THỬ GIAO DIỆN", results, TimeSpan.FromMinutes(12.5))); return 0; }
        if (args.Contains("--preview-history")) { Application.Run(new HistoryForm(fixture)); return 0; }
        foreach (var size in new[] { new Size(1000, 680), new Size(1180, 760), new Size(1366, 768) })
        {
            using (var form = new MainForm(Path.Combine(root, "MosTrainer", "Exams")))
            {
                form.Show(); form.MinimumSize = Size.Empty; form.Size = size; Application.DoEvents();
                Check($"Main {size}: 3 project cards", All(form).Count(c => c.GetType().Name == "ExamTile") == 3);
                var nameBox = All(form).OfType<TextBox>().Single();
                var startButton = All(form).OfType<Button>().Single(b => b.AccessibleName == "Làm bài");
                Check($"Main {size}: name and start remain usable", nameBox.Width >= 180 && startButton.GetPreferredSize(Size.Empty).Width <= startButton.Width, $"Name={nameBox.Bounds}, Start={startButton.Bounds}, StartParent={startButton.Parent.ClientSize}, DPI={form.DeviceDpi}");
                var logo = All(form).OfType<PictureBox>().Single(c => c.Name == "BrandLogo");
                Check($"Main {size}: logo loads and fits the upper left corner", logo.Image != null && logo.Image.Width == 2000 && logo.Image.Height == 500 && logo.SizeMode == PictureBoxSizeMode.Zoom && logo.Left == 0 && logo.Top == 0 && logo.Right <= logo.Parent.ClientSize.Width);
                var navigation = All(form).OfType<Button>().Where(b => !b.AutoSize && b.GetType().Name != "ExamTile");
                Check($"Main {size}: navigation labels fit", navigation.All(b => b.GetPreferredSize(Size.Empty).Width <= b.Width), string.Join("; ", navigation.Where(b => b.GetPreferredSize(Size.Empty).Width > b.Width).Select(b => $"{b.Text}: width={b.Width}, preferred={b.GetPreferredSize(Size.Empty).Width}")));
                CheckButtons(form, $"Main {size}");
                string logoOutput = Path.Combine(root, "artifacts", "ui-logo");
                Directory.CreateDirectory(logoOutput);
                using var preview = new Bitmap(form.Width, form.Height);
                form.DrawToBitmap(preview, new Rectangle(Point.Empty, form.Size));
                preview.Save(Path.Combine(logoOutput, $"main-{size.Width}.png"), System.Drawing.Imaging.ImageFormat.Png);
            }
            using (var form = new ResultForm(exam, "KIỂM THỬ GIAO DIỆN", results, TimeSpan.FromMinutes(12.5)))
            {
                form.Show(); form.MinimumSize = Size.Empty; form.Size = size; Application.DoEvents();
                Check($"Result {size}: actual score and 7 rows", All(form).Any(c => c.Text == "71 / 100") && All(form).OfType<ListView>().Single().Items.Count == 7);
                var scoreLabel = All(form).OfType<Label>().Single(l => l.Text == "71 / 100");
                Check($"Result {size}: maximum score text fits", TextRenderer.MeasureText("100 / 100", scoreLabel.Font).Width <= scoreLabel.ClientSize.Width, $"Label={scoreLabel.Width}, measured={TextRenderer.MeasureText("100 / 100", scoreLabel.Font).Width}, font={scoreLabel.Font.SizeInPoints}");
                Check($"Result {size}: details can scroll", All(form).OfType<RichTextBox>().Single().Height >= 60);
                var metrics = All(form).OfType<Label>().Where(l => l.Text is "5 / 7" or "12:30" or "70").ToList();
                Check($"Result {size}: all metric numbers fit", metrics.Count == 3 && metrics.All(l => l.Height >= l.Font.Height && FitsAncestors(l)));
                var advice = All(form).OfType<Label>().Single(l => l.Text.StartsWith("Còn 2 câu"));
                Check($"Result {size}: advice text fits", advice.Height >= advice.Font.Height && FitsAncestors(advice), $"Advice height={advice.Height}, font={advice.Font.Height}");
                CheckButtons(form, $"Result {size}");
            }
            foreach (bool training in new[] { true, false })
            {
                using var session = new LayoutSession();
                using var form = new TaskBarForm(exam, session, training, "KIỂM THỬ GIAO DIỆN");
                form.Show(); form.Width = size.Width; Application.DoEvents();
                var controls = All(form).ToList();
                Check($"Tasks {size}, training={training}: scrollable instructions", controls.OfType<RichTextBox>().Single().Height >= 60);
                Check($"Tasks {size}, training={training}: checking is available while hints follow the mode", controls.OfType<Button>().Any(b => b.Text == "Chấm câu này") && controls.OfType<Button>().Any(b => b.Text.StartsWith("Gợi ý")) == training);
                if (training)
                {
                    var check = controls.OfType<Button>().Single(b => b.AccessibleName == "Chấm câu này");
                    Check($"Training {size}: first question and enabled marking button are immediately on screen", check.Visible && check.Enabled && check.Parent.ClientRectangle.Contains(check.Bounds) && Screen.FromControl(form).WorkingArea.Contains(check.RectangleToScreen(check.ClientRectangle)) && controls.OfType<RichTextBox>().Single().Text == exam.Tasks[0].Text);
                }
                Check($"Tasks {size}, training={training}: tabs replace previous/next and file actions are removed", controls.OfType<Button>().All(b => !b.Text.Contains("Câu trước") && !b.Text.Contains("Câu tiếp") && b.AccessibleName != "Tệp bài làm"));
                Check($"Tasks {size}, training={training}: seven tabs", controls.OfType<Button>().Count(b => b.Text.StartsWith("Câu ") && !b.Text.StartsWith("Câu tiếp")) == 7);
                CheckButtons(form, $"Tasks {size}, training={training}");
            }
        }
        using (var form = new HistoryForm(fixture))
        {
            form.Show(); Application.DoEvents();
            var list = All(form).OfType<ListView>().Single();
            Check("History: quoted comma and Unicode are parsed", list.Items.Count == 1 && list.Items[0].SubItems[1].Text == "KIỂM THỬ, GIAO DIỆN" && list.Items[0].SubItems[3].Text.Contains('"'));
        }
        using (var form = new HistoryForm(Path.Combine(output, "history-does-not-exist.csv")))
        {
            form.Show(); Application.DoEvents();
            Check("History: missing file has an empty state", All(form).Any(c => c.Visible && c.Text.StartsWith("Chưa có kết quả")));
        }
        File.WriteAllText(Path.Combine(output, "layout-results.json"), JsonSerializer.Serialize(new { Timestamp = DateTimeOffset.Now, Total = Checks.Count, Failures = _failures, Checks }, new JsonSerializerOptions { WriteIndented = true }), Encoding.UTF8);
        Console.WriteLine($"DONE {Checks.Count} checks; {_failures} failures");
        return _failures == 0 ? 0 : 1;
    }

    private static IEnumerable<Control> All(Control parent)
    {
        foreach (Control child in parent.Controls)
        {
            yield return child;
            foreach (var descendant in All(child)) yield return descendant;
        }
    }

    private static void CheckButtons(Form form, string label)
    {
        var clipped = All(form).OfType<Button>().Where(b => b.Visible && b.Parent is not ScrollableControl { AutoScroll: true } && !b.Parent.ClientRectangle.Contains(b.Bounds)).Select(b => $"{b.Text}: {b.Bounds} in {b.Parent.ClientSize}").ToArray();
        Check(label + ": buttons fit their containers", clipped.Length == 0, string.Join("; ", clipped));
    }

    private static bool FitsAncestors(Control control)
    {
        Rectangle bounds = control.Bounds;
        for (Control parent = control.Parent; parent != null; parent = parent.Parent)
        {
            if (!parent.ClientRectangle.Contains(bounds)) return false;
            bounds.Offset(parent.Left, parent.Top);
        }
        return true;
    }

    private static void Check(string name, bool pass, string detail = "")
    {
        Checks.Add(new { name, pass, detail });
        if (!pass) _failures++;
        Console.WriteLine($"{(pass ? "OK" : "FAIL")} {name} {detail}");
    }

    private sealed class LayoutSession : OfficeSession
    {
        public LayoutSession() : base("") { }
        protected override string ProgId => "";
        protected override string AppName => "Layout";
        protected override dynamic OpenDocument(string path) => null;
        protected override void CloseDocument() { }
        protected override void QuitApp() { }
        public override IntPtr GetWindowHandle() => IntPtr.Zero;
    }
}
