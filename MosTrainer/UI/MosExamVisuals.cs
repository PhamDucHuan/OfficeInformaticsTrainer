using MosTrainer.Models;
namespace MosTrainer.UI;

internal static class MosVisuals
{
    public static ComboBox QuestionLanguagePicker(bool englishQuestions)
    {
        var selector = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = 116,
            MinimumSize = new Size(116, 0),
            AccessibleName = L("Ngôn ngữ câu hỏi", "Question language")
        };
        selector.Items.AddRange(new object[] { "Tiếng Việt", "English" });
        selector.SelectedIndex = englishQuestions ? 1 : 0;
        return selector;
    }

    public static PictureBox Logo(int width, int height)
    {
        using var stream = typeof(AppBranding).Assembly.GetManifestResourceStream("MosTrainer.Assets.tin-hoc-can-tho.png");
        using var original = Image.FromStream(stream);
        var box = new PictureBox { Image = new Bitmap(original), SizeMode = PictureBoxSizeMode.Zoom, Size = new Size(width, height), BackColor = Theme.Surface, AccessibleName = "Logo Tin Học Cần Thơ", TabStop = false };
        box.Disposed += (_, _) => box.Image.Dispose(); return box;
    }
}

public sealed class MosSetupDialog : Form
{
    public bool Training => _mode.SelectedIndex == 0;
    public bool Resume { get; private set; }
    public bool EnglishQuestions => _questionsLanguage?.SelectedIndex == 1;
    private readonly ComboBox _questionsLanguage;
    public string Student => _student.Text.Trim();
    private readonly ComboBox _mode = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 240, AccessibleName = L("Chế độ thi MOS", "MOS exam mode") };
    private readonly TextBox _student = new() { Width = 240, AccessibleName = L("Tên học viên MOS", "MOS student name") };
    public MosSetupDialog(Exam exam, bool training, string student, bool saved, bool accountNameLocked = false, bool englishQuestions = false)
    {
        Theme.Configure(this, L("Tin Học Cần Thơ – Thiết lập bài thi MOS", "Tin Học Cần Thơ – MOS exam setup"), new Size(940, 620), new Size(760, 540));
        MaximizeBox = false; MinimizeBox = false; ShowInTaskbar = false; BackColor = Theme.Canvas;
        var side = new Panel { Dock = DockStyle.Left, Width = 190, BackColor = Theme.Navy, Padding = new Padding(12) };
        var logo = MosVisuals.Logo(166, 62); logo.Dock = DockStyle.Bottom;
        var nav = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, Padding = new Padding(0, 10, 0, 0) };
        var brand = Theme.Label("MOS Trainer", 14, true, Theme.OnBrand);
        brand.Margin = new Padding(10,0,0,22);
        nav.Controls.Add(brand);
        void Nav(string text, string glyph, DialogResult result)
        {
            var b = Theme.Action(text, Theme.Navy, (_, _) => DialogResult = result);
            b.Width = 160;
            b.Height = 42;
            b.Padding = new Padding(8,0,0,0);
            ((MotionButton)b).Glyph = glyph;
            b.TextAlign = ContentAlignment.MiddleLeft;
            Theme.SetNavigation(b, false);
            nav.Controls.Add(b);
        }
        Nav(L("Trang chủ", "Home"), "home", DialogResult.Cancel);
        Nav(L("Bảng điểm", "Score history"), "history", DialogResult.Abort);
        Nav(L("Hướng dẫn", "Help"), "help", DialogResult.No);
        side.Controls.Add(nav); side.Controls.Add(logo);
        var page = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(28, 24, 28, 24), ColumnCount = 2, RowCount = 7 };
        page.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112)); page.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        foreach (float size in new float[] { 73, 42, 42, 46, 40, 140, 54 }) page.RowStyles.Add(new RowStyle(SizeType.Absolute, size));
        var title = Theme.Label(exam.AppDisplay + " " + exam.OfficeVersionKey + "  ·  " + exam.NumberedTitle, 15, true); title.Dock = DockStyle.Fill; title.AutoSize = false;
        page.Controls.Add(title, 0, 0); page.SetColumnSpan(title, 2);
        page.Controls.Add(Theme.Label(L("Ngôn ngữ đề:", "Question language:"), 9), 0, 1);
        if (exam.SupportsEnglishQuestions)
        {
            _questionsLanguage = MosVisuals.QuestionLanguagePicker(englishQuestions);
            _questionsLanguage.Dock = DockStyle.Fill;
            page.Controls.Add(_questionsLanguage, 1, 1);
        }
        else
        {
            page.Controls.Add(Theme.Label(L("Tiếng Việt", "Vietnamese"), 9), 1, 1);
        }
        page.Controls.Add(Theme.Label(L("Chế độ:", "Mode:")), 0, 2); _mode.Items.AddRange(new object[] { L("Đào tạo", "Training"), L("Kiểm tra", "Testing") }); _mode.SelectedIndex = training ? 0 : 1; _mode.Dock = DockStyle.Fill; _mode.MinimumSize = new Size(180, 0); page.Controls.Add(_mode, 1, 2);
        page.Controls.Add(Theme.Label(L("Học viên:", "Student:")), 0, 3); _student.Text = student; _student.ReadOnly = accountNameLocked; _student.Dock = DockStyle.Fill; _student.MinimumSize = new Size(180, 0); page.Controls.Add(_student, 1, 3);
        var note = Theme.Label("", 9, color: Theme.Muted); note.Dock = DockStyle.Fill; note.AutoSize = false; page.Controls.Add(note, 0, 4); page.SetColumnSpan(note, 2);
        bool selfReview = exam.OfficeVersionKey == OfficeVersions.Office2016 && exam.StudyOnly && !exam.Tasks.Any(MosTrainer.Grading.Grader.NeedsDocument);
        if (selfReview)
            note.Text = exam.HasTemplate
                ? L("Tự đối chiếu với đề và mẫu trong Tài nguyên. Bài này chưa chấm tự động.", "Compare your work with the original in Resources. Self-review only.")
                : L("Chỉ đọc đề. Chưa có văn bản gốc đi kèm các câu hỏi này.", "Reading only. The original documents are missing.");
        var stats = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1, BackColor = Theme.Surface, Margin = new Padding(3, 10, 3, 20) };
        for (int i = 0; i < 3; i++) stats.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / 3));
        (Label Number, Label Caption) Stat(int i, string number, string caption)
        {
            var tile = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0, 4, 0, 8), BackColor = Theme.Surface };
            var n = Theme.Label(number, 23, true, Theme.AppColor(exam.App)); n.Dock = DockStyle.Fill; n.AutoSize = false; n.TextAlign = ContentAlignment.MiddleCenter;
            var c = Theme.Label(caption, 9.5f, true, Theme.Muted); c.Dock = DockStyle.Bottom; c.Height = 34; c.AutoSize = false; c.TextAlign = ContentAlignment.TopCenter;
            tile.Controls.Add(n); tile.Controls.Add(c); stats.Controls.Add(tile, i, 0);
            return (n, c);
        }
        bool practice = exam.Category == ExamCollections.Practice;
        Stat(0, exam.QuestionCount.ToString(), L("Câu hỏi", "Questions"));
        var duration = Stat(1, "", "");
        if (selfReview) Stat(2, "—", L("Tự đối chiếu", "Self-review"));
        else Stat(2, practice ? "70" : "700", practice ? L("Điểm đạt / 100", "Passing score / 100") : L("Điểm đạt / 1.000", "Passing score / 1,000"));
        page.Controls.Add(stats, 0, 5); page.SetColumnSpan(stats, 2);
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
        var start = Theme.Action("", Theme.Brand, (_, _) => { DialogResult = DialogResult.OK; });
        buttons.Controls.Add(start);
        void UpdateMode()
        {
            duration.Number.Text = Training ? "∞" : (exam.TimeMinutes > 0 ? exam.TimeMinutes : 50).ToString();
            duration.Caption.Text = Training ? L("Không giới hạn", "No time limit") : L("Phút", "Minutes");
            start.Text = Training ? L("Bắt đầu luyện tập", "Start practice") : L("Bắt đầu kiểm tra", "Start exam");
            start.AccessibleName = Training ? L("Bắt đầu luyện tập MOS", "Start MOS practice") : L("Bắt đầu kiểm tra MOS", "Start MOS exam");
            if (saved)
            {
                start.Text = Training ? L("Luyện tập mới", "New practice") : L("Kiểm tra mới", "New exam");
                start.AccessibleName = start.Text + " MOS";
            }
            if (!selfReview)
                note.Text = Training
                    ? L("Có hướng dẫn và chấm từng câu. Đồng hồ đếm thời gian đã luyện.", "Use hints and check each answer. The timer shows elapsed time.")
                    : L("Đồng hồ đếm ngược. Xem kết quả sau khi nộp bài.", "The timer counts down. See results after submitting.");
        }
        _mode.SelectedIndexChanged += (_, _) => UpdateMode();
        UpdateMode();
        if (saved) buttons.Controls.Add(Theme.Action(L("Mở lại bài đã lưu", "Resume saved"), Theme.Brand, (_, _) => { Resume = true; DialogResult = DialogResult.OK; }));
        var cancel = Theme.Action(L("Hủy bỏ", "Cancel"), Theme.Muted, (_, _) => DialogResult = DialogResult.Cancel); buttons.Controls.Add(cancel);
        var preview = Theme.Action(L("Xem đề", "Preview"), Theme.Brand, (_, _) => DialogResult = DialogResult.Ignore); preview.Width = 85; buttons.Controls.Add(preview);
        foreach (Button secondary in buttons.Controls)
        {
            secondary.Height = 40;
            secondary.Margin = new Padding(5,0,0,0);
            if (secondary == start) continue;
            Theme.SetPrimary(secondary, false);
        }
        cancel.Width = 86;
        page.Controls.Add(buttons, 0, 6); page.SetColumnSpan(buttons, 2); AcceptButton = start; CancelButton = cancel;
        if (selfReview && !exam.HasTemplate)
        {
            start.Visible = false;
            _mode.Enabled = false;
            AcceptButton = preview;
        }
        Controls.Add(page); Controls.Add(side); ResumeLayout(true);
    }
}
