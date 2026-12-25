using MosTrainer.Models;
namespace MosTrainer.UI;

internal static class MosVisuals
{
    public static readonly Color Blue = Color.FromArgb(43, 84, 147), Navy = Color.FromArgb(5, 47, 91), Paper = Color.FromArgb(241, 244, 248), Tab = Color.FromArgb(72, 72, 72);
    public static Button Action(string text, Color color, EventHandler click)
    {
        var b = Theme.Button(text); b.AutoSize = false; b.Size = new Size(130, 30); b.MinimumSize = Size.Empty; b.Margin = new Padding(2, 0, 2, 0); b.Padding = Padding.Empty;
        Theme.Solid(b, color); b.Click += click; return b;
    }
    public static PictureBox Logo(int width, int height)
    {
        using var stream = typeof(AppBranding).Assembly.GetManifestResourceStream("MosTrainer.Assets.tin-hoc-can-tho.png");
        using var original = Image.FromStream(stream);
        var box = new PictureBox { Image = new Bitmap(original), SizeMode = PictureBoxSizeMode.Zoom, Size = new Size(width, height), BackColor = Color.White, AccessibleName = "Logo Tin Học Cần Thơ", TabStop = false };
        box.Disposed += (_, _) => box.Image.Dispose(); return box;
    }
}

public sealed class MosSetupDialog : Form
{
    public bool Training => _mode.SelectedIndex == 0;
    public bool Resume { get; private set; }
    public string Student => _student.Text.Trim();
    private readonly ComboBox _mode = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 240, AccessibleName = "Chế độ thi MOS" };
    private readonly TextBox _student = new() { Width = 240, AccessibleName = "Tên học viên MOS" };
    public MosSetupDialog(Exam exam, bool training, string student, bool saved)
    {
        Theme.Configure(this, "Tin Học Cần Thơ – Thiết lập bài thi MOS", new Size(940, 620), new Size(760, 540));
        MaximizeBox = false; MinimizeBox = false; ShowInTaskbar = false; BackColor = MosVisuals.Paper;
        var side = new Panel { Dock = DockStyle.Left, Width = 190, BackColor = MosVisuals.Navy, Padding = new Padding(12) };
        var logo = MosVisuals.Logo(166, 62); logo.Dock = DockStyle.Bottom;
        var sideTitle = Theme.Label("TIN HỌC CẦN THƠ\n\n⌂   Trang chủ\n\n▤   Bảng điểm\n\n?   Hướng dẫn", 11, true, Color.White); sideTitle.Dock = DockStyle.Fill; sideTitle.AutoSize = false; sideTitle.Padding = new Padding(6, 14, 0, 0);
        side.Controls.Add(sideTitle); side.Controls.Add(logo);
        var page = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(28, 24, 28, 24), ColumnCount = 2, RowCount = 7 };
        page.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112)); page.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        foreach (float size in new float[] { 76, 42, 42, 46, 36, 150, 64 }) page.RowStyles.Add(new RowStyle(SizeType.Absolute, size));
        var title = Theme.Label(exam.AppDisplay + " " + exam.OfficeVersionKey + "  ·  " + exam.NumberedTitle, 16); title.Dock = DockStyle.Fill; title.AutoSize = false;
        page.Controls.Add(title, 0, 0); page.SetColumnSpan(title, 2);
        page.Controls.Add(Theme.Label("Ngôn ngữ:"), 0, 1); page.Controls.Add(new Label { Text = "Tiếng Việt", AutoSize = true }, 1, 1);
        page.Controls.Add(Theme.Label("Chế độ:"), 0, 2); _mode.Items.AddRange(new object[] { "Đào tạo", "Kiểm tra" }); _mode.SelectedIndex = training ? 0 : 1; page.Controls.Add(_mode, 1, 2);
        page.Controls.Add(Theme.Label("Học viên:"), 0, 3); _student.Text = student; page.Controls.Add(_student, 1, 3);
        var note = Theme.Label("", 9, color: Theme.Muted); note.Dock = DockStyle.Fill; note.AutoSize = false; page.Controls.Add(note, 0, 4); page.SetColumnSpan(note, 2);
        void ModeNote() => note.Text = Training ? "Đào tạo: có hướng dẫn, kiểm tra từng câu và đồng hồ đếm lên." : "Kiểm tra: giới hạn thời gian, xem kết quả sau khi chấm bài.";
        _mode.SelectedIndexChanged += (_, _) => ModeNote(); ModeNote();
        var stats = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1 };
        for (int i = 0; i < 3; i++) stats.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / 3));
        void Stat(int i, string number, string caption)
        {
            var tile = new Panel { Dock = DockStyle.Fill, Margin = new Padding(6, 8, 6, 14), BackColor = Color.White };
            var n = Theme.Label(number, 32, true, Color.FromArgb(98, 108, 124)); n.Dock = DockStyle.Fill; n.AutoSize = false; n.TextAlign = ContentAlignment.MiddleCenter;
            var c = Theme.Label(caption, 10); c.Dock = DockStyle.Bottom; c.Height = 34; c.AutoSize = false; c.TextAlign = ContentAlignment.TopCenter;
            tile.Controls.Add(n); tile.Controls.Add(c); stats.Controls.Add(tile, i, 0);
        }
        bool practice = exam.Category == ExamCollections.Practice;
        Stat(0, exam.QuestionCount.ToString(), "Câu hỏi"); Stat(1, (exam.TimeMinutes > 0 ? exam.TimeMinutes : 50).ToString(), "Phút"); Stat(2, practice ? "70" : "700", practice ? "Điểm đạt / 100" : "Điểm đạt / 1.000");
        page.Controls.Add(stats, 0, 5); page.SetColumnSpan(stats, 2);
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
        var start = MosVisuals.Action("Bắt đầu kiểm tra", Color.FromArgb(17, 110, 184), (_, _) => { DialogResult = DialogResult.OK; }); start.AccessibleName = "Bắt đầu kiểm tra MOS"; buttons.Controls.Add(start);
        if (saved) buttons.Controls.Add(MosVisuals.Action("Mở lại bài đã lưu", MosVisuals.Blue, (_, _) => { Resume = true; DialogResult = DialogResult.OK; }));
        var cancel = MosVisuals.Action("Hủy bỏ", Color.Gray, (_, _) => DialogResult = DialogResult.Cancel); buttons.Controls.Add(cancel);
        page.Controls.Add(buttons, 0, 6); page.SetColumnSpan(buttons, 2); AcceptButton = start; CancelButton = cancel;
        Controls.Add(page); Controls.Add(side);
    }
}
