namespace MosTrainer.UI;

/// <summary>Thanh làm bài dùng cho MOS và CNTT trên cả hai bản Windows.</summary>
internal static class ExamToolbar
{
    public static BufferedTableLayoutPanel Header(bool compact = false) => new()
    {
        Dock = DockStyle.Top, BackColor = Theme.Brand, ColumnCount = 3, RowCount = 1,
        Height = compact ? 32 : 42,
        Padding = compact ? new Padding(10, 2, 8, 1) : new Padding(14, 3, 8, 3)
    };

    public static Label Clock()
    {
        var label = Theme.Label("00:00:00", 12, color: Theme.OnBrand);
        label.Dock = DockStyle.Fill;
        label.AutoSize = false;
        label.TextAlign = ContentAlignment.MiddleCenter;
        label.AccessibleName = L("Đồng hồ bài thi", "Exam timer");
        return label;
    }

    public static FlowLayoutPanel Tabs(string name) => new()
    {
        Dock = DockStyle.Top, Height = 52, BackColor = Theme.Toolbar,
        Padding = new Padding(14, 4, 14, 0), WrapContents = false, AutoScroll = true,
        AccessibleName = name
    };

    // TaskBarForm creates its tabs before DPI scaling. StudyProjectForm also rebuilds
    // them after the form has opened, when logical dimensions need conversion.
    public static void AddTab(FlowLayoutPanel tabs, Button button, int width, bool compact = false, Control scaledOwner = null)
    {
        int Px(int value) => scaledOwner == null ? value : UiScale.Pixels(scaledOwner, value);
        button.AutoSize = false;
        button.MinimumSize = Size.Empty;
        button.Size = new Size(Px(compact ? Math.Min(width, 94) : width), Px(compact ? 24 : 30));
        button.Margin = new Padding(0, 0, Px(4), 0);
        button.Padding = Padding.Empty;
        tabs.Controls.Add(button);
    }

    public static void SetTab(Button button, bool active, Color? border = null)
    {
        button.BackColor = active ? Theme.Surface : Theme.TaskTab;
        button.ForeColor = active ? Theme.Ink : Theme.OnBrand;
        button.FlatAppearance.BorderSize = active || border != null ? 2 : 0;
        button.FlatAppearance.BorderColor = active ? Theme.Brand : border ?? Theme.TaskTab;
        button.FlatAppearance.MouseOverBackColor = active ? Theme.BrandLight : ControlPaint.Light(Theme.TaskTab, 0.12F);
        button.FlatAppearance.MouseDownBackColor = active ? Theme.Line : ControlPaint.Dark(Theme.TaskTab, 0.1F);
    }

    public static FlowLayoutPanel Actions(bool compact = false) => new()
    {
        Dock = DockStyle.Bottom, Height = compact ? 30 : 48, BackColor = Theme.Toolbar,
        Padding = compact ? new Padding(0, 2, 0, 0) : new Padding(14, 6, 14, 4),
        WrapContents = false, AutoScroll = true
    };

    public static RichTextBox Instructions(string name) => new()
    {
        Dock = DockStyle.Fill, ReadOnly = true, BorderStyle = BorderStyle.None, BackColor = Theme.Surface,
        ForeColor = Theme.Ink, Font = Theme.TextFont(11F), DetectUrls = false,
        ScrollBars = RichTextBoxScrollBars.Vertical, AccessibleName = name
    };
}
