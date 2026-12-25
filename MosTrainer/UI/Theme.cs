namespace MosTrainer.UI;

internal static class Theme
{
    public static readonly Color Brand = Color.FromArgb(0x2B, 0x54, 0x93);
    public static readonly Color BrandLight = Color.FromArgb(0xEA, 0xF0, 0xFA);
    public static readonly Color Navy = Color.FromArgb(0x05, 0x2F, 0x5B);
    public static readonly Color Ink = Color.FromArgb(0x27, 0x37, 0x4A);
    public static readonly Color Muted = Color.FromArgb(0x72, 0x7E, 0x8E);
    public static readonly Color Line = Color.FromArgb(0xDE, 0xE4, 0xEC);
    public static readonly Color Canvas = Color.FromArgb(0xF3, 0xF5, 0xF8);
    public static readonly Color Pass = Color.FromArgb(0x2B, 0x93, 0x78);
    public static readonly Color Fail = Color.FromArgb(0xC4, 0x48, 0x48);
    public static readonly Color Review = Color.FromArgb(0xD6, 0x97, 0x1B);
    public static readonly Color Toolbar = Color.FromArgb(0xED, 0xF0, 0xF4);
    public static readonly Color TaskTab = Color.FromArgb(0x4B, 0x50, 0x58);

    public static Color AppColor(string app) => app?.ToLowerInvariant() switch
    {
        "word" => Color.FromArgb(0x2B, 0x65, 0xBA),
        "excel" => Color.FromArgb(0x22, 0x86, 0x60),
        "powerpoint" or "ppt" => Color.FromArgb(0xCD, 0x65, 0x43),
        _ => Brand
    };

    public static Button Button(string text, bool primary = false)
    {
        var button = new MotionButton
        {
            Text = text, AutoSize = true,
            MinimumSize = new Size(96, 36), Padding = new Padding(14, 3, 14, 3),
            Margin = new Padding(0, 0, 8, 0), FlatStyle = FlatStyle.Flat,
            BackColor = primary ? Brand : Color.White,
            ForeColor = primary ? Color.White : Ink,
            Font = new Font("Segoe UI", 9.5F), Cursor = Cursors.Hand,
            UseVisualStyleBackColor = false
        };
        button.FlatAppearance.BorderColor = primary ? Brand : Line;
        button.FlatAppearance.BorderSize = primary ? 0 : 1;
        button.FlatAppearance.MouseOverBackColor = primary ? Color.FromArgb(51, 78, 134) : BrandLight;
        return button;
    }

    public static void Solid(Button button, Color color, Color? text = null)
    {
        button.BackColor = color;
        button.ForeColor = text ?? Color.White;
        button.FlatAppearance.BorderSize = 0;
        button.FlatAppearance.MouseOverBackColor = ControlPaint.Dark(color, 0.08F);
        button.FlatAppearance.MouseDownBackColor = ControlPaint.Dark(color, 0.16F);
    }

    public static Label Label(string text, float size = 10, bool bold = false, Color? color = null) => new()
    {
        Text = text, AutoSize = true, ForeColor = color ?? Ink,
        Font = new Font("Segoe UI", size, bold ? FontStyle.Bold : FontStyle.Regular),
        Margin = new Padding(0), BackColor = Color.Transparent
    };

    public static void Configure(Form form, string title, Size size, Size minimum)
    {
        form.SuspendLayout();
        form.Text = title;
        var icon = AppBranding.CreateIcon();
        form.Icon = icon;
        form.Disposed += (_, _) => icon.Dispose();
        form.Font = new Font("Segoe UI", 10F);
        form.ForeColor = Ink;
        form.BackColor = Canvas;
        form.AutoScaleDimensions = new SizeF(96, 96);
        form.AutoScaleMode = AutoScaleMode.Dpi;
        form.StartPosition = FormStartPosition.CenterScreen;
        form.MinimumSize = minimum;
        var area = Screen.PrimaryScreen.WorkingArea;
        form.Size = new Size(Math.Min(size.Width, area.Width - 48), Math.Min(size.Height, area.Height - 48));
        form.Shown += (_, _) =>
        {
            var screen = Screen.FromControl(form).WorkingArea;
            form.MinimumSize = new Size(Math.Min(form.MinimumSize.Width, screen.Width - 32), Math.Min(form.MinimumSize.Height, screen.Height - 32));
            form.Size = new Size(Math.Min(form.Width, screen.Width - 32), Math.Min(form.Height, screen.Height - 32));
            form.Location = new Point(screen.Left + (screen.Width - form.Width) / 2, screen.Top + (screen.Height - form.Height) / 2);
        };
    }

    public static void ConfigureView(UserControl view)
    {
        view.SuspendLayout();
        view.Font = new Font("Segoe UI", 10F);
        view.ForeColor = Ink;
        view.BackColor = Canvas;
        view.AutoScaleDimensions = new SizeF(96, 96);
        view.AutoScaleMode = AutoScaleMode.Dpi;
    }

    public static string Clock(TimeSpan t) => $"{(int)t.TotalMinutes:00}:{t.Seconds:00}";
}
