namespace MosTrainer.UI;

internal static class Theme
{
    // Cùng tệp với Webadmin. Cả hai bản Windows nhúng tài nguyên này khi build.
    private static readonly Dictionary<string, string> Values = ReadTheme();
    private static readonly string Typeface = Values["font"].Trim('"');
    public static readonly Color Brand = ReadColor("brand");
    public static readonly Color Banner = ReadColor("banner");
    public static readonly Color BannerEnd = ReadColor("banner-end");
    public static readonly Color Mint = ReadColor("mint");
    public static readonly Color BrandLight = ReadColor("brand-light");
    public static readonly Color Navy = ReadColor("navy");
    public static readonly Color NavActive = ReadColor("nav-active");
    public static readonly Color NavMuted = ReadColor("nav-muted");
    public static readonly Color Ink = ReadColor("ink");
    public static readonly Color Muted = ReadColor("muted");
    public static readonly Color Line = ReadColor("line");
    public static readonly Color Canvas = ReadColor("canvas");
    public static readonly Color Surface = ReadColor("surface");
    public static readonly Color OnBrand = ReadColor("on-brand");
    public static readonly Color Pass = ReadColor("pass");
    public static readonly Color PassLight = ReadColor("pass-light");
    public static readonly Color Fail = ReadColor("fail");
    public static readonly Color FailLight = ReadColor("fail-light");
    public static readonly Color Review = ReadColor("review");
    public static readonly Color Toolbar = ReadColor("toolbar");
    public static readonly Color TaskTab = ReadColor("task-tab");
    public static readonly Color CompletedCorner = ReadColor("completed-corner");
    public static readonly Color ReviewCorner = ReadColor("review-corner");
    public static readonly Color TimerWarning = ReadColor("timer-warning");
    public static readonly Color Word = ReadColor("word");
    public static readonly Color Excel = ReadColor("excel");
    public static readonly Color PowerPoint = ReadColor("powerpoint");
    public static readonly Color FieldBorder = ReadColor("field-border");
    public static readonly Color Focus = ReadColor("focus");

    private static Dictionary<string, string> ReadTheme()
    {
        using var stream = typeof(Theme).Assembly.GetManifestResourceStream("MosTrainer.theme.css")
            ?? throw new InvalidOperationException("Missing embedded theme.css");
        using var reader = new StreamReader(stream);
        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (System.Text.RegularExpressions.Match match in System.Text.RegularExpressions.Regex.Matches(
            reader.ReadToEnd(), @"--([a-z-]+)\s*:\s*([^;{}]+);"))
            values.Add(match.Groups[1].Value, match.Groups[2].Value.Trim());
        return values;
    }

    private static Color ReadColor(string name)
    {
        string value = Values[name];
        if (value.Length != 7 || value[0] != '#') throw new FormatException($"theme.css --{name} must use #RRGGBB");
        return ColorTranslator.FromHtml(value);
    }

    public static Font TextFont(float size = 10F, FontStyle style = FontStyle.Regular) => new(Typeface, size, style);

    public static Color AppColor(string app) => app?.ToLowerInvariant() switch
    {
        "word" => Word,
        "excel" => Excel,
        "powerpoint" or "ppt" => PowerPoint,
        _ => Brand
    };

    public static Color VerdictColor(bool? passed) => passed == true ? Pass : passed == false ? Fail : Muted;

    public static Button Button(string text, bool primary = false)
    {
        var button = new MotionButton
        {
            Text = text, AutoSize = true, MinimumSize = new Size(96, 36),
            Padding = new Padding(14, 3, 14, 3), Margin = new Padding(0, 0, 8, 0),
            FlatStyle = FlatStyle.Flat, Font = TextFont(9.5F), Cursor = Cursors.Hand,
            UseVisualStyleBackColor = false
        };
        SetPrimary(button, primary);
        return button;
    }

    public static void SetPrimary(Button button, bool primary)
    {
        if (primary) Solid(button, Brand);
        else
        {
            button.BackColor = Surface;
            button.ForeColor = Ink;
            button.FlatAppearance.BorderSize = 1;
            button.FlatAppearance.BorderColor = Line;
            button.FlatAppearance.MouseOverBackColor = BrandLight;
            button.FlatAppearance.MouseDownBackColor = Line;
        }
    }

    public static void SetNavigation(Button button, bool selected)
    {
        Solid(button, selected ? NavActive : Navy);
        if (button is MotionButton nav) nav.Current = selected;
        button.FlatAppearance.MouseOverBackColor = NavActive;
    }

    public static Button Action(string text, Color color, EventHandler click)
    {
        var button = Button(text);
        button.AutoSize = false;
        button.MinimumSize = Size.Empty;
        button.Size = new Size(130, 30);
        button.Margin = new Padding(2, 0, 2, 0);
        button.Padding = Padding.Empty;
        Solid(button, color);
        button.Click += click;
        return button;
    }

    public static void Solid(Button button, Color color, Color? text = null)
    {
        button.BackColor = color;
        button.ForeColor = text ?? OnBrand;
        button.FlatAppearance.BorderSize = 0;
        button.FlatAppearance.BorderColor = color;
        button.FlatAppearance.MouseOverBackColor = ControlPaint.Dark(color, 0.08F);
        button.FlatAppearance.MouseDownBackColor = ControlPaint.Dark(color, 0.16F);
    }

    public static Label Label(string text, float size = 10, bool bold = false, Color? color = null) => new()
    {
        Text = text, AutoSize = true, ForeColor = color ?? Ink,
        Font = TextFont(size, bold ? FontStyle.Bold : FontStyle.Regular),
        Margin = new Padding(0), BackColor = Color.Transparent
    };

    public static void Configure(Form form, string title, Size size, Size minimum)
    {
        form.SuspendLayout();
        form.Text = title;
        var icon = AppBranding.CreateIcon();
        form.Icon = icon;
        form.Disposed += (_, _) => icon.Dispose();
        form.Font = TextFont();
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
        view.Font = TextFont();
        view.ForeColor = Ink;
        view.BackColor = Canvas;
        view.AutoScaleDimensions = new SizeF(96, 96);
        view.AutoScaleMode = AutoScaleMode.Dpi;
    }

    public static string Clock(TimeSpan t) => $"{(int)t.TotalMinutes:00}:{t.Seconds:00}";
}
