using MosTrainer.Models;

namespace MosTrainer.UI;

internal sealed class CardPanel : Panel
{
    public CardPanel()
    {
        BackColor = Theme.Surface;
        DoubleBuffered = true;
        ResizeRedraw = true;
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        if (Padding.Left >= 8)
        {
            e.Graphics.Clear(Parent?.BackColor ?? Theme.Canvas);
            UiArt.Box(e.Graphics, new RectangleF(1,1,Width-3,Height-3),UiScale.Pixels(this,10),BackColor,Theme.Line);
        }
        else
        {
            using var pen = new Pen(Theme.Line);
            e.Graphics.DrawRectangle(pen,0,0,Width-1,Height-1);
        }
    }
}

internal sealed class ExamTile : Button
{
    public Exam Exam { get; }
    public bool ShowSubject { get; set; } = true;
    private readonly UiTween _hover, _selection;
    private bool _selected;
    public bool Selected { get => _selected; set { if (_selected == value) return; _selected = value; _selection.To(value ? 1 : 0); } }

    public ExamTile(Exam exam)
    {
        _hover = new UiTween(this);
        _selection = new UiTween(this);
        Exam = exam;
        Text = exam.IsCombined ? exam.ProgramDisplay : exam.AppDisplay;
        AccessibleName = exam.IsCombined ? L($"{exam.ProgramDisplay}: {exam.NumberedTitle}, {exam.Sections.Count} phần: {string.Join(", ", exam.Sections.Select(section => section.AppDisplay))}", $"{exam.ProgramDisplay}: {exam.NumberedTitle}, {exam.Sections.Count} sections: {string.Join(", ", exam.Sections.Select(section => section.AppDisplay))}") :
            $"{exam.AppVersionDisplay}: {exam.NumberedTitle}, " + (exam.IsMosMock ? $"{exam.MosProjects.Count} project, " : "") + L($"{exam.QuestionCount} câu, ", $"{exam.QuestionCount} questions, ") + (exam.StudyOnly ? exam.CategoryDisplay + L(", có hướng dẫn", ", guidance available") : L($"{exam.TimeMinutes} phút", $"{exam.TimeMinutes} minutes"));
        AccessibleDescription = exam.ProgramKey == ExamPrograms.Mos
            ? L("Mở thiết lập để xem đề, chọn chế độ hoặc bắt đầu.", "Open setup to preview the exam, choose a mode or start.")
            : L("Chọn đề, sau đó bấm Mở bài mẫu hoặc Làm bài ở phía dưới.", "Select an exam, then choose Preview exam or Start below.");
        Dock = DockStyle.Fill;
        Height = 164;
        Margin = new Padding(0, 0, 14, 14);
        BackColor = Theme.Surface;
        Cursor = Cursors.Hand;
        FlatStyle = FlatStyle.Flat;
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        int P(int value) => UiScale.Pixels(this, value);
        g.Clear(Parent.BackColor);
        Color accent = Exam.IsCombined ? Theme.Brand : Theme.AppColor(Exam.App);
        float active = Focused ? 1 : Math.Max(_selection.Value, _hover.Value * .8f);
        var fill = UiTween.Blend(Theme.Surface, accent, active * .055f);
        UiArt.Box(g, new RectangleF(2,2,Width-5,Height-5), P(10), fill,
            UiTween.Blend(Theme.Line,accent,active), Focused || Selected ? P(2) : 1);
        if (!Exam.IsCombined)
        {
            DrawProject(g);
            if (Focused) ControlPaint.DrawFocusRectangle(g, Rectangle.Inflate(ClientRectangle, -P(5), -P(5)), Theme.Brand, BackColor);
            return;
        }
        using var titleFont = Theme.TextFont(12, FontStyle.Bold);
        OfficeAppIcons.Draw(g, AppBranding.Logo, new Rectangle(P(14), P(20), P(40), P(40)));
        TextRenderer.DrawText(g, "CNTT", titleFont, new Rectangle(P(64), P(18), Width - P(76), P(25)), Theme.Ink, TextFormatFlags.Left | TextFormatFlags.NoPadding);
        using var levelFont = Theme.TextFont(10, FontStyle.Bold);
        string level = Exam.ProgramKey == ExamPrograms.Advanced ? L("Nâng cao", "Advanced") : L("Cơ bản", "Basic");
        TextRenderer.DrawText(g, level, levelFont, new Rectangle(P(64), P(43), Width - P(76), P(24)), Theme.Ink, TextFormatFlags.Left | TextFormatFlags.NoPadding);
        using var textFont = Theme.TextFont(9.5F);
        TextRenderer.DrawText(g, Exam.NumberedTitle, textFont, new Rectangle(P(18), P(78), Width - P(36), P(46)), Theme.Ink, TextFormatFlags.WordBreak | TextFormatFlags.EndEllipsis);
        string detail = L($"{Exam.Sections.Count} phần   ·   Đề gốc", $"{Exam.Sections.Count} sections   ·   Original exam");
        TextRenderer.DrawText(g, detail, textFont, new Rectangle(P(18), Height - P(34), Width - P(36), P(24)), Theme.Muted, TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
        if (Selected)
            TextRenderer.DrawText(g, "✓", Font, new Rectangle(Width - P(30), P(7), P(22), P(22)), Theme.Brand);
        if (Focused) ControlPaint.DrawFocusRectangle(g, new Rectangle(P(5), P(5), Width - P(11), Height - P(11)), Theme.Brand, BackColor);
    }

    private void DrawProject(Graphics graphics)
    {
        int P(int value) => UiScale.Pixels(this, value);
        int pad = P(14);
        int width = Width - 2 * pad;
        if (width <= 0) return;
        const TextFormatFlags flags = TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding;
        using var label = Theme.TextFont(9.5F);
        using var title = Theme.TextFont(11F, FontStyle.Bold);
        if (ShowSubject)
        {
            var icon = OfficeAppIcons.For(Exam.App);
            if (icon != null) OfficeAppIcons.Draw(graphics, icon, new Rectangle(pad, P(12), P(24), P(24)));
            TextRenderer.DrawText(graphics, Exam.AppVersionDisplay, label,
                new Rectangle(pad + P(32), P(12), width - P(32), P(24)), Theme.Muted, flags | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
        }
        int top = ShowSubject ? P(43) : pad;
        var accent = Theme.AppColor(Exam.App);
        UiArt.Glyph(graphics, "arrow", new Rectangle(Width-pad-P(17), top+P(2), P(17), P(17)),accent);
        TextRenderer.DrawText(graphics, Exam.NumberedTitle, title,
            new Rectangle(pad, top, width-P(18), Height - top - P(35)), Theme.Ink, flags | TextFormatFlags.WordBreak | TextFormatFlags.EndEllipsis);
        string questions = L($"{Exam.QuestionCount} câu hỏi", $"{Exam.QuestionCount} questions");
        string detail = Exam.IsMosMock ? L($"{Exam.MosProjects.Count} project", $"{Exam.MosProjects.Count} projects")
            : Exam.StudyOnly ? L("Có hướng dẫn", "Guidance available") : L($"{Exam.TimeMinutes} phút", $"{Exam.TimeMinutes} minutes");
        using var rule = new Pen(Theme.Line);
        graphics.DrawLine(rule,pad,Height-P(39),Width-pad,Height-P(39));
        TextRenderer.DrawText(graphics, questions + "  ·  " + detail, label,
            new Rectangle(pad, Height - P(32), width, P(22)), Theme.Muted, flags | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
    }

    protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); _hover.To(1); }
    protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); _hover.To(0); }
    protected override void Dispose(bool disposing)
    {
        if (disposing) { _hover.Dispose(); _selection.Dispose(); }
        base.Dispose(disposing);
    }
}

internal sealed class ScoreBar : Control
{
    public int Score { get; init; }
    public int Maximum { get; init; } = Grading.Grader.MaxScore;
    public int Threshold { get; init; } = Grading.Grader.PassScore;
    public Color BarColor { get; init; } = Color.Empty;
    public ScoreBar()
    {
        DoubleBuffered = true;
        Height = 12;
        AccessibleRole = AccessibleRole.Graphic;
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        e.Graphics.Clear(Theme.Toolbar);
        using var brush = new SolidBrush(BarColor.IsEmpty ? Score >= Threshold ? Theme.Pass : Theme.Fail : BarColor);
        e.Graphics.FillRectangle(brush, 0, 0, Width * RuntimeCompat.Clamp((float)Score / Math.Max(1, Maximum), 0, 1), Height);
        int threshold = Width * Threshold / Math.Max(1, Maximum);
        using var pen = new Pen(Theme.Ink, 2);
        e.Graphics.DrawLine(pen, threshold, 0, threshold, Height);
    }
}
