using MosTrainer.Models;

namespace MosTrainer.UI;

internal sealed class CardPanel : Panel
{
    public CardPanel()
    {
        BackColor = Color.White;
        DoubleBuffered = true;
        ResizeRedraw = true;
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        using var pen = new Pen(Theme.Line);
        e.Graphics.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);
    }
}

internal sealed class ExamTile : Button
{
    public Exam Exam { get; }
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
        AccessibleDescription = L("Chọn đề, sau đó bấm Mở bài mẫu hoặc Làm bài ở phía dưới.", "Select an exam, then choose Preview exam or Start below.");
        Dock = DockStyle.Fill;
        Height = 164;
        Margin = new Padding(0, 0, 14, 14);
        BackColor = Color.White;
        Cursor = Cursors.Hand;
        FlatStyle = FlatStyle.Flat;
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.Clear(UiTween.Blend(Color.White, Theme.BrandLight, _selection.Value + _hover.Value * 0.32F));
        int P(int value) => UiScale.Pixels(this, value);
        using var border = new Pen(UiTween.Blend(Theme.Line, Theme.Brand, _selection.Value), P(Selected ? 2 : 1));
        g.DrawRectangle(border, 1, 1, Width - 3, Height - 3);
        using var titleFont = new Font("Segoe UI", 12, FontStyle.Bold);
        if (Exam.IsCombined)
        {
            OfficeAppIcons.Draw(g, AppBranding.Logo, new Rectangle(P(14), P(20), P(40), P(40)));
            TextRenderer.DrawText(g, "CNTT", titleFont, new Rectangle(P(64), P(18), Width - P(76), P(25)), Theme.Ink, TextFormatFlags.Left | TextFormatFlags.NoPadding);
            using var levelFont = new Font("Segoe UI", 10, FontStyle.Bold);
            string level = Exam.ProgramKey == ExamPrograms.Advanced ? L("Nâng cao", "Advanced") : L("Cơ bản", "Basic");
            TextRenderer.DrawText(g, level, levelFont, new Rectangle(P(64), P(43), Width - P(76), P(24)), Theme.Ink, TextFormatFlags.Left | TextFormatFlags.NoPadding);
        }
        else
        {
            var iconBounds = new Rectangle(P(18), P(18), P(42), P(44));
            var icon = OfficeAppIcons.For(Exam.App);
            if (icon != null)
            {
                OfficeAppIcons.Draw(g, icon, iconBounds);
            }
            else
            {
                using var brush = new SolidBrush(Theme.AppColor(Exam.App));
                g.FillRectangle(brush, iconBounds);
                using var letterFont = new Font("Segoe UI", 21, FontStyle.Bold);
                TextRenderer.DrawText(g, Exam.AppDisplay[..1], letterFont, iconBounds, Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }
            TextRenderer.DrawText(g, Exam.AppDisplay, titleFont, new Rectangle(P(74), P(22), Width - P(94), P(28)), Theme.Ink, TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
        }
        using var textFont = new Font("Segoe UI", 9.5F);
        TextRenderer.DrawText(g, Exam.NumberedTitle, textFont, new Rectangle(P(18), P(78), Width - P(36), P(46)), Theme.Ink, TextFormatFlags.WordBreak | TextFormatFlags.EndEllipsis);
        string detail = Exam.IsMosMock ? L($"{Exam.MosProjects.Count} project   ·   {Exam.QuestionCount} câu hỏi", $"{Exam.MosProjects.Count} projects   ·   {Exam.QuestionCount} questions") : Exam.IsCombined ? L($"{Exam.Sections.Count} phần   ·   Đề gốc", $"{Exam.Sections.Count} sections   ·   Original exam") : L($"{Exam.QuestionCount} câu hỏi   ·   ", $"{Exam.QuestionCount} questions   ·   ") + (Exam.StudyOnly ? L("Có hướng dẫn", "Guidance available") : L($"{Exam.TimeMinutes} phút", $"{Exam.TimeMinutes} minutes"));
        TextRenderer.DrawText(g, detail, textFont, new Rectangle(P(18), Height - P(34), Width - P(36), P(24)), Theme.Muted, TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
        if (Selected)
            TextRenderer.DrawText(g, "✓", Font, new Rectangle(Width - P(30), P(7), P(22), P(22)), Theme.Brand);
        if (Focused) ControlPaint.DrawFocusRectangle(g, new Rectangle(P(5), P(5), Width - P(11), Height - P(11)), Theme.Brand, BackColor);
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
