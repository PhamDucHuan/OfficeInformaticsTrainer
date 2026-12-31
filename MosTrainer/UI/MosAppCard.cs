using MosTrainer.Models;

namespace MosTrainer.UI;

internal sealed class MosAppCard : Button
{
    public string Office { get; }
    public string App { get; }
    public string Subject { get; }
    private readonly string _detail;
    private readonly UiTween _hover;
    private bool _pressed;
    private readonly Image _icon;

    public MosAppCard(string office, string app, string subject, int exams, int mocks)
    {
        Office = office;
        App = app;
        Subject = subject;
        Name = $"mos-{app}-{office}";
        Tag = app;
        Text = subject + " " + office;
        _detail = L($"{exams} bài ôn", exams == 1 ? "1 practice exam" : $"{exams} practice exams");
        if (mocks > 0)
            _detail += L($"  ·  {mocks} bài thi thử", mocks == 1 ? "  ·  1 mock exam" : $"  ·  {mocks} mock exams");
        AccessibleName = L("Chọn môn ", "Choose ") + Text;
        AccessibleDescription = _detail;
        _hover = new UiTween(this);
        MouseEnter += (_, _) => _hover.To(1);
        MouseLeave += (_, _) => { _pressed = false; _hover.To(0); };
        MouseDown += (_, e) => { _pressed = e.Button == MouseButtons.Left; Invalidate(); };
        MouseUp += (_, _) => { _pressed = false; Invalidate(); };
        _icon = OfficeAppIcons.For(app);
        BackColor = Theme.Canvas;
        Cursor = Cursors.Hand;
        Margin = Padding.Empty;
        UseMnemonic = false;
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.Clear(BackColor);
        int P(int n) => UiScale.Pixels(this,n);
        int face = Height - P(34);
        if (face <= 4 || Width <= 8) return;
        var accent = Theme.AppColor(App);
        float emphasis = Focused || _pressed ? 1 : _hover.Value;
        UiArt.Box(g, new RectangleF(2, P(4), Width-5, face-3), P(8), Color.FromArgb(22,Theme.Navy));
        UiArt.Box(g, new RectangleF(2,1,Width-5,face-3), P(8),
            UiTween.Blend(Theme.Surface,accent,_pressed ? .12f : .04f*emphasis),
            UiTween.Blend(Theme.Line,accent,emphasis), Focused ? P(2) : 1);

        const TextFormatFlags flags = TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix |
            TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis;
        bool narrow = Width < P(248);
        int icon = P(narrow ? 36 : 46), gap = P(narrow ? 10 : 14);
        using var title = Theme.TextFont(narrow ? 12 : 14, FontStyle.Bold);
        using var detail = Theme.TextFont(9.5F);
        int Measure(string str) => TextRenderer.MeasureText(g, str, title, new Size(int.MaxValue,int.MaxValue),
            TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix).Width;
        bool wrap = Measure(Text) + icon + gap + P(16) > Width;
        int textWidth = (wrap ? Measure(Subject) : Measure(Text)) + P(3);
        int left = Math.Max(P(7), (Width - icon - gap - textWidth)/2);
        OfficeAppIcons.Draw(g, _icon, new Rectangle(left,(face-icon)/2,icon,icon));
        int x = left + icon + gap;
        int textHeight = wrap ? face/2 : face;
        var box = new Rectangle(x,0,Width-x-P(4),textHeight);
        TextRenderer.DrawText(g,wrap ? Subject : Text,title,box,accent,wrap ? (flags & ~TextFormatFlags.VerticalCenter) | TextFormatFlags.Bottom : flags);
        if (wrap)
        {
            box.Y = textHeight;
            TextRenderer.DrawText(g, Office, title, box, accent, flags & ~TextFormatFlags.VerticalCenter);
        }
        TextRenderer.DrawText(g,_detail,detail,new Rectangle(0,face+P(2),Width,P(30)),Theme.Muted,flags | TextFormatFlags.HorizontalCenter);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) _hover.Dispose();
        base.Dispose(disposing);
    }
}
