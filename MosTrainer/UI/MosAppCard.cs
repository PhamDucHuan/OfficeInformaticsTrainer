namespace MosTrainer.UI;

internal sealed class MosAppCard : Button
{
    private readonly string _name;
    private string _detail = "";
    private bool _hover, _pressed;
    private readonly Image _icon;

    public MosAppCard(string app, string name)
    {
        _name = name;
        MouseEnter += (_, _) => { _hover = true; Invalidate(); };
        MouseLeave += (_, _) => { _hover = _pressed = false; Invalidate(); };
        MouseDown += (_, e) => { _pressed = e.Button == MouseButtons.Left; Invalidate(); };
        MouseUp += (_, _) => { _pressed = false; Invalidate(); };
        _icon = OfficeAppIcons.For(app);
        Dock = DockStyle.Fill; BackColor = Theme.Surface; Cursor = Cursors.Hand;
        Margin = new Padding(0, 12, 18, 28); AccessibleName = L("Chọn môn ", "Choose ") + name;
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
    }
    public void ShowCount(int count, string collection)
    {
        _detail = L($"{collection} · {count} bài", $"{collection} · {count} " + (count == 1 ? "exam" : "exams"));
        AccessibleDescription = _detail;
        Invalidate();
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.Clear(_pressed ? Theme.Line : _hover ? Theme.BrandLight : Theme.Surface);
        int P(int value) => UiScale.Pixels(this, value);
        using var line = new Pen(Focused || _hover ? Theme.Brand : Theme.Line, P(Focused ? 2 : 1));
        g.DrawRectangle(line, 1, 1, Width - 3, Height - 3);
        int mid = Height / 2;
        OfficeAppIcons.Draw(g, _icon, new Rectangle(P(16), mid - P(20), P(40), P(40)));
        using var title = Theme.TextFont(14, FontStyle.Bold);
        using var detail = Theme.TextFont(9.5F);
        var flags = TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis;
        TextRenderer.DrawText(g, _name, title, new Rectangle(P(68), mid - P(26), Width - P(74), P(30)), Theme.Ink, flags);
        TextRenderer.DrawText(g, _detail, detail, new Rectangle(P(68), mid + P(6), Width - P(74), P(27)), Theme.Muted, flags);
        if (Focused) ControlPaint.DrawFocusRectangle(g, Rectangle.Inflate(ClientRectangle, -P(5), -P(5)));
    }
}
