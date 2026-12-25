namespace MosTrainer.UI;

internal sealed class MosAppCard : Button
{
    private readonly string _name;
    private readonly Color _color;
    private readonly Image _icon;

    public MosAppCard(string app, string name)
    {
        _name = name;
        _color = Theme.AppColor(app);
        _icon = OfficeAppIcons.For(app);
        Dock = DockStyle.Fill; BackColor = Color.White; Cursor = Cursors.Hand;
        Margin = new Padding(0, 12, 18, 28); AccessibleName = L("Chọn môn ", "Choose ") + name;
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        e.Graphics.Clear(Color.White);
        using var line = new Pen(Focused ? MosVisuals.Blue : Theme.Line, Focused ? 2 : 1);
        e.Graphics.DrawRectangle(line, 1, 1, Width - 3, Height - 3);
        int unit = UiScale.Pixels(this, 12), x = Math.Max(unit, Width / 2 - unit * 6), y = Height / 2 - unit * 2;
        OfficeAppIcons.Draw(e.Graphics, _icon, new Rectangle(x, y, unit * 4, unit * 4));
        using var title = new Font("Segoe UI", _name == "PowerPoint" ? 14 : 17);
        TextRenderer.DrawText(e.Graphics, _name, title, new Rectangle(x + unit * 5, y, Width - x - unit * 5, unit * 4), _color, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
    }
}
