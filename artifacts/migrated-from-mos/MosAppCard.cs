namespace MosTrainer.UI;

internal sealed class MosAppCard : Button
{
    private readonly string _name, _letter;
    private readonly Color _color;
    public MosAppCard(string name, string letter, Color color)
    {
        _name = name; _letter = letter; _color = color;
        Dock = DockStyle.Fill; BackColor = Color.White; Cursor = Cursors.Hand;
        Margin = new Padding(0, 12, 18, 28); AccessibleName = "Chọn môn " + name;
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        e.Graphics.Clear(Color.White);
        using var line = new Pen(Focused ? MosVisuals.Blue : Theme.Line, Focused ? 2 : 1);
        e.Graphics.DrawRectangle(line, 1, 1, Width - 3, Height - 3);
        int unit = UiScale.Pixels(this, 12), x = Math.Max(unit, Width / 2 - unit * 6), y = Height / 2 - unit * 2;
        using var light = new SolidBrush(ControlPaint.Light(_color)); using var dark = new SolidBrush(_color);
        e.Graphics.FillRectangle(light, x + unit, y, unit * 3, unit * 4);
        e.Graphics.FillRectangle(dark, x, y + unit / 2, unit * 3, unit * 3);
        using var letter = new Font("Segoe UI", 19, FontStyle.Bold); using var title = new Font("Segoe UI", 17);
        TextRenderer.DrawText(e.Graphics, _letter, letter, new Rectangle(x, y + unit / 2, unit * 3, unit * 3), Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        TextRenderer.DrawText(e.Graphics, _name, title, new Rectangle(x + unit * 5, y, Width - x - unit * 5, unit * 4), _color, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
    }
}
