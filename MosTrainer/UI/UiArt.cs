using System.Drawing.Drawing2D;

namespace MosTrainer.UI;

// All illustration coordinates are local to the artwork. Text and controls scale independently.
internal static class UiArt
{
    public static GraphicsPath Rounded(RectangleF r, float radius)
    {
        float d = Math.Min(radius * 2, Math.Min(r.Width, r.Height));
        var path = new GraphicsPath();
        if (d <= 0) return path;
        path.AddArc(r.Left, r.Top, d, d, 180, 90);
        path.AddArc(r.Right - d, r.Top, d, d, 270, 90);
        path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
        path.AddArc(r.Left, r.Bottom - d, d, d, 90, 90);
        path.CloseFigure();
        return path;
    }

    public static void Box(Graphics g, RectangleF r, float radius, Color fill, Color border = default, float weight = 1)
    {
        var old = g.SmoothingMode;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        using var path = Rounded(r, radius);
        using var brush = new SolidBrush(fill);
        g.FillPath(brush, path);
        if (!border.IsEmpty)
        {
            using var pen = new Pen(border, weight);
            g.DrawPath(pen, path);
        }
        g.SmoothingMode = old;
    }

    public static void Glyph(Graphics g, string kind, Rectangle r, Color color)
    {
        var state = g.Save();
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.TranslateTransform(r.X, r.Y);
        g.ScaleTransform(r.Width / 24f, r.Height / 24f);
        using var p = new Pen(color, 1.85f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round };
        void Line(params Point[] points) => g.DrawLines(p, points);
        switch (kind)
        {
            case "home":
                Line(new(2,11),new(12,3),new(22,11));
                Line(new(5,10),new(5,21),new(10,21),new(10,14),new(14,14),new(14,21),new(19,21),new(19,10)); break;
            case "history":
                Line(new(3,3),new(3,21),new(22,21)); g.DrawLine(p,8,16,8,12);
                g.DrawLine(p,13,16,13,6); g.DrawLine(p,18,16,18,9); break;
            case "basic":
                g.DrawRectangle(p,3,4,18,13); g.DrawLine(p,12,17,12,21); g.DrawLine(p,8,21,16,21); break;
            case "advanced":
                Line(new(2,8),new(12,3),new(22,8),new(12,13),new(2,8));
                Line(new(3,13),new(12,17),new(21,13)); Line(new(3,17),new(12,21),new(21,17)); break;
            case "settings":
                g.DrawLine(p,3,7,7,7); g.DrawEllipse(p,7,4,6,6); g.DrawLine(p,13,7,21,7);
                g.DrawLine(p,3,17,11,17); g.DrawEllipse(p,11,14,6,6); g.DrawLine(p,17,17,21,17); break;
            case "help":
                g.DrawEllipse(p,2,2,20,20); g.DrawArc(p,9,6,6,6,180,265); g.DrawLine(p,12,12,12,13); g.DrawLine(p,12,17,12,17.2f); break;
            case "logout":
                Line(new(10,4),new(4,4),new(4,20),new(10,20)); g.DrawLine(p,10,12,21,12);
                Line(new(17,8),new(21,12),new(17,16)); break;
            case "search": g.DrawEllipse(p,3,3,13,13); g.DrawLine(p,15,15,21,21); break;
            case "arrow": g.DrawLine(p,4,12,20,12); Line(new(14,6),new(20,12),new(14,18)); break;
            case "user": g.DrawEllipse(p,8,3,8,8); g.DrawArc(p,4,15,16,12,180,180); break;
            case "lock": g.DrawArc(p,7,3,10,12,180,180); g.DrawRectangle(p,5,10,14,11); g.DrawLine(p,12,14,12,17); break;
        }
        g.Restore(state);
    }

    // A small, editable vector scene reused on the welcome panel and sign-in page.
    public static void Desk(Graphics g, RectangleF area)
    {
        var state = g.Save();
        g.SmoothingMode = SmoothingMode.AntiAlias;
        float scale = Math.Min(area.Width / 300, area.Height / 156);
        if (scale <= 0) { g.Restore(state); return; }
        g.TranslateTransform(area.X + (area.Width - 300 * scale) / 2, area.Y + (area.Height - 156 * scale) / 2);
        g.ScaleTransform(scale, scale);
        Color white = Theme.Surface, blue = Theme.BannerEnd, mint = Theme.Mint;
        void Block(float x, float y, float w, float h, float radius, Color c) => Box(g,new RectangleF(x,y,w,h),radius,c);
        using var orbit = new Pen(Color.FromArgb(82, white),1);
        using var highlight = new SolidBrush(mint);
        using var dot = new SolidBrush(Color.FromArgb(145, white));
        g.DrawEllipse(orbit,49,-18,202,202);
        g.DrawEllipse(orbit,23,-44,254,254);
        for (int i = 0; i < 5; i++)
            for (int j = 0; j < 3; j++) g.FillEllipse(dot,237 + 9*i,27 + 9*j,2.4f,2.4f);
        Block(63,27,169,102,9,Theme.Navy);
        Block(70,34,155,88,4,Theme.BrandLight);
        Block(70,34,155,14,3,white);
        for(int i=0;i<3;i++) Block(77+i*6,39,3,3,1.5f,i==0?mint:Theme.NavMuted);
        Block(81,56,91,58,4,white);
        Block(89,64,40,5,2,blue);
        for(int i=0;i<3;i++) Block(89,76+i*11,70-i*9,4,2,Theme.Line);
        Block(179,56,37,58,4,white);
        for(int i=0;i<4;i++) Block(184+i*7,91-i*7,5,14+i*7,2,i%2==0?blue:mint);
        Block(49,126,197,7,3,Theme.NavMuted);
        Block(49,125,197,4,2,white);
        Block(128,125,38,3,1,Theme.NavMuted);

        var sheet = g.Save();
        g.TranslateTransform(20,58);
        g.RotateTransform(-11);
        Block(2,4,58,66,6,Color.FromArgb(50,Theme.Navy));
        Block(0,0,58,66,6,white);
        Block(9,10,26,5,2,blue);
        for(int i=0;i<3;i++) Block(9,22+i*8,40,3,1.5f,Theme.NavMuted);
        Block(9,48,17,8,3,mint);
        g.Restore(sheet);
        var chart = g.Save();
        g.TranslateTransform(216,49);
        g.RotateTransform(10);
        Block(2,4,66,53,7,Color.FromArgb(55,Theme.Navy));
        Block(0,0,66,53,7,white);
        using var ring = new Pen(blue,7);
        using var arc = new Pen(mint,7);
        g.DrawArc(ring,20,13,26,26,0,266);
        g.DrawArc(arc,20,13,26,26,277,73);
        g.Restore(chart);
        g.FillEllipse(highlight,161,92,32,32);
        using var tick = new Pen(Theme.Navy,3) { StartCap=LineCap.Round, EndCap=LineCap.Round, LineJoin=LineJoin.Round };
        g.DrawLines(tick,new Point[] {new(170,108),new(175,113),new(184,103)});
        foreach(var pt in new[]{ new Point(36,26),new Point(268,124) })
        {
            int x=pt.X, y=pt.Y;
            g.FillPolygon(highlight,new Point[]{new(x,y-7),new(x+2,y-2),new(x+7,y),new(x+2,y+2),new(x,y+7),new(x-2,y+2),new(x-7,y),new(x-2,y-2)});
        }
        g.Restore(state);
    }
}

internal sealed class WorkspaceBanner : Control
{
    private readonly bool _portrait;
    public WorkspaceBanner(bool portrait = false)
    {
        _portrait = portrait;
        DoubleBuffered = true;
        ResizeRedraw = true;
        AccessibleRole = AccessibleRole.StaticText;
    }

    internal void SetCaption(string version, string subtitle)
    {
        _version = version;
        _subtitle = subtitle;
        AccessibleName = Text + " · " + version;
        AccessibleDescription = subtitle;
        Invalidate();
    }
    private string _version = "", _subtitle = "";

    protected override void OnPaint(PaintEventArgs e)
    {
        if (Width < 2 || Height < 2) return;
        var g = e.Graphics;
        int P(int x) => UiScale.Pixels(this, x);
        g.Clear(_portrait ? Theme.Banner : Parent?.BackColor ?? Theme.Canvas);
        using var fill = new LinearGradientBrush(ClientRectangle, Theme.Banner, Theme.BannerEnd, _portrait ? 80f : 12f);
        using var path = UiArt.Rounded(new RectangleF(0,0,Width-1,Height-1),_portrait ? 0.5f : P(15));
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.FillPath(fill,path);
        g.SetClip(path);
        using var glow = new SolidBrush(Color.FromArgb(16,Theme.Surface));
        g.FillEllipse(glow, Width * .42f, -Height * .5f, Width * .84f, Height * 2.1f);
        int artWidth = _portrait ? Width : Math.Min(P(350),Width * 43 / 100);
        int top = _portrait ? Height / 2 - P(153) : Height / 2 - P(43);
        var area = _portrait ? new Rectangle(0,top+P(132),Width, P(176)) : new Rectangle(Width-artWidth-P(9),0,artWidth,Height);
        UiArt.Desk(g,area);
        int left = P(_portrait ? 24 : 26);
        int width = _portrait ? Width - left*2 : Width - artWidth - left;
        using var title = Theme.TextFont(_portrait ? 20 : 21,FontStyle.Bold);
        using var sub = Theme.TextFont(10);
        using var kicker = Theme.TextFont(8.5f, FontStyle.Bold);
        var flags = TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding | TextFormatFlags.WordBreak;
        TextRenderer.DrawText(g, _version, kicker, new Rectangle(left,top,width,P(20)), Theme.Mint, flags);
        TextRenderer.DrawText(g, Text, title, new Rectangle(left,top+P(20),width,P(42)), Theme.OnBrand, flags);
        TextRenderer.DrawText(g, _subtitle, sub, new Rectangle(left,top+P(65),width,P(42)), Theme.OnBrand, flags);
    }
}

internal sealed class InputFrame : Panel
{
    public InputFrame(TextBox field, string icon)
    {
        DoubleBuffered = true;
        ResizeRedraw = true;
        BackColor = Theme.Surface;
        field.BorderStyle = BorderStyle.None;
        field.Dock = DockStyle.None;
        field.ForeColor = Theme.Ink;
        Controls.Add(field);
        void Fit()
        {
            int left = UiScale.Pixels(this,36);
            field.SetBounds(left, (Height - field.PreferredHeight) / 2, Math.Max(1, Width-left-UiScale.Pixels(this,10)), field.PreferredHeight);
        }
        SizeChanged += (_,_) => Fit();
        HandleCreated += (_,_) => Fit();
        field.FontChanged += (_,_) => Fit();
        field.GotFocus += (_,_) => Invalidate();
        field.LostFocus += (_,_) => Invalidate();
        Click += (_,_) => field.Focus();
        Paint += (_,e) =>
        {
            var g=e.Graphics;
            int P(int v) => UiScale.Pixels(this,v);
            g.Clear(Parent?.BackColor ?? Theme.Surface);
            UiArt.Box(g, new RectangleF(1,1,Width-3,Height-3),P(8),Theme.Surface, field.Focused ? Theme.Focus : Theme.FieldBorder,field.Focused ? 2 : 1);
            UiArt.Glyph(g, icon, new Rectangle(P(10),(Height-P(18))/2,P(18),P(18)),field.Focused ? Theme.Brand : Theme.Muted);
        };
    }
}
