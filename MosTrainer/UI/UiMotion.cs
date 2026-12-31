using System.Diagnostics;

namespace MosTrainer.UI;

/// <summary>Short, interruptible UI transitions. Hidden controls and reduced-motion settings settle immediately.</summary>
internal sealed class UiTween : IDisposable
{
    private readonly Control _owner;
    private readonly System.Windows.Forms.Timer _timer = new() { Interval = 16 };
    private readonly Stopwatch _clock = new();
    private float _from, _target;
    public float Value { get; private set; }

    public UiTween(Control owner)
    {
        _owner = owner;
        _timer.Tick += (_, _) =>
        {
            float progress = RuntimeCompat.Clamp((float)_clock.Elapsed.TotalMilliseconds / 150, 0, 1);
            if (!_owner.Visible || !MotionEnabled) progress = 1;
            float eased = 1 - (float)Math.Pow(1 - progress, 3);
            Value = _from + (_target - _from) * eased;
            if (progress >= 1) _timer.Stop();
            _owner.Invalidate();
        };
    }

    private static bool MotionEnabled => !SystemInformation.HighContrast && SystemInformation.IsMenuAnimationEnabled;

    public void To(float target)
    {
        if (_owner.IsDisposed) return;
        _timer.Stop();
        _target = target;
        if (!_owner.Visible || !MotionEnabled || Math.Abs(Value - target) < 0.001F)
        {
            Value = target;
            _owner.Invalidate();
            return;
        }
        _from = Value;
        _clock.Restart();
        _timer.Start();
    }

    public static Color Blend(Color from, Color to, float progress)
    {
        progress = RuntimeCompat.Clamp(progress, 0, 1);
        int Channel(int a, int b) => (int)Math.Round(a + (b - a) * progress);
        return Color.FromArgb(Channel(from.R, to.R), Channel(from.G, to.G), Channel(from.B, to.B));
    }

    public void Dispose() => _timer.Dispose();
}

internal sealed class MotionButton : Button
{
    private readonly UiTween _hover;
    private bool _pressed;
    internal string Glyph { get; set; }
    internal bool Current { get; set; }
    internal bool IsTab { get; set; }
    private Color _topLeftMarker, _topRightMarker;

    public void SetCornerMarkers(Color topLeft, Color topRight)
    {
        if (_topLeftMarker == topLeft && _topRightMarker == topRight) return;
        _topLeftMarker = topLeft;
        _topRightMarker = topRight;
        Invalidate();
    }

    public MotionButton()
    {
        _hover = new UiTween(this);
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
    }

    protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); if (Enabled) _hover.To(1); }
    protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); _pressed = false; _hover.To(0); }
    protected override void OnMouseDown(MouseEventArgs e) { base.OnMouseDown(e); if (e.Button == MouseButtons.Left) { _pressed = true; Invalidate(); } }
    protected override void OnMouseUp(MouseEventArgs e) { base.OnMouseUp(e); _pressed = false; Invalidate(); }
    protected override void OnKeyDown(KeyEventArgs e) { base.OnKeyDown(e); if (e.KeyCode == Keys.Space) { _pressed = true; Invalidate(); } }
    protected override void OnKeyUp(KeyEventArgs e) { base.OnKeyUp(e); _pressed = false; Invalidate(); }
    protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); _pressed = false; Invalidate(); }
    protected override void OnEnabledChanged(EventArgs e) { base.OnEnabledChanged(e); _pressed = false; if (!Enabled) _hover?.To(0); Invalidate(); }
    protected override void OnPaintBackground(PaintEventArgs e) { }

    protected override void OnPaint(PaintEventArgs e)
    {
        var over = FlatAppearance.MouseOverBackColor.IsEmpty ? ControlPaint.Light(BackColor, 0.1F) : FlatAppearance.MouseOverBackColor;
        var background = UiTween.Blend(BackColor, over, Enabled ? _hover.Value : 0);
        if (_pressed && Enabled) background = FlatAppearance.MouseDownBackColor.IsEmpty ? ControlPaint.Dark(over, 0.08F) : FlatAppearance.MouseDownBackColor;
        if (!Enabled) background = UiTween.Blend(background, SystemColors.Control, 0.45F);
        int P(int n) => UiScale.Pixels(this,n);
        bool square = !_topLeftMarker.IsEmpty || !_topRightMarker.IsEmpty || Height < P(31);
        e.Graphics.Clear(square ? background : Parent?.BackColor ?? background);
        if (IsTab)
        {
            e.Graphics.Clear(background);
            if (Current)
                UiArt.Box(e.Graphics, new RectangleF(2,Height-P(3),Width-4,P(3)),P(1),ForeColor);
        }
        else if (square)
        {
            if (FlatAppearance.BorderSize > 0)
                ControlPaint.DrawBorder(e.Graphics, ClientRectangle,
                    FlatAppearance.BorderColor, FlatAppearance.BorderSize, ButtonBorderStyle.Solid,
                    FlatAppearance.BorderColor, FlatAppearance.BorderSize, ButtonBorderStyle.Solid,
                    FlatAppearance.BorderColor, FlatAppearance.BorderSize, ButtonBorderStyle.Solid,
                    FlatAppearance.BorderColor, FlatAppearance.BorderSize, ButtonBorderStyle.Solid);
        }
        else
        {
            UiArt.Box(e.Graphics, new RectangleF(1,1,Width-3,Height-3), P(8), background,
                FlatAppearance.BorderSize > 0 ? FlatAppearance.BorderColor : Color.Empty, FlatAppearance.BorderSize);
        }
        if (Current && !IsTab)
            UiArt.Box(e.Graphics, new RectangleF(P(2),Height/4,P(3),Height/2),P(2),Theme.Mint);
        int markerInset = FlatAppearance.BorderSize;
        int markerSize = Math.Min(UiScale.Pixels(this, 11), Math.Min(Width, Height) / 3);
        if (!_topLeftMarker.IsEmpty)
        {
            using var brush = new SolidBrush(_topLeftMarker);
            e.Graphics.FillPolygon(brush, new[]
            {
                new Point(markerInset, markerInset),
                new Point(markerInset + markerSize, markerInset),
                new Point(markerInset, markerInset + markerSize)
            });
        }
        if (!_topRightMarker.IsEmpty)
        {
            using var brush = new SolidBrush(_topRightMarker);
            int right = Width - markerInset;
            e.Graphics.FillPolygon(brush, new[]
            {
                new Point(right, markerInset),
                new Point(right - markerSize, markerInset),
                new Point(right, markerInset + markerSize)
            });
        }
        var bounds = new Rectangle(Padding.Left, Padding.Top, Math.Max(0, Width - Padding.Horizontal), Math.Max(0, Height - Padding.Vertical));
        if (Image != null || Glyph != null)
        {
            int size = UiScale.Pixels(this, 20);
            var iconBounds = new Rectangle(bounds.Left, bounds.Top + (bounds.Height - size) / 2, size, size);
            if (Image != null) OfficeAppIcons.Draw(e.Graphics, Image, iconBounds);
            else UiArt.Glyph(e.Graphics, Glyph, iconBounds, Current ? Theme.Mint : Theme.NavMuted);
            int offset = UiScale.Pixels(this, 28);
            bounds = new Rectangle(bounds.Left + offset, bounds.Top, Math.Max(0, bounds.Width - offset), bounds.Height);
        }

        var flags = TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine;
        flags |= TextAlign is ContentAlignment.TopLeft or ContentAlignment.MiddleLeft or ContentAlignment.BottomLeft ? TextFormatFlags.Left
            : TextAlign is ContentAlignment.TopRight or ContentAlignment.MiddleRight or ContentAlignment.BottomRight ? TextFormatFlags.Right : TextFormatFlags.HorizontalCenter;
        flags |= TextAlign is ContentAlignment.TopLeft or ContentAlignment.TopCenter or ContentAlignment.TopRight ? TextFormatFlags.Top
            : TextAlign is ContentAlignment.BottomLeft or ContentAlignment.BottomCenter or ContentAlignment.BottomRight ? TextFormatFlags.Bottom : TextFormatFlags.VerticalCenter;
        if (!UseMnemonic) flags |= TextFormatFlags.NoPrefix;
        else if (!ShowKeyboardCues) flags |= TextFormatFlags.HidePrefix;
        if (RightToLeft == RightToLeft.Yes) flags |= TextFormatFlags.RightToLeft;
        TextRenderer.DrawText(e.Graphics, Text, Font, bounds, Enabled ? ForeColor : SystemColors.GrayText, flags);
        if (Focused && ShowFocusCues)
            UiArt.Box(e.Graphics, new RectangleF(4,4,Width-9,Height-9), P(5), Color.Transparent, ForeColor, 2);
    }

    protected override void Dispose(bool disposing) { if (disposing) _hover.Dispose(); base.Dispose(disposing); }
}

internal sealed class BufferedPanel : Panel
{
    public BufferedPanel() { DoubleBuffered = true; ResizeRedraw = true; }
}

internal sealed class BufferedTableLayoutPanel : TableLayoutPanel
{
    public BufferedTableLayoutPanel() { DoubleBuffered = true; ResizeRedraw = true; }
}
