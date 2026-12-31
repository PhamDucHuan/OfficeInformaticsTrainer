namespace MosTrainer.UI;

internal sealed class ReferenceImageView : UserControl
{
    private readonly ComboBox _pages = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 150, AccessibleName = L("Trang hình đề gốc", "Reference image page") };
    private readonly ComboBox _zoom = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 150, AccessibleName = L("Phóng to hình đề gốc", "Reference image zoom") };
    private readonly Panel _scroll = new() { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Theme.Line };
    private readonly PictureBox _picture = new() { SizeMode = PictureBoxSizeMode.StretchImage, BackColor = Theme.Surface };
    private string[] _files = Array.Empty<string>();

    public ReferenceImageView()
    {
        Dock = DockStyle.Fill;
        var tools = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 36, WrapContents = false };
        tools.SizeChanged += (_, _) =>
        {
            int available = tools.ClientSize.Width - _pages.Margin.Horizontal - _zoom.Margin.Horizontal;
            _zoom.Width = _pages.Width = Math.Max(1, Math.Min(UiScale.Pixels(this, 150), available / 2));
        };
        tools.Controls.Add(_pages); tools.Controls.Add(_zoom);
        _zoom.Items.AddRange(new object[] { L("Vừa chiều rộng", "Fit to width"), "125%", "150%", "200%" });
        _zoom.SelectedIndex = 0;
        _pages.SelectedIndexChanged += (_, _) => LoadPage();
        _zoom.SelectedIndexChanged += (_, _) => FitImage();
        _scroll.Resize += (_, _) => FitImage();
        _scroll.Controls.Add(_picture);
        Controls.Add(_scroll); Controls.Add(tools);
    }

    public void SetImages(IEnumerable<string> files)
    {
        var next = files.Where(File.Exists).ToArray();
        // Hint, mark and grading updates can refresh the same question repeatedly.
        if (_files.SequenceEqual(next, StringComparer.OrdinalIgnoreCase)) return;
        _files = next;
        _pages.Items.Clear();
        var previous = _picture.Image;
        _picture.Image = null;
        previous?.Dispose();
        for (int index = 0; index < _files.Length; index++) _pages.Items.Add(L($"Hình {index + 1}/{_files.Length}", $"Image {index + 1}/{_files.Length}"));
        if (_files.Length > 0) _pages.SelectedIndex = 0;
    }

    private void LoadPage()
    {
        if (_pages.SelectedIndex < 0) return;
        _picture.AccessibleName = _pages.Text;
        using var original = Image.FromFile(_files[_pages.SelectedIndex]);
        var previous = _picture.Image;
        _picture.Image = new Bitmap(original);
        previous?.Dispose();
        _scroll.AutoScrollPosition = Point.Empty;
        FitImage();
    }

    private void FitImage()
    {
        if (_picture.Image == null) return;
        double zoom = _zoom.SelectedIndex switch { 1 => 1.25, 2 => 1.5, 3 => 2, _ => 1 };
        int width = Math.Max(50, (int)((_scroll.ClientSize.Width - SystemInformation.VerticalScrollBarWidth - 8) * zoom));
        _picture.Size = new Size(width, (int)((double)width * _picture.Image.Height / _picture.Image.Width));
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) _picture.Image?.Dispose();
        base.Dispose(disposing);
    }
}
