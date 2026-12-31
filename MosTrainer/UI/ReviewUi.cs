namespace MosTrainer.UI;

/// <summary>Bố cục dùng chung cho bảng điểm, kết quả bài thi và kết quả project.</summary>
internal static class ReviewUi
{
    public static TableLayoutPanel Filter(string caption, TextBox search, Button reload = null)
    {
        var row = new TableLayoutPanel
        {
            Dock = DockStyle.Top, Height = 40, RowCount = 1, ColumnCount = reload == null ? 3 : 4,
            Margin = Padding.Empty
        };
        row.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        if (reload != null) row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        var label = Theme.Label(caption, 9.5F, true);
        label.Anchor = AnchorStyles.Left;
        label.Margin = new Padding(0, 0, 8, 0);
        search.Dock = DockStyle.None;
        var clear = Theme.Button(L("Xóa lọc", "Clear"));
        clear.Click += (_, _) => { search.Clear(); search.Focus(); };
        void Sync() => clear.Enabled = search.Enabled && search.Text.Length > 0;
        search.EnabledChanged += (_, _) => Sync();
        search.TextChanged += (_, _) => Sync();
        Sync();
        row.Controls.Add(label, 0, 0);
        search.Anchor = AnchorStyles.Left | AnchorStyles.Top;
        search.Margin = Padding.Empty;
        row.Controls.Add(new InputFrame(search,"search") { Dock = DockStyle.Fill, Margin = new Padding(0,0,8,4) }, 1, 0);
        row.Controls.Add(clear, 2, 0);
        if (reload != null) row.Controls.Add(reload, 3, 0);
        return row;
    }

    public static ListView List(string name)
    {
        var list = new ListView
        {
            Dock = DockStyle.Fill, View = View.Details, BorderStyle = BorderStyle.None,
            FullRowSelect = true, MultiSelect = false, HideSelection = false,
            BackColor = Theme.Surface, ForeColor = Theme.Ink, ShowItemToolTips = true,
            AccessibleName = name, OwnerDraw = !SystemInformation.HighContrast
        };
        // ListView uses the small image list to measure row height in Details mode.
        var spacing = new ImageList();
        list.HandleCreated += (_, _) =>
        {
            spacing.ImageSize = new Size(1, Math.Min(256,UiScale.Pixels(list,32)));
            list.SmallImageList = spacing;
        };
        var heading = Theme.TextFont(9, FontStyle.Bold);
        list.Disposed += (_,_) => { spacing.Dispose(); heading.Dispose(); };
        const TextFormatFlags flags = TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter |
            TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding;
        list.DrawColumnHeader += (_, e) =>
        {
            using var fill = new SolidBrush(Theme.Toolbar);
            e.Graphics.FillRectangle(fill, e.Bounds);
            if (e.Bounds.Width > 16)
                TextRenderer.DrawText(e.Graphics,e.Header.Text,heading,Rectangle.Inflate(e.Bounds,-7,0),Theme.Muted,flags);
        };
        list.DrawSubItem += (_,e) =>
        {
            // WinForms returns the first logical cell at the left edge even after
            // reordering columns. Measure it using its actual display position.
            var cell = e.Bounds;
            if (e.ColumnIndex == 0 && e.Header.DisplayIndex != 0)
            {
                cell.X = e.Item.Bounds.X;
                foreach (ColumnHeader column in list.Columns)
                    if (column.DisplayIndex < e.Header.DisplayIndex) cell.X += column.Width;
                cell.Width = e.Header.Width;
            }
            if (cell.Width < 1) return;
            Color background = e.Item.Selected ? Theme.BrandLight : Theme.Surface;
            using var fill = new SolidBrush(background);
            e.Graphics.FillRectangle(fill,cell);
            using var line = new Pen(Theme.Line);
            e.Graphics.DrawLine(line,cell.Left,cell.Bottom-1,cell.Right,cell.Bottom-1);
            if (e.Item.Selected && e.Header.DisplayIndex == 0)
            {
                using var accent = new SolidBrush(Theme.Brand);
                e.Graphics.FillRectangle(accent,cell.Left,cell.Top,3,cell.Height);
            }
            if (cell.Width > 16)
                TextRenderer.DrawText(e.Graphics,e.SubItem.Text,e.SubItem.Font,Rectangle.Inflate(cell,-7,0),e.SubItem.ForeColor,flags);
            if (e.Item.Focused && list.Focused && e.Header.DisplayIndex == 0)
                ControlPaint.DrawFocusRectangle(e.Graphics, cell);
        };
        return list;
    }

    public static RichTextBox Detail(string name, int height = 88) => new()
    {
        Dock = DockStyle.Bottom, Height = height, ReadOnly = true, DetectUrls = false,
        BackColor = Theme.BrandLight, ForeColor = Theme.Ink, BorderStyle = BorderStyle.None,
        Font = Theme.TextFont(9.5F), ScrollBars = RichTextBoxScrollBars.Vertical, AccessibleName = name
    };

    public static Panel Table(ListView list, RichTextBox detail, Func<ListViewItem, string> describe, Label empty = null)
    {
        var card = new CardPanel { Dock = DockStyle.Fill, Padding = new Padding(1), Margin = Padding.Empty, AccessibleName = list.AccessibleName };
        list.SelectedIndexChanged += (_, _) =>
            detail.Text = list.SelectedItems.Count == 0 ? "" : describe(list.SelectedItems[0]);
        card.Controls.Add(list);
        if (empty != null) card.Controls.Add(empty);
        card.Controls.Add(detail);
        return card;
    }

    public static ListView Questions(bool showRequirement, bool includeProject = false)
    {
        var list = List(L("Kết quả từng câu", "Question results"));
        list.Columns.Add(L("Câu", "Question"));
        if (showRequirement) list.Columns.Add(L("Yêu cầu", "Requirement"));
        int verdict = list.Columns.Count;
        list.Columns.Add(L("Kết quả", "Result"));
        list.Columns.Add(L("Nhận xét", "Feedback"));
        void FitColumns()
        {
            int Px(int value) => UiScale.Pixels(list, value);
            int number = Px(!showRequirement ? 94 : includeProject || UiLanguage.English ? 86 : 60);
            int requirement = showRequirement ? RuntimeCompat.Clamp(list.ClientSize.Width / 3, Px(220), Px(420)) : 0;
            list.Columns[0].Width = number;
            if (showRequirement) list.Columns[1].Width = requirement;
            list.Columns[verdict].Width = Px(136);
            list.Columns[verdict + 1].Width = Math.Max(Px(110), list.ClientSize.Width - number - requirement - Px(136) - 8);
        }
        list.Resize += (_, _) => FitColumns();
        list.HandleCreated += (_, _) => FitColumns();
        return list;
    }

    public static void SelectFirst(ListView list)
    {
        if (list.Items.Count > 0) list.Items[0].Focused = list.Items[0].Selected = true;
    }

    public static Button Back(EventHandler clicked)
    {
        var button = Theme.Button(L("Về danh sách bài thi", "Back to exams"), true);
        button.Click += clicked;
        return button;
    }

    public static FlowLayoutPanel Footer(params Button[] buttons)
    {
        var row = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom, Height = 50, Padding = new Padding(0, 7, 0, 0),
            WrapContents = false, FlowDirection = FlowDirection.RightToLeft
        };
        row.Controls.AddRange(buttons);
        return row;
    }
}
