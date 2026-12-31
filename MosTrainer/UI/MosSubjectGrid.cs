using MosTrainer.Models;

namespace MosTrainer.UI;

// Only the catalog items permitted for this account can produce a card or search result.
internal sealed class MosSubjectGrid : Panel
{
    private readonly List<MosAppCard> _items = new();
    private readonly List<Label> _headings = new();
    private List<MosAppCard[]> _rows = new();
    private int _rowHeight;

    public MosSubjectGrid()
    {
        Dock = DockStyle.Top;
        DoubleBuffered = true;
        ResizeRedraw = true;
        Margin = Padding.Empty;
        AccessibleName = L("Chọn môn thi MOS", "Choose a MOS application");
        SizeChanged += (_,_) => PlaceCards();
    }

    public void Bind(IReadOnlyList<Exam> catalog, Action<MosAppCard> open)
    {
        foreach (var card in _items) card.Dispose();
        _items.Clear();
        _rows.Clear();
        foreach (string office in OfficeVersions.All)
        {
            foreach (var group in catalog.Where(e => e.OfficeVersionKey == office).GroupBy(e => e.AppDisplay))
            {
                string app = group.Key.ToLowerInvariant();
                int mocks = group.Count(e => e.IsMosMock);
                var card = new MosAppCard(office, app, group.Key, group.Count()-mocks, mocks);
                card.Click += (_,_) => open(card);
                _items.Add(card);
                Controls.Add(card);
            }
        }
    }

    public bool Filter(string query, bool byApp)
    {
        string[] words = query.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
        var matches = _items.Where(card => words.All(word =>
            (card.Text + " " + VersionName(card.Office)).IndexOf(word,StringComparison.OrdinalIgnoreCase) >= 0));
        var groups = matches.GroupBy(card => byApp ? card.Subject : VersionName(card.Office)).ToList();
        SuspendLayout();
        try
        {
            _rows = groups.Select(group => group.ToArray()).ToList();
            while (_headings.Count < groups.Count)
            {
                var heading = Theme.Label("", 14, true);
                heading.AutoSize = false;
                heading.TextAlign = ContentAlignment.MiddleLeft;
                _headings.Add(heading);
                Controls.Add(heading);
            }
            for (int i = 0; i < _headings.Count; i++)
            {
                _headings[i].Visible = i < groups.Count;
                if (i < groups.Count) _headings[i].Text = groups[i].Key;
            }
            foreach (var card in _items) card.Visible = _rows.Any(row => row.Contains(card));
            PlaceCards();
        }
        finally { ResumeLayout(true); }
        return groups.Count > 0;
    }

    public void FocusFirst() => _rows.FirstOrDefault()?.FirstOrDefault()?.Focus();

    private static string VersionName(string office) =>
        office == OfficeVersions.Office365 ? "Microsoft 365 Apps" : "Microsoft " + OfficeVersions.Display(office);

    public void FitHeight(int available)
    {
        _rowHeight = Math.Max(UiScale.Pixels(this,144), Math.Min(UiScale.Pixels(this,234),available / 3));
        PlaceCards();
    }

    private void PlaceCards()
    {
        if (_rowHeight <= 0 || Width < 1) return;
        int P(int n) => UiScale.Pixels(this,n);
        int gap = P(18);
        int width = Math.Max(1,(ClientSize.Width-P(12)-gap*2)/3);
        int heading = P(46);
        int height = _rowHeight * _rows.Count;
        if (Height != height) Height = height;
        for (int i = 0; i < _rows.Count; i++)
        {
            int top = i * _rowHeight;
            _headings[i].SetBounds(0,top,ClientSize.Width,heading);
            for (int j = 0; j < _rows[i].Length; j++)
            {
                var card = _rows[i][j];
                card.TabIndex = i * 3 + j;
                card.SetBounds(j*(width+gap),top+heading,width,_rowHeight-heading-P(6));
            }
        }
    }
}
