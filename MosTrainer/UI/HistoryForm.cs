using System.Diagnostics;
using Microsoft.VisualBasic.FileIO;
using MosTrainer.Grading;
using MosTrainer.Models;

namespace MosTrainer.UI;

/// <summary>Hiển thị lịch sử CSV hiện có ngay trong ứng dụng.</summary>
public class HistoryView : UserControl
{
    public event EventHandler BackRequested;
    public Button ReturnButton { get; private set; }
    private readonly List<string[]> _rows = new();
    private readonly ListView _list = new() { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true, HideSelection = false, BorderStyle = BorderStyle.None };
    private readonly Label _empty = Theme.Label(L("Chưa có kết quả nào. Hoàn thành và nộp một bài để xem tại đây.", "No results yet. Complete and submit an exam to see its result here."), 11, color: Theme.Muted);
    private readonly Label _count = Theme.Label("", 10, color: Theme.Muted);
    private readonly CueTextBox _search = new() { PlaceholderText = L("Tìm học viên, môn hoặc dự án…", "Search by student, application, or project…"), Width = 340, AccessibleName = L("Tìm kết quả", "Search results") };
    private readonly string _path;

    public HistoryView(string historyPath = null, string program = ExamPrograms.Mos)
    {
        _path = historyPath ?? ResultStore.PathForProgram(program);
        string programName = ExamPrograms.Display(program);
        Theme.ConfigureView(this);
        var body = new Panel { Dock = DockStyle.Fill, Padding = new Padding(24) };
        var heading = new Panel { Dock = DockStyle.Top, Height = 78 };
        var title = Theme.Label(L($"Kết quả thi {programName}", $"{programName} exam results"), 22, true);
        title.Dock = DockStyle.Top;
        _count.Dock = DockStyle.Bottom;
        _count.Height = 28;
        _count.AutoSize = false;
        heading.Controls.Add(_count);
        heading.Controls.Add(title);
        var tools = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 46 };
        tools.Controls.Add(_search);
        var card = new CardPanel { Dock = DockStyle.Fill, Padding = new Padding(1), AccessibleName = L("Danh sách kết quả", "Results list") };
        foreach (var (titleText, width) in new[] { (L("Thời điểm", "Date and time"), 145), (L("Học viên", "Student"), 145), (L("Môn", "Application"), 95), (L("Dự án", "Project"), 280), (L("Chế độ", "Mode"), 95), (L("Điểm", "Score"), 65), (L("Kết quả", "Result"), 90), (L("Thời gian", "Duration"), 85) })
            _list.Columns.Add(titleText, width);
        _list.ShowItemToolTips = true;
        void FitColumns()
        {
            bool compact = _list.ClientSize.Width < UiScale.Pixels(this, 900);
            int[] order = compact ? new[] { 1, 3, 5, 6, 0, 2, 4, 7 } : Enumerable.Range(0, 8).ToArray();
            for (int i = 0; i < order.Length; i++) _list.Columns[order[i]].DisplayIndex = i;
            int[] widths = compact ? new[] { 120, 110, 75, 0, 90, 55, 75, 60 } : new[] { 156, 180, 105, 0, 105, 65, 105, 85 };
            int occupied = 0;
            for (int i = 0; i < widths.Length; i++)
            {
                if (i == 3) continue;
                _list.Columns[i].Width = UiScale.Pixels(this, widths[i]);
                occupied += _list.Columns[i].Width;
            }
            _list.Columns[3].Width = compact ? UiScale.Pixels(this, 150) : Math.Max(UiScale.Pixels(this, 220), _list.ClientSize.Width - occupied - 8);
        }
        _list.Resize += (_, _) => FitColumns();
        _empty.AutoSize = false;
        _empty.Dock = DockStyle.Fill;
        _empty.TextAlign = ContentAlignment.MiddleCenter;
        card.Controls.Add(_list);
        card.Controls.Add(_empty);
        var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 60, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(0, 16, 0, 0) };
        var close = Theme.Button(L("Về danh sách bài thi", "Back to exams"));
        ReturnButton = close;
        close.Click += (_, _) => BackRequested?.Invoke(this, EventArgs.Empty);
        var csv = Theme.Button(L("Mở tệp CSV", "Open CSV"));
        csv.Enabled = File.Exists(_path);
        csv.Click += (_, _) =>
        {
            try { Process.Start(new ProcessStartInfo(_path) { UseShellExecute = true }); }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, L("Không mở được tệp", "Could not open the file"), MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        };
        bottom.Controls.Add(close);
        bottom.Controls.Add(csv);
        body.Controls.Add(card);
        body.Controls.Add(bottom);
        body.Controls.Add(tools);
        body.Controls.Add(heading);
        Controls.Add(body);
        _search.TextChanged += (_, _) => RefreshRows();
        Load += (_, _) => ReadHistory();
        Load += (_, _) => FitColumns();
        ResumeLayout(true);
    }

    private void ReadHistory()
    {
        _rows.Clear();
        try
        {
            if (File.Exists(_path))
            {
                using var parser = new TextFieldParser(_path, System.Text.Encoding.UTF8);
                parser.SetDelimiters(",");
                parser.HasFieldsEnclosedInQuotes = true;
                if (!parser.EndOfData) parser.ReadFields(); // header
                while (!parser.EndOfData)
                {
                    var row = parser.ReadFields();
                    if (row?.Length >= 8) _rows.Add(row);
                }
                _rows.Reverse();
            }
            RefreshRows();
        }
        catch (Exception ex)
        {
            _empty.Text = L("Không đọc được lịch sử kết quả.\n", "Could not read the score history.\n") + ex.Message;
            _list.Visible = false;
            _empty.Visible = true;
        }
    }

    private void RefreshRows()
    {
        string search = _search.Text.Trim();
        var matches = _rows.Where(r => search.Length == 0 || r.Any(f => f.Contains(search, StringComparison.OrdinalIgnoreCase))).ToList();
        _list.BeginUpdate();
        _list.Items.Clear();
        foreach (var row in matches)
        {
            var values = row.Take(8).ToArray();
            if (UiLanguage.English)
            {
                values[4] = values[4] switch { "Luyện tập" or "Ôn luyện" => "Practice", "Thi thử" => "Mock exam", _ => values[4] };
                values[6] = values[6] switch { "Đạt" => "Pass", "Chưa đạt" => "Fail", "Cần đối chiếu" => "Needs review", _ => values[6] };
            }
            var item = new ListViewItem(values) { ToolTipText = string.Join(" · ", row) };
            item.SubItems[6].ForeColor = row[6].Equals("Đạt", StringComparison.OrdinalIgnoreCase) ? Theme.Pass : row[6].Equals("Cần đối chiếu", StringComparison.OrdinalIgnoreCase) ? Theme.Muted : Theme.Fail;
            item.UseItemStyleForSubItems = false;
            _list.Items.Add(item);
        }
        _list.EndUpdate();
        _count.Text = L($"{matches.Count} kết quả  ·  Ôn luyện: 100 điểm · Thi thử: 1.000 điểm · Mức đạt 70%", $"{matches.Count} results  ·  Practice: 100 points · Mock exam: 1,000 points · Pass: 70%");
        _empty.Text = _rows.Count == 0 ? L("Chưa có kết quả nào. Hoàn thành và nộp một bài để xem tại đây.", "No results yet. Complete and submit an exam to see its result here.") : L("Không tìm thấy kết quả phù hợp.", "No matching results.");
        _empty.Visible = matches.Count == 0;
        _list.Visible = matches.Count > 0;
    }
}

// Host used by standalone previews; MainForm uses HistoryView directly.
public class HistoryForm : Form
{
    public HistoryForm(string historyPath = null, string program = ExamPrograms.Mos)
    {
        Theme.Configure(this, L($"MOS Trainer – Kết quả thi {ExamPrograms.Display(program)}", $"MOS Trainer – {ExamPrograms.Display(program)} exam results"), new Size(1120, 700), new Size(900, 560));
        var view = new HistoryView(historyPath, program) { Dock = DockStyle.Fill };
        view.BackRequested += (_, _) => Close();
        Controls.Add(view);
        AcceptButton = CancelButton = view.ReturnButton;
        ResumeLayout(true);
    }
}
