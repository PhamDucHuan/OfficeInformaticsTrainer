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
    private readonly ListView _list = ReviewUi.List(L("Bảng điểm", "Score history"));
    private readonly Label _empty = Theme.Label(L("Chưa có kết quả nào. Hoàn thành và nộp một bài để xem tại đây.", "No results yet. Complete and submit an exam to see its result here."), 11, color: Theme.Muted);
    private readonly Label _count = Theme.Label("", 10, color: Theme.Muted);
    private readonly CueTextBox _search = new() { PlaceholderText = L("Tìm học viên, môn hoặc dự án…", "Search by student, application, or project…"), Width = 340, AccessibleName = L("Tìm kết quả", "Search results") };
    private readonly string _path;
    private readonly Button _csv = Theme.Button(L("Mở tệp CSV", "Open CSV"));
    private readonly RichTextBox _detail = ReviewUi.Detail(L("Chi tiết lần làm bài", "Attempt details"), 68);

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
        var reload = Theme.Button(L("Tải lại", "Reload"));
        reload.Click += (_, _) => ReadHistory();
        var tools = ReviewUi.Filter(L("Tìm kết quả", "Find results"), _search, reload);
        tools.Height = 48;
        foreach (var (titleText, width) in new[] { (L("Thời điểm", "Date and time"), 145), (L("Học viên", "Student"), 145), (L("Môn", "Application"), 95), (L("Dự án", "Project"), 280), (L("Chế độ", "Mode"), 95), (L("Điểm", "Score"), 65), (L("Kết quả", "Result"), 90), (L("Thời gian", "Duration"), 85) })
            _list.Columns.Add(titleText, width);
        void FitColumns()
        {
            bool compact = _list.ClientSize.Width < UiScale.Pixels(this, 1030);
            int[] order = compact ? new[] { 1, 3, 5, 6, 0, 2, 4, 7 } : Enumerable.Range(0, 8).ToArray();
            for (int i = 0; i < order.Length; i++) _list.Columns[order[i]].DisplayIndex = i;
            int[] widths = compact ? new[] { 138, 128, 0, 0, 0, 98, 113, 0 } : new[] { 150, 140, 102, 0, 96, 98, 115, 85 };
            int occupied = 0;
            int room = _list.ClientSize.Width - SystemInformation.VerticalScrollBarWidth;
            for (int i = 0; i < widths.Length; i++)
            {
                if (i == 3) continue;
                int target = UiScale.Pixels(this, widths[i]);
                if (_list.Columns[i].Width != target) _list.Columns[i].Width = target;
                occupied += _list.Columns[i].Width;
            }
            int project = Math.Max(UiScale.Pixels(this, compact ? 115 : 180), room - occupied);
            if (_list.Columns[3].Width != project) _list.Columns[3].Width = project;
        }
        _list.Resize += (_, _) => FitColumns();
        _empty.AutoSize = false;
        _empty.Dock = DockStyle.Fill;
        _empty.TextAlign = ContentAlignment.MiddleCenter;
        var card = ReviewUi.Table(_list, _detail, item => item.ToolTipText, _empty);
        ReturnButton = ReviewUi.Back((_, _) => BackRequested?.Invoke(this, EventArgs.Empty));
        var bottom = ReviewUi.Footer(ReturnButton, _csv);
        var csv = _csv;
        csv.Enabled = File.Exists(_path);
        csv.Click += (_, _) =>
        {
            try { Process.Start(new ProcessStartInfo(_path) { UseShellExecute = true }); }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, L("Không mở được tệp", "Could not open the file"), MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        };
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
        _list.Items.Clear();
        _detail.Visible = false;
        _csv.Enabled = File.Exists(_path);
        try
        {
            if (_csv.Enabled)
            {
                using var parser = new TextFieldParser(_path, System.Text.Encoding.UTF8);
                parser.SetDelimiters(",");
                parser.HasFieldsEnclosedInQuotes = true;
                void Validate(string[] fields)
                {
                    if (fields == null || fields.Length < 8)
                        throw new InvalidDataException(L("Mỗi dòng CSV cần có ít nhất 8 cột.", "Each CSV row needs at least 8 columns."));
                }
                if (!parser.EndOfData) Validate(parser.ReadFields());
                while (!parser.EndOfData)
                {
                    var row = parser.ReadFields();
                    Validate(row);
                    _rows.Add(row);
                }
                _rows.Reverse();
            }
            _search.Enabled = true;
            RefreshRows();
        }
        catch (Exception ex)
        {
            _rows.Clear();
            _count.Text = L("Kiểm tra tệp CSV rồi chọn Tải lại.", "Check the CSV file and select Reload.");
            _search.Enabled = false;
            _empty.Text = L("Không đọc được lịch sử kết quả.\n", "Could not read the score history.\n") + ex.Message;
            _list.Visible = false;
            _empty.Visible = true;
        }
    }

    private void RefreshRows()
    {
        string search = _search.Text.Trim();
        if (!_search.Enabled) return;
        _list.BeginUpdate();
        _list.Items.Clear();
        foreach (var row in _rows)
        {
            var values = row.Take(8).ToArray();
            if (UiLanguage.English)
            {
                values[4] = values[4] switch { "Luyện tập" or "Ôn luyện" => "Practice", "Thi thử" => "Mock exam", _ => values[4] };
                values[6] = values[6] switch { "Đạt" => "Pass", "Chưa đạt" or "Không đạt" => "Fail", "Cần đối chiếu" => "Needs review", _ => values[6] };
            }
            if (search.Length > 0 && !row.Concat(values).Any(field => field.Contains(search, StringComparison.OrdinalIgnoreCase))) continue;
            string details = $"{values[1]}  ·  {values[2]}  ·  {values[3]}\n{values[0]}  ·  {values[4]}  ·  {values[5]}  ·  {values[6]}  ·  {values[7]}";
            if (row.Length > 8 && !string.IsNullOrWhiteSpace(row[8]))
                details += "\n" + L("Đ = Đúng, S = Sai, ? = Cần đối chiếu", "Đ = Correct, S = Incorrect, ? = Needs review") + "   ·   " + row[8];
            var item = new ListViewItem(values) { ToolTipText = details };
            item.SubItems[6].ForeColor = row[6].Equals("Đạt", StringComparison.OrdinalIgnoreCase) ? Theme.Pass : row[6].Equals("Cần đối chiếu", StringComparison.OrdinalIgnoreCase) ? Theme.Muted : Theme.Fail;
            item.UseItemStyleForSubItems = false;
            _list.Items.Add(item);
        }
        _list.EndUpdate();
        int count = _list.Items.Count;
        _detail.Visible = count > 0;
        ReviewUi.SelectFirst(_list);
        _count.Text = L($"{count} kết quả  ·  Ôn luyện: 100 điểm · Thi thử: 1.000 điểm · Mức đạt 70%", $"{count} results  ·  Practice: 100 points · Mock exam: 1,000 points · Pass: 70%");
        _empty.Text = _rows.Count == 0 ? L("Chưa có kết quả nào. Hoàn thành và nộp một bài để xem tại đây.", "No results yet. Complete and submit an exam to see its result here.") : L("Không tìm thấy kết quả phù hợp.", "No matching results.");
        _empty.Visible = count == 0;
        _list.Visible = count > 0;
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
