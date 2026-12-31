using MosTrainer.Models;
namespace MosTrainer.UI;

public sealed class MosSummaryDialog : Form
{
    public Exam SelectedProject { get; private set; }
    public int SelectedQuestion { get; private set; }
    private readonly TreeView _tree = new() { Dock = DockStyle.Fill, BorderStyle = BorderStyle.None, FullRowSelect = true, HideSelection = false, ShowNodeToolTips = true, ItemHeight = 30, AccessibleName = L("Danh sách project và câu hỏi", "Projects and questions") };
    public MosSummaryDialog(IReadOnlyList<Exam> projects, IReadOnlyDictionary<string, bool[]> viewed, IReadOnlyDictionary<string, bool[]> review, IReadOnlyDictionary<string, bool[]> complete, bool englishQuestions = false)
    {
        Theme.Configure(this, L("Tổng hợp bài thi MOS", "MOS exam summary"), new Size(640, 640), new Size(520, 440));
        BackColor = Theme.Surface; Padding = new Padding(18); MaximizeBox = false; MinimizeBox = false;
        _tree.ItemHeight = UiScale.Pixels(this, 26);
        var top = new Panel { Dock = DockStyle.Top, Height = 112 };
        var title = Theme.Label(L("Tổng hợp bài thi", "Exam summary"), 19, true); title.Dock = DockStyle.Top;
        var legend = Theme.Label(L("✓ Đã xem     ⚑ Xem lại     ● Đã đánh dấu hoàn thành", "✓ Viewed     ⚑ Flagged     ● Marked complete"), 9, color: Theme.Muted); legend.Dock = DockStyle.Bottom; legend.Height = 24; legend.AutoSize = false;
        var search = new CueTextBox { Dock = DockStyle.Bottom, PlaceholderText = L("Tìm project hoặc nội dung câu hỏi", "Search projects or questions"), AccessibleName = L("Tìm câu hỏi MOS", "Search MOS questions") };
        var filter = ReviewUi.Filter(L("Tìm câu hỏi", "Find question"), search);
        filter.Dock = DockStyle.Bottom;
        top.Controls.Add(filter); top.Controls.Add(legend); top.Controls.Add(title);
        var empty = Theme.Label(L("Không tìm thấy câu hỏi. Hãy thử từ khác hoặc xóa bộ lọc.", "No matching questions. Try another term or clear the filter."), 10, color:Theme.Muted);
        empty.AutoSize = false;
        empty.TextAlign = ContentAlignment.MiddleCenter;
        empty.Dock = DockStyle.Fill;
        var detail = ReviewUi.Detail(L("Nội dung câu hỏi", "Question details"), 80);
        var go = Theme.Action(L("Đi đến câu", "Go to question"), Theme.Brand, (_, _) => Go());
        go.Width = 122;
        void SelectQuestion()
        {
            var target = _tree.SelectedNode?.Tag as Tuple<Exam, int>;
            go.Enabled = target != null;
            if (target == null) { detail.Clear(); return; }
            var project = target.Item1;
            int index = target.Item2;
            var status = new List<string> { project.NumberedTitle, L($"Câu {index + 1}", $"Question {index + 1}") };
            if (viewed[project.Id][index]) status.Add(L("Đã xem", "Viewed"));
            if (review[project.Id][index]) status.Add(L("Xem lại", "Flagged"));
            if (complete[project.Id][index]) status.Add(L("Đã đánh dấu hoàn thành", "Marked complete"));
            detail.Text = string.Join(" · ", status) + "\n" + project.Tasks[index].PromptFor(englishQuestions);
        }
        void Build()
        {
            string query = search.Text.Trim();
            _tree.BeginUpdate(); _tree.Nodes.Clear();
            foreach (var project in projects)
            {
                var group = new TreeNode(project.NumberedTitle) { BackColor = Theme.BrandLight, ForeColor = Theme.Brand };
                for (int i = 0; i < project.Tasks.Count; i++)
                {
                    string text = L("Câu ", "Question ") + (i + 1) + ": " + project.Tasks[i].TitleFor(englishQuestions);
                    string prompt = project.Tasks[i].PromptFor(englishQuestions);
                    if (query.Length > 0 && (text + "\n" + project.NumberedTitle + "\n" + prompt).IndexOf(query, StringComparison.OrdinalIgnoreCase) < 0) continue;
                    string flags = (viewed[project.Id][i] ? "✓ " : "") + (review[project.Id][i] ? "⚑ " : "") + (complete[project.Id][i] ? "● " : "");
                    group.Nodes.Add(new TreeNode(flags + (text.Length > 70 ? text.Substring(0, 67) + "…" : text)) { ToolTipText = text + "\n" + prompt, Tag = Tuple.Create(project, i), ForeColor = review[project.Id][i] ? Theme.Review : Theme.Ink });
                }
                if (group.Nodes.Count > 0) _tree.Nodes.Add(group);
            }
            _tree.ExpandAll();
            bool found = _tree.Nodes.Count > 0;
            _tree.Visible = detail.Visible = found;
            empty.Visible = !found;
            if (found)
            {
                _tree.SelectedNode = _tree.Nodes[0].Nodes[0];
                _tree.TopNode = _tree.Nodes[0];
            }
            _tree.EndUpdate();
            SelectQuestion();
        }
        search.TextChanged += (_, _) => Build();
        void Go() { if (_tree.SelectedNode?.Tag is Tuple<Exam, int> target) { SelectedProject = target.Item1; SelectedQuestion = target.Item2; DialogResult = DialogResult.OK; } }
        var finish = Theme.Action(L("Kết thúc bài", "Finish exam"), Theme.Brand, (_, _) => DialogResult = DialogResult.Retry); finish.Width = 112;
        var save = Theme.Action(L("Lưu bài", "Save exam"), Theme.Brand, (_, _) => DialogResult = DialogResult.Yes); save.Width = 88;
        var cancel = Theme.Action(L("Đóng", "Close"), Theme.Muted, (_, _) => DialogResult = DialogResult.Cancel); cancel.Width = 80;
        Theme.SetPrimary(save, false);
        Theme.SetPrimary(finish, false);
        var buttons = ReviewUi.Footer(go, save, finish, cancel);
        _tree.NodeMouseDoubleClick += (_, e) => { if (e.Node.Tag != null) Go(); };
        _tree.AfterSelect += (_, _) => SelectQuestion();
        Controls.Add(_tree);
        Controls.Add(empty);
        Controls.Add(detail);
        Controls.Add(buttons);
        Controls.Add(top);
        search.TabIndex = top.TabIndex = 0;
        _tree.TabIndex = 1;
        detail.TabIndex = 2;
        buttons.TabIndex = 3;
        AcceptButton = go;
        CancelButton = cancel;
        ResumeLayout(true);
        Build();
    }
}
