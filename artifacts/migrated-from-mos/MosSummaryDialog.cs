using MosTrainer.Models;
namespace MosTrainer.UI;

public sealed class MosSummaryDialog : Form
{
    public Exam SelectedProject { get; private set; }
    public int SelectedQuestion { get; private set; }
    private readonly TreeView _tree = new() { Dock = DockStyle.Fill, BorderStyle = BorderStyle.None, FullRowSelect = true, HideSelection = false, ItemHeight = 30, AccessibleName = "Danh sách project và câu hỏi" };
    public MosSummaryDialog(IReadOnlyList<Exam> projects, IReadOnlyDictionary<string, bool[]> viewed, IReadOnlyDictionary<string, bool[]> review, IReadOnlyDictionary<string, bool[]> complete)
    {
        Theme.Configure(this, "Tổng hợp bài thi MOS", new Size(640, 640), new Size(520, 440));
        BackColor = Color.White; Padding = new Padding(18); MaximizeBox = false; MinimizeBox = false;
        var top = new Panel { Dock = DockStyle.Top, Height = 102 };
        var title = Theme.Label("Tổng hợp bài thi", 19); title.Dock = DockStyle.Top;
        var legend = Theme.Label("✓ Đã xem     ⚑ Xem lại     ● Đã đánh dấu hoàn thành", 9, color: Theme.Muted); legend.Dock = DockStyle.Bottom; legend.Height = 24; legend.AutoSize = false;
        var search = new CueTextBox { Dock = DockStyle.Bottom, PlaceholderText = "Tìm project hoặc nội dung câu hỏi", AccessibleName = "Tìm câu hỏi MOS" };
        top.Controls.Add(search); top.Controls.Add(legend); top.Controls.Add(title);
        void Build()
        {
            _tree.BeginUpdate(); _tree.Nodes.Clear();
            foreach (var project in projects)
            {
                var group = new TreeNode(project.NumberedTitle) { BackColor = Color.FromArgb(4, 111, 183), ForeColor = Color.White };
                for (int i = 0; i < project.Tasks.Count; i++)
                {
                    string text = "Câu " + (i + 1) + ": " + project.Tasks[i].Title;
                    if (search.Text.Length > 0 && (text + project.NumberedTitle).IndexOf(search.Text, StringComparison.OrdinalIgnoreCase) < 0) continue;
                    string flags = (viewed[project.Id][i] ? "✓ " : "") + (review[project.Id][i] ? "⚑ " : "") + (complete[project.Id][i] ? "● " : "");
                    group.Nodes.Add(new TreeNode(flags + text) { Tag = Tuple.Create(project, i), ForeColor = review[project.Id][i] ? Color.DarkOrange : Color.FromArgb(65, 65, 65) });
                }
                if (group.Nodes.Count > 0) _tree.Nodes.Add(group);
            }
            _tree.ExpandAll(); _tree.EndUpdate();
        }
        search.TextChanged += (_, _) => Build();
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 42, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
        void Go() { if (_tree.SelectedNode?.Tag is Tuple<Exam, int> target) { SelectedProject = target.Item1; SelectedQuestion = target.Item2; DialogResult = DialogResult.OK; } }
        var finish = MosVisuals.Action("Kết thúc bài", MosVisuals.Blue, (_, _) => DialogResult = DialogResult.Retry); finish.Width = 112;
        var save = MosVisuals.Action("Lưu bài", MosVisuals.Blue, (_, _) => DialogResult = DialogResult.Yes); save.Width = 88;
        var go = MosVisuals.Action("Đi đến câu", MosVisuals.Blue, (_, _) => Go()); go.Width = 112;
        var cancel = MosVisuals.Action("Đóng", Color.Gray, (_, _) => DialogResult = DialogResult.Cancel); cancel.Width = 80;
        buttons.Controls.AddRange(new Control[] { finish, save, go, cancel });
        _tree.NodeMouseDoubleClick += (_, _) => Go(); _tree.AfterSelect += (_, _) => go.Enabled = _tree.SelectedNode?.Tag != null;
        Controls.Add(_tree); Controls.Add(buttons); Controls.Add(top); CancelButton = cancel; Build();
    }
}
