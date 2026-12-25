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
        BackColor = Color.White; Padding = new Padding(18); MaximizeBox = false; MinimizeBox = false;
        var top = new Panel { Dock = DockStyle.Top, Height = 102 };
        var title = Theme.Label(L("Tổng hợp bài thi", "Exam summary"), 19); title.Dock = DockStyle.Top;
        var legend = Theme.Label(L("✓ Đã xem     ⚑ Xem lại     ● Đã đánh dấu hoàn thành", "✓ Viewed     ⚑ Flagged     ● Marked complete"), 9, color: Theme.Muted); legend.Dock = DockStyle.Bottom; legend.Height = 24; legend.AutoSize = false;
        var search = new CueTextBox { Dock = DockStyle.Bottom, PlaceholderText = L("Tìm project hoặc nội dung câu hỏi", "Search projects or questions"), AccessibleName = L("Tìm câu hỏi MOS", "Search MOS questions") };
        top.Controls.Add(search); top.Controls.Add(legend); top.Controls.Add(title);
        void Build()
        {
            _tree.BeginUpdate(); _tree.Nodes.Clear();
            foreach (var project in projects)
            {
                var group = new TreeNode(project.NumberedTitle) { BackColor = Color.FromArgb(4, 111, 183), ForeColor = Color.White };
                for (int i = 0; i < project.Tasks.Count; i++)
                {
                    string text = L("Câu ", "Question ") + (i + 1) + ": " + project.Tasks[i].TitleFor(englishQuestions);
                    if (search.Text.Length > 0 && (text + project.NumberedTitle).IndexOf(search.Text, StringComparison.OrdinalIgnoreCase) < 0) continue;
                    string flags = (viewed[project.Id][i] ? "✓ " : "") + (review[project.Id][i] ? "⚑ " : "") + (complete[project.Id][i] ? "● " : "");
                    group.Nodes.Add(new TreeNode(flags + (text.Length > 70 ? text.Substring(0, 67) + "…" : text)) { ToolTipText = text, Tag = Tuple.Create(project, i), ForeColor = review[project.Id][i] ? Color.DarkOrange : Color.FromArgb(65, 65, 65) });
                }
                if (group.Nodes.Count > 0) _tree.Nodes.Add(group);
            }
            _tree.ExpandAll(); _tree.EndUpdate();
        }
        _tree.DrawMode = TreeViewDrawMode.OwnerDrawText;
        _tree.DrawNode += (_, e) => {
            if (e.Node.Tag != null) { e.DrawDefault = true; return; }
            using var bg = new SolidBrush(Color.FromArgb(4, 111, 183));
            e.Graphics.FillRectangle(bg, new Rectangle(0, e.Bounds.Y, _tree.ClientSize.Width, e.Bounds.Height));
            TextRenderer.DrawText(e.Graphics, e.Node.Text, _tree.Font, e.Bounds, Color.White, TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        };
        search.TextChanged += (_, _) => Build();
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 42, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
        void Go() { if (_tree.SelectedNode?.Tag is Tuple<Exam, int> target) { SelectedProject = target.Item1; SelectedQuestion = target.Item2; DialogResult = DialogResult.OK; } }
        var finish = MosVisuals.Action(L("Kết thúc bài", "Finish exam"), MosVisuals.Blue, (_, _) => DialogResult = DialogResult.Retry); finish.Width = 112;
        var save = MosVisuals.Action(L("Lưu bài", "Save exam"), MosVisuals.Blue, (_, _) => DialogResult = DialogResult.Yes); save.Width = 88;
        var go = MosVisuals.Action(L("Đi đến câu", "Go to question"), MosVisuals.Blue, (_, _) => Go()); go.Width = 112;
        var cancel = MosVisuals.Action(L("Đóng", "Close"), Color.Gray, (_, _) => DialogResult = DialogResult.Cancel); cancel.Width = 80;
        buttons.Controls.AddRange(new Control[] { finish, save, go, cancel });
        _tree.NodeMouseDoubleClick += (_, _) => Go(); _tree.AfterSelect += (_, _) => go.Enabled = _tree.SelectedNode?.Tag != null;
        Controls.Add(_tree); Controls.Add(buttons); Controls.Add(top); CancelButton = cancel; Build(); ResumeLayout(true);
    }
}
