using MosTrainer.Office;

namespace MosTrainer.UI;

internal sealed class Mos2016SettingsDialog : Form
{
    public Mos2016SettingsDialog()
    {
        Theme.Configure(this, L("Cài đặt", "Settings"), new Size(640, 360), new Size(560, 350));
        StartPosition = FormStartPosition.CenterParent;
        MinimizeBox = MaximizeBox = false;
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(22), ColumnCount = 1, RowCount = 5 };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        foreach (int height in new[] { 44, 60, 48, 50 })
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        var title = Theme.Label(L("Thư mục làm bài MOS 2016", "MOS 2016 practice folder"), 15, true);
        var note = Theme.Label(L("Mỗi lượt làm bài có một thư mục riêng trong OfficeTrainer. Sau khi chấm xong, ứng dụng sẽ dọn thư mục của lượt đó. Thay đổi áp dụng từ lượt mở bài tiếp theo.",
            "Each attempt gets its own folder in OfficeTrainer. It is removed after grading. Changes apply the next time you open an exam."), 10, color: Theme.Muted);
        note.AutoSize = false;
        note.Dock = DockStyle.Fill;
        var path = new TextBox { ReadOnly = true, Dock = DockStyle.Fill, Text = Mos2016FolderSettings.Folder,
            AccessibleName = title.Text, BackColor = Theme.Surface, ForeColor = Theme.Ink };
        var browse = Theme.Button(L("Chọn thư mục…", "Choose folder…"));
        var reset = Theme.Button(L("Dùng mặc định", "Use default"));
        var save = Theme.Button(L("Lưu cài đặt", "Save settings"), true);
        var cancel = Theme.Button(L("Hủy", "Cancel"));
        browse.Click += (_, _) =>
        {
            using var picker = new FolderBrowserDialog
            {
                Description = L("Chọn nơi đặt thư mục OfficeTrainer", "Choose the parent of OfficeTrainer"),
                SelectedPath = Path.GetDirectoryName(path.Text), ShowNewFolderButton = true
            };
            if (picker.ShowDialog(this) == DialogResult.OK) path.Text = Mos2016FolderSettings.Under(picker.SelectedPath);
        };
        reset.Click += (_, _) => path.Text = Mos2016FolderSettings.DefaultFolder;
        save.Click += (_, _) =>
        {
            try { Mos2016FolderSettings.Folder = path.Text; DialogResult = DialogResult.OK; }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        };
        cancel.DialogResult = DialogResult.Cancel;
        AcceptButton = save;
        CancelButton = cancel;
        var choices = new FlowLayoutPanel { Dock = DockStyle.Fill, Margin = Padding.Empty };
        choices.Controls.AddRange(new Control[] { browse, reset });
        var actions = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, Margin = Padding.Empty };
        actions.Controls.AddRange(new Control[] { save, cancel });
        layout.Controls.Add(title, 0, 0);
        layout.Controls.Add(note, 0, 1);
        layout.Controls.Add(path, 0, 2);
        layout.Controls.Add(choices, 0, 3);
        layout.Controls.Add(actions, 0, 4);
        Controls.Add(layout);
        ResumeLayout(true);
    }
}
