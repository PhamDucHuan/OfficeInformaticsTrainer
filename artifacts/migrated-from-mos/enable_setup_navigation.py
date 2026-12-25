from pathlib import Path
r=Path('D:/UNITY/APPMOSTrainer')
p=r/'MosTrainer/UI/MosExamVisuals.cs';s=p.read_text('utf-8');start=s.index('        var sideTitle =');end=s.index('        var page =',start)
s=s[:start]+'''        var nav = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, Padding = new Padding(0, 12, 0, 0) };
        var brand = Theme.Label("TIN HỌC CẦN THƠ", 10, true, Color.White); brand.AutoSize = false; brand.Size = new Size(164, 44); nav.Controls.Add(brand);
        void Nav(string text, DialogResult result) {
            var b = MosVisuals.Action(text, MosVisuals.Navy, (_, _) => DialogResult = result); b.Width = 160; b.Height = 38; b.TextAlign = ContentAlignment.MiddleLeft; nav.Controls.Add(b);
        }
        Nav("⌂   Trang chủ", DialogResult.Cancel); Nav("▤   Bảng điểm", DialogResult.Abort); Nav("?   Hướng dẫn", DialogResult.No);
        side.Controls.Add(nav); side.Controls.Add(logo);
'''+s[end:];p.write_text(s,'utf-8')
p=r/'MosTrainer/UI/MainForm.Mos.cs';s=p.read_text('utf-8').replace('        if (result == DialogResult.Ignore)', '        if (result == DialogResult.Abort) { ShowHistory(); return; }\n        if (result == DialogResult.No) { ShowGuide(); return; }\n        if (result == DialogResult.Ignore)');p.write_text(s,'utf-8')
