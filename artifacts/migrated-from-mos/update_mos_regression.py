from pathlib import Path
p=Path('D:/UNITY/APPMOSTrainer/tools/MosMockGroupTests/Program.cs');s=p.read_text('utf-8-sig')
s=s.replace('new StudyProjectForm(group.MosProjects, group.MosProjects[0], false, launchOptions: options,', 'new StudyProjectForm(group.MosProjects, group.MosProjects[0], true, launchOptions: options,')
s=s.replace('picker.Visible && picker.Enabled && picker.Items.Count == 7','Button(form, "Tổng hợp bài thi MOS").Visible && picker.Enabled && picker.Items.Count == 7').replace('visible project selector with seven choices','summary navigation has seven projects')
s=s.replace('picker.Parent.ClientRectangle.Contains(picker.Bounds) && picker.Width >= 140 && save.Parent.ClientRectangle.Contains(save.Bounds)', 'Button(form, "Tổng hợp bài thi MOS").Parent.ClientRectangle.Contains(Button(form, "Tổng hợp bài thi MOS").Bounds) && save.Parent.ClientRectangle.Contains(save.Bounds)')
s=s.replace('static void Modal(Button action, Action<StudyProjectForm> inspect)','static void Modal(Button action, Action<StudyProjectForm> inspect, bool resume = false)')
s=s.replace('int ticks = 0; Exception failure = null;', 'int ticks = 0; bool setupAccepted = false; Exception failure = null;')
s=s.replace('            var form = Application.OpenForms.OfType<StudyProjectForm>()', '''            var setup = Application.OpenForms.OfType<MosSetupDialog>().FirstOrDefault(f => f.Visible);
            if (setup != null && !setupAccepted) {
                setupAccepted = true;
                var start = resume ? All(setup).OfType<Button>().Single(b => b.Text == "Mở lại bài đã lưu") : All(setup).OfType<Button>().Single(b => b.AccessibleName == "Bắt đầu kiểm tra MOS");
                start.PerformClick(); return;
            }
            var form = Application.OpenForms.OfType<StudyProjectForm>()''')
start=s.index('        All(main).OfType<Button>().Single(b => (string)b.Tag == "mock-1")');end=s.index('        using var image = new Bitmap(main.Width',start)
s=s[:start]+'''        typeof(MainForm).GetMethod("Filter",System.Reflection.BindingFlags.NonPublic|System.Reflection.BindingFlags.Instance).Invoke(main,new object[]{"word"});
        All(main).OfType<Button>().Single(b => (string)b.Tag == "mock-1").PerformClick();
        var tiles = All(main).OfType<Button>().Where(b => b.GetType().Name == "ExamTile").ToList();
        Check("Word catalog shows a seven-project mock exam",tiles.Count==1 && tiles[0].AccessibleName.Contains("7 project, 35 câu"));
        Modal(tiles[0], form => { All(form).OfType<ComboBox>().Single().SelectedIndex = 4; Button(form, "Lưu project").PerformClick(); });
        Check("Saved mock offers resume data for the setup dialog",StudyPracticeSession.HasSavedProject(Word,options));
        Modal(tiles[0], form => { Check("Resume opens the last active project", ((Exam)All(form).OfType<ComboBox>().Single().SelectedItem).ProjectNumber == 5); form.Close(); }, resume:true);
'''+s[end:];p.write_text(s,'utf-8')
p=Path('D:/UNITY/APPMOSTrainer/README.md');s=p.read_text('utf-8');s+='''

Giao diện MOS theo video tham chiếu: trang chủ chọn Word/Excel/PowerPoint, chọn phiên bản,
chọn bài và mở thiết lập Đào tạo/Kiểm tra. Logo Tin Học Cần Thơ thay cho thương hiệu của mẫu.
Thanh đề đặt dưới Office gồm đồng hồ, Tổng hợp, Làm lại project, Lưu bài, Chấm project,
tab Tổng quan/câu hỏi và các nút Câu trước, Hoàn thành, Xem lại, Câu tiếp. Trong chế độ Đào tạo
có hướng dẫn và chấm từng câu. Tổng hợp có tìm kiếm, trạng thái đã xem/xem lại/hoàn thành,
chọn câu ở bất kỳ project nào để chuyển đến, lưu hoặc kết thúc bài thi.
Chế độ Kiểm tra đếm ngược theo thời gian của đề (mặc định 50 phút nếu đề chưa khai báo);
Đào tạo đếm lên. Bộ chấm, file nguồn và checkpoint bài làm sử dụng luồng hiện có.
Kiểm thử UI: `dotnet run --project tools/MosVideoUiTests -- D:\\UNITY\\APPMOSTrainer`;
thêm `--office` để kiểm tra chấm/lưu một bản sao trên Word thật.
''';p.write_text(s,'utf-8')
