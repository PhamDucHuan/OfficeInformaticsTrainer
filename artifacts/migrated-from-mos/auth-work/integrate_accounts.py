from pathlib import Path
import shutil

project = Path('D:/UNITY/APPMOSTrainer')
source = Path(__file__).parent
for folder in ['Webadmin', 'MosTrainer/Accounts', 'MosTrainer/UI']:
    shutil.copytree(source / folder, project / folder, dirs_exist_ok=True)
shutil.copy2(project / 'MosTrainer/Assets/tin-hoc-can-tho.png', project / 'Webadmin/public/logo.png')

def edit(relative, replacements):
    file = project / relative
    current = file.read_text('utf-8-sig')
    for old, new in replacements:
        if current.count(old) != 1:
            raise ValueError(f'{relative}: expected one match for {old}')
        current = current.replace(old, new)
    file.write_text(current, 'utf-8')

p = project / 'MosTrainer/Program.cs'
s = p.read_text('utf-8-sig')
s = s[:s.index('        string resumeExam')] + '''        while (true)
        {
            using var accounts = new Accounts.AccountClient();
            using var login = new UI.LoginForm(accounts);
            if (login.ShowDialog() != DialogResult.OK) return;
            using var main = new UI.MainForm(initialProgram: program, initialOfficeVersion: version,
                studyLaunchOptions: accounts.Profile.StudyOptions(), accounts: accounts);
            Application.Run(main);
            accounts.Logout().GetAwaiter().GetResult();
            if (!main.SignOutRequested) return;
        }
    }
}
'''
p.write_text(s, 'utf-8')

edit('MosTrainer/UI/MainForm.cs', [
    ('using MosTrainer.Models;', 'using MosTrainer.Models;\nusing MosTrainer.Accounts;'),
    ('StudyLaunchOptions studyLaunchOptions = null)', 'StudyLaunchOptions studyLaunchOptions = null, AccountClient accounts = null)'),
    ('        _program = ExamPrograms.Normalize(initialProgram);', '        _accounts = accounts;\n        _program = ExamPrograms.Normalize(initialProgram);'),
    ('        Load += (_, _) =>', '''        if (_accounts != null)
        {
            _name.Text = _accounts.Profile.Name;
            _name.ReadOnly = true;
            foreach (var entry in _programNav) entry.Value.Visible = CanSee(entry.Key);
        }
        Load += (_, _) =>'''),
    ('        Nav("?    Hướng dẫn", ShowGuide);', '''        Nav("?    Hướng dẫn", ShowGuide);
        if (_accounts != null) Nav("Đăng xuất", () => { SignOutRequested = true; Close(); });'''),
    ('        SelectProgram(_program);\n        if (errors.Count', '        RefreshPermissions();\n        if (errors.Count'),
    ('        _program = ExamPrograms.Normalize(program);', '''        program = ExamPrograms.Normalize(program);
        if (!CanSee(program) && (CanSee(ExamPrograms.Mos) || CanSee(ExamPrograms.Basic) || CanSee(ExamPrograms.Advanced))) return;
        _program = program;'''),
    ('        foreach (var button in _applicationNav) button.Visible = isMos;', '''        for (int i = 0; i < _applicationNav.Count; i++)
            _applicationNav[i].Visible = isMos && CanSee(ExamPrograms.Mos, new[] { "word", "excel", "powerpoint" }[i]);
        foreach (var button in _filters) button.Visible = isMos && CanSee(ExamPrograms.Mos, (string)button.Tag);'''),
    ('        _appFilter = app;', '        if (!CanSee(_program, app)) app = "all";\n        _appFilter = app;'),
    ('_exams.Where(e => e.ProgramKey == _program &&', '_exams.Where(e => CanSee(e) && e.ProgramKey == _program &&'),
    ('var view = new HistoryView(historyPath, _program);', 'var view = new HistoryView(_accounts == null ? historyPath : _studyLaunchOptions.HistoryPath, _program);'),
    ('    private void OpenSample()\n', '    private async void OpenSample()\n'),
    ('        if (_selected == null || _selected.QuestionCount == 0) return;', '''        var selected = _selected;
        if (selected == null || selected.QuestionCount == 0 || !await CheckAccountAccess(selected) || selected != _selected) return;'''),
    ('    private void StartExam(bool startFresh)\n    {\n        if (_selected == null) return;', '''    private async void StartExam(bool startFresh)
    {
        var selected = _selected;
        if (selected == null || !await CheckAccountAccess(selected) || selected != _selected) return;'''),
])

edit('MosTrainer/UI/MainForm.Mos.cs', [
    ('button.Click += (_, _) => Filter(app);', 'button.Tag = app; button.Click += (_, _) => Filter(app);'),
    ('bool mos = _program == ExamPrograms.Mos, subjects = mos && _appFilter == "all";', 'bool mos = _program == ExamPrograms.Mos, subjects = mos && CanSee(_program) && _appFilter == "all";'),
    ('        _mosSearch.Visible = mos;', '''        if (mos && !CanSee(_program))
        {
            _cards.Visible = false;
            _pageTitle.Text = "Chưa có quyền làm bài";
            _pageDescription.Text = "Liên hệ quản trị viên để được cấp quyền. Đăng nhập lại sau khi quyền được cập nhật.";
        }
        _mosSearch.Visible = mos && CanSee(_program);'''),
    ('card.Visible = card.AccessibleName.IndexOf', 'card.Visible = CanSee(ExamPrograms.Mos, (string)card.Tag) && card.AccessibleName.IndexOf'),
    ('        SelectExam(exam);', '        if (!CanSee(exam)) return;\n        SelectExam(exam);'),
    ('StudyPracticeSession.HasSavedProject(exam, _studyLaunchOptions));', 'StudyPracticeSession.HasSavedProject(exam, _studyLaunchOptions), accountNameLocked: _accounts != null);'),
])

edit('MosTrainer/UI/MosExamVisuals.cs', [
    ('bool training, string student, bool saved)', 'bool training, string student, bool saved, bool accountNameLocked = false)'),
    ('_student.Text = student;', '_student.Text = student; _student.ReadOnly = accountNameLocked;'),
])
