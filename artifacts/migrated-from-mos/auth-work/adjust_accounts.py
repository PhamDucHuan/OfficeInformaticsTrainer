from pathlib import Path
import shutil

base = Path(__file__).parent
project = Path('D:/UNITY/APPMOSTrainer')
for name in ['.htaccess', '.gitignore', 'app/.htaccess', 'storage/.htaccess']:
    target = project / 'Webadmin' / name
    target.parent.mkdir(exist_ok=True)
    shutil.copy2(base / 'Webadmin' / name, target)

client = project / 'MosTrainer/Accounts/AccountClient.cs'
text = client.read_text('utf-8').replace('using System.Globalization;\n', '')
text = text.replace('    public StudyLaunchOptions StudyOptions()\n    {\n        var root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MosTrainer", "Accounts", Id);', '''    private string DataRoot => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MosTrainer", "Accounts", Id);

    public string HistoryPath(string program) => Path.Combine(DataRoot, "history-" + ExamPrograms.Normalize(program) + ".csv");

    public StudyLaunchOptions StudyOptions()
    {''')
text = text.replace('Path.Combine(root, "Work")','Path.Combine(DataRoot, "Work")').replace('CheckpointRoot = Path.Combine(root, "SavedProjects"),\n            HistoryPath = Path.Combine(root, "history.tsv")','CheckpointRoot = Path.Combine(DataRoot, "SavedProjects")')
text = text.replace('    private sealed class ApiReply\n    {','    private sealed class ApiReply\n    {\n        public ApiReply() { }')
client.write_text(text, 'utf-8')

main = project / 'MosTrainer/UI/MainForm.cs'
text = main.read_text('utf-8').replace('_accounts == null ? historyPath : _studyLaunchOptions.HistoryPath','_accounts?.Profile.HistoryPath(_program) ?? historyPath')
text = text.replace('results, submission.Elapsed, _studyLaunchOptions.HistoryPath);','results, submission.Elapsed, _accounts?.Profile.HistoryPath(submission.Exam.ProgramKey) ?? _studyLaunchOptions.HistoryPath);')
main.write_text(text, 'utf-8')

login = project / 'MosTrainer/UI/LoginForm.cs'
text = login.read_text('utf-8').replace('Dock = DockStyle.Fill, ColumnCount = 1, Padding', 'Dock = DockStyle.Fill, AutoScroll = true, ColumnCount = 1, Padding')
login.write_text(text, 'utf-8')
