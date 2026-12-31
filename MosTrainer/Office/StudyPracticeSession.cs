using MosTrainer.Models;
using MosTrainer.Grading;

namespace MosTrainer.Office;

public interface IStudyApplicationLauncher : IDisposable
{
    void Open(Exam part, string folder, string document);
#if NETFRAMEWORK
    void Arrange(Exam part, string document, Rectangle bounds, int dpi, bool activate);
    object GetDocument(Exam part, string document);
    IReadOnlyList<string> OpenDocumentPaths { get; }
    string DocumentFileName(string path);
    void SaveDocuments(IReadOnlyDictionary<string, string> destinations);
    void CloseDocuments();
#else
    void Arrange(Exam part, string document, Rectangle bounds, int dpi, bool activate) { }
    object GetDocument(Exam part, string document) => null;
    IReadOnlyList<string> OpenDocumentPaths => Array.Empty<string>();
    string DocumentFileName(string path) => Path.GetFileName(path);
    void SaveDocuments(IReadOnlyDictionary<string, string> destinations) => throw new NotSupportedException("Ứng dụng mở bài chưa hỗ trợ lưu project.");
    void CloseDocuments() => throw new NotSupportedException("Ứng dụng mở bài chưa hỗ trợ đóng project.");
#endif
}

public sealed class StudyLaunchOptions
{
    public Func<IStudyApplicationLauncher> LauncherFactory { get; init; } = () => new OfficeStudyApplicationLauncher();
    public string WorkspaceRoot { get; init; }
    public Func<string> Mos2016Folder { get; init; }
    public IReadOnlyDictionary<string, string> ResumeDocuments { get; set; }
    public string CheckpointRoot { get; init; }
    public string HistoryPath { get; init; }
    public Func<ISubmissionDocumentReader> SubmissionReaderFactory { get; init; } = () => new OfficeSubmissionReader();
}

/// <summary>Retains one shared workspace for CNTT, or an independent workspace for each MOS project.</summary>
public sealed class StudyPracticeSession : IDisposable
{
    private readonly Exam _exam;
    private readonly IStudyApplicationLauncher _launcher;
    private readonly string _outputRoot;
    private readonly Mos2016Workspace _mos2016;
    internal string ActiveMos2016Folder => _mos2016 != null && _files.TryGetValue(_exam.Id, out var work) ? work.Folder : null;
    private readonly IReadOnlyDictionary<string, string> _resumeDocuments;
    private readonly StudyLaunchOptions _options;
    private readonly StudyCheckpointStore _checkpoints;
    private readonly bool _startFresh;
    private readonly bool _hasMockCheckpoint;
    private readonly Dictionary<string, (string Folder, string Document)> _files = new();
    private string _folder;
    private string _currentProjectId = "";
    public OfficeSessionState State { get; private set; } = OfficeSessionState.Created;

    public StudyPracticeSession(Exam exam, StudyLaunchOptions options, bool startFresh = false)
    {
        _exam = exam;
        _options = options;
        _startFresh = startFresh;
        if (exam.ProgramKey == ExamPrograms.Mos && exam.OfficeVersionKey == OfficeVersions.Office2016 && exam.StudyOnly && !exam.IsMosMock)
            _mos2016 = new Mos2016Workspace(exam, options.Mos2016Folder?.Invoke() ?? options.WorkspaceRoot ?? Mos2016FolderSettings.Folder);
        _launcher = options.LauncherFactory();
        _outputRoot = options.WorkspaceRoot;
        _resumeDocuments = options.ResumeDocuments;
        _checkpoints = new StudyCheckpointStore(CheckpointRoot(options));
        if (exam.IsMosMock && !startFresh)
        {
            var saved = _checkpoints.Find(exam.Id);
            _hasMockCheckpoint = saved != null;
            _currentProjectId = saved?.CurrentProjectId ?? "";
            foreach (var part in exam.MosProjects)
            {
                string document = null;
                if (saved != null)
                {
                    if (saved.Documents.TryGetValue(part.Id, out string grouped)) document = grouped;
                }
                else if (_resumeDocuments?.TryGetValue(part.Id, out string explicitPath) == true && File.Exists(explicitPath)) document = explicitPath;
                else if (_checkpoints.Find(part.Id)?.Documents.TryGetValue(part.Id, out string legacy) == true) document = legacy;
                if (!string.IsNullOrEmpty(document)) _files[part.Id] = (Path.GetDirectoryName(document), document);
            }
        }
        if (exam.IsCombined && !startFresh)
        {
            var saved = _checkpoints.Find(exam.Id);
            if (saved != null)
            {
                _folder = saved.Folder;
                foreach (var pair in saved.Documents) _files[pair.Key] = (saved.Folder, pair.Value);
            }
        }
    }

    private static string CheckpointRoot(StudyLaunchOptions options) => options.CheckpointRoot ?? Path.Combine(options.WorkspaceRoot ?? Path.Combine(Path.GetTempPath(), "MosTrainer"), "SavedProjects");

    public static bool HasSavedProject(Exam exam, StudyLaunchOptions options)
    {
        if (exam.IsMosMock) return new StudyCheckpointStore(CheckpointRoot(options)).Find(exam.Id) != null || exam.MosProjects.Any(p => HasSavedProject(p, options));
        if (!exam.StudyOnly && !exam.IsCombined) return false;
        if (!exam.IsCombined && options.ResumeDocuments != null && options.ResumeDocuments.TryGetValue(exam.Id, out string path) && File.Exists(path)) return true;
        return new StudyCheckpointStore(CheckpointRoot(options)).Find(exam.Id) != null;
    }

    public static string SavedProjectId(Exam exam, StudyLaunchOptions options)
    {
        var saved = new StudyCheckpointStore(CheckpointRoot(options)).Find(exam.Id);
        if (!exam.IsMosMock) return saved?.CurrentProjectId ?? "";
        if (exam.MosProjects.Any(p => p.Id == saved?.CurrentProjectId)) return saved.CurrentProjectId;
        if (saved != null) return exam.MosProjects.FirstOrDefault(p => saved.Documents.ContainsKey(p.Id))?.Id ?? "";
        return exam.MosProjects.FirstOrDefault(p => HasSavedProject(p, options))?.Id ?? "";
    }

    public (string Folder, string Document) FilesFor(Exam part)
    {
        if (_files.TryGetValue(part.Id, out var existing)) return existing;
        if (!_startFresh && !_exam.IsCombined && !_hasMockCheckpoint && _resumeDocuments != null && _resumeDocuments.TryGetValue(part.Id, out string resumed) && File.Exists(resumed))
        {
            string path = Path.GetFullPath(resumed);
            var previous = _mos2016 == null ? null : _checkpoints.Find(part.Id);
            bool sameCheckpoint = previous != null && previous.Documents.TryGetValue(part.Id, out var savedPath) &&
                string.Equals(savedPath, path, StringComparison.OrdinalIgnoreCase);
            var resumedFiles = _mos2016 == null ? (Path.GetDirectoryName(path), path) :
                sameCheckpoint ? _mos2016.Resume(previous.Folder, path, previous.Mos2016Attempts) :
                StudyWorkspace.Populate(part, path, _mos2016.Create());
            _files[part.Id] = resumedFiles;
            return resumedFiles;
        }
        if (!_exam.IsCombined)
        {
            var saved = _startFresh || _hasMockCheckpoint ? null : _checkpoints.Find(part.Id);
            if (saved != null && saved.Documents.TryGetValue(part.Id, out string savedDocument))
            {
                var restored = _mos2016 == null ? (saved.Folder, savedDocument) :
                    _mos2016.Resume(saved.Folder, savedDocument, saved.Mos2016Attempts);
                _files[part.Id] = restored;
                return restored;
            }
            var projectFiles = CreateProjectFiles(part);
            _files[part.Id] = projectFiles;
            return projectFiles;
        }
        var combinedSaved = _startFresh ? null : _checkpoints.Find(_exam.Id);
        if (combinedSaved != null && combinedSaved.Documents.TryGetValue(part.Id, out string savedPart))
        {
            _folder = combinedSaved.Folder;
            var restored = (_folder, savedPart);
            _files[part.Id] = restored;
            return restored;
        }
        _folder ??= combinedSaved?.Folder ?? StudyWorkspace.Create(_exam, outputRoot: _outputRoot, allowEmpty: true).Folder;
        if (Directory.Exists(part.ResourcesPath) && !part.ResourcesPath.Equals(_exam.ResourcesPath, StringComparison.OrdinalIgnoreCase))
        {
            foreach (string source in Directory.EnumerateFiles(part.ResourcesPath, "*", SearchOption.AllDirectories))
            {
                string destination = Path.Combine(_folder, RuntimeCompat.RelativePath(part.ResourcesPath, source));
                Directory.CreateDirectory(Path.GetDirectoryName(destination));
                if (!File.Exists(destination)) File.Copy(source, destination);
            }
        }
        string document = "";
        if (part.App != "windows")
        {
            if (part.HasTemplate)
            {
                string relative = Directory.Exists(part.ResourcesPath) ? RuntimeCompat.RelativePath(part.ResourcesPath, part.TemplatePath) : Path.GetFileName(part.TemplatePath);
                if (Path.IsPathRooted(relative) || relative == ".." || relative.StartsWith(".." + Path.DirectorySeparatorChar)) relative = Path.GetFileName(part.TemplatePath);
                document = Path.Combine(_folder, relative);
                Directory.CreateDirectory(Path.GetDirectoryName(document));
                if (!File.Exists(document)) File.Copy(part.TemplatePath, document);
                File.SetAttributes(document, FileAttributes.Normal);
            }
            else
            {
                document = BlankDocument(part, _folder);
            }
        }
        var files = (_folder, document);
        _files[part.Id] = files;
        return files;
    }

    public void Open(Exam part)
    {
        ThrowIfDisposed();
        State = OfficeSessionState.Starting;
        try
        {
            var files = FilesFor(part);
            Com.RetryBusy(() => { _launcher.Open(part, files.Folder, files.Document); return true; });
            _currentProjectId = part.Id;
            State = OfficeSessionState.Ready;
        }
        catch (Exception error) { SetFailureState(error); throw; }
    }

    /// <summary>Starts a fresh MOS copy; previous files and open documents remain available.</summary>
    public void ResetProject(Exam part)
    {
        ThrowIfDisposed();
        State = OfficeSessionState.Starting;
        try
        {
            if (_exam.IsCombined || part.ProgramKey != ExamPrograms.Mos)
                throw new InvalidOperationException("Reset project chỉ áp dụng cho bài MOS.");
            var fresh = CreateProjectFiles(part);
            // Commit only after Office opens successfully, so a failed reset keeps
            // grading and navigation connected to the student's previous work.
            Com.RetryBusy(() => { _launcher.Open(part, fresh.Folder, fresh.Document); return true; });
            _files[part.Id] = fresh;
            foreach (var task in part.Tasks) _milestones.Remove(task);
            _recordedSaves.Remove(part.Id);
            UpdateResume(new Dictionary<string, string> { [part.Id] = fresh.Document });
            State = OfficeSessionState.Ready;
        }
        catch (Exception error) { SetFailureState(error); throw; }
    }

    /// <summary>Saves live Office edits before committing resume paths and closing this session's documents.</summary>
    public string SaveProject()
    {
        ThrowIfDisposed();
        State = OfficeSessionState.Starting;
        try
        {
            string folder = SaveProjectCore();
            State = OfficeSessionState.Ready;
            return folder;
        }
        catch (Exception error) { SetFailureState(error); throw; }
    }

    private string SaveProjectCore()
    {
        if (_files.Count == 0) throw new InvalidOperationException("Chưa có file làm bài để lưu.");
        string root = _checkpoints.CreateFolder(_exam.Id);
        var destinations = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var records = new Dictionary<string, StudyCheckpoint>();
        var resume = new Dictionary<string, string>();
        foreach (var pair in _files)
        {
            string folder = _exam.IsCombined ? root : Path.Combine(root, pair.Key);
            if (!records.Values.Any(r => r.Folder == folder)) StudyCheckpointStore.CopyFolder(pair.Value.Folder, folder);
            string document = pair.Value.Document.Length == 0 ? "" : Path.Combine(folder, _launcher.DocumentFileName(pair.Value.Document));
            if (document.Length > 0) { destinations[pair.Value.Document] = document; resume[pair.Key] = document; }
            string key = _exam.IsCombined || _exam.IsMosMock ? _exam.Id : pair.Key;
            if (!records.TryGetValue(key, out var record)) records[key] = record = new StudyCheckpoint { Folder = _exam.IsMosMock ? root : folder, SavedUtc = DateTime.UtcNow, CurrentProjectId = _currentProjectId };
            record.Mos2016Attempts = _mos2016?.Attempts;
            record.Documents[pair.Key] = document;
        }
        int archive = 0;
        foreach (string document in _launcher.OpenDocumentPaths)
        {
            if (destinations.ContainsKey(document)) continue;
            string folder = Path.Combine(root, "PreviousVersions", (++archive).ToString("D2"));
            StudyCheckpointStore.CopyFolder(Path.GetDirectoryName(document), folder);
            destinations[document] = Path.Combine(folder, _launcher.DocumentFileName(document));
        }
        Com.RetryBusy(() => { _launcher.SaveDocuments(destinations); return true; });
        if (destinations.Values.Any(path => !File.Exists(path))) throw new IOException("Chưa lưu đủ file project; các cửa sổ làm bài vẫn được giữ mở.");
        _checkpoints.Commit(records);
        UpdateResume(resume);
        Com.RetryBusy(() => { _launcher.CloseDocuments(); return true; });
        foreach (var pair in _files.ToArray())
        {
            var record = records[_exam.IsCombined || _exam.IsMosMock ? _exam.Id : pair.Key];
            _files[pair.Key] = (_exam.IsMosMock ? Path.GetDirectoryName(record.Documents[pair.Key]) : record.Folder, record.Documents[pair.Key]);
        }
        if (_exam.IsCombined) _folder = root;
        return root;
    }

    // A later instruction can deliberately replace the result of a previous step.
    private readonly Dictionary<ExamTask, TaskResult> _milestones = new();
    private readonly Dictionary<string, HashSet<DateTime>> _recordedSaves = new();
    private static bool IsSaveStep(ExamTask task) => task.Checks.Any(c => new CheckArgs(c).Str("mode") == "saved");
    private static bool IsIntermediate(ExamTask task) => task.Checks.Any(c => new CheckArgs(c).Bool("live") == true);

    public StudySubmission Submit(Exam exam, TimeSpan elapsed)
    {
        // PowerPoint resets print options when the saved presentation is reopened.
        var liveResults = new Dictionary<ExamTask, TaskResult>();
        if (exam.App == "powerpoint" && exam.ProgramKey == ExamPrograms.Mos && exam.OfficeVersionKey == "2019"
            && exam.Category == ExamCollections.Practice && _files.ContainsKey(exam.Id))
        {
            for (int i = 0; i < exam.Tasks.Count; i++)
            {
                var task = exam.Tasks[i];
                if (!task.Checks.Any(c => new CheckArgs(c).Get("target") is { } target &&
                    new CheckArgs(target).Str("path") == "PrintOptions")) continue;
                try { liveResults[task] = CheckQuestion(exam, i).Result; }
                catch (Exception ex) when (ex is InvalidOperationException or System.Runtime.InteropServices.COMException)
                {
                    liveResults[task] = null;
                }
            }
        }
        if (exam.OfficeVersionKey == OfficeVersions.Office2016 && _files.ContainsKey(exam.Id))
        {
            for (int i = 0; i < exam.Tasks.Count; i++)
            {
                var task = exam.Tasks[i];
                // Check exported files in the actual attempt before SaveProject creates
                // its own copy, which must not count as a student's Save As.
                if (!IsIntermediate(task) && !task.Checks.Any(c => new CheckArgs(c).Type == "2016.file")) continue;
                // A single Ctrl+S cannot satisfy several separate save instructions.
                if (IsSaveStep(task) && !_milestones.ContainsKey(task) && exam.Tasks.Skip(i + 1).Any(IsSaveStep))
                {
                    var pending = new TaskResult { Index = i, Task = task, RequiresReview = true };
                    pending.Messages.Add("Chưa ghi nhận lần lưu riêng của bước này. Cần đối chiếu.");
                    liveResults[task] = pending;
                    continue;
                }
                try { liveResults[task] = CheckQuestion(exam, i).Result; }
                catch (Exception ex) when (ex is InvalidOperationException or System.Runtime.InteropServices.COMException)
                {
                    liveResults[task] = null;
                }
            }
        }
        string folder = SaveProject();
        var projects = exam.IsMosMock ? exam.MosProjects : exam.IsCombined
            ? exam.Sections.Select((section, index) => section.ToStudyExam(exam, index)).ToList()
            : new List<Exam> { exam };
        var files = projects.Select(part => new SubmittedProject(part, _files.TryGetValue(part.Id, out var file) ? file.Document : null)).ToList();
        return new StudySubmission(exam, folder, elapsed, files, _options.SubmissionReaderFactory) { LiveResults = liveResults, Workspace = _mos2016 };
    }

    private void UpdateResume(IReadOnlyDictionary<string, string> updates)
    {
        var map = _options.ResumeDocuments?.ToDictionary(pair => pair.Key, pair => pair.Value) ?? new Dictionary<string, string>();
        foreach (var pair in updates) map[pair.Key] = pair.Value;
        _options.ResumeDocuments = map;
    }

    private (string Folder, string Document) CreateProjectFiles(Exam part)
    {
        var files = _mos2016 == null ? StudyWorkspace.Create(part, outputRoot: _outputRoot, allowEmpty: true) :
            StudyWorkspace.Populate(part, part.HasTemplate ? part.TemplatePath : null, _mos2016.Create());
        if (files.Document.Length == 0) files.Document = BlankDocument(part, files.Folder);
        return files;
    }

    public void Arrange(Exam part, Rectangle bounds, int dpi, bool activate)
    {
        ThrowIfDisposed();
        try
        {
            if (_files.TryGetValue(part.Id, out var files))
                Com.RetryBusy(() => { _launcher.Arrange(part, files.Document, bounds, dpi, activate); return true; });
        }
        catch (Exception error) { SetFailureState(error); throw; }
    }

    public QuestionCheckResult CheckQuestion(Exam part, int index)
    {
        ThrowIfDisposed();
        try
        {
            var result = CheckQuestionCore(part, index);
            if (_files.ContainsKey(part.Id)) State = OfficeSessionState.Ready;
            return result;
        }
        catch (Exception error) { SetFailureState(error); throw; }
    }

    private QuestionCheckResult CheckQuestionCore(Exam part, int index)
    {
        var task = part.Tasks[index];
        if (!Grader.NeedsDocument(task)) return Grader.CheckQuestion(index, task, null);
        if (!_files.TryGetValue(part.Id, out var files)) throw new InvalidOperationException("Chưa mở bài thực hành. Hãy quay về danh sách đề và mở lại bài.");
        object document = _launcher.GetDocument(part, files.Document) ?? throw new InvalidOperationException("Không kết nối được với bài đang làm. Hãy quay về danh sách đề và mở lại bài.");
        bool intermediate = part.OfficeVersionKey == OfficeVersions.Office2016 && IsIntermediate(task);
        if (intermediate && _milestones.TryGetValue(task, out var saved))
            return new(saved.Passed ? true : null, "Đã ghi nhận bước này trong lần kiểm tra trước. " + string.Join(" · ", saved.Messages), saved);
        if (_mos2016 != null && Mos2016Workspace.UsesPracticeFolder(task) &&
            !string.Equals(Com.Str((object)((dynamic)document).Path), files.Folder, StringComparison.OrdinalIgnoreCase))
        {
            string message = L("Hãy lưu bài trong thư mục Tài nguyên của lượt này: ", "Save your work in this attempt's Resources folder: ") + files.Folder;
            var wrongFolder = new TaskResult { Index = index, Task = task, HasAutomaticFailure = true, Messages = { message } };
            return new(false, message, wrongFolder);
        }
        var checkedTask = Grader.CheckQuestion(index, task, document);
        if (intermediate && checkedTask.Passed == true && IsSaveStep(task))
        {
            if (!_recordedSaves.TryGetValue(part.Id, out var stamps))
                _recordedSaves[part.Id] = stamps = new HashSet<DateTime>();
            if (!stamps.Add(File.GetLastWriteTimeUtc((string)((dynamic)document).FullName)))
            {
                var pending = new TaskResult { Index = index, Task = task, RequiresReview = true };
                pending.Messages.Add("Lần lưu này đã ghi nhận cho câu khác. Lưu lại sau khi làm bước mới.");
                return new(null, pending.Messages[0], pending);
            }
        }
        if (intermediate && checkedTask.Result is { HasAutomaticFailure: false, AutomaticPassed: > 0 } result
            && result.AutomaticPassed == task.Checks.Count(c => new CheckArgs(c).Type != "manual.review"))
            _milestones[task] = result;
        return checkedTask;
    }

    private static string BlankDocument(Exam part, string folder)
    {
        string extension = part.App switch { "word" => ".docx", "excel" => ".xlsx", "powerpoint" => ".pptx", _ => throw new NotSupportedException("Phần thi không hỗ trợ: " + part.App) };
        return Path.Combine(folder, "Bai-lam-" + part.AppDisplay + extension);
    }

    // Visible Office documents stay open so closing the question window cannot discard work.
    public void Dispose()
    {
        if (State == OfficeSessionState.Disposed) return;
        try { _launcher.Dispose(); }
        finally { State = OfficeSessionState.Disposed; }
    }

    private void ThrowIfDisposed()
    {
        if (State == OfficeSessionState.Disposed) throw new ObjectDisposedException(nameof(StudyPracticeSession));
    }

    private void SetFailureState(Exception error) =>
        State = Com.IsBusy(error) ? OfficeSessionState.Busy : OfficeSessionState.Faulted;
}
