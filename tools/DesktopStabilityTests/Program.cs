using System.Runtime.InteropServices;
using System.Text.Json;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;

internal static class Program
{
    private static int _failures;

    [STAThread]
    private static int Main()
    {
        string root = Path.Combine(Path.GetTempPath(), "MosTrainer-desktop-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string template = Path.Combine(root, "template.docx");
        File.WriteAllText(template, "fixture");
        try
        {
            TestBusyRetry();
            TestOfficeSession(template);
            TestPracticeSession(root, template);
            TestSubmissionGrading();
            TestGraderDiagnostics();
        }
        finally { Directory.Delete(root, true); }
        Console.WriteLine($"DONE: {_failures} failure(s).");
        return _failures == 0 ? 0 : 1;
    }

    private static void TestBusyRetry()
    {
        int attempts = 0;
        int result = Com.RetryBusy(() =>
        {
            if (++attempts < 3) throw Busy();
            return 42;
        }, TimeSpan.FromMilliseconds(500));
        Check("Busy COM call is retried and returns on recovery", result == 42 && attempts == 3);

        attempts = 0;
        var timer = System.Diagnostics.Stopwatch.StartNew();
        bool timedOut = false;
        try
        {
            Com.RetryBusy<int>(() => { attempts++; throw Busy(); }, TimeSpan.FromMilliseconds(150));
        }
        catch (OfficeBusyTimeoutException error)
        {
            timedOut = Com.IsBusy(error);
        }
        Check("Repeated rejected COM calls stop at their deadline", timedOut && attempts > 1 && timer.Elapsed < TimeSpan.FromSeconds(2));
    }

    private static void TestOfficeSession(string template)
    {
        var session = new FakeOfficeSession(template);
        Check("Session begins in Created state", session.State == OfficeSessionState.Created);
        session.Start();
        Check("Fake COM session starts and becomes Ready", session.State == OfficeSessionState.Ready && File.Exists(session.WorkPath));

        session.Document.BusyFailures = 2;
        session.Ping();
        Check("Transient Office busy state recovers to Ready", session.State == OfficeSessionState.Ready);

        session.Document.AlwaysBusy = true;
        bool timedOut = false;
        try { session.Ping(); }
        catch (OfficeBusyTimeoutException) { timedOut = session.State == OfficeSessionState.Busy; }
        Check("Persistent Office busy state times out and is exposed", timedOut);

        session.Document.AlwaysBusy = false;
        session.Ping();
        session.Restart();
        Check("Restart reopens the work copy and restores Ready state", session.State == OfficeSessionState.Ready && session.OpenCount == 2);
        session.Dispose();
        session.Dispose();
        Check("Dispose is idempotent and records Disposed state", session.State == OfficeSessionState.Disposed && session.CloseCount == 2 && session.QuitCount == 1);
        bool disposedGuard = false;
        try { session.Ping(); }
        catch (ObjectDisposedException) { disposedGuard = true; }
        Check("Disposed sessions reject further Office calls", disposedGuard);

        var failed = new FakeOfficeSession(template) { FailOpen = true };
        try { failed.Start(); }
        catch (IOException) { }
        Check("Open failures leave the session in Faulted state", failed.State == OfficeSessionState.Faulted);
        failed.Dispose();
    }

    private static void TestSubmissionGrading()
    {
        var task = new ExamTask { Title = "Fixture" };
        var exam = new Exam { Id = "fixture", App = "word", Tasks = new() { task } };
        var submission = new StudySubmission(exam, "", TimeSpan.Zero,
            new[] { new SubmittedProject(exam, null) }, () => new EmptyReader());
        int callbackThread = 0;
        ApartmentState callbackApartment = ApartmentState.Unknown;
        var results = SubmissionGradingService.GradeAsync(submission, (done, total) =>
        {
            callbackThread = Environment.CurrentManagedThreadId;
            callbackApartment = Thread.CurrentThread.GetApartmentState();
            Check("Submission grading reports progress", done == 1 && total == 1);
        }).GetAwaiter().GetResult();
        Check("Submission grading runs away from the caller on an STA", callbackThread != Environment.CurrentManagedThreadId && callbackApartment == ApartmentState.STA);
        Check("Submission grading preserves unattempted-task semantics", results.Count == 1 && !results[0].Passed && !results[0].RequiresReview);
    }

    private static void TestPracticeSession(string root, string template)
    {
        var launcher = new FakeStudyLauncher { BusyFailures = 1 };
        var exam = new Exam
        {
            Id = "practice-session",
            App = "word",
            StudyOnly = true,
            Folder = Path.GetDirectoryName(template),
            Template = Path.GetFileName(template)
        };
        var options = new StudyLaunchOptions
        {
            LauncherFactory = () => launcher,
            WorkspaceRoot = Path.Combine(root, "practice-work"),
            CheckpointRoot = Path.Combine(root, "practice-saved")
        };
        var session = new StudyPracticeSession(exam, options);
        session.Open(exam);
        Check("Practice launcher retries a rejected COM open and becomes Ready", session.State == OfficeSessionState.Ready && launcher.OpenCount == 2);
        launcher.FailOpen = true;
        bool surfaced = false;
        try { session.Open(exam); }
        catch (IOException) { surfaced = session.State == OfficeSessionState.Faulted; }
        Check("Practice session records launcher failures", surfaced);
        session.Dispose();
        Check("Practice session records Disposed state", session.State == OfficeSessionState.Disposed);
        bool disposedGuard = false;
        try { session.Open(exam); }
        catch (ObjectDisposedException) { disposedGuard = true; }
        Check("Disposed practice sessions reject new opens", disposedGuard);
    }

    private static void TestGraderDiagnostics()
    {
        using var json = JsonDocument.Parse("{\"type\":\"manual.review\",\"reason\":\"fixture\"}");
        var task = new ExamTask { Checks = new() { json.RootElement.Clone() } };
        Grader.GradeTask(0, task, null);
        var metric = Grader.TimingSnapshot().SingleOrDefault(item => item.Type == "manual.review");
        Check("Criterion timing is recorded by criterion type", metric != null && metric.Count > 0 && metric.Total >= TimeSpan.Zero && metric.Maximum >= TimeSpan.Zero);
    }

    private static COMException Busy() => new("Office busy", unchecked((int)0x80010001));

    private static void Check(string name, bool passed)
    {
        if (!passed) _failures++;
        Console.WriteLine($"{(passed ? "OK" : "FAIL")} {name}");
    }

    private sealed class FakeOfficeSession : OfficeSession
    {
        public FakeOfficeSession(string template) : base(template) { }
        public FakeOfficeDocument Document { get; private set; }
        public bool FailOpen { get; set; }
        public int OpenCount { get; private set; }
        public int CloseCount { get; private set; }
        public int QuitCount { get; private set; }
        protected override string ProgId => "Fake.Office";
        protected override string AppName => "Fake Office";
        protected override dynamic CreateApp() => new object();
        protected override dynamic OpenDocument(string path)
        {
            if (FailOpen) throw new IOException("fixture open error");
            OpenCount++;
            Document = new FakeOfficeDocument();
            return Document;
        }
        protected override void CloseDocument() => CloseCount++;
        protected override void QuitApp() => QuitCount++;
        public override IntPtr GetWindowHandle() => IntPtr.Zero;
    }

    private sealed class EmptyReader : ISubmissionDocumentReader
    {
        public object Open(Exam project, string path) => throw new NotSupportedException();
        public void Dispose() { }
    }

    private sealed class FakeStudyLauncher : IStudyApplicationLauncher
    {
        public int BusyFailures { get; set; }
        public bool FailOpen { get; set; }
        public int OpenCount { get; private set; }
        public void Open(Exam part, string folder, string document)
        {
            OpenCount++;
            if (FailOpen) throw new IOException("fixture launcher failure");
            if (BusyFailures-- > 0) throw Busy();
        }
        public void Dispose() { }
    }
}

public sealed class FakeOfficeDocument
{
    public int BusyFailures { get; set; }
    public bool AlwaysBusy { get; set; }
    public string Name
    {
        get
        {
            if (AlwaysBusy || BusyFailures-- > 0)
                throw new COMException("Office busy", unchecked((int)0x80010001));
            return "fixture.docx";
        }
    }
}
