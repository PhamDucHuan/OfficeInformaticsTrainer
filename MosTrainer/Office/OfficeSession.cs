using System.Runtime.InteropServices;

namespace MosTrainer.Office;

/// <summary>
/// Một phiên làm bài: chép file mẫu ra thư mục tạm, mở bằng Office thật qua COM,
/// giữ tham chiếu tới tài liệu để bộ chấm đọc trực tiếp.
/// </summary>
public abstract class OfficeSession : IDisposable
{
    private readonly List<string> _workDirs = new();
    public OfficeSessionState State { get; private set; } = OfficeSessionState.Created;

    protected OfficeSession(string templatePath)
    {
        TemplatePath = templatePath;
    }

    public string TemplatePath { get; }
    public string WorkPath { get; private set; }

    /// <summary>Word: Document · Excel: Workbook · PowerPoint: Presentation</summary>
    public dynamic Doc { get; protected set; }

    protected dynamic App;

    protected abstract string ProgId { get; }
    protected abstract string AppName { get; }
    protected abstract dynamic OpenDocument(string path);
    protected abstract void CloseDocument();
    protected abstract void QuitApp();
    public abstract IntPtr GetWindowHandle();
    public virtual void Arrange(Rectangle bounds, int dpi, bool activate = true) => OfficeWindowLayout.Place(GetWindowHandle(), bounds, activate);

    public static OfficeSession Create(string app, string templatePath) =>
        app?.Trim().ToLowerInvariant() switch
        {
            "word" => new WordSession(templatePath),
            "excel" => new ExcelSession(templatePath),
            "powerpoint" or "ppt" => new PowerPointSession(templatePath),
            _ => throw new NotSupportedException($"Ứng dụng không hỗ trợ: {app}")
        };

    public void Start()
    {
        ThrowIfDisposed();
        State = OfficeSessionState.Starting;
        try
        {
            WorkPath = CopyTemplate();
            if (App == null) App = CreateApp();
            try { Doc = Com.RetryBusy(() => OpenDocument(WorkPath)); }
            catch (Exception ex) when (ex is COMException or InvalidComObjectException)
            {
                // Người dùng có thể đã tự đóng Office: tạo phiên mới rồi mở lại
                Com.Release(App);
                App = CreateApp();
                Doc = Com.RetryBusy(() => OpenDocument(WorkPath));
            }
            State = OfficeSessionState.Ready;
        }
        catch (Exception ex) { SetFailureState(ex); throw; }
    }

    /// <summary>Hủy mọi thay đổi và mở lại file mẫu từ đầu.</summary>
    public void Restart()
    {
        try { if (Doc != null) CloseDocument(); } catch { }
        Com.Release(Doc);
        Doc = null;
        Start();
    }

    /// <summary>Reactivates the current document, or reopens its existing work copy after Office was closed.</summary>
    public void Reopen()
    {
        ThrowIfDisposed();
        try
        {
            try { if (Doc != null) { Ping(); return; } }
            catch (Exception ex) when (!Com.IsBusy(ex)) { }
            if (string.IsNullOrEmpty(WorkPath) || !File.Exists(WorkPath)) throw new FileNotFoundException("Không tìm thấy bản làm bài hiện tại.", WorkPath);
            Com.Release(Doc); Doc = null;
            if (App == null) App = CreateApp();
            State = OfficeSessionState.Starting;
            try { Doc = Com.RetryBusy(() => OpenDocument(WorkPath)); }
            catch (Exception ex) when (ex is COMException or InvalidComObjectException)
            {
                Com.Release(App); App = CreateApp();
                Doc = Com.RetryBusy(() => OpenDocument(WorkPath));
            }
            State = OfficeSessionState.Ready;
        }
        catch (Exception ex) { SetFailureState(ex); throw; }
    }

    /// <summary>Gọi thử một thuộc tính để biết Office còn sống và không bận.</summary>
    public void Ping()
    {
        ThrowIfDisposed();
        try
        {
            Com.RetryBusy(() => Com.Str(Doc.Name));
            State = OfficeSessionState.Ready;
        }
        catch (Exception ex) { SetFailureState(ex); throw; }
    }

    public void Dispose()
    {
        if (State == OfficeSessionState.Disposed) return;
        try { if (Doc != null) CloseDocument(); } catch { }
        try { if (App != null) QuitApp(); } catch { }
        Com.Release(Doc);
        Com.Release(App);
        Doc = null;
        App = null;
        foreach (var dir in _workDirs)
        {
            try { Directory.Delete(dir, true); } catch { }
        }
        State = OfficeSessionState.Disposed;
    }

    protected virtual dynamic CreateApp()
    {
        var type = Type.GetTypeFromProgID(ProgId)
            ?? throw new InvalidOperationException($"Máy chưa cài Microsoft {AppName} (không tìm thấy {ProgId}).");
        return Activator.CreateInstance(type);
    }

    private void ThrowIfDisposed()
    {
        if (State == OfficeSessionState.Disposed) throw new ObjectDisposedException(GetType().Name);
    }

    private void SetFailureState(Exception error) =>
        State = Com.IsBusy(error) ? OfficeSessionState.Busy : OfficeSessionState.Faulted;

    private string CopyTemplate()
    {
        var dir = Path.Combine(Path.GetTempPath(), "MosTrainer", DateTime.Now.ToString("yyyyMMdd_HHmmss_fff"));
        Directory.CreateDirectory(dir);
        _workDirs.Add(dir);
        var dest = Path.Combine(dir, Path.GetFileName(TemplatePath));
        File.Copy(TemplatePath, dest, true);
        File.SetAttributes(dest, FileAttributes.Normal);
        return dest;
    }

}

public enum OfficeSessionState { Created, Starting, Ready, Busy, Faulted, Disposed }

internal sealed class WordSession : OfficeSession
{
    public WordSession(string templatePath) : base(templatePath) { }

    protected override string ProgId => "Word.Application";
    protected override string AppName => "Word";

    protected override dynamic OpenDocument(string path)
    {
        App.Visible = true;
        // Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles)
        dynamic doc = App.Documents.Open(path, false, false, false);
        App.Activate();
        return doc;
    }

    protected override void CloseDocument() => Doc.Close(0); // wdDoNotSaveChanges
    protected override void QuitApp() => App.Quit(0);

    public override IntPtr GetWindowHandle()
    {
        int hwnd = Com.Int(Doc.ActiveWindow.Hwnd);
        return new IntPtr(hwnd);
    }
}

internal sealed class ExcelSession : OfficeSession
{
    public ExcelSession(string templatePath) : base(templatePath) { }

    protected override string ProgId => "Excel.Application";
    protected override string AppName => "Excel";

    protected override dynamic OpenDocument(string path)
    {
        App.Visible = true;
        return App.Workbooks.Open(path);
    }

    protected override void CloseDocument()
    {
        App.DisplayAlerts = false;
        Doc.Close(false);
    }

    protected override void QuitApp()
    {
        App.DisplayAlerts = false;
        App.Quit();
    }

    public override IntPtr GetWindowHandle()
    {
        int hwnd = Com.Int(App.Hwnd);
        return new IntPtr(hwnd);
    }
}

internal sealed class PowerPointSession : OfficeSession
{
    public PowerPointSession(string templatePath) : base(templatePath) { }

    protected override string ProgId => "PowerPoint.Application";
    protected override string AppName => "PowerPoint";

    protected override dynamic OpenDocument(string path)
    {
        App.Visible = -1; // msoTrue
        return App.Presentations.Open(path);
    }

    protected override void CloseDocument()
    {
        Doc.Saved = -1;
        Doc.Close();
    }

    // PowerPoint chỉ có một tiến trình: chỉ thoát khi không còn bài trình chiếu nào khác của người dùng
    protected override void QuitApp()
    {
        if (Com.Int(App.Presentations.Count) == 0) App.Quit();
    }

    public override IntPtr GetWindowHandle() => IntPtr.Zero;
    public override void Arrange(Rectangle bounds, int dpi, bool activate = true) => OfficeWindowLayout.PlacePowerPoint((object)App, (object)Doc, bounds, dpi);
}
