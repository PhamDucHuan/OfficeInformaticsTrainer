using MosTrainer.Models;

namespace MosTrainer.Office;

public sealed class StudyOpenedFolder
{
    public string Path { get; init; }
    public object Window { get; internal set; }
    public IntPtr WindowHandle { get; internal set; }
    internal Rectangle? Bounds { get; set; }
    internal bool Activate { get; set; }
    internal int Attempts { get; set; }
    internal bool Opening { get; set; }
}

/// <summary>Tracks only Explorer windows displaying this practice session's exact working folders.</summary>
internal sealed class WindowsStudyFolders : IDisposable
{
    private readonly Dictionary<string, StudyOpenedFolder> _folders = new();
    private readonly System.Windows.Forms.Timer _timer = new() { Interval = 100 };
    private object _shell;
    private string _activePart;
    private bool _disposed;
    public IReadOnlyList<StudyOpenedFolder> OpenedFolders => _folders.Values.ToList();

    public WindowsStudyFolders() => _timer.Tick += (_, _) => LocatePendingWindows();

    public void Deactivate() => _activePart = null;

    public void Open(Exam part, string folder)
    {
        _activePart = part.Id;
        if (!_folders.TryGetValue(part.Id, out var opened))
            _folders[part.Id] = opened = new StudyOpenedFolder { Path = Path.GetFullPath(folder) };
        opened.Activate = true;
        if (Connect(opened)) { Place(part.Id, opened); return; }
        if (opened.Opening) { _timer.Start(); return; }
        opened.Attempts = 0;
        dynamic shell = Shell();
        opened.Opening = true;
        try { shell.Explore(opened.Path); }
        catch { opened.Opening = false; throw; }
        _timer.Start();
    }

    public void Arrange(Exam part, Rectangle bounds, bool activate)
    {
        if (!_folders.TryGetValue(part.Id, out var opened)) return;
        opened.Bounds = bounds;
        opened.Activate = activate;
        if (Connect(opened)) Place(part.Id, opened);
        else { opened.Attempts = 0; _timer.Start(); }
    }

    private object Shell() => _shell ??= Activator.CreateInstance(Type.GetTypeFromProgID("Shell.Application") ?? throw new InvalidOperationException("Không mở được Windows Explorer."));

    private static bool Matches(object window, string folder)
    {
        try
        {
            dynamic browser = window;
            string location = Com.Str(browser.LocationURL);
            return Uri.TryCreate(location, UriKind.Absolute, out var uri) && uri.IsFile &&
                Path.GetFullPath(uri.LocalPath).TrimEnd(Path.DirectorySeparatorChar).Equals(folder.TrimEnd(Path.DirectorySeparatorChar), StringComparison.OrdinalIgnoreCase);
        }
        catch { return false; }
    }

    private bool Connect(StudyOpenedFolder opened)
    {
        if (opened.Window != null && Matches(opened.Window, opened.Path)) return true;
        Com.Release(opened.Window);
        opened.Window = null;
        opened.WindowHandle = IntPtr.Zero;
        object windows = null;
        try
        {
            dynamic shell = Shell();
            windows = shell.Windows();
            for (int index = 0; index < Com.Int(Com.Get(windows, "Count")); index++)
            {
                object window = Com.Item(windows, index);
                if (Matches(window, opened.Path))
                {
                    dynamic browser = window;
                    opened.WindowHandle = new IntPtr(Com.Int(browser.HWND));
                    opened.Window = window;
                    opened.Opening = false;
                    return true;
                }
                Com.Release(window);
            }
        }
        finally { Com.Release(windows); }
        return false;
    }

    private void LocatePendingWindows()
    {
        bool pending = false;
        foreach (var pair in _folders)
        {
            var opened = pair.Value;
            if (opened.Window != null) continue;
            if (opened.Attempts >= 50) { opened.Opening = false; continue; }
            opened.Attempts++;
            try
            {
                if (Connect(opened)) Place(pair.Key, opened);
                else pending = true;
            }
            catch { pending = opened.Attempts < 50 || pending; }
        }
        if (!pending) _timer.Stop();
    }

    private void Place(string part, StudyOpenedFolder opened)
    {
        if (opened.WindowHandle == IntPtr.Zero) return;
        bool activate = opened.Activate && _activePart == part;
        if (activate) Win32.ShowWindow(opened.WindowHandle, Win32.SW_RESTORE);
        if (opened.Bounds is Rectangle bounds)
            Win32.SetWindowPos(opened.WindowHandle, IntPtr.Zero, bounds.Left, bounds.Top, bounds.Width, bounds.Height,
                Win32.SWP_NOZORDER | Win32.SWP_SHOWWINDOW | (activate ? 0 : Win32.SWP_NOACTIVATE));
        if (activate) Win32.SetForegroundWindow(opened.WindowHandle);
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        _timer.Stop(); _timer.Dispose();
        foreach (var opened in _folders.Values) Com.Release(opened.Window);
        _folders.Clear();
        Com.Release(_shell); _shell = null;
    }

    public void Close()
    {
        _timer.Stop();
        foreach (var opened in _folders.Values)
        {
            if (opened.Window == null || !Matches(opened.Window, opened.Path)) continue;
            ((dynamic)opened.Window).Quit();
            Com.Release(opened.Window); opened.Window = null;
        }
    }
}
