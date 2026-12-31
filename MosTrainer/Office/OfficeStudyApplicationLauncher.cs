using MosTrainer.Models;
using System.Runtime.InteropServices;

namespace MosTrainer.Office;

public sealed class StudyOpenedDocument
{
    public string App { get; init; }
    public string Path { get; init; }
    public object Application { get; init; }
    public object Document { get; init; }
    public IntPtr WindowHandle { get; init; }
    public bool CreatedBlank { get; init; }
    internal string PreviousRecoveryFolder { get; set; }
}

/// <summary>Opens the requested Microsoft Office application, retaining its document across section switches.</summary>
public sealed class OfficeStudyApplicationLauncher : IStudyApplicationLauncher
{
    [DllImport("oleaut32.dll", PreserveSig = false)]
    private static extern void GetActiveObject(ref Guid clsid, IntPtr reserved, [MarshalAs(UnmanagedType.IUnknown)] out object application);
    private readonly Dictionary<string, StudyOpenedDocument> _documents = new(StringComparer.OrdinalIgnoreCase);
    private readonly WindowsStudyFolders _folders = new();
    public IReadOnlyList<StudyOpenedDocument> OpenedDocuments => _documents.Values.ToList();
    public IReadOnlyList<StudyOpenedFolder> OpenedFolders => _folders.OpenedFolders;
    public IReadOnlyList<string> OpenDocumentPaths => _documents.Keys.ToList();
    public string DocumentFileName(string path)
    {
        if (_documents.TryGetValue(path, out var opened))
        {
            try { return Path.GetFileName(Com.Str((object)((dynamic)opened.Document).Name)); }
            catch (Exception ex) when (!Com.IsBusy(ex)) { }
        }
        return Path.GetFileName(path);
    }

    public void Open(Exam part, string folder, string document)
    {
        if (part.App == "windows")
        {
            _folders.Open(part, folder);
            return;
        }
        _folders.Deactivate();
        if (_documents.TryGetValue(document, out var previous))
        {
            try { Activate(previous); return; }
            catch (Exception ex) when (!Com.IsBusy(ex))
            {
                Com.Release(previous.Document); Com.Release(previous.Application);
                _documents.Remove(document);
            }
        }
        // An update may resume a workspace whose unsaved document is still open.
        // Attach to that exact path before opening a second copy from disk.
        if (part.App == "word" && TryAttachWord(document, out var attached))
        {
            _documents[document] = attached;
            Activate(attached);
            return;
        }
        string progId = part.App switch
        {
            "word" => "Word.Application",
            "excel" => "Excel.Application",
            "powerpoint" => "PowerPoint.Application",
            _ => throw new NotSupportedException("Ứng dụng không hỗ trợ: " + part.App)
        };
        var type = Type.GetTypeFromProgID(progId) ?? throw new InvalidOperationException($"Máy chưa cài Microsoft {part.AppDisplay}.");
        dynamic app = Activator.CreateInstance(type);
        dynamic doc = null;
        bool create = !File.Exists(document);
        try
        {
            Directory.CreateDirectory(folder);
            if (part.App == "powerpoint") app.Visible = -1; else app.Visible = true;
            switch (part.App)
            {
                case "word":
                    doc = create ? app.Documents.Add() : app.Documents.Open(document, false, false, false);
                    if (create) doc.SaveAs2(document, 16); // DOCX
                    break;
                case "excel":
                    doc = create ? app.Workbooks.Add() : app.Workbooks.Open(document, 0, false);
                    if (create) doc.SaveAs(document, 51); // XLSX
                    app.UserControl = true;
                    break;
                case "powerpoint":
                    doc = create ? app.Presentations.Add() : app.Presentations.Open(document);
                    if (create)
                    {
                        if (Com.Int(doc.Slides.Count) == 0) doc.Slides.Add(1, 1);
                        doc.SaveAs(document, 24); // PPTX
                    }
                    break;
            }
            var opened = new StudyOpenedDocument
            {
                App = part.App, Path = document, Application = app, Document = doc,
                WindowHandle = Handle(part.App, app, doc), CreatedBlank = create
            };
            if (part.ProgramKey == ExamPrograms.Mos && part.OfficeVersionKey == OfficeVersions.Office2016 &&
                part.App == "word" && part.Tasks.Any(t => t.Checks.Any(c =>
                    c.TryGetProperty("mode", out var mode) && mode.GetString() is "recovery" or "folder")))
                opened.PreviousRecoveryFolder = (string)app.Options.DefaultFilePath[5];
            _documents[document] = opened;
            Activate(opened);
        }
        catch
        {
            // Keep an already visible document available if opening/activation failed late.
            if (!_documents.ContainsKey(document)) { Com.Release(doc); Com.Release(app); }
            throw;
        }
    }

    private static bool TryAttachWord(string path, out StudyOpenedDocument opened)
    {
        opened = null;
        try
        {
            var clsid = Type.GetTypeFromProgID("Word.Application").GUID;
            GetActiveObject(ref clsid, IntPtr.Zero, out object running);
            dynamic app = running;
            for (int i = 1; i <= Com.Int(app.Documents.Count); i++)
            {
                dynamic doc = Com.Item(app.Documents, i);
                if (!Path.GetFullPath(Com.Str((object)doc.FullName)).Equals(Path.GetFullPath(path), StringComparison.OrdinalIgnoreCase)) continue;
                opened = new StudyOpenedDocument { App = "word", Path = path, Application = running, Document = doc, WindowHandle = Handle("word", app, doc), CreatedBlank = false };
                return true;
            }
            // GetActiveObject may return the same RCW as another tracked project.
            // Balance only this lookup's reference; FinalRelease would invalidate
            // the earlier document's application when opening a reset copy.
            Marshal.ReleaseComObject(running);
        }
        catch (Exception ex) when (!Com.IsBusy(ex)) { }
        return false;
    }

    private static IntPtr Handle(string appName, dynamic app, dynamic doc) => appName switch
    {
        "word" => new IntPtr(Com.Int(doc.ActiveWindow.Hwnd)),
        "excel" => new IntPtr(Com.Int(app.Hwnd)),
        _ => IntPtr.Zero // PowerPoint exposes DocumentWindow.Activate, but no HWND in its public object model.
    };

    private static void Activate(StudyOpenedDocument opened)
    {
        dynamic app = opened.Application, doc = opened.Document;
        _ = opened.App == "powerpoint" ? Com.Str(doc.Name) : Com.Str(doc.FullName);
        if (opened.App == "powerpoint")
        {
            dynamic window = Com.Item(doc.Windows, 1);
            window.WindowState = 1; // ppWindowNormal: restore a minimized presentation.
            window.Activate();
        }
        else doc.Activate();
        if (opened.App == "word") app.Activate();
        if (opened.WindowHandle != IntPtr.Zero)
        {
            Win32.ShowWindow(opened.WindowHandle, Win32.SW_RESTORE);
            Win32.SetForegroundWindow(opened.WindowHandle);
        }
    }

    public void Arrange(Exam part, string document, Rectangle bounds, int dpi, bool activate)
    {
        if (part.App == "windows") { _folders.Arrange(part, bounds, activate); return; }
        if (!_documents.TryGetValue(document, out var opened)) return;
        if (opened.WindowHandle != IntPtr.Zero)
            OfficeWindowLayout.Place(opened.WindowHandle, bounds, activate);
        else if (opened.App == "powerpoint")
            OfficeWindowLayout.PlacePowerPoint(opened.Application, opened.Document, bounds, dpi);
    }

    public object GetDocument(Exam part, string document)
    {
        if (!_documents.TryGetValue(document, out var opened)) return null;
        dynamic doc = opened.Document;
        _ = Com.Str(doc.Name);
        return opened.Document;
    }

    public void SaveDocuments(IReadOnlyDictionary<string, string> destinations)
    {
        foreach (var pair in destinations)
        {
            if (!_documents.TryGetValue(pair.Key, out var opened)) continue;
            dynamic doc = opened.Document, app = opened.Application;
            try { _ = Com.Str((object)doc.Name); }
            catch (Exception ex) when (!Com.IsBusy(ex))
            {
                if (!File.Exists(pair.Value)) throw new IOException("Không tìm thấy bản lưu của file đã đóng: " + Path.GetFileName(pair.Key), ex);
                continue;
            }
            object alerts = app.DisplayAlerts;
            try
            {
                if (File.Exists(pair.Value)) File.SetAttributes(pair.Value, File.GetAttributes(pair.Value) & ~FileAttributes.ReadOnly);
                if (opened.App == "word") { app.DisplayAlerts = 0; doc.SaveAs2(pair.Value, doc.SaveFormat); }
                else if (opened.App == "excel") { app.DisplayAlerts = false; doc.SaveCopyAs(pair.Value); }
                else { app.DisplayAlerts = 1; doc.SaveCopyAs(pair.Value); }
            }
            finally { app.DisplayAlerts = alerts; }
            if (!File.Exists(pair.Value)) throw new IOException("Office chưa tạo được bản lưu project.");
        }
    }

    private static void RestoreRecoveryFolder(StudyOpenedDocument opened)
    {
        if (string.IsNullOrEmpty(opened.PreviousRecoveryFolder)) return;
        dynamic options = ((dynamic)opened.Application).Options;
        string current = (string)options.DefaultFilePath[5];
        string work = Path.GetDirectoryName(opened.Path);
        if (!string.IsNullOrWhiteSpace(current) &&
            (current.Equals(work, StringComparison.OrdinalIgnoreCase) ||
             current.StartsWith(work + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)))
            options.DefaultFilePath[5] = opened.PreviousRecoveryFolder;
    }

    public void CloseDocuments()
    {
        var closed = new List<StudyOpenedDocument>();
        Exception failure = null;
        foreach (var pair in _documents.ToArray())
        {
            var opened = pair.Value;
            dynamic doc = opened.Document;
            bool exists = true;
            try { _ = Com.Str((object)doc.Name); }
            catch (Exception ex) when (!Com.IsBusy(ex)) { exists = false; }
            try
            {
                if (exists)
                {
                    RestoreRecoveryFolder(opened);
                    if (opened.App == "word") doc.Close(0);
                    else if (opened.App == "excel") doc.Close(false);
                    else { doc.Saved = -1; doc.Close(); }
                }
                closed.Add(opened);
                _documents.Remove(pair.Key);
            }
            catch (Exception ex) { failure ??= ex; }
        }
        foreach (var opened in closed) Com.Release(opened.Document);
        foreach (var opened in closed.DistinctBy(d => d.Application, ReferenceEqualityComparer.Instance))
        {
            if (_documents.Values.Any(d => ReferenceEquals(d.Application, opened.Application))) continue;
            dynamic app = opened.Application;
            try
            {
                if (opened.App == "word" && Com.Int(app.Documents.Count) == 0) app.Quit(0);
                else if (opened.App == "excel" && Com.Int(app.Workbooks.Count) == 0) app.Quit();
                else if (opened.App == "powerpoint" && Com.Int(app.Presentations.Count) == 0) app.Quit();
            }
            catch (Exception ex) when (!Com.IsBusy(ex)) { }
            Com.Release(opened.Application);
        }
        if (failure != null) throw new IOException("Đã lưu project nhưng chưa đóng được một số file. Hãy đóng hộp thoại Office rồi bấm Lưu project lại.", failure);
        _folders.Close();
    }

    public void Dispose()
    {
        _folders.Dispose();
        foreach (var opened in _documents.Values)
        {
            try { RestoreRecoveryFolder(opened); }
            catch (COMException) { /* Word was closed separately. */ }
            Com.Release(opened.Document);
            Com.Release(opened.Application);
        }
        _documents.Clear();
    }
}
