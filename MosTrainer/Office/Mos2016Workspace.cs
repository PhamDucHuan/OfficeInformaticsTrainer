using MosTrainer.Models;
using MosTrainer.Grading;

namespace MosTrainer.Office;

public static class Mos2016FolderSettings
{
    private static string SettingsFile => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "MosTrainer", "mos-2016-folder.txt");

    public static string DefaultFolder => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "OfficeTrainer");

    public static string Folder
    {
        get
        {
            if (File.Exists(SettingsFile))
            {
                string saved = File.ReadAllText(SettingsFile).Trim();
                if (Path.IsPathRooted(saved) && Path.GetFileName(saved).Equals("OfficeTrainer", StringComparison.OrdinalIgnoreCase))
                    return Path.GetFullPath(saved);
            }
            return DefaultFolder;
        }
        set
        {
            string folder = Under(value);
            Directory.CreateDirectory(folder);
            using (new FileStream(Path.Combine(folder, Guid.NewGuid().ToString("N") + ".tmp"),
                FileMode.CreateNew, FileAccess.Write, FileShare.None, 1, FileOptions.DeleteOnClose)) { }
            Directory.CreateDirectory(Path.GetDirectoryName(SettingsFile));
            string temp = SettingsFile + "." + Guid.NewGuid().ToString("N");
            try
            {
                File.WriteAllText(temp, folder);
                RuntimeCompat.MoveOverwrite(temp, SettingsFile);
            }
            finally { if (File.Exists(temp)) File.Delete(temp); }
        }
    }

    public static string Under(string parent)
    {
        var dir = new DirectoryInfo(parent);
        return dir.Name.Equals("OfficeTrainer", StringComparison.OrdinalIgnoreCase) ? dir.FullName : Path.Combine(dir.FullName, "OfficeTrainer");
    }
}

// Only opaque IDs issued by this workspace can be used for cleanup. Neither a
// document's Save As path nor a path supplied in an exam is a deletion target.
internal sealed class Mos2016Workspace
{
    private readonly string _root, _prefix;
    private const string Marker = "~$OfficeTrainer.owner";
    private readonly HashSet<Guid> _ids = new();
    public Guid[] Attempts => _ids.Where(id => Directory.Exists(Location(id))).ToArray();

    internal static bool UsesPracticeFolder(ExamTask task) => task.Checks.Select(c => new CheckArgs(c)).Any(c =>
        c.Type == "2016.file" || c.Str("mode") is "folder" or "recovery" or "pdf" or "xps" or "calendar" or "twoSaved"
            or "saved" or "saveAs" or "otherDoc" or "customTab" or "developer" or "quick" or "qat" ||
        c.Has("workbook") || c.Has("book")) || task.Prompt.Contains("BAITAP2.xlsx") ||
        task.Prompt.Contains("BT2.xlsx") || task.Prompt.Contains("lưu trong thư mục");

    public Mos2016Workspace(Exam exam, string root)
    {
        _root = Path.GetFullPath(root);
        string app = exam.App switch { "word" => "Word", "excel" => "Excel", "powerpoint" => "PowerPoint", _ => "MOS" };
        _prefix = $"{app}-{exam.ProjectNumber:00}-";
    }

    private string Location(Guid id) => Path.Combine(_root, _prefix + id.ToString("N").Substring(0, 12));

    public string Create()
    {
        Guid id = Guid.NewGuid();
        string folder = Location(id);
        if (Directory.Exists(folder)) throw new IOException("Thư mục làm bài đã tồn tại.");
        Directory.CreateDirectory(folder);
        string marker = Path.Combine(folder, Marker);
        using (var stream = new FileStream(marker, FileMode.CreateNew, FileAccess.Write))
            stream.Write(id.ToByteArray(), 0, 16);
        File.SetAttributes(marker, FileAttributes.Hidden);
        _ids.Add(id);
        return folder;
    }

    public (string Folder, string Document) Resume(string saved, string document, Guid[] attempts)
    {
        // A checkpoint stays private and is never itself opened as a working directory.
        if (attempts != null) _ids.UnionWith(attempts);
        string folder = Create();
        StudyCheckpointStore.CopyFolder(saved, folder);
        return (folder, Path.Combine(folder, Path.GetFileName(document)));
    }

    private static bool IsLink(string path) => (File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0;

    private static void RemoveContents(string folder, string marker)
    {
        if (IsLink(folder)) throw new IOException("Thư mục liên kết.");
        foreach (string entry in Directory.EnumerateFileSystemEntries(folder))
        {
            if (entry.Equals(marker, StringComparison.OrdinalIgnoreCase)) continue;
            if (IsLink(entry)) throw new IOException("Liên kết trong thư mục làm bài.");
            if (Directory.Exists(entry))
            {
                RemoveContents(entry, marker);
                Directory.Delete(entry, false);
            }
            else File.Delete(entry);
        }
    }

    public string Cleanup()
    {
        var remaining = new List<string>();
        foreach (Guid id in _ids)
        {
            string folder = Location(id);
            try
            {
                if (!Directory.Exists(folder)) continue;
                string marker = Path.Combine(folder, Marker);
                if (IsLink(folder) || !File.Exists(marker) || IsLink(marker) || new FileInfo(marker).Length != 16 ||
                    !File.ReadAllBytes(marker).SequenceEqual(id.ToByteArray()))
                    throw new IOException("Không xác nhận được thư mục làm bài.");
                RemoveContents(folder, marker);
                File.Delete(marker);
                Directory.Delete(folder, false);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                remaining.Add(folder + " — " + ex.Message);
            }
        }
        return string.Join(Environment.NewLine, remaining);
    }
}
