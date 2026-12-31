using System.Text.Json;
using System.Text.RegularExpressions;

namespace MosTrainer.Office;

internal sealed class StudyCheckpoint
{
    public string Folder { get; set; }
    public Dictionary<string, string> Documents { get; set; } = new();
    public Guid[] Mos2016Attempts { get; set; }
    public DateTime SavedUtc { get; set; }
    public string CurrentProjectId { get; set; } = "";
}

internal sealed class StudyCheckpointStore
{
    private readonly string _root;
    private string IndexPath => Path.Combine(_root, "projects.json");
    public StudyCheckpointStore(string root) => _root = Path.GetFullPath(root);

    public string CreateFolder(string examId)
    {
        string name = Regex.Replace(examId, @"[^a-zA-Z0-9_-]", "_");
        if (name.Length == 0) name = "project";
        string folder = Path.Combine(_root, name, DateTime.Now.ToString("yyyyMMdd-HHmmss") + "-" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(folder);
        return folder;
    }

    public StudyCheckpoint Find(string key)
    {
        if (!Read().TryGetValue(key, out var checkpoint) || checkpoint == null || !Directory.Exists(checkpoint.Folder) || checkpoint.Documents == null) return null;
        string folder = Path.GetFullPath(checkpoint.Folder);
        if (!folder.StartsWith(_root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) return null;
        if (checkpoint.Documents.Values.Any(path => path == null || path.Length > 0 && (!File.Exists(path) || !Path.GetFullPath(path).StartsWith(folder + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)))) return null;
        return checkpoint;
    }

    public void Commit(IReadOnlyDictionary<string, StudyCheckpoint> updates)
    {
        var records = Read();
        foreach (var item in updates) records[item.Key] = item.Value;
        Directory.CreateDirectory(_root);
        string temporary = IndexPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.WriteAllText(temporary, JsonSerializer.Serialize(records, new JsonSerializerOptions { WriteIndented = true }));
            RuntimeCompat.MoveOverwrite(temporary, IndexPath);
        }
        finally { if (File.Exists(temporary)) File.Delete(temporary); }
    }

    private Dictionary<string, StudyCheckpoint> Read()
    {
        if (!File.Exists(IndexPath)) return new();
        try { return JsonSerializer.Deserialize<Dictionary<string, StudyCheckpoint>>(File.ReadAllText(IndexPath)) ?? new(); }
        catch (JsonException) { return new(); }
    }

    internal static void CopyFolder(string source, string destination)
    {
        source = Path.GetFullPath(source).TrimEnd(Path.DirectorySeparatorChar);
        destination = Path.GetFullPath(destination).TrimEnd(Path.DirectorySeparatorChar);
        if (destination.Equals(source, StringComparison.OrdinalIgnoreCase) || destination.StartsWith(source + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
            throw new IOException("Không thể lưu project vào bên trong thư mục nguồn của chính nó.");
        Directory.CreateDirectory(destination);
        foreach (string file in RuntimeCompat.SafeFiles(source))
        {
            if (Path.GetFileName(file).StartsWith("~$", StringComparison.Ordinal)) continue;
            string target = Path.Combine(destination, RuntimeCompat.RelativePath(source, file));
            Directory.CreateDirectory(Path.GetDirectoryName(target));
            File.Copy(file, target, true);
            File.SetAttributes(target, File.GetAttributes(file));
        }
        foreach (string folder in RuntimeCompat.SafeDirectories(source))
        {
            string target = Path.Combine(destination, RuntimeCompat.RelativePath(source, folder));
            Directory.CreateDirectory(target);
            File.SetAttributes(target, File.GetAttributes(folder));
        }
    }
}
