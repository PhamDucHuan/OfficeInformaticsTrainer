namespace MosTrainer.Office;

public static class ExportFolderSettings
{
    public static string SettingsFile { get; set; } = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MosTrainer", "export-folder.txt");
    public static string Folder
    {
        get
        {
            if (File.Exists(SettingsFile)) { string saved = File.ReadAllText(SettingsFile).Trim(); if (Path.IsPathRooted(saved)) return saved; }
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "MOSTrainer");
        }
        set
        {
            string path = Path.GetFullPath(value);
            Directory.CreateDirectory(path);
            Directory.CreateDirectory(Path.GetDirectoryName(SettingsFile));
            File.WriteAllText(SettingsFile, path);
        }
    }
}
