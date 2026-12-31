using MosTrainer.Models;

namespace MosTrainer.Office;

/// <summary>Tạo bản làm bài có thể giữ lại; không mở hay sửa tệp dữ liệu gốc.</summary>
public static class StudyWorkspace
{
    public static (string Folder, string Document) Create(Exam exam, string selectedFile = null, string outputRoot = null, bool allowEmpty = false)
    {
        string source = selectedFile ?? (exam.HasTemplate ? exam.TemplatePath : null);
        if (source != null && !File.Exists(source) || source == null && !Directory.Exists(exam.ResourcesPath) && !allowEmpty)
            throw new FileNotFoundException("Chưa có tệp thực hành cho project này.", source);
        string root = outputRoot ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "MOS Trainer",
            exam.ProgramKey == ExamPrograms.Mos ? "Bai-luyen-" + exam.OfficeVersionKey : exam.ProgramKey == ExamPrograms.Basic ? "Bai-luyen-CNTT-co-ban" : "Bai-luyen-CNTT-nang-cao");
        string folder = Path.Combine(root, exam.Id, DateTime.Now.ToString("yyyyMMdd-HHmmss") + "-" + Guid.NewGuid().ToString("N")[..8]);
        return Populate(exam, source, folder);
    }

    internal static (string Folder, string Document) Populate(Exam exam, string source, string folder)
    {
        Directory.CreateDirectory(folder);
        string document = source == null ? "" : Path.Combine(folder, Path.GetFileName(source));
        if (!string.IsNullOrEmpty(exam.ResourcesPath) && Directory.Exists(exam.ResourcesPath))
        {
            foreach (string resource in Directory.EnumerateFiles(exam.ResourcesPath, "*", SearchOption.AllDirectories))
            {
                string destination = Path.Combine(folder, RuntimeCompat.RelativePath(exam.ResourcesPath, resource));
                // The selected template is copied last. Skip only its exact output slot,
                // keeping nested resources and any original used alongside a starter.
                if (string.Equals(destination, document, StringComparison.OrdinalIgnoreCase)) continue;
                Directory.CreateDirectory(Path.GetDirectoryName(destination));
                File.Copy(resource, destination, true);
                File.SetAttributes(destination, FileAttributes.Normal);
            }
        }
        if (source != null)
        {
            File.Copy(source, document, true);
            File.SetAttributes(document, FileAttributes.Normal);
        }
        return (folder, document);
    }
}
