using System.Text.Json.Serialization;

namespace MosTrainer.Models;

public sealed class ExamSection
{
    public string App { get; set; } = "";
    public string Description { get; set; } = "";
    public string Template { get; set; } = "";
    public string ResourcesFolder { get; set; } = "";
    public string SourceReference { get; set; } = "";
    public List<ExamTask> Tasks { get; set; } = new();
    [JsonIgnore] public string Folder { get; set; } = "";
    [JsonIgnore] public string AppKey => App.Trim().ToLowerInvariant() is "ppt" ? "powerpoint" : App.Trim().ToLowerInvariant();
    [JsonIgnore] public string AppDisplay => CnttExamStructure.Display(AppKey);

    public Exam ToStudyExam(Exam parent, int index) => new()
    {
        Id = parent.Id + "-" + AppKey,
        App = AppKey,
        Program = parent.ProgramKey,
        OfficeVersion = parent.OfficeVersionKey,
        StudyOnly = true,
        Folder = Folder,
        Title = $"Phần {index + 1} – {AppDisplay}",
        Description = Description,
        Template = Template,
        ResourcesFolder = ResourcesFolder,
        SourceReference = SourceReference,
        TimeMinutes = 0,
        Tasks = Tasks
    };
}

public static class CnttExamStructure
{
    public static IReadOnlyList<string> Apps { get; } = Array.AsReadOnly(new[] { "windows", "word", "excel", "powerpoint" });
    public static IReadOnlyList<string> RequiredApps(string program) => ExamPrograms.Normalize(program) == ExamPrograms.Advanced ? Apps.Skip(1).ToArray() : Apps;
    public static string Display(string app) => app switch
    {
        "windows" => "Windows",
        "word" => "Word",
        "excel" => "Excel",
        "powerpoint" => "PowerPoint",
        _ => app
    };

    public static void Prepare(Exam exam)
    {
        var required = RequiredApps(exam.ProgramKey);
        if (exam.Sections.Count == 0)
        {
            // Keep legacy CNTT questions and file bindings inside the corresponding section.
            string legacyApp = exam.App.Trim().ToLowerInvariant() is "ppt" ? "powerpoint" : exam.App.Trim().ToLowerInvariant();
            if (!required.Contains(legacyApp)) throw new InvalidDataException("Phần thi không thuộc cấu trúc của nhóm CNTT này.");
            exam.Sections = required.Select(app => new ExamSection
            {
                App = app,
                Tasks = app == legacyApp ? exam.Tasks : new(),
                Template = app == legacyApp ? exam.Template : "",
                ResourcesFolder = app == legacyApp ? exam.ResourcesFolder : "",
                SourceReference = app == legacyApp ? exam.SourceReference : ""
            }).ToList();
        }
        if (exam.Sections.Count != required.Count || !exam.Sections.Select(section => section.AppKey).Order().SequenceEqual(required.Order()))
            throw new InvalidDataException("Cấu trúc đề CNTT không hợp lệ. Các phần bắt buộc: " + string.Join(", ", required.Select(Display)) + ".");
        exam.Sections = required.Select(app => exam.Sections.Single(section => section.AppKey == app)).ToList();
        foreach (var section in exam.Sections) section.Folder = exam.Folder;
        exam.App = "combined";
        exam.StudyOnly = true;
    }
}
