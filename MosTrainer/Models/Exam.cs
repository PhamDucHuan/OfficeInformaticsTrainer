using System.Text.Json;
using System.Text.Json.Serialization;

namespace MosTrainer.Models;

/// <summary>Một bài thi thực hành: file mẫu + danh sách yêu cầu + tiêu chí chấm.</summary>
public class Exam
{
    public string Id { get; set; } = "";
    public string App { get; set; } = "";          // word | excel | powerpoint | combined
    public string Program { get; set; } = ExamPrograms.Mos;
    public string OfficeVersion { get; set; } = OfficeVersions.Office365;
    public string Category { get; set; } = ExamCollections.Practice;
    public int ProjectNumber { get; set; }
    public bool StudyOnly { get; set; }
    public string SourceReference { get; set; } = "";
    public string ResourcesFolder { get; set; } = "";
    public string Title { get; set; } = "";
    public string Description { get; set; } = "";
    public string Template { get; set; } = "";     // tên file mẫu nằm cùng thư mục exam.json
    public int TimeMinutes { get; set; } = 50;
    public List<ExamTask> Tasks { get; set; } = new();
    public List<ExamSection> Sections { get; set; } = new();
    [JsonIgnore] public IReadOnlyList<Exam> MosProjects { get; set; } = Array.Empty<Exam>();

    [JsonIgnore] public string Folder { get; set; } = "";
    [JsonIgnore] public string TemplatePath => Path.Combine(Folder, Template);
    [JsonIgnore] public bool HasTemplate => !string.IsNullOrWhiteSpace(Template) && File.Exists(TemplatePath);
    [JsonIgnore] public string ResourcesPath => string.IsNullOrWhiteSpace(ResourcesFolder) ? "" : Path.Combine(Folder, ResourcesFolder);
    [JsonIgnore] public string CategoryDisplay => ExamCollections.Display(Category);
    [JsonIgnore] public bool IsCombined => ProgramKey != ExamPrograms.Mos && Sections.Count > 0;
    [JsonIgnore] public bool IsMosMock => MosProjects.Count > 0;
    [JsonIgnore] public bool SupportsEnglishQuestions => IsMosMock
        ? MosProjects.All(project => project.SupportsEnglishQuestions)
        : Tasks.Count > 0 && Tasks.All(task => !string.IsNullOrWhiteSpace(task.LocalizedText?.English));

    [JsonIgnore] public int QuestionCount => IsMosMock ? MosProjects.Sum(project => project.QuestionCount) : IsCombined ? Sections.Sum(section => section.Tasks.Count) : Tasks.Count;
    [JsonIgnore] public string NumberedTitle
    {
        get
        {
            if (IsCombined || !StudyOnly || ProjectNumber <= 0) return Title;
            if (Category != ExamCollections.Practice) return $"{CategoryDisplay} – Project {ProjectNumber}";
            string prefix = $"Project {ProjectNumber}";
            string name = Title.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) ? Title[prefix.Length..].Trim(' ', '-', '–') : Title;
            return L($"Bài ôn {ProjectNumber}", $"Practice {ProjectNumber}") + (name.Length > 0 ? " – " + name : "");
        }
    }
    [JsonIgnore] public string ProgramKey => ExamPrograms.Normalize(Program);
    [JsonIgnore] public string ProgramDisplay => ExamPrograms.Display(ProgramKey);
    [JsonIgnore] public string OfficeVersionKey => OfficeVersions.Normalize(OfficeVersion);
    [JsonIgnore] public string OfficeVersionDisplay => OfficeVersions.Display(OfficeVersionKey);
    [JsonIgnore] public string AppVersionDisplay => ProgramKey == ExamPrograms.Mos ? $"{AppDisplay} · {OfficeVersionDisplay}" : AppDisplay;

    [JsonIgnore]
    public string AppDisplay => App.ToLowerInvariant() switch
    {
        "word" => "Word",
        "excel" => "Excel",
        "powerpoint" or "ppt" => "PowerPoint",
        "windows" => "Windows",
        "combined" => L("Bộ đề CNTT", "IT exam"),
        _ => App
    };
}

public class ExamTask
{
    public string Title { get; set; } = "";
    public string Text { get; set; } = "";
    public string DisplayText { get; set; } = "";
    [JsonIgnore] public string Prompt => string.IsNullOrWhiteSpace(DisplayText) ? Text : DisplayText;
    [JsonIgnore] internal ExamQuestionText LocalizedText { get; set; }

    internal string PromptFor(bool englishQuestions) => englishQuestions && !string.IsNullOrWhiteSpace(LocalizedText?.English)
        ? LocalizedText.English
        : !string.IsNullOrWhiteSpace(LocalizedText?.Vietnamese) ? LocalizedText.Vietnamese : Prompt;

    internal string TitleFor(bool englishQuestions)
    {
        if (!englishQuestions || string.IsNullOrWhiteSpace(LocalizedText?.English)) return Title;
        string text = LocalizedText.English;
        if (text.Length <= 96) return text;
        int end = text.LastIndexOf(' ', 92);
        return text.Substring(0, end > 0 ? end : 92) + "…";
    }

    public string Hint { get; set; } = "";
    public string DisplayHint { get; set; } = "";
    [JsonIgnore] public string Guidance => string.IsNullOrWhiteSpace(DisplayHint) ? Hint : DisplayHint;
    public string SourceReference { get; set; } = "";
    public List<string> Images { get; set; } = new();
    public string GradingStatus { get; set; } = "";
    public string GradingReference { get; set; } = "";
    /// <summary>Mỗi phần tử là một tiêu chí: { "type": "word.paragraph_style", ...tham số }. Tất cả phải đạt thì câu mới đạt.</summary>
    public List<JsonElement> Checks { get; set; } = new();
}

internal sealed class ExamQuestionText
{
    public string Vietnamese { get; set; } = "";
    public string English { get; set; } = "";
}

public static class ExamLoader
{
    private static readonly JsonSerializerOptions Options = new()
    {
        PropertyNameCaseInsensitive = true,
        ReadCommentHandling = JsonCommentHandling.Skip,
        AllowTrailingCommas = true
    };

    public static List<Exam> LoadAll(string root, List<string> errors)
    {
        var exams = new List<Exam>();
        if (!Directory.Exists(root))
        {
            errors.Add($"Không tìm thấy thư mục đề: {root}");
            return exams;
        }

        var languageFile = Path.Combine(root, "mos-2019", "question-languages.json");
        var localized = new Dictionary<string, ExamQuestionText[]>();
        if (File.Exists(languageFile))
        {
            try
            {
                localized = JsonSerializer.Deserialize<Dictionary<string, ExamQuestionText[]>>(File.ReadAllText(languageFile), Options) ?? localized;
            }
            catch (Exception ex) when (ex is JsonException or IOException or UnauthorizedAccessException)
            {
                errors.Add($"{languageFile}: {ex.Message}");
            }
        }

        foreach (var file in Directory.GetFiles(root, "exam.json", SearchOption.AllDirectories))
        {
            try
            {
                var exam = JsonSerializer.Deserialize<Exam>(File.ReadAllText(file), Options);
                if (!ExamPrograms.IsKnown(exam.ProgramKey))
                    throw new InvalidDataException($"Nhóm thi không hợp lệ: {exam.Program}.");
                if (exam.ProgramKey == ExamPrograms.Mos && !OfficeVersions.IsKnown(exam.OfficeVersionKey))
                    throw new InvalidDataException($"Phiên bản Office không hợp lệ: {exam.OfficeVersion}.");
                exam.Folder = Path.GetDirectoryName(file);
                if (!ExamCollections.IsKnown(exam.Category))
                    throw new InvalidDataException($"Nhóm project không hợp lệ: {exam.Category}.");
                if (exam.ProgramKey != ExamPrograms.Mos) CnttExamStructure.Prepare(exam);
                else if (exam.Sections.Count > 0) throw new InvalidDataException("Bộ đề kết hợp chỉ dành cho CNTT cơ bản hoặc nâng cao.");
                if (!exam.StudyOnly && !exam.HasTemplate)
                {
                    errors.Add($"{file}: thiếu file mẫu \"{exam.Template}\".");
                    continue;
                }
                if (exam.ProgramKey == ExamPrograms.Mos && exam.OfficeVersionKey == "2019" && localized.TryGetValue(exam.Id, out var translations))
                {
                    if (translations != null && translations.Length == exam.Tasks.Count)
                    {
                        for (int i = 0; i < translations.Length; i++) exam.Tasks[i].LocalizedText = translations[i];
                    }
                    else
                    {
                        errors.Add($"{languageFile}: {exam.Id} does not match its question count.");
                    }
                }
                exams.Add(exam);
            }
            catch (Exception ex)
            {
                errors.Add($"{file}: {ex.Message}");
            }
        }

        return exams.OrderBy(e => e.AppDisplay).ThenBy(e => e.Id).ToList();
    }
}

public static class ExamCollections
{
    public const string Practice = "practice";
    public const string Mock1 = "mock-1";
    public const string Mock2 = "mock-2";
    public static IReadOnlyList<string> All { get; } = Array.AsReadOnly(new[] { Practice, Mock1, Mock2 });
    public static bool IsKnown(string value) => All.Contains(value);
    public static string Display(string value) => value switch
    {
        Mock1 => L("Bài thi thử 1", "Mock exam 1"),
        Mock2 => L("Bài thi thử 2", "Mock exam 2"),
        _ => L("Ôn luyện", "Practice")
    };
}

public static class ExamPrograms
{
    public const string Mos = "mos";
    public const string Basic = "cntt-basic";
    public const string Advanced = "cntt-advanced";
    public static string Normalize(string value) => string.IsNullOrWhiteSpace(value) ? Mos : value.Trim().ToLowerInvariant();
    public static bool IsKnown(string value) => Normalize(value) is Mos or Basic or Advanced;
    public static string Display(string value) => Normalize(value) switch
    {
        Basic => L("CNTT cơ bản", "Basic IT"),
        Advanced => L("CNTT nâng cao", "Advanced IT"),
        _ => "MOS"
    };
}
