namespace MosTrainer.Models;

/// <summary>Catalog entries group mock projects without changing their source files or question identities.</summary>
public static class MosMockExams
{
    public static IReadOnlyList<Exam> ForCatalog(IEnumerable<Exam> exams)
    {
        var result = new List<Exam>();
        var groups = new Dictionary<(string Version, string App, string Category), List<Exam>>();
        foreach (var exam in exams)
        {
            if (exam.ProgramKey != ExamPrograms.Mos || !exam.StudyOnly || exam.Category == ExamCollections.Practice || exam.IsMosMock)
            {
                result.Add(exam); continue;
            }
            var key = (exam.OfficeVersionKey, exam.App, exam.Category);
            if (!groups.TryGetValue(key, out var projects)) groups[key] = projects = new List<Exam>();
            projects.Add(exam);
        }
        foreach (var projects in groups.Values)
        {
            var ordered = projects.OrderBy(p => p.ProjectNumber).ThenBy(p => p.Id).ToList();
            var first = ordered[0];
            result.Add(new Exam
            {
                Id = $"mos-{first.OfficeVersionKey}-{first.App}-{first.Category}",
                Program = ExamPrograms.Mos, App = first.App, OfficeVersion = first.OfficeVersionKey,
                Category = first.Category, StudyOnly = true, TimeMinutes = 0,
                Title = first.CategoryDisplay + " – " + first.AppDisplay,
                Description = $"{ordered.Count} project trong cùng một bài thi. Chuyển project trên thanh đề; mỗi project giữ file làm bài riêng.",
                SourceReference = string.Join("; ", ordered.Select(p => p.SourceReference)),
                MosProjects = ordered
            });
        }
        return result.OrderBy(e => e.ProgramKey == ExamPrograms.Mos ? e.App.ToLowerInvariant() switch
            { "word" => 0, "excel" => 1, "powerpoint" or "ppt" => 2, _ => 3 } : 3)
            .ThenBy(e => e.AppDisplay)
            .ThenBy(e => e.ProgramKey == ExamPrograms.Mos ? e.ProjectNumber : 0)
            .ThenBy(e => e.Id).ToList();
    }
}
