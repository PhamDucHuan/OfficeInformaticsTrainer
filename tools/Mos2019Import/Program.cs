using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using MosTrainer.Office;

if (args.Length != 3) throw new ArgumentException("Usage: Mos2019Import <textbook.docx> <resource-root> <workspace>");
string source = Path.GetFullPath(args[0]), resources = Path.GetFullPath(args[1]), workspace = Path.GetFullPath(args[2]);
string output = Path.Combine(workspace, "MosTrainer", "Exams", "mos-2019");
string audit = Path.Combine(workspace, "artifacts", "mos-2019-import");
Directory.CreateDirectory(audit);
XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
using var archive = ZipFile.OpenRead(source);
using var xmlStream = archive.GetEntry("word/document.xml")!.Open();
var xml = XDocument.Load(xmlStream);
var paragraphs = xml.Descendants(w + "body").Single().Descendants(w + "p")
    .Select((p, i) => new Paragraph(i, string.Concat(p.Descendants(w + "t").Select(t => t.Value)).Trim(), p.Descendants(a + "blip").Any())).ToList();
var projects = new List<Project>();
string? module = null, category = null, section = null;
Project? project = null;
Question? question = null;
bool hint = false;
foreach (var p in paragraphs)
{
    string text = p.Text;
    var sectionMatch = Regex.Match(text, @"^(W7|W8|W9|E7|E8|E9|P6|P7|P8) (Câu hỏi|Hai bài thi)");
    if (sectionMatch.Success)
    {
        section = sectionMatch.Groups[1].Value;
        module = section[0] switch { 'W' => "word", 'E' => "excel", _ => "powerpoint" };
        category = section is "W7" or "E8" or "P6" ? "practice" : null;
        if (section is "W9" or "E9" or "P8") { module = null; category = null; }
        project = null; question = null; continue;
    }
    if (module == null || section == null) continue;
    var testMatch = Regex.Match(text, @"^[WEP]\d \d Bài thi thử ([12])$");
    if (testMatch.Success)
    {
        category = "mock-" + testMatch.Groups[1].Value;
        project = null; question = null; continue;
    }
    var projectMatch = Regex.Match(text, @"^(?:[WEP]\d \d )?Project ([1-8])(?: (.+))?$");
    if (projectMatch.Success && category != null)
    {
        project = new Project(module, category, int.Parse(projectMatch.Groups[1].Value), projectMatch.Groups[2].Value, section, p.Index);
        projects.Add(project); question = null; continue;
    }
    if (project == null) continue;
    var questionMatch = Regex.Match(text, @"^Câu (\d+)(?:\.\s*|\s+)(.*)$");
    if (questionMatch.Success)
    {
        string rest = questionMatch.Groups[2].Value;
        bool inline = rest.StartsWith("Đề bài:", StringComparison.Ordinal);
        question = new Question(int.Parse(questionMatch.Groups[1].Value), p.Index)
        {
            Title = inline ? "" : rest,
            Text = inline ? rest[7..].Trim() : "",
            HasImage = p.HasImage
        };
        project.Tasks.Add(question); hint = false; continue;
    }
    if (question == null) continue;
    question.HasImage |= p.HasImage;
    if (text.StartsWith("Đề bài:", StringComparison.Ordinal)) { question.Text = text[7..].Trim(); hint = false; }
    else if (text.StartsWith("Hướng dẫn:", StringComparison.Ordinal)) { question.Hint = text[10..].Trim(); hint = true; }
    else if (text.Length > 0)
    {
        if (hint) question.Hint += "\n" + text;
        else if (question.Text.Length > 0) question.Text += "\n" + text;
    }
}

// Validate the complete source before writing any exam data.
if (projects.Count != 66 || projects.Sum(p => p.Tasks.Count) != 402) throw new InvalidDataException($"Unexpected source structure: {projects.Count} projects, {projects.Sum(p => p.Tasks.Count)} questions.");
foreach (string app in new[] { "word", "excel", "powerpoint" })
foreach (string group in new[] { "practice", "mock-1", "mock-2" })
{
    var set = projects.Where(p => p.App == app && p.Category == group).ToList();
    int expectedProjects = group == "practice" ? 8 : 7, expectedQuestions = group == "practice" ? 8 : 5;
    if (set.Count != expectedProjects || !set.Select(p => p.Number).SequenceEqual(Enumerable.Range(1, expectedProjects)) || set.Any(p => p.Tasks.Count != expectedQuestions))
        throw new InvalidDataException($"Incomplete set: {app}/{group}.");
}
foreach (var p in projects)
{
    if (!p.Tasks.Select(t => t.Number).SequenceEqual(Enumerable.Range(1, p.Tasks.Count)) || p.Tasks.Any(t => string.IsNullOrWhiteSpace(t.Text) || string.IsNullOrWhiteSpace(t.Hint)))
        throw new InvalidDataException($"Missing question text or guide: {p.App}/{p.Category}/{p.Number}.");
    if (p.Tasks.Any(t => t.HasImage)) throw new InvalidDataException($"Question images require explicit import: {p.App}/{p.Category}/{p.Number}.");
}

var options = new JsonSerializerOptions { WriteIndented = true, Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping, DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull };
// Re-imports keep reviewed criteria only when the exact question text matches.
string criteriaPath = Path.Combine(workspace, "tools", "MosCriteria", "catalog.json");
var criteriaBank = File.Exists(criteriaPath)
    ? JsonSerializer.Deserialize<Dictionary<string, List<JsonElement>>>(File.ReadAllText(criteriaPath))!
    : new Dictionary<string, List<JsonElement>>();
JsonElement? CriteriaFor(string id, Question task)
{
    if (!criteriaBank.TryGetValue(id, out var list) || task.Number < 1 || task.Number > list.Count) return null;
    var item = list[task.Number - 1];
    string digest = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(task.Text))).ToLowerInvariant();
    return item.GetProperty("questionSha256").GetString() == digest ? item : null;
}
string? DisplayTextFor(string id, Question task) => CriteriaFor(id, task) is JsonElement criteria && criteria.TryGetProperty("displayText", out var prompt) ? prompt.GetString() : null;
string? DisplayHintFor(string id, Question task) => CriteriaFor(id, task) is JsonElement criteria && criteria.TryGetProperty("displayHint", out var hint) ? hint.GetString() : null;
var inventory = new List<object>();
foreach (var p in projects)
{
    string directory = Path.Combine(output, p.App, p.Category, $"project-{p.Number:00}");
    Directory.CreateDirectory(directory);
    string appName = p.App switch { "word" => "Word", "excel" => "Excel", _ => "PowerPoint" };
    string categoryName = p.Category switch { "practice" => "Ôn luyện", "mock-1" => "Bài thi thử 1", _ => "Bài thi thử 2" };
    string dataFolder = Path.Combine(resources, "MOS " + appName + " 2019", $"Project {p.Number} MOS {appName} 2019");
    string template = "";
    int resourceCount = 0;
    if (p.Category == "practice" && Directory.Exists(dataFolder))
    {
        string? starter = Directory.EnumerateFiles(dataFolder).Where(file =>
            Path.GetFileName(file).StartsWith(appName + " - Project ", StringComparison.OrdinalIgnoreCase) &&
            (p.App == "word" ? Path.GetExtension(file) is ".docx" or ".doc" : p.App == "excel" ? Path.GetExtension(file) == ".xlsx" : Path.GetExtension(file) == ".pptx")).SingleOrDefault();
        foreach (string file in Directory.EnumerateFiles(dataFolder, "*", SearchOption.AllDirectories))
        {
            if (Path.GetFileName(file).StartsWith("~$")) continue;
            string destination = Path.Combine(directory, "Resources", Path.GetRelativePath(dataFolder, file));
            Directory.CreateDirectory(Path.GetDirectoryName(destination)!);
            File.Copy(file, destination, true); resourceCount++;
        }
        if (starter != null) template = "Resources/" + Path.GetFileName(starter);
        if (starter != null && p.App == "word" && p.Category == "practice" && p.Number == 1)
        {
            template = "Starter/" + Path.GetFileName(starter);
            WordPracticeStarter.CreateSquareExercise(starter, Path.Combine(directory, template));
        }
        if (starter != null && p.App == "word" && p.Category == "practice" && p.Number == 5)
        {
            template = "Starter/" + Path.GetFileName(starter);
            WordPracticeStarter.CreatePurposeExercise(starter, Path.Combine(directory, template));
        }
    }
    string reference = $"{p.Section}, {categoryName}, Project {p.Number}";
    var exam = new
    {
        id = $"mos-2019-{p.App}-{p.Category}-{p.Number:00}", program = "mos", officeVersion = "2019", app = p.App,
        category = p.Category, projectNumber = p.Number, studyOnly = true,
        title = $"Project {p.Number}" + (p.Name.Length > 0 ? " – " + p.Name : ""),
        description = p.App == "word" && p.Category == "practice" && p.Number == 5
            ? "Word 2019. Ôn luyện. 8 câu theo Giao_trinh_MOS_2019.docx, mục W7. Cả 8 câu có chấm tự động. File luyện tập riêng chưa hoàn thành sẵn các yêu cầu."
            : $"{appName} 2019. {categoryName}. {p.Tasks.Count} câu theo Giao_trinh_MOS_2019.docx, mục {p.Section}. Đối chiếu bài làm với hướng dẫn; chưa chấm điểm tự động.",
        sourceReference = reference, template, resourcesFolder = resourceCount > 0 ? "Resources" : "", timeMinutes = 0,
        tasks = p.Tasks.Select(t => new
        {
            title = DisplayTextFor($"mos-2019-{p.App}-{p.Category}-{p.Number:00}", t) is string prompt ? ShortTitle(prompt) : t.Title.Length > 0 ? t.Title : ShortTitle(t.Text), text = t.Text, hint = t.Hint,
            displayText = DisplayTextFor($"mos-2019-{p.App}-{p.Category}-{p.Number:00}", t),
            displayHint = DisplayHintFor($"mos-2019-{p.App}-{p.Category}-{p.Number:00}", t),
            sourceReference = $"{reference}, Câu {t.Number}",
            checks = CriteriaFor($"mos-2019-{p.App}-{p.Category}-{p.Number:00}", t)?.GetProperty("checks").EnumerateArray().ToArray() ?? Array.Empty<JsonElement>(),
            gradingStatus = CriteriaFor($"mos-2019-{p.App}-{p.Category}-{p.Number:00}", t)?.GetProperty("gradingStatus").GetString() ?? "",
            gradingReference = "MOS 2019: yêu cầu, hướng dẫn và dữ liệu trong file thực hành đi kèm nếu có."
        })
    };
    File.WriteAllText(Path.Combine(directory, "exam.json"), JsonSerializer.Serialize(exam, options), new UTF8Encoding(false));
    inventory.Add(new { exam.id, exam.app, exam.category, exam.title, questions = p.Tasks.Count, template, resourceCount, sourceParagraph = p.Paragraph, sourceReference = reference });
}
File.WriteAllText(Path.Combine(audit, "import-manifest.json"), JsonSerializer.Serialize(new
{
    sourceName = Path.GetFileName(source), sourceSha256 = Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(source))),
    projects = projects.Count, questions = projects.Sum(p => p.Tasks.Count), imagesInQuestions = 0,
    sourceProjects = projects, inventory
}, options), new UTF8Encoding(false));
Console.WriteLine($"Imported {projects.Count} projects and {projects.Sum(p => p.Tasks.Count)} questions.");
foreach (var group in projects.GroupBy(p => new { p.App, p.Category })) Console.WriteLine($"{group.Key.App}/{group.Key.Category}: {group.Count()} projects, {group.Sum(p => p.Tasks.Count)} questions");
Console.WriteLine($"Manifest: {Path.Combine(audit, "import-manifest.json")}");

static string ShortTitle(string text) => text.Length <= 78 ? text : text[..75] + "…";
record Paragraph(int Index, string Text, bool HasImage);
record Project(string App, string Category, int Number, string Name, string Section, int Paragraph)
{
    public List<Question> Tasks { get; } = new();
}
class Question(int number, int paragraph)
{
    public int Number { get; } = number;
    public int Paragraph { get; } = paragraph;
    public string Title { get; set; } = "";
    public string Text { get; set; } = "";
    public string Hint { get; set; } = "";
    public bool HasImage { get; set; }
}
