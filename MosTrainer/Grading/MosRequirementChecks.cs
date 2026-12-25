using System.Collections;
using System.Globalization;
using System.Reflection;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using System.Xml.XPath;
using MosTrainer.Office;

namespace MosTrainer.Grading;

/// <summary>Declarative checks for requirements extracted from the MOS question bank.</summary>
internal static class MosRequirementChecks
{
    public static void Register(IDictionary<string, Grader.CheckFn> checks)
    {
        checks["manual.review"] = (_, a) => CheckResult.Review(a.Str("reason") ?? "Đối chiếu yêu cầu này với đề và tài nguyên gốc.");
        checks["office.properties"] = Properties;
        checks["word.xml"] = WordXml;
        checks["office.export"] = Export;
        ExcelRequirementChecks.Register(checks);
        ExcelRequirementExtras.Register(checks);
        WordRequirementChecks.Register(checks);
        WordRequirementExtras.Register(checks);
        WordCertificateChecks.Register(checks);
        WordStyleSetChecks.Register(checks);
        PowerPointRequirementChecks.Register(checks);
        PowerPointRequirementExtras.Register(checks);
    }

    private static CheckResult Properties(dynamic doc, CheckArgs args)
    {
        var config = args.Get("target") ?? JsonSerializer.SerializeToElement(new { kind = "root" });
        List<object> targets;
        try { targets = Targets((object)doc, config).ToList(); }
        catch (Exception ex) when (!Com.IsBusy(ex)) { return CheckResult.Review("Chưa xác định được đối tượng đích: " + RootMessage(ex)); }
        if (targets.Count == 0) return CheckResult.Fail("Chưa tìm thấy đúng đối tượng: " + args.Str("label", "đối tượng được yêu cầu") + ".");
        if (targets.Count > 1 && args.Str("match") != "all" && args.Str("match") != "any")
            return CheckResult.Review("Có nhiều đối tượng phù hợp; cần xác định đúng " + args.Str("label", "đối tượng đích") + ".");
        var tests = args.Get("assert")?.EnumerateArray().ToList() ?? new();
        if (tests.Count == 0) return CheckResult.Review("Tiêu chí chưa mô tả thuộc tính cần so sánh.");
        var results = targets.Select(target => CheckProperties(target, tests, (object)doc)).ToList();
        return args.Str("match") == "any" ? results.FirstOrDefault(r => r.Passed) ?? results[0]
            : results.FirstOrDefault(r => !r.Passed && !r.RequiresReview) ?? results.FirstOrDefault(r => r.RequiresReview) ?? CheckResult.Ok();
    }

    private static CheckResult CheckProperties(object target, List<JsonElement> tests, object root)
    {
        foreach (var test in tests)
        {
            var a = new CheckArgs(test);
            string path = a.Str("path");
            object value;
            try { value = Read(target, path); }
            catch (Exception ex) when (!Com.IsBusy(ex)) { return CheckResult.Review("Office chưa cung cấp thuộc tính " + path + ": " + RootMessage(ex)); }
            JsonElement? expected = a.Get("equals");
            if (a.Get("reference") is JsonElement reference)
            {
                var referenceArgs = new CheckArgs(reference);
                var matches = Targets(root, referenceArgs.Get("target").Value).ToList();
                if (matches.Count != 1) return CheckResult.Review("Không xác định duy nhất đối tượng đối chiếu cho " + path + ".");
                expected = JsonSerializer.SerializeToElement(Read(matches[0], referenceArgs.Str("path")));
            }
            bool ok = true;
            if (expected != null) ok &= Equal(value, expected.Value, a.Dbl("tolerance") ?? 0.01);
            if (a.Str("contains") is string text) ok &= Com.Str(value).Contains(text, StringComparison.OrdinalIgnoreCase);
            if (a.Str("regex") is string pattern) ok &= Regex.IsMatch(Com.Str(value), pattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            if (a.Dbl("min") is double min) ok &= value != null && TryNumber(value, out double lower) && lower >= min;
            if (a.Dbl("max") is double max) ok &= value != null && TryNumber(value, out double upper) && upper <= max;
            if (a.Bool("empty") is bool empty) ok &= string.IsNullOrEmpty(Com.Str(value)) == empty;
            if (!ok) return CheckResult.Fail(a.Str("message") ?? $"Thuộc tính {path} chưa đúng yêu cầu (đang là {Com.Str(value)}).");
        }
        return CheckResult.Ok();
    }

    internal static bool Equal(object value, JsonElement expected, double tolerance = 0.01)
    {
        if (value is DBNull || value == null) return expected.ValueKind == JsonValueKind.Null;
        return expected.ValueKind switch
        {
            JsonValueKind.True or JsonValueKind.False => value is bool b ? b == expected.GetBoolean()
                : long.TryParse(Com.Str(value), out long n) && (n is -1 or 0 or 1) && (n != 0) == expected.GetBoolean(),
            JsonValueKind.Number => TryNumber(value, out double actual) && Math.Abs(actual - expected.GetDouble()) <= tolerance,
            JsonValueKind.String => Com.Str(value).Trim().Equals(expected.GetString()?.Trim(), StringComparison.OrdinalIgnoreCase),
            _ => false
        };
    }

    private static bool TryNumber(object value, out double number)
    {
        if (value is byte or short or int or long or float or double or decimal) { number = Convert.ToDouble(value, CultureInfo.InvariantCulture); return true; }
        return double.TryParse(Com.Str(value), NumberStyles.Float, CultureInfo.InvariantCulture, out number);
    }

    internal static object Read(object target, string path)
    {
        if (string.IsNullOrEmpty(path)) return target;
        if (path == "WrapFormat.Type")
        {
            try { return Com.Get(Com.Get(target, "WrapFormat"), "Type"); }
            catch (Exception ex) when (!Com.IsBusy(ex))
            {
                // Word InlineShape has a Range but no WrapFormat. Its wrapping is Inline.
                _ = Com.Get(target, "Range");
                return 7;
            }
        }
        object current = target;
        if (!Regex.IsMatch(path, @"^[A-Za-z_][A-Za-z0-9_]*(?:\[[^\]]+\])?(?:\.[A-Za-z_][A-Za-z0-9_]*(?:\[[^\]]+\])?)*$")) throw new ArgumentException("???ng d?n thu?c t?nh kh?ng h?p l?.");
        foreach (Match part in Regex.Matches(path, @"([A-Za-z_][A-Za-z0-9_]*)(?:\[([^\]]+)\])?(?:\.|$)"))
        {
            current = Com.Get(current, part.Groups[1].Value);
            if (part.Groups[2].Success)
            {
                string index = part.Groups[2].Value.Trim('"', '\'');
                current = Com.Item(current, int.TryParse(index, out int number) ? number : index);
            }
        }
        return current;
    }

    internal static IEnumerable<object> Items(object collection)
    {
        if (collection == null) yield break;
        int count = Com.Int(Com.Get(collection, "Count"));
        for (int index = 1; index <= count; index++) yield return Com.Item(collection, index);
    }

    internal static IEnumerable<object> Targets(object document, JsonElement target)
    {
        var a = new CheckArgs(target);
        string kind = a.Str("kind", "root");
        if (kind == "root") { yield return Read(document, a.Str("path")); yield break; }
        var resolved = kind.StartsWith("word.") ? WordRequirementChecks.Resolve(document, a)
            : kind.StartsWith("excel.") ? ExcelRequirementChecks.Resolve(document, a)
            : PowerPointRequirementChecks.Resolve(document, a);
        var list = resolved.ToList();
        if (a.Int("index") is int index)
        {
            if (index > 0 && index <= list.Count) yield return list[index - 1];
        }
        else foreach (var item in list) yield return item;
    }

    private static CheckResult WordXml(dynamic doc, CheckArgs args)
    {
        using var reader = XmlReader.Create(new StringReader(Com.Str(doc.WordOpenXML)), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
        var xml = XDocument.Load(reader);
        var namespaces = new XmlNamespaceManager(new NameTable());
        foreach (var (prefix, uri) in new[]
        {
            ("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"),
            ("a", "http://schemas.openxmlformats.org/drawingml/2006/main"),
            ("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"),
            ("a14", "http://schemas.microsoft.com/office/drawing/2010/main"),
            ("w15", "http://schemas.microsoft.com/office/word/2012/wordml"),
            ("w14", "http://schemas.microsoft.com/office/word/2010/wordml"),
            ("pkg", "http://schemas.microsoft.com/office/2006/xmlPackage"),
            ("dgm", "http://schemas.openxmlformats.org/drawingml/2006/diagram"),
            ("v", "urn:schemas-microsoft-com:vml")
        }) namespaces.AddNamespace(prefix, uri);
        object result = xml.XPathEvaluate(args.Str("query"), namespaces);
        return result is bool passed ? passed ? CheckResult.Ok() : CheckResult.Fail(args.Str("message", "Cấu trúc hoặc định dạng tài liệu chưa đúng yêu cầu."))
            : CheckResult.Review("Biểu thức kiểm tra tài liệu chưa trả về đúng kiểu dữ liệu.");
    }

    private static CheckResult Export(dynamic doc, CheckArgs a)
    {
        string documentPath = Com.Str((object)doc.FullName);
        string folder = Path.GetDirectoryName(documentPath);
        string expected = a.Str("filename");
        if (string.IsNullOrEmpty(folder) || string.IsNullOrEmpty(expected)) return CheckResult.Review("Cần xác nhận nơi lưu và tên tệp xuất.");
        bool usesExportFolder = a.Str("folder") == "MOSTrainer";
        string exportFolder = usesExportFolder ? ExportFolderSettings.Folder : folder;
        var candidates = usesExportFolder ? new[] { Path.Combine(exportFolder, expected) } : new[] { Path.Combine(folder, expected), Path.Combine(folder, "GMetrixTemplates", expected) };
        string file = candidates.FirstOrDefault(File.Exists);
        bool documentHasExpectedName = string.Equals(Path.GetFileName(documentPath), expected, StringComparison.OrdinalIgnoreCase);
        if (!usesExportFolder && file == null && documentHasExpectedName) file = documentPath;
        if (file == null && usesExportFolder)
        {
            if (documentHasExpectedName && File.Exists(documentPath))
                return CheckResult.Fail($"{expected} đang mở từ {folder}. Lưu một bản sao vào {exportFolder} hoặc bấm Thư mục lưu để chọn đúng thư mục.");
            return CheckResult.Fail($"Chưa thấy {expected} tại {exportFolder}. Lưu đúng thư mục hoặc bấm Thư mục lưu để đổi đường dẫn.");
        }
        if (file == null) return CheckResult.Review($"Chưa thấy {expected} trong thư mục bài làm. Nếu lưu tại GMetrixTemplates ngoài thư mục này, cần đối chiếu tệp đã xuất.");
        using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        byte[] header = new byte[5]; stream.ReadExactly(header);
        bool valid = expected.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) ? System.Text.Encoding.ASCII.GetString(header) == "%PDF-"
            : expected.EndsWith(".dotx", StringComparison.OrdinalIgnoreCase) ? IsTemplate(stream)
            : stream.Length > 20;
        return valid ? CheckResult.Ok() : CheckResult.Fail("Tệp đã xuất chưa đúng định dạng yêu cầu.");
    }

    private static bool IsTemplate(Stream stream)
    {
        stream.Position = 0;
        using var zip = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Read, true);
        var entry = zip.GetEntry("[Content_Types].xml");
        if (entry == null || zip.Entries.Any(e => e.FullName.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase))) return false;
        using var reader = entry.Open();
        var xml = XDocument.Load(reader);
        return xml.Descendants().Any(e => (string)e.Attribute("ContentType") == "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml");
    }

    internal static string RootMessage(Exception ex) { while (ex.InnerException != null) ex = ex.InnerException; return ex.Message; }
}
