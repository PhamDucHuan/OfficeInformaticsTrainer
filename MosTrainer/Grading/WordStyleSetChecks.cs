using System.IO.Compression;
using System.Xml.Linq;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class WordStyleSetChecks
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace Package = "http://schemas.microsoft.com/office/2006/xmlPackage";

    public static void Register(IDictionary<string, Grader.CheckFn> checks) => checks["word.style_set"] = Check;

    private static CheckResult Check(dynamic doc, CheckArgs a)
    {
        string key = a.Str("preset");
        if (key is not ("linesstylish" or "linessimple")) return CheckResult.Review("Chưa có bộ kiểu đối chiếu được xác định chính xác.");
        string office = Com.Str((object)doc.Application.Path);
        string file = new[] { "1033", "1066" }.Select(locale => Path.Combine(office, locale, "QuickStyles", key + ".dotx")).FirstOrDefault(File.Exists);
        if (file == null) return CheckResult.Review("Chưa tìm thấy mẫu bộ kiểu " + a.Str("label", key) + " trong bản Word đang sử dụng.");
        using var archive = ZipFile.OpenRead(file);
        using var stream = archive.GetEntry("word/styles.xml").Open();
        var expected = XDocument.Load(stream);
        var live = XDocument.Parse(Com.Str((object)doc.WordOpenXML));
        var actual = live.Descendants(Package + "part").Single(p => (string)p.Attribute(Package + "name") == "/word/styles.xml").Descendants(W + "styles").Single();
        foreach (string id in new[] { "Heading1", "Heading2", "Title", "Subtitle", "Quote", "IntenseQuote" })
        {
            var reference = expected.Descendants(W + "style").Single(s => (string)s.Attribute(W + "styleId") == id);
            var target = actual.Elements(W + "style").SingleOrDefault(s => (string)s.Attribute(W + "styleId") == id);
            if (target == null || Signature(reference) != Signature(target)) return CheckResult.Fail("Bộ kiểu toàn tài liệu chưa khớp " + a.Str("label", key) + " (kiểu " + id + ").");
        }
        return CheckResult.Ok();
    }

    private static string Signature(XElement style) => string.Join("|", new[] { "pPr", "rPr" }.Select(name => Canonical(style.Element(W + name))));
    private static string Canonical(XElement node)
    {
        if (node == null) return "";
        var attributes = node.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.LocalName != "rsid")
            .Where(a => !(node.Attribute(W + "themeColor") != null && a.Name.LocalName is "val" or "color") && !(node.Attribute(W + "themeFill") != null && a.Name.LocalName == "fill"))
            .OrderBy(a => a.Name.ToString()).Select(a => a.Name.LocalName + "=" + a.Value);
        return node.Name.LocalName + "[" + string.Join(",", attributes) + "](" + string.Join("", node.Elements().Where(e => e.Name != W + "lang").OrderBy(e => e.Name.ToString()).Select(Canonical)) + ")";
    }
}
