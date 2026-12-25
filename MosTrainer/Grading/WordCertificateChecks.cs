using System.Xml.Linq;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class WordCertificateChecks
{
    public static void Register(IDictionary<string, Grader.CheckFn> checks)
    {
        checks["word.logo_link_rule"] = LogoLink;
        checks["word.clear_format_rule"] = ClearFormat;
    }
    private static CheckResult LogoLink(dynamic doc, CheckArgs a)
    {
        var shapes = MosRequirementChecks.Targets((object)doc, a.Get("target").Value).ToList();
        if (shapes.Count != 1) return CheckResult.Fail("Không tìm thấy đúng logo góc trên bên phải.");
        dynamic shape = shapes[0];
        try
        {
            string address = Com.Str(shape.Hyperlink.Address);
            if (address.Equals(a.Str("address"), StringComparison.OrdinalIgnoreCase)) return CheckResult.Ok();
        }
        catch (Exception ex) when (!Com.IsBusy(ex)) { }
        // Inline pictures expose their hyperlink through the picture's Range.
        try { foreach (dynamic link in shape.Range.Hyperlinks) if (Com.Str(link.Address).Equals(a.Str("address"), StringComparison.OrdinalIgnoreCase)) return CheckResult.Ok(); }
        catch (Exception ex) when (!Com.IsBusy(ex)) { }
        return CheckResult.Fail("Chọn logo → Ctrl+K → nhập đúng URL Facebook trong đề.");
    }
    private static CheckResult ClearFormat(dynamic doc, CheckArgs a)
    {
        var xml = XDocument.Parse(Com.Str((object)doc.WordOpenXML));
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
        var parts = xml.Root.Elements(pkg + "part");
        var body = parts.Single(e => (string)e.Attribute(pkg + "name") == "/word/document.xml").Descendants(w + "body").Single();
        string text = a.Str("text");
        bool wholeParagraph = a.Bool("whole_paragraph") == true;
        var candidates = wholeParagraph ? body.Elements(w + "p") : body.Descendants(w + "p");
        var paragraphs = candidates.Where(p =>
        {
            string content = string.Concat(p.Descendants(w + "t").Select(t => t.Value)).Trim();
            return wholeParagraph ? content.StartsWith(text, StringComparison.Ordinal) : content == text;
        }).ToList();
        if (paragraphs.Count != 1) return CheckResult.Fail($"Không tìm thấy duy nhất đoạn chứa “{text}” trong thân tài liệu.");

        var allowed = wholeParagraph ? new[] { "lang", "noProof", "rPrChange" } : new[] { "lang", "noProof" };
        var paragraph = paragraphs[0];
        if (wholeParagraph && paragraph.Element(w + "pPr") is XElement properties)
        {
            var styles = parts.SingleOrDefault(e => (string)e.Attribute(pkg + "name") == "/word/styles.xml");
            string defaultStyle = (string)styles?.Descendants(w + "style").FirstOrDefault(s =>
                (string)s.Attribute(w + "type") == "paragraph" && (string)s.Attribute(w + "default") is "1" or "true")?.Attribute(w + "styleId") ?? "Normal";
            string style = (string)properties.Element(w + "pStyle")?.Attribute(w + "val") ?? defaultStyle;
            if (style != defaultStyle ||
                properties.Elements().Any(e => e.Name.LocalName is not ("pStyle" or "rPr" or "pPrChange")) ||
                properties.Element(w + "rPr")?.Elements().Any(e => !allowed.Contains(e.Name.LocalName)) == true)
                return CheckResult.Fail("Đoạn vẫn còn định dạng đoạn. Chọn cả đoạn kèm dấu ¶ → Home → Clear All Formatting.");
        }

        foreach (var run in paragraph.Descendants(w + "r").Where(run => run.Element(w + "t") != null))
            if (run.Element(w + "rPr")?.Elements().Any(e => !allowed.Contains(e.Name.LocalName)) == true)
                return CheckResult.Fail($"“{text}” vẫn còn định dạng ký tự riêng. Chọn vùng văn bản theo đề → Home → Clear All Formatting.");
        return CheckResult.Ok();
    }
}
