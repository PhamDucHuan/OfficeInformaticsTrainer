using System.Text.RegularExpressions;
using System.Xml.Linq;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class WordTocPresetChecks
{
    internal static CheckResult Check(object document, string preset, string afterTitle)
    {
        string heading = preset switch { "Automatic Table 1" => "Contents", "Automatic Table 2" => "Table of Contents", _ => null };
        if (heading == null) return CheckResult.Review("Chưa có phép đối chiếu mẫu mục lục " + preset + ".");
        dynamic doc = document;
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var body = XDocument.Parse(Com.Str((object)doc.WordOpenXML)).Descendants(w + "body").Single();
        var controls = body.Descendants(w + "sdt").Where(e =>
            e.Element(w + "sdtPr")?.Element(w + "docPartObj")?.Element(w + "docPartGallery") != null &&
            e.Descendants(w + "instrText").Any(code => Regex.IsMatch(code.Value, @"\bTOC\b", RegexOptions.IgnoreCase))).ToList();
        if (controls.Count != 1) return CheckResult.Fail("Mục lục chưa có cấu trúc mẫu " + preset + "; chỉ chèn trường TOC hoặc gõ chữ chưa đủ.");
        var control = controls[0];
        var paragraphs = control.Element(w + "sdtContent")?.Descendants(w + "p").ToList() ?? new();
        var title = paragraphs.FirstOrDefault(p => Text(p, w).Length > 0);
        if (title == null || !Text(title, w).Equals(heading, StringComparison.OrdinalIgnoreCase) ||
            (string)title.Element(w + "pPr")?.Element(w + "pStyle")?.Attribute(w + "val") != "TOCHeading")
            return CheckResult.Fail("Chưa đúng mẫu " + preset + ": tiêu đề mục lục phải là \"" + heading + "\" và dùng kiểu tiêu đề mục lục.");
        dynamic toc = doc.TablesOfContents[1];
        if (!Com.True(toc.IncludePageNumbers) || !Com.True(toc.RightAlignPageNumbers) || !Com.True(toc.UseHyperlinks))
            return CheckResult.Fail("Mục lục chưa giữ số trang căn phải và liên kết của mẫu " + preset + ".");
        if (!string.IsNullOrWhiteSpace(afterTitle))
        {
            var nodes = body.Elements().ToList();
            var titleNodes = nodes.Where(e => e.Name == w + "p" && Text(e, w).Equals(afterTitle, StringComparison.OrdinalIgnoreCase)).ToList();
            if (titleNodes.Count != 1) return CheckResult.Fail("Không xác định được tiêu đề tài liệu \"" + afterTitle + "\".");
            var container = control.AncestorsAndSelf().FirstOrDefault(e => e.Parent == body);
            int start = nodes.IndexOf(titleNodes[0]), end = nodes.IndexOf(container);
            if (end <= start || nodes.Skip(start + 1).Take(end - start - 1).Any(e =>
                e.Name != w + "p" || Text(e, w).Length > 0 || e.Descendants(w + "drawing").Any() || e.Descendants(w + "pict").Any()))
                return CheckResult.Fail("Mục lục phải nằm ngay sau tiêu đề \"" + afterTitle + "\", trước phần nội dung.");
        }
        return CheckResult.Ok();
    }
    private static string Text(XElement node, XNamespace w) => string.Concat(node.Descendants(w + "t").Select(t => t.Value)).Trim();
}
