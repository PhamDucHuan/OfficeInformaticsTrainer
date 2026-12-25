using System.Text.RegularExpressions;
using System.Xml.Linq;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class WordRevisionChecks
{
    internal static CheckResult Check(dynamic doc, CheckArgs args)
    {
        var pending = MosRequirementChecks.Items((object)doc.Revisions)
            .Select(revision => Com.Int((object)((dynamic)revision).Type)).ToList();
        if (pending.Count > 0)
        {
            int textChanges = pending.Count(type => type is 1 or 2); // wdRevisionInsert, wdRevisionDelete
            int otherChanges = pending.Count - textChanges;
            return CheckResult.Fail($"Còn {textChanges} thay đổi chèn/xóa và {otherChanges} thay đổi khác đang chờ xử lý. Mở Review → All Markup → Reviewing Pane.");
        }

        var xml = XDocument.Parse(Com.Str((object)doc.WordOpenXML));
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var body = xml.Descendants(w + "body").Single();
        var paragraphs = body.Descendants(w + "p").Select(p => Normalize(string.Concat(p.Descendants(w + "t")
            .Where(t => t.Ancestors(w + "p").First() == p).Select(t => t.Value)))).ToList();

        foreach (string expected in args.List("accepted"))
            if (!paragraphs.Any(p => p.Contains(Normalize(expected), StringComparison.OrdinalIgnoreCase)))
                return CheckResult.Fail($"Thiếu nội dung phải giữ sau khi chấp nhận thay đổi: “{expected}”.");

        foreach (string removed in args.List("removed"))
            if (paragraphs.Any(p => p.Contains(Normalize(removed), StringComparison.OrdinalIgnoreCase)))
                return CheckResult.Fail($"Nội dung cần xóa vẫn còn: “{removed}”.");

        return CheckResult.Ok();
    }

    private static string Normalize(string value) => Regex.Replace(value, @"[\s\p{Pd}]+", " ").Trim();
}
