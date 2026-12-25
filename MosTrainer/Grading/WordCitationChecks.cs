using System.Text.RegularExpressions;
using System.Xml.Linq;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class WordCitationChecks
{
    internal static CheckResult Check(dynamic doc, CheckArgs a)
    {
        dynamic paragraph;
        int? anchorEnd = null;
        if (a.Str("anchor") is string anchor)
        {
            dynamic found = WordRequirementChecks.Find((object)doc, anchor);
            if (found == null) return CheckResult.Fail("Không tìm thấy điểm chèn Citation: " + anchor + ".");
            anchorEnd = Com.Int(found.End);
            paragraph = found.Paragraphs[1].Range;
        }
        else
        {
            dynamic heading = WordRequirementChecks.Heading((object)doc, a.Str("after"));
            if (heading == null) return CheckResult.Fail("Không tìm thấy phần cần chèn Citation.");
            int after = Com.Int(heading.Paragraphs[1].Range.End);
            var paragraphs = MosRequirementChecks.Items((object)doc.Range(after, doc.Content.End).Paragraphs)
                .Where(p => !Com.True(((dynamic)p).Range.Information[12]) && !string.IsNullOrWhiteSpace(Com.Str(((dynamic)p).Range.Text))).ToList();
            int index = (a.Int("paragraph") ?? 1) - 1;
            if (index < 0 || index >= paragraphs.Count) return CheckResult.Fail("Không tìm thấy đoạn văn cần chèn Citation.");
            paragraph = ((dynamic)paragraphs[index]).Range;
        }
        string tag = a.Str("tag");
        bool matchingField = false;
        foreach (dynamic field in doc.Fields)
        {
            var match = Regex.Match(Com.Str(field.Code.Text), "^\\s*CITATION\\s+(?:\"(?<tag>[^\"]+)\"|(?<tag>[^\\s\\\\]+))(?=\\s|$)", RegexOptions.IgnoreCase);
            if (!match.Success || !match.Groups["tag"].Value.Equals(tag, StringComparison.OrdinalIgnoreCase)) continue;
            matchingField = true;
            int start = Com.Int(field.Code.Start), end = Com.Int(field.Result.End) + 1;
            if (start < Com.Int(paragraph.Start) || end > Com.Int(paragraph.End)) continue;
            if (anchorEnd is int at && (start - 1 < at || !string.IsNullOrWhiteSpace(Com.Str(doc.Range(at, start - 1).Text)))) continue;
            string tail = Com.Str(doc.Range(end, paragraph.End).Text).Trim('\r', '\a', ' ', '\t', '\n');
            if (tail.Length != 0) continue;
            if (a.Bool("placeholder") == true)
            {
                // A placeholder may have only a tag and bookkeeping fields, or
                // no source yet. An authored source with the same tag is different.
                foreach (dynamic source in doc.Bibliography.Sources)
                {
                    if (!Com.Str(source.Tag).Equals(tag, StringComparison.OrdinalIgnoreCase)) continue;
                    var xml = XDocument.Parse(Com.Str((object)source.XML));
                    var metadata = new HashSet<string> { "Tag", "Guid", "LCID", "SourceType", "RefOrder" };
                    if (xml.Root.Elements().Any(e => !metadata.Contains(e.Name.LocalName) && !string.IsNullOrWhiteSpace(e.Value)))
                        return CheckResult.Fail($"Citation {tag} đang là nguồn đã nhập thông tin. Hãy dùng Add New Placeholder tên {tag}.");
                }
            }
            return CheckResult.Ok();
        }
        return CheckResult.Fail(matchingField ? (anchorEnd != null ? $"Citation {tag} phải nằm ngay sau {a.Str("anchor")} và ở cuối đoạn." : $"Citation {tag} chưa ở cuối đoạn văn thứ {a.Int("paragraph") ?? 1} của {a.Str("after")}.") : $"Chưa có Placeholder Citation tên {tag}.");
    }
}
