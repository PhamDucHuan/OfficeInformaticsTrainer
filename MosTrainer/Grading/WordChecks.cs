using System.Runtime.InteropServices;
using MosTrainer.Office;

namespace MosTrainer.Grading;

/// <summary>Các tiêu chí chấm cho Word. doc = Word.Document.</summary>
internal static class WordChecks
{
    private const double PointsPerCm = 28.3465;

    // WdBuiltinStyle: so theo style dựng sẵn nên đúng cả với Office tiếng Việt ("Đầu đề 1" = Heading 1)
    private static readonly Dictionary<string, int> BuiltinStyles = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Normal"] = -1,
        ["Heading1"] = -2,
        ["Heading2"] = -3,
        ["Heading3"] = -4,
        ["Title"] = -63,
        ["Subtitle"] = -75,
        ["ListParagraph"] = -180,
        ["Quote"] = -181,
        ["IntenseQuote"] = -182
    };

    private static readonly Dictionary<string, int> Alignments = new(StringComparer.OrdinalIgnoreCase)
    {
        ["left"] = 0,
        ["center"] = 1,
        ["right"] = 2,
        ["justify"] = 3
    };

    // WdStoryType
    private static readonly int[] HeaderStories = { 6, 7, 10 };
    private static readonly int[] FooterStories = { 8, 9, 11 };
    private const int FieldPage = 33;
    private const int WdUndefined = 9999999;

    public static void Register(IDictionary<string, Grader.CheckFn> d)
    {
        d["word.paragraph_style"] = ParagraphStyle;
        d["word.text_format"] = TextFormat;
        d["word.paragraph_alignment"] = ParagraphAlignment;
        d["word.margins"] = Margins;
        d["word.orientation"] = Orientation;
        d["word.page_number"] = PageNumber;
        d["word.header_footer_text"] = HeaderFooterText;
        d["word.table"] = Table;
        d["word.toc"] = Toc;
        d["word.columns"] = Columns;
        d["word.doc_property"] = DocProperty;
        d["word.text_exists"] = TextExists;
        d["word.text_not_exists"] = TextNotExists;
        d["word.hyperlink"] = Hyperlink;
    }

    // { "text": "Giới thiệu", "style": "Heading1" }
    private static CheckResult ParagraphStyle(dynamic doc, CheckArgs a)
    {
        string text = a.Str("text");
        string style = a.Str("style");
        dynamic p = FindParagraph(doc, text);
        if (p == null) return CheckResult.Fail($"Không tìm thấy đoạn \"{text}\".");

        string expected = BuiltinStyles.TryGetValue(style, out int id)
            ? Com.Str(Com.Item(doc.Styles, id).NameLocal)
            : style;
        string actual = StyleName(p.Style);
        return actual.Equals(expected, StringComparison.OrdinalIgnoreCase)
            ? CheckResult.Ok()
            : CheckResult.Fail($"Đoạn \"{text}\" đang dùng style \"{actual}\", yêu cầu \"{expected}\".");
    }

    // { "text": "...", "bold": true, "italic": true, "underline": true, "size": 14, "font": "Arial" }
    private static CheckResult TextFormat(dynamic doc, CheckArgs a)
    {
        string text = a.Str("text");
        dynamic r = FindText(doc, text);
        if (r == null) return CheckResult.Fail($"Không tìm thấy cụm từ \"{text}\".");

        dynamic font = r.Font;
        var errors = new List<string>();
        if (a.Bool("bold") is bool bold)
        {
            if (!UniformToggle(font.Bold, bold)) errors.Add(bold ? "chưa in đậm toàn bộ" : "chưa bỏ in đậm toàn bộ");
        }
        if (a.Bool("italic") is bool italic)
        {
            if (!UniformToggle(font.Italic, italic)) errors.Add(italic ? "chưa in nghiêng toàn bộ" : "chưa bỏ in nghiêng toàn bộ");
        }
        if (a.Bool("underline") is bool underline)
        {
            object value = font.Underline;
            bool uniform = value is not (null or DBNull) && Com.Int(value) != WdUndefined;
            if (!uniform || (Com.Int(value) != 0) != underline)
                errors.Add(underline ? "chưa gạch chân toàn bộ" : "chưa bỏ gạch chân toàn bộ");
        }
        if (a.Dbl("size") is double size)
        {
            double actual = Com.Dbl(font.Size);
            if (Math.Abs(actual - size) > 0.1) errors.Add($"cỡ chữ đang là {actual}, yêu cầu {size}");
        }
        if (a.Str("font") is string name)
        {
            string actual = Com.Str(font.Name);
            if (!actual.Equals(name, StringComparison.OrdinalIgnoreCase)) errors.Add($"phông đang là {actual}, yêu cầu {name}");
        }

        return errors.Count == 0
            ? CheckResult.Ok()
            : CheckResult.Fail($"\"{text}\": {string.Join(", ", errors)}.");
    }

    // { "text": "...", "alignment": "center" }
    private static CheckResult ParagraphAlignment(dynamic doc, CheckArgs a)
    {
        string text = a.Str("text");
        string want = a.Str("alignment", "center");
        dynamic p = FindParagraph(doc, text);
        if (p == null) return CheckResult.Fail($"Không tìm thấy đoạn \"{text}\".");

        int actual = Com.Int(p.Alignment);
        string actualName = Alignments.FirstOrDefault(x => x.Value == actual).Key ?? actual.ToString();
        return Alignments.TryGetValue(want, out int w) && w == actual
            ? CheckResult.Ok()
            : CheckResult.Fail($"Đoạn \"{text}\" đang căn {actualName}, yêu cầu {want}.");
    }

    // { "top": 2, "bottom": 2, "left": 3, "right": 2, "tolerance": 0.05, "section": 1 }
    // Đơn vị cm. Bỏ section = kiểm tra toàn bộ tài liệu.
    private static CheckResult Margins(dynamic doc, CheckArgs a)
    {
        double tolerance = a.Dbl("tolerance") ?? 0.05;
        var names = new Dictionary<string, string> { ["top"] = "trên", ["bottom"] = "dưới", ["left"] = "trái", ["right"] = "phải" };
        var errors = new List<string>();

        foreach (dynamic section in SelectedSections((object)doc, a))
        {
            dynamic ps = section.PageSetup;
            foreach (var (key, label) in names)
            {
                if (a.Dbl(key) is not double want) continue;
                double points = key switch
                {
                    "top" => Com.Dbl(ps.TopMargin),
                    "bottom" => Com.Dbl(ps.BottomMargin),
                    "left" => Com.Dbl(ps.LeftMargin),
                    _ => Com.Dbl(ps.RightMargin)
                };
                double cm = points / PointsPerCm;
                if (Math.Abs(cm - want) > tolerance)
                    errors.Add($"section {Com.Int(section.Index)}: lề {label} đang là {cm:0.##} cm, yêu cầu {want} cm");
            }
        }

        return errors.Count == 0 ? CheckResult.Ok() : CheckResult.Fail(string.Join("; ", errors) + ".");
    }

    // { "value": "landscape" | "portrait", "section": 1 } — bỏ section = toàn tài liệu
    private static CheckResult Orientation(dynamic doc, CheckArgs a)
    {
        string want = a.Str("value", "landscape").Trim().ToLowerInvariant();
        if (want is not ("landscape" or "portrait")) return CheckResult.Fail($"Hướng trang không hợp lệ trong tiêu chí: {want}.");
        foreach (dynamic section in SelectedSections((object)doc, a))
        {
            bool isLandscape = Com.Int(section.PageSetup.Orientation) == 1;
            if (isLandscape != (want == "landscape"))
                return CheckResult.Fail($"Section {Com.Int(section.Index)} đang có hướng trang {(isLandscape ? "ngang" : "dọc")}.");
        }
        return CheckResult.Ok();
    }

    // { "part": "footer" | "header", "alignment": "center", "plain": true }
    // alignment và plain chỉ được kiểm tra khi đề khai báo.
    private static CheckResult PageNumber(dynamic doc, CheckArgs a)
    {
        string part = a.Str("part")?.Trim().ToLowerInvariant();
        if (part is not (null or "" or "header" or "footer")) return CheckResult.Fail($"Vị trí số trang không hợp lệ trong tiêu chí: {part}.");
        string alignment = a.Str("alignment")?.Trim().ToLowerInvariant();
        int? wantAlignment = null;
        if (alignment != null)
        {
            if (!Alignments.TryGetValue(alignment, out int value))
                return CheckResult.Fail($"Căn lề số trang không hợp lệ trong tiêu chí: {alignment}.");
            wantAlignment = value;
        }
        var errors = new List<string>();
        foreach (dynamic range in HeaderFooterRanges((object)doc, part))
        {
            foreach (dynamic field in range.Fields)
            {
                if (Com.Int(field.Type) != FieldPage) continue;
                dynamic paragraph = Com.Item(field.Result.Paragraphs, 1).Range;
                if (wantAlignment is int expected && Com.Int(paragraph.ParagraphFormat.Alignment) != expected)
                {
                    string label = alignment switch { "left" => "trái", "center" => "giữa", "right" => "phải", _ => "đều" };
                    errors.Add($"Số trang chưa căn {label}.");
                    continue;
                }
                if (a.Bool("plain") == true &&
                    (Com.Int(paragraph.Fields.Count) != 1 ||
                     Clean(Com.Str(paragraph.Text)) != Clean(Com.Str(field.Result.Text)) ||
                     Com.Int(paragraph.InlineShapes.Count) > 0))
                {
                    errors.Add("Dòng số trang phải chỉ có số trang tự động, không kèm chữ, ký hiệu hoặc hình bổ sung.");
                    continue;
                }
                return CheckResult.Ok();
            }
        }
        if (errors.Count > 0) return CheckResult.Fail(string.Join(" ", errors.Distinct()));
        string where = part == "header" ? "đầu trang" : part == "footer" ? "chân trang" : "tài liệu";
        return CheckResult.Fail($"Chưa có số trang ở {where}.");
    }

    // { "part": "header" | "footer", "text": "..." }
    private static CheckResult HeaderFooterText(dynamic doc, CheckArgs a)
    {
        string part = a.Str("part", "header").Trim().ToLowerInvariant();
        if (part is not ("header" or "footer")) return CheckResult.Fail($"Vị trí header/footer không hợp lệ trong tiêu chí: {part}.");
        string text = a.Str("text");
        foreach (dynamic range in HeaderFooterRanges((object)doc, part))
        {
            string content = Clean(Com.Str(range.Text));
            if (content.Contains(text, StringComparison.OrdinalIgnoreCase)) return CheckResult.Ok();
        }
        return CheckResult.Fail($"Chưa có \"{text}\" ở {(part == "footer" ? "chân trang" : "đầu trang")}.");
    }

    // { "min_count": 1, "rows": 4, "cols": 3 }
    private static CheckResult Table(dynamic doc, CheckArgs a)
    {
        int count = Com.Int(doc.Tables.Count);
        int min = a.Int("min_count") ?? 1;
        if (count < min) return CheckResult.Fail($"Tài liệu có {count} bảng, yêu cầu ít nhất {min}.");

        int? rows = a.Int("rows"), cols = a.Int("cols");
        if (rows == null && cols == null) return CheckResult.Ok();

        var seen = new List<string>();
        foreach (dynamic t in doc.Tables)
        {
            int r = Com.Int(t.Rows.Count), c = Com.Int(t.Columns.Count);
            if ((rows == null || rows == r) && (cols == null || cols == c)) return CheckResult.Ok();
            seen.Add($"{r} dòng × {c} cột");
        }
        return CheckResult.Fail($"Không có bảng {rows} dòng × {cols} cột (đang có: {string.Join(", ", seen)}).");
    }

    private static CheckResult Toc(dynamic doc, CheckArgs a) =>
        Com.Int(doc.TablesOfContents.Count) >= 1 ? CheckResult.Ok() : CheckResult.Fail("Chưa chèn mục lục.");

    // { "count": 2 } — có ít nhất một section chia đúng số cột
    private static CheckResult Columns(dynamic doc, CheckArgs a)
    {
        int want = a.Int("count") ?? 2;
        foreach (dynamic s in doc.Sections)
        {
            if (Com.Int(s.PageSetup.TextColumns.Count) == want) return CheckResult.Ok();
        }
        return CheckResult.Fail($"Chưa có phần văn bản nào chia {want} cột.");
    }

    // { "name": "Title", "value": "..." }
    private static CheckResult DocProperty(dynamic doc, CheckArgs a)
    {
        string name = a.Str("name");
        string want = a.Str("value");
        object props = doc.BuiltInDocumentProperties;
        object prop = Com.Item(props, name);
        string actual;
        try { actual = Com.Str(((dynamic)prop).Value); }
        catch { actual = Com.Str(Com.Get(prop, "Value")); }

        return actual.Trim().Equals(want, StringComparison.OrdinalIgnoreCase)
            ? CheckResult.Ok()
            : CheckResult.Fail($"Thuộc tính {name} đang là \"{actual}\", yêu cầu \"{want}\".");
    }

    private static CheckResult TextExists(dynamic doc, CheckArgs a)
    {
        string text = a.Str("text");
        var contexts = a.List("contexts");
        if (contexts.Count > 0)
        {
            // Word separates table cells with a paragraph mark and an end-of-cell marker.
            string body = System.Text.RegularExpressions.Regex.Replace(Com.Str((object)doc.Content.Text), @"[\s\a]+", " ");
            foreach (string context in contexts)
                if (!body.Contains(context.Replace("{text}", text), StringComparison.OrdinalIgnoreCase))
                    return CheckResult.Fail($"Chưa thay \"{text}\" tại đầy đủ các vị trí ban đầu.");
            return CheckResult.Ok();
        }
        return FindText(doc, text) != null ? CheckResult.Ok() : CheckResult.Fail($"Chưa có nội dung \"{text}\".");
    }

    private static CheckResult TextNotExists(dynamic doc, CheckArgs a)
    {
        string text = a.Str("text");
        return FindText(doc, text) == null ? CheckResult.Ok() : CheckResult.Fail($"Vẫn còn nội dung \"{text}\".");
    }

    // { "text": "website", "address": "https://..." }
    private static CheckResult Hyperlink(dynamic doc, CheckArgs a)
    {
        string text = a.Str("text");
        string address = a.Str("address");
        foreach (dynamic h in doc.Hyperlinks)
        {
            string addr = Com.Str(h.Address);
            string display = Com.Str(h.TextToDisplay);
            bool textOk = text == null || display.Contains(text, StringComparison.OrdinalIgnoreCase);
            bool addrOk = address == null || addr.TrimEnd('/').Equals(address.TrimEnd('/'), StringComparison.OrdinalIgnoreCase);
            if (textOk && addrOk) return CheckResult.Ok();
        }
        return CheckResult.Fail($"Chưa có liên kết{(text != null ? $" trên chữ \"{text}\"" : "")} tới {address}.");
    }

    // ---------- helpers ----------

    private static string Clean(string s) =>
        (s ?? "").Replace('\r', ' ').Replace('\a', ' ').Replace('\v', ' ').Replace('\f', ' ').Trim();

    private static string StyleName(object style) =>
        style is string s ? s : Com.Str(((dynamic)style).NameLocal);

    /// <summary>Ưu tiên đoạn trùng khớp hoàn toàn, nếu không có thì lấy đoạn đầu tiên chứa chuỗi.</summary>
    private static dynamic FindParagraph(dynamic doc, string text)
    {
        dynamic partial = null;
        foreach (dynamic p in doc.Paragraphs)
        {
            string t = Clean(Com.Str(p.Range.Text));
            if (t.Equals(text, StringComparison.OrdinalIgnoreCase)) return p;
            if (partial == null && t.Contains(text, StringComparison.OrdinalIgnoreCase)) partial = p;
        }
        return partial;
    }

    /// <summary>Tìm chuỗi trong thân tài liệu; trả về Range của lần xuất hiện đầu tiên hoặc null.</summary>
    private static dynamic FindText(dynamic doc, string text)
    {
        dynamic r = doc.Content;
        dynamic f = r.Find;
        f.ClearFormatting();
        f.Text = text;
        f.Forward = true;
        f.Wrap = 0; // wdFindStop
        f.Format = false;
        f.MatchCase = false;
        f.MatchWholeWord = false;
        f.MatchWildcards = false;
        bool found = Com.True(f.Execute());
        return found ? r : null;
    }

    private static bool UniformToggle(object value, bool expected)
    {
        if (value is null or DBNull) return false;
        if (value is bool b) return b == expected;
        int number = Com.Int(value);
        return expected ? number is -1 or 1 : number == 0;
    }

    private static List<object> SelectedSections(object document, CheckArgs a)
    {
        dynamic doc = document;
        int count = Com.Int(doc.Sections.Count);
        if (a.Int("section") is int index)
        {
            if (index < 1 || index > count) throw new ArgumentException($"Section {index} không tồn tại (tài liệu có {count} section).");
            return new() { (object)Com.Item(doc.Sections, index) };
        }
        var sections = new List<object>();
        for (int i = 1; i <= count; i++) sections.Add((object)Com.Item(doc.Sections, i));
        return sections;
    }

    /// <summary>Chỉ lấy header/footer thật và các textbox neo trong đúng range đó.</summary>
    private static List<object> HeaderFooterRanges(object document, string part)
    {
        dynamic doc = document;
        var ranges = new List<object>();
        foreach (dynamic section in doc.Sections)
        {
            foreach (string kind in new[] { "header", "footer" })
            {
                if (!string.IsNullOrEmpty(part) && part != kind) continue;
                dynamic items = kind == "header" ? section.Headers : section.Footers;
                foreach (dynamic item in items)
                {
                    if (!Com.True(item.Exists)) continue;
                    dynamic range = item.Range;
                    int story = Com.Int(range.StoryType);
                    if (!(kind == "header" ? HeaderStories.Contains(story) : FooterStories.Contains(story))) continue;
                    ranges.Add((object)range);
                    object shapes;
                    try { shapes = range.ShapeRange; }
                    catch (COMException ex) when (!Com.IsBusy(ex)) { continue; } // range không có shape
                    AddShapeTextRanges(ranges, shapes);
                }
            }
        }
        return ranges;
    }

    private static void AddShapeTextRanges(List<object> ranges, object shapeCollection)
    {
        dynamic shapes = shapeCollection;
        for (int i = 1; i <= Com.Int(shapes.Count); i++)
        {
            dynamic shape = Com.Item(shapes, i);
            if (Com.Int(shape.Type) == 6) // msoGroup
            {
                AddShapeTextRanges(ranges, (object)shape.GroupItems);
                continue;
            }
            try
            {
                if (Com.True(shape.TextFrame.HasText)) ranges.Add((object)shape.TextFrame.TextRange);
            }
            catch (COMException ex) when (!Com.IsBusy(ex)) { } // ảnh/OLE không có TextFrame
        }
    }
}
