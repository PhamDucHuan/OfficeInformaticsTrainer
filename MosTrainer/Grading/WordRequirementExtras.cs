using System.Text.Json;
using System.Xml.Linq;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class WordRequirementExtras
{
    public static void Register(IDictionary<string, Grader.CheckFn> checks)
    {
        checks["word.artistic_rule"] = Artistic;
        checks["word.header_rule"] = Header;
        checks["word.title_text_effect"] = WordTitleTextEffectChecks.Check;
        checks["word.page_orientation_rule"] = PageOrientation;
        checks["word.smartart_rule"] = SmartArt;
        checks["word.model_rule"] = WordModelChecks.Check;
        checks["word.columns_rule"] = Columns;
        checks["word.border_rule"] = Border;
        checks["word.toc_rule"] = Toc;
        checks["word.convert_table_rule"] = ConvertedTable;
        checks["word.symbol_rule"] = Symbol;
        checks["word.shape_placement_rule"] = WordShapePlacementChecks.Check;
    }

    private static CheckResult Symbol(dynamic doc, CheckArgs a)
    {
        dynamic anchor = WordRequirementChecks.Find((object)doc, a.Str("before"));
        if (anchor == null) return CheckResult.Fail("Không tìm thấy điểm chèn ký hiệu.");
        int end = Com.Int(anchor.Start);
        while (end > 0 && string.IsNullOrWhiteSpace(Com.Str(doc.Range(end - 1, end).Text))) end--;
        if (end <= 0) return CheckResult.Fail("Chưa chèn ký hiệu trước văn bản yêu cầu.");
        dynamic symbol = doc.Range(end - 1, end);
        string text = Com.Str(symbol.Text);
        int code = a.Int("character") ?? 0;
        bool plain = text.Length == 1 && (text[0] == code || text[0] == code + 0xF000) && Com.Str(symbol.Font.Name).Equals(a.Str("font"), StringComparison.OrdinalIgnoreCase);
        var xml = XDocument.Parse(Com.Str((object)symbol.WordOpenXML));
        bool encoded = xml.Descendants().Any(e => e.Name.LocalName == "sym" && e.Attributes().Any(v => v.Name.LocalName == "font" && v.Value.Equals(a.Str("font"), StringComparison.OrdinalIgnoreCase)) && e.Attributes().Any(v => v.Name.LocalName == "char" && int.TryParse(v.Value, System.Globalization.NumberStyles.HexNumber, null, out int value) && (value == code || value == code + 0xF000)));
        return plain || encoded ? CheckResult.Ok() : CheckResult.Fail("Ký hiệu chưa đúng font, mã ký tự hoặc điểm chèn.");
    }

    private static CheckResult Artistic(dynamic doc, CheckArgs a)
    {
        var targets = MosRequirementChecks.Targets((object)doc, a.Get("target").Value).ToList();
        if (targets.Count != 1) return targets.Count == 0 ? CheckResult.Fail("Chưa có đúng hình ảnh cần áp dụng Artistic Effect.") : CheckResult.Review("Có nhiều hình ảnh phù hợp; cần xác định đúng ảnh đích.");
        dynamic shape = targets[0];
        string name = WordRequirementChecks.SafeText(targets[0], "Name");
        if (name.Length == 0) name = WordRequirementChecks.DrawingName((object)doc, targets[0], true);
        var root = XDocument.Parse(Com.Str((object)doc.WordOpenXML));
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var body = root.Descendants(w + "body").Single();
        var drawings = body.Descendants(w + "drawing").ToList();
        if (name.Length > 0) drawings = drawings.Where(e => e.Descendants().Any(d => d.Name.LocalName == "docPr" && (string)d.Attribute("name") == name)).ToList();
        else
        {
            var inline = drawings.Where(e => e.Descendants().Any(n => n.Name.LocalName == "inline")).ToList();
            int start = Com.Int(shape.Range.Start), index = -1, current = 0;
            foreach (dynamic item in doc.InlineShapes) { if (Com.Int(item.Range.Start) == start) index = current; current++; }
            if (index < 0 || current != inline.Count) return CheckResult.Review("Không đối chiếu được ảnh nội tuyến với cấu trúc mẫu một cách duy nhất.");
            drawings = new() { inline[index] };
        }
        if (drawings.Count != 1) return CheckResult.Review("Không nhận diện duy nhất ảnh trong cấu trúc tài liệu.");
        return drawings[0].Descendants().Any(e => e.Name.LocalName == a.Str("effect")) ? CheckResult.Ok() : CheckResult.Fail("Artistic Effect của ảnh chưa đúng yêu cầu.");
    }

    private static CheckResult Header(dynamic doc, CheckArgs a)
    {
        foreach (dynamic section in doc.Sections)
        {
            if (a.Bool("absent") == true)
            {
                foreach (dynamic collection in new object[] { section.Headers, section.Footers })
                    foreach (dynamic item in collection)
                        if (!string.IsNullOrWhiteSpace(Com.Str(item.Range.Text)) || Com.Int(item.Shapes.Count) > 0 || Com.Int(item.Range.InlineShapes.Count) > 0) return CheckResult.Fail("Header, Footer hoặc Watermark vẫn còn.");
                continue;
            }
            dynamic headers = a.Str("part") == "footer" ? section.Footers : section.Headers;
            if (a.Bool("exclude_first") == true)
            {
                bool startsOnFirstPage = WordRequirementChecks.PageAtStart((object)section.Range) == 1;
                bool different = Com.True(section.PageSetup.DifferentFirstPageHeaderFooter);
                if (startsOnFirstPage && !different) return CheckResult.Fail("Chưa bật Different First Page cho trang đầu tài liệu.");
                if (different)
                {
                    dynamic first = headers[2];
                    bool hasContent = !string.IsNullOrWhiteSpace(Com.Str(first.Range.Text)) || Com.Int(first.Shapes.Count) > 0 || Com.Int(first.Range.InlineShapes.Count) > 0;
                    if (startsOnFirstPage && hasContent) return CheckResult.Fail("Trang đầu vẫn còn đầu/chân trang.");
                    if (!startsOnFirstPage && !hasContent) return CheckResult.Fail("Đầu/chân trang đang bị ẩn ở trang đầu của một section phía sau.");
                    if (!startsOnFirstPage && a.Str("preset") is string firstPreset)
                    {
                        var result = HeaderPreset((object)first, firstPreset);
                        if (!result.Passed) return result;
                    }
                }
            }
            dynamic primary = headers[1];
            if (a.Str("text") is string text && !Com.Str(primary.Range.Text).Contains(text, StringComparison.OrdinalIgnoreCase)) return CheckResult.Fail("Nội dung đầu/chân trang chưa đúng.");
            if (a.Str("preset") != null && string.IsNullOrWhiteSpace(Com.Str(primary.Range.Text)) && Com.Int(primary.Shapes.Count) == 0) return CheckResult.Fail("Chưa có đầu/chân trang theo yêu cầu.");
            if (a.Str("preset") is string preset)
            {
                var result = HeaderPreset((object)primary, preset);
                if (!result.Passed) return result;
            }
        }
        return CheckResult.Ok();
    }

    private static CheckResult HeaderPreset(object header, string preset)
    {
        if (!preset.Equals("Integral", StringComparison.OrdinalIgnoreCase)) return CheckResult.Review("Chưa có phép đối chiếu chính xác mẫu đầu trang " + preset + ".");
        dynamic value = header;
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var xml = XDocument.Parse(Com.Str((object)value.Range.WordOpenXML));
        var body = xml.Descendants(w + "body").Single();
        foreach (var table in body.Descendants(w + "tbl"))
        {
            var rows = table.Elements(w + "tr").ToList();
            if (rows.Count != 1) continue;
            var cells = rows[0].Elements(w + "tc").ToList();
            if (cells.Count != 2) continue;
            var props = table.Element(w + "tblPr");
            bool shaded = (string)props?.Element(w + "shd")?.Attribute(w + "themeFill") == "accent2"
                && cells.All(c => (string)c.Element(w + "tcPr")?.Element(w + "shd")?.Attribute(w + "themeFill") == "accent2");
            bool right = (string)props?.Element(w + "jc")?.Attribute(w + "val") == "right"
                && cells[1].Descendants(w + "jc").Any(e => (string)e.Attribute(w + "val") == "right");
            bool centered = cells.All(c => (string)c.Element(w + "tcPr")?.Element(w + "vAlign")?.Attribute(w + "val") == "center");
            bool whiteCaps = cells.All(c => c.Descendants(w + "rPr").Any(r => r.Element(w + "caps") != null && (string)r.Element(w + "color")?.Attribute(w + "themeColor") == "background1"));
            if (shaded && right && centered && whiteCaps) return CheckResult.Ok();
        }
        return CheckResult.Fail("Đầu trang chưa đúng thiết kế Integral (bảng hai ô, nền Accent 2, chữ trắng viết hoa và tiêu đề căn phải).");
    }

    private static CheckResult PageOrientation(dynamic doc, CheckArgs a)
    {
        int page = a.Int("page") ?? 1, total = Com.Int(doc.ComputeStatistics(2));
        if (total < page) return CheckResult.Fail("Tài liệu chưa có đủ trang theo yêu cầu.");
        for (int i = 1; i <= total; i++)
        {
            dynamic range = doc.GoTo(1, 1, i);
            int want = i == page ? a.Int("orientation") ?? 1 : a.Int("other_orientation") ?? 0;
            if (Com.Int(range.Sections[1].PageSetup.Orientation) != want) return CheckResult.Fail("Hướng của trang " + i + " chưa đúng; chỉ trang được yêu cầu mới được đổi hướng.");
        }
        return CheckResult.Ok();
    }

    private static CheckResult SmartArt(dynamic doc, CheckArgs a)
    {
        var shapes = MosRequirementChecks.Targets((object)doc, a.Get("target").Value).ToList();
        if (shapes.Count != 1) return shapes.Count == 0 ? CheckResult.Fail("Chưa có đúng SmartArt cần kiểm tra.") : CheckResult.Review("Cần xác định đúng SmartArt.");
        dynamic smart = ((dynamic)shapes[0]).SmartArt;
        var nodes = MosRequirementChecks.Items((object)smart.AllNodes).ToList();
        if (a.Str("layout") is string layout && !Com.Str(smart.Layout.Name).Replace(" ", "").Equals(layout.Replace(" ", ""), StringComparison.OrdinalIgnoreCase)) return CheckResult.Fail("Bố cục SmartArt chưa đúng.");
        if (a.Int("count") is int count && nodes.Count != count) return CheckResult.Fail("Số nút SmartArt chưa đúng.");
        foreach (string text in a.List("text"))
            if (!nodes.Any(n => Com.Str(((dynamic)n).TextFrame2.TextRange.Text).Trim().Equals(text, StringComparison.OrdinalIgnoreCase))) return CheckResult.Fail("SmartArt thiếu nội dung " + text + ".");
        var readingOrder = a.List("reading_order");
        if (readingOrder.Count > 0)
        {
            // Text Pane order alone does not reflect Right to Left. Read the
            // rendered nodes in rows, from left to right, after Word lays out.
            var positions = nodes.Select(n =>
            {
                dynamic node = n;
                dynamic shape = node.Shapes[1];
                return (Text: Com.Str((object)node.TextFrame2.TextRange.Text).Trim(), Left: Com.Dbl((object)shape.Left), Top: Com.Dbl((object)shape.Top));
            }).OrderBy(n => n.Top).ToList();
            var actual = new List<string>();
            while (positions.Count > 0)
            {
                double top = positions[0].Top;
                var row = positions.Where(n => Math.Abs(n.Top - top) <= 2).OrderBy(n => n.Left).ToList();
                actual.AddRange(row.Select(n => n.Text));
                positions.RemoveAll(n => Math.Abs(n.Top - top) <= 2);
            }
            if (!actual.SequenceEqual(readingOrder, StringComparer.OrdinalIgnoreCase))
                return CheckResult.Fail("Thứ tự hiển thị SmartArt từ trái sang phải chưa đúng: " + string.Join(" → ", readingOrder) + ".");
        }
        if (a.Int("bevel") is int bevel)
            foreach (dynamic node in nodes)
                foreach (dynamic shape in node.Shapes)
                    if (Com.Int(shape.ThreeD.BevelTopType) != bevel) return CheckResult.Fail("Hiệu ứng Bevel của SmartArt chưa đúng.");
        return CheckResult.Ok();
    }

    private static CheckResult Columns(dynamic doc, CheckArgs a)
    {
        // Column count and paragraph count are different concepts. A nested
        // scope avoids interpreting "two columns" as "two paragraphs".
        dynamic scope = WordRequirementChecks.Scope((object)doc, a.Get("scope") is JsonElement config ? new CheckArgs(config) : a);
        if (scope == null) return CheckResult.Fail("Không tìm thấy phạm vi chia cột.");
        int start = Com.Int(scope.Start), end = Com.Int(scope.End);
        var expected = a.List("paragraph_starts");
        if (expected.Count > 0)
        {
            var paragraphs = MosRequirementChecks.Items((object)scope.Paragraphs)
                .Select(p => Com.Str(((dynamic)p).Range.Text).Trim()).Where(t => t.Length > 0).ToList();
            if (paragraphs.Count != expected.Count || paragraphs.Where((p, i) => !p.StartsWith(expected[i], StringComparison.OrdinalIgnoreCase)).Any())
                return CheckResult.Fail("Cần giữ đủ bốn đoạn từ Welcome đến The website contains trước hình ảnh.");
        }
        // Exclude a trailing paragraph/section mark: it may belong to the next
        // section after Word's Apply to Selected text inserts its boundaries.
        while (end > start && string.IsNullOrWhiteSpace(Com.Str(doc.Range(end - 1, end).Text))) end--;
        int checkedSections = 0;
        foreach (dynamic section in doc.Sections)
        {
            int sectionStart = Com.Int(section.Range.Start), sectionEnd = Com.Int(section.Range.End);
            if (sectionStart >= end || sectionEnd <= start) continue;
            dynamic columns = section.PageSetup.TextColumns;
            if (Com.Int(columns.Count) != a.Int("count")) return CheckResult.Fail("Chưa chia đúng số cột trên toàn bộ phần yêu cầu.");
            checkedSections++;
            if (a.Dbl("spacing") is double spacing && Math.Abs(Com.Dbl(columns.Spacing) - spacing) > .5) return CheckResult.Fail("Khoảng cách cột chưa đúng.");
            if (a.Bool("line") is bool line && Com.True(columns.LineBetween) != line) return CheckResult.Fail("Đường thẳng giữa các cột chưa đúng.");
            if (a.Dbl("width") is double width)
                foreach (dynamic column in columns)
                    if (Math.Abs(Com.Dbl(column.Width) - width) > 1) return CheckResult.Fail("Độ rộng cột chưa đúng.");
        }
        if (a.Bool("exclusive") == true)
        {
            foreach (dynamic section in doc.Sections)
            {
                if (Com.Int(section.PageSetup.TextColumns.Count) == 1) continue;
                int sectionStart = Com.Int(section.Range.Start), sectionEnd = Com.Int(section.Range.End);
                if (HasContentOutside(sectionStart, Math.Min(sectionEnd, start)) || HasContentOutside(Math.Max(sectionStart, end), sectionEnd))
                    return CheckResult.Fail("Chỉ chia hai cột cho bốn đoạn trước hình ảnh; tiêu đề, hình ảnh và phần còn lại phải giữ một cột.");
            }
        }
        return checkedSections > 0 ? CheckResult.Ok() : CheckResult.Fail("Chưa chia đúng số cột trong phần yêu cầu.");

        bool HasContentOutside(int from, int to)
        {
            if (to <= from) return false;
            dynamic range = doc.Range(from, to);
            if (!string.IsNullOrWhiteSpace(Com.Str(range.Text)) || Com.Int(range.InlineShapes.Count) > 0) return true;
            foreach (dynamic shape in doc.Shapes)
            {
                int anchor = Com.Int(shape.Anchor.Start);
                if (anchor >= from && anchor < to) return true;
            }
            return false;
        }
    }

    private static CheckResult Border(dynamic doc, CheckArgs a)
    {
        var xml = XDocument.Parse(Com.Str((object)doc.WordOpenXML));
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace d = "http://schemas.openxmlformats.org/drawingml/2006/main";
        string theme = a.Str("theme", "accent1");
        string rgb = xml.Descendants(d + "clrScheme").FirstOrDefault()?.Element(d + theme)?.Elements().FirstOrDefault()?.Attribute("val")?.Value;
        foreach (var section in xml.Descendants(w + "body").Single().Descendants(w + "sectPr"))
        {
            var borders = section.Element(w + "pgBorders");
            foreach (var side in new[] { "top", "bottom", "left", "right" })
            {
                var b = borders?.Element(w + side);
                if ((string)b?.Attribute(w + "val") != "single" || (int?)b?.Attribute(w + "sz") != a.Int("width"))
                    return CheckResult.Fail("Page Border phải đủ bốn cạnh Box, nét liền, độ dày 3 pt.");
                string selected = (string)b.Attribute(w + "themeColor");
                bool correct = selected != null ? selected == theme : rgb != null && rgb.Equals((string)b.Attribute(w + "color"), StringComparison.OrdinalIgnoreCase);
                bool tinted = b.Attributes().Any(v => (v.Name.LocalName == "themeTint" && v.Value != "00") || (v.Name.LocalName == "themeShade" && v.Value != "FF"));
                if (!correct || tinted) return CheckResult.Fail("Màu Page Border phải là Red, Accent 1 của theme hiện tại, không chọn biến thể sáng/tối.");
            }
        }
        return CheckResult.Ok();
    }

    private static CheckResult Toc(dynamic doc, CheckArgs a)
    {
        if (Com.Int(doc.TablesOfContents.Count) != 1) return CheckResult.Fail("Chưa có một mục lục tự động duy nhất.");
        dynamic toc = doc.TablesOfContents[1];
        if (a.Int("upper") is int upper && Com.Int(toc.UpperHeadingLevel) != upper ||
            a.Int("lower") is int lower && Com.Int(toc.LowerHeadingLevel) != lower)
            return CheckResult.Fail("Cấp Heading của mục lục chưa đúng.");
        if (a.Str("preset") is string preset)
            return WordTocPresetChecks.Check((object)doc, preset, a.Str("after_title"));
        return CheckResult.Ok();
    }

    private static CheckResult ConvertedTable(dynamic doc, CheckArgs a)
    {
        dynamic scope = WordRequirementChecks.Scope((object)doc, a.Str("near") is string heading
            ? new CheckArgs(JsonSerializer.SerializeToElement(new { after = heading })) : a);
        if (scope == null) return CheckResult.Fail("Không tìm thấy phần chuyển đổi bảng.");
        if (Com.Int(scope.Tables.Count) != 0) return CheckResult.Fail("Phần yêu cầu vẫn còn bảng.");
        string text = Com.Str(scope.Text);
        string separator = a.Str("separator") == "tabs" ? "\t" : "\r";
        return text.Contains(separator) && text.Trim().Length > 0 ? CheckResult.Ok() : CheckResult.Fail("Chưa có văn bản phân tách đúng theo yêu cầu.");
    }
}
