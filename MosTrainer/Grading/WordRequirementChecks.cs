using System.Globalization;
using System.Text.RegularExpressions;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class WordRequirementChecks
{
    public static void Register(IDictionary<string, Grader.CheckFn> checks)
    {
        checks["word.list_rule"] = ListRule;
        checks["word.note_rule"] = NoteRule;
        checks["word.revisions_rule"] = WordRevisionChecks.Check;
        checks["word.comment_rule"] = CommentRule;
        checks["word.bookmark_rule"] = BookmarkRule;
        checks["word.table_rule"] = TableRule;
        checks["word.field_rule"] = FieldRule;
        checks["word.citation_rule"] = WordCitationChecks.Check;
        checks["word.format_match"] = FormatMatch;
        checks["word.section_rule"] = SectionRule;
    }

    internal static object Find(object document, string text)
    {
        dynamic doc = document;
        dynamic range = doc.Content.Duplicate;
        if (string.IsNullOrEmpty(text)) return range;
        range.Find.ClearFormatting();
        range.Find.Text = text;
        range.Find.Forward = true; range.Find.Wrap = 0;
        range.Find.MatchCase = false; range.Find.MatchWholeWord = false; range.Find.MatchWildcards = false;
        if (Com.True(range.Find.Execute())) return range;
        if (text.Contains(" - "))
        {
            range = doc.Content.Duplicate;
            range.Find.Text = text.Replace(" - ", " – "); range.Find.Wrap = 0;
            if (Com.True(range.Find.Execute())) return range;
        }
        return null;
    }

    internal static object Heading(object document, string text)
    {
        dynamic doc = document;
        foreach (dynamic paragraph in doc.Content.Paragraphs)
            if (!Com.True(paragraph.Range.Information[12]) && Com.Str(paragraph.Range.Text).Trim().TrimEnd(':').Equals(text.TrimEnd(':'), StringComparison.OrdinalIgnoreCase)) return paragraph.Range;
        return Find(document, text);
    }

    internal static int PageAtStart(object range)
    {
        dynamic start = ((dynamic)range).Duplicate;
        start.Collapse(1);
        return Com.Int((object)start.Information[3]);
    }

    internal static object Scope(object document, CheckArgs a)
    {
        dynamic doc = document;
        if (a.Str("text") is string text)
        {
            dynamic found = Find(document, text);
            if (found == null) return null;
            if (a.Bool("paragraph") == true || a.Int("count") != null) found = found.Paragraphs[1].Range.Duplicate;
            if (a.Int("count") is int paragraphCount)
                for (int i = 1; i < paragraphCount && Com.Int(found.End) < Com.Int(doc.Content.End); i++) found.MoveEnd(4, 1);
            if (a.Str("through") is string through)
            {
                dynamic last = Find(document, through);
                if (last == null || Com.Int(last.End) < Com.Int(found.Start)) return null;
                found.End = last.Paragraphs[1].Range.End;
            }
            return found;
        }
        int start = Com.Int(doc.Content.Start), end = Com.Int(doc.Content.End);
        if (a.Str("after") is string after)
        {
            dynamic anchor = Heading(document, after);
            if (anchor == null) return null;
            start = Com.Int(anchor.Paragraphs[1].Range.End);
        }
        if (a.Str("until") is string until)
        {
            dynamic anchor = Find(document, until);
            if (anchor == null) return null;
            end = Com.Int(anchor.Start);
        }
        if (start > end) return null;
        dynamic result = doc.Range(start, end);
        int skip = a.Int("skip") ?? 0;
        for (int i = 0; i < skip && Com.Int(result.Start) < end; i++) result.Start = result.Paragraphs[1].Range.End;
        if (a.Int("count") is int count && count > 0 && Com.Int((object)result.Paragraphs.Count) >= count)
            result.End = result.Paragraphs[count].Range.End;
        return result;
    }

    internal static IEnumerable<object> Resolve(object document, CheckArgs a)
    {
        dynamic doc = document;
        string kind = a.Str("kind");
        if (kind is "word.range" or "word.paragraph" or "word.paragraphs")
        {
            dynamic range = Scope(document, a);
            if (range == null) yield break;
            if (kind == "word.range") { yield return range; yield break; }
            int count = 0;
            foreach (dynamic paragraph in range.Paragraphs)
            {
                if (string.IsNullOrWhiteSpace(Com.Str(paragraph.Range.Text))) continue;
                yield return paragraph;
                if (kind == "word.paragraph" || ++count == a.Int("count")) yield break;
            }
            yield break;
        }
        if (kind == "word.table")
        {
            var tables = MosRequirementChecks.Items((object)doc.Tables).ToList();
            if (a.Str("contains") is string contains) tables = tables.Where(t => Com.Str(((dynamic)t).Range.Text).Contains(contains, StringComparison.OrdinalIgnoreCase)).ToList();
            if (a.Int("page") is int page) tables = tables.Where(t => PageAtStart((object)((dynamic)t).Range) == page).ToList();
            if (a.Str("before") is string before)
            {
                dynamic anchor = Heading(document, before);
                if (anchor == null) yield break;
                int end = Com.Int(anchor.Start);
                tables = tables.Where(t => Com.Int(((dynamic)t).Range.End) <= end).ToList();
            }
            if (a.Str("near") is string heading)
            {
                dynamic anchor = Heading(document, heading);
                if (anchor == null) yield break;
                int start = Com.Int(anchor.End);
                tables = tables.Where(t => Com.Int(((dynamic)t).Range.Start) >= start).OrderBy(t => Com.Int(((dynamic)t).Range.Start)).Take(1).ToList();
            }
            foreach (var table in tables) yield return table;
            yield break;
        }
        if (kind == "word.shape")
        {
            var shapes = new List<(object Shape, object Range, bool Inline)>();
            foreach (dynamic sh in doc.InlineShapes) shapes.Add((sh, sh.Range, true));
            foreach (dynamic sh in doc.Shapes) shapes.Add((sh, sh.Anchor, false));
            if (a.Str("shape") is string shapeKind)
                shapes = shapes.Where(s => IsShape(s.Shape, s.Inline, shapeKind)).ToList();
            if (a.Int("page") is int page) shapes = shapes.Where(s => PageAtStart(s.Range) == page).ToList();
            if (a.Str("name") is string name) shapes = shapes.Where(s => DrawingName(document, s.Shape, s.Inline).Equals(name, StringComparison.OrdinalIgnoreCase)).ToList();
            if (a.Int("id") is int id) shapes = shapes.Where(s => !s.Inline && int.TryParse(SafeText(s.Shape, "ID"), out int actual) && actual == id).ToList();
            if (a.Str("contains") is string contains) shapes = shapes.Where(s => ShapeText(s.Shape).Contains(contains, StringComparison.OrdinalIgnoreCase)).ToList();
            if (a.Str("near") is string near)
            {
                dynamic anchor = Heading(document, near);
                if (anchor == null) yield break;
                int start = Com.Int(anchor.Start);
                var after = shapes.Where(s => Com.Int(((dynamic)s.Range).Start) >= start).ToList();
                shapes = after.OrderBy(s => Com.Int(((dynamic)s.Range).Start) - start).Take(a.Int("take") ?? 1).ToList();
            }
            if (a.Str("position") is string position)
                shapes = (position.Contains("right") ? shapes.OrderByDescending(s => Horizontal(s.Shape, s.Range, s.Inline)) : shapes.OrderBy(s => Horizontal(s.Shape, s.Range, s.Inline))).Take(a.Int("take") ?? 1).ToList();
            if (a.Bool("last") == true) shapes = shapes.OrderBy(s => Com.Int(((dynamic)s.Range).Start)).TakeLast(1).ToList();
            foreach (var shape in shapes) yield return shape.Shape;
        }
    }

    private static double Horizontal(object shape, object range, bool inline)
    {
        try { return inline ? Com.Dbl(((dynamic)range).Information[5]) : Com.Dbl(((dynamic)shape).Left); }
        catch { return 0; }
    }
    internal static string DrawingName(object document, object shape, bool inline)
    {
        if (!inline) return SafeText(shape, "Name");
        // Range.WordOpenXML can serialize an inline picture as legacy VML and omit
        // docPr entirely. The live document package retains its drawing name.
        dynamic doc = document;
        var xml = System.Xml.Linq.XDocument.Parse(Com.Str((object)doc.WordOpenXML));
        System.Xml.Linq.XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        System.Xml.Linq.XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        System.Xml.Linq.XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        var body = xml.Descendants(w + "body").Single();
        var drawings = body.Descendants(wp + "inline").Where(e => !e.Ancestors(w + "txbxContent").Any() && !e.Ancestors(mc + "Fallback").Any()).ToList();
        var objects = MosRequirementChecks.Items((object)doc.InlineShapes)
            .Where(s => Com.Int(((dynamic)s).Type) is 3 or 4 or >= 12).OrderBy(s => Com.Int(((dynamic)s).Range.Start)).ToList();
        if (objects.Count != drawings.Count) throw new InvalidOperationException("Chưa đối chiếu duy nhất được tên ảnh nội tuyến trong tài liệu; cần kiểm tra cấu trúc ảnh.");
        int start = Com.Int(((dynamic)shape).Range.Start);
        int index = objects.FindIndex(s => Com.Int(((dynamic)s).Range.Start) == start);
        if (index < 0) throw new InvalidOperationException("Không xác định được vị trí ảnh nội tuyến.");
        return (string)drawings[index].Elements(wp + "docPr").SingleOrDefault()?.Attribute("name") ?? "";
    }
    private static bool IsShape(object shape, bool inline, string kind)
    {
        dynamic sh = shape;
        int type = Com.Int(sh.Type);
        return kind switch
        {
            "picture" => inline ? type is 3 or 4 : type is 11 or 13,
            "smartart" => SafeBool(shape, "HasSmartArt"),
            // Word also stores editable text containers as AutoShapes, e.g. the
            // supplied dark-blue Rectangle 216. Empty containers must resolve too.
            "textbox" => !inline && type is 1 or 17,
            "model3d" => inline ? type is 19 or 20 : type is 30 or 31,
            _ => true
        };
    }
    internal static string SafeText(object obj, string path) { try { return Com.Str(MosRequirementChecks.Read(obj, path)); } catch (Exception ex) when (!Com.IsBusy(ex)) { return ""; } }
    private static bool SafeBool(object obj, string path) { try { return Com.True(MosRequirementChecks.Read(obj, path)); } catch (Exception ex) when (!Com.IsBusy(ex)) { return false; } }
    private static string ShapeText(object shape) => SafeText(shape, "TextFrame.TextRange.Text");

    private static CheckResult ListRule(dynamic doc, CheckArgs a)
    {
        dynamic range = Scope((object)doc, a);
        if (range == null) return CheckResult.Fail("Không tìm thấy đoạn danh sách được yêu cầu.");
        var paragraphs = MosRequirementChecks.Items((object)range.Paragraphs).Where(p => !string.IsNullOrWhiteSpace(Com.Str(((dynamic)p).Range.Text))).ToList();
        if (a.Int("count") is int count)
        {
            if (paragraphs.Count < count) return CheckResult.Fail("Chưa đủ số mục danh sách theo yêu cầu.");
            paragraphs = paragraphs.Take(count).ToList();
        }
        if (paragraphs.Count == 0) return CheckResult.Fail("Không có mục danh sách để kiểm tra.");
        int expectedNumber = a.Int("start") ?? -1;
        foreach (dynamic p in paragraphs)
        {
            dynamic format = p.Range.ListFormat;
            int type = Com.Int(format.ListType);
            if (a.Str("list") == "bullet" && type != 2) return CheckResult.Fail("Các đoạn chưa dùng danh sách dấu đầu dòng.");
            if (a.Str("list") == "number" && type is not (3 or 4)) return CheckResult.Fail("Các đoạn chưa dùng danh sách đánh số.");
            if (a.Int("level") is int level && Com.Int((object)format.ListLevelNumber) != level) return CheckResult.Fail($"Mục danh sách chưa ở Level {level}.");
            if (expectedNumber >= 0 && Com.Int(format.ListValue) != expectedNumber++) return CheckResult.Fail("Danh sách chưa đánh số liên tiếp đúng điểm bắt đầu.");
            if (a.Dbl("indent") is double indent && Math.Abs(Com.Dbl(p.Range.ParagraphFormat.LeftIndent) + Com.Dbl(p.Range.ParagraphFormat.FirstLineIndent) - indent) > 0.5) return CheckResult.Fail("Dấu đầu dòng chưa căn theo lề yêu cầu.");
            if (a.Int("character") is int character || a.Str("bullet_font") != null)
            {
                dynamic levelFormat = Com.Item(format.ListTemplate.ListLevels, Com.Int(format.ListLevelNumber));
                if (a.Int("character") is int c && !Com.Str(levelFormat.NumberFormat).Contains(char.ConvertFromUtf32(c))) return CheckResult.Fail("Ký hiệu dấu đầu dòng chưa đúng mã ký tự.");
                if (a.Str("bullet_font") is string font && !Com.Str(levelFormat.Font.Name).Equals(font, StringComparison.OrdinalIgnoreCase)) return CheckResult.Fail("Phông dấu đầu dòng chưa đúng.");
            }
        }
        return CheckResult.Ok();
    }

    private static CheckResult NoteRule(dynamic doc, CheckArgs a)
    {
        bool endnote = a.Str("note") == "endnote";
        dynamic notes = endnote ? doc.Endnotes : doc.Footnotes;
        if (a.Bool("convert_all") == true)
        {
            int count = Com.Int(doc.Endnotes.Count);
            if (Com.Int(doc.Footnotes.Count) != 0 || count < (a.Int("min") ?? 1)) return CheckResult.Fail("Chưa chuyển đủ Footnotes thành Endnotes.");
            if (a.Int("expected_count") is int expected && count != expected)
                return CheckResult.Fail($"Tài liệu cần giữ đúng {expected} Endnotes sau khi chuyển.");
            foreach (string text in a.List("preserve_text"))
                if (!MosRequirementChecks.Items((object)doc.Endnotes).Any(n => Com.Str(((dynamic)n).Range.Text).Contains(text, StringComparison.OrdinalIgnoreCase))) return CheckResult.Fail("Nội dung chú thích chưa được giữ đầy đủ.");
            return CheckResult.Ok();
        }
        var expectedTexts = a.List("text");
        string after = a.Str("paragraph_after");
        string anchor = a.Str("anchor");
        int start = 0, limit = 0;
        if (after != null)
        {
            dynamic heading = Heading((object)doc, after);
            if (heading == null) return CheckResult.Fail($"Không tìm thấy tiêu đề {after}.");
            dynamic following = doc.Range(Com.Int(heading.Paragraphs[1].Range.End), Com.Int(doc.Content.End));
            foreach (dynamic paragraph in following.Paragraphs)
            {
                if (string.IsNullOrWhiteSpace(Com.Str((object)paragraph.Range.Text))) continue;
                start = Com.Int(paragraph.Range.Start);
                limit = Com.Int(paragraph.Range.End);
                break;
            }
        }

        bool foundAnchor = false;
        foreach (dynamic note in notes)
        {
            int end = Com.Int(note.Reference.Start);
            if (after != null && (end < start || end >= limit || Com.Int(note.Reference.StoryType) != 1)) continue;
            if (anchor != null)
            {
                string preceding = Com.Str(doc.Range(Math.Max(start, end - anchor.Length - 5), end).Text);
                if (after == null)
                {
                    if (!preceding.Trim().EndsWith(anchor, StringComparison.OrdinalIgnoreCase)) continue;
                }
                else
                {
                    if (!preceding.EndsWith(anchor, StringComparison.OrdinalIgnoreCase)) continue;
                    int precedingCharacter = preceding.Length - anchor.Length - 1;
                    if (precedingCharacter >= 0 && char.IsLetterOrDigit(preceding[precedingCharacter])) continue;
                }
            }
            foundAnchor = true;
            if (expectedTexts.Count > 0 && !expectedTexts.Contains(Com.Str((object)note.Range.Text).Trim(), StringComparer.OrdinalIgnoreCase)) continue;
            if (a.Int("number_style") is int style && Com.Int(notes.NumberStyle) != style) return CheckResult.Fail("Kiểu đánh số chú thích chưa đúng.");
            return CheckResult.Ok();
        }
        if (after != null)
            return CheckResult.Fail(foundAnchor
                ? $"Chú thích ở đúng vị trí. Nhập nội dung {expectedTexts[0]}."
                : $"Chèn Footnote ngay sau từ {anchor} trong đoạn đầu dưới {after}.");
        return CheckResult.Fail("Chưa có chú thích đúng nội dung và đúng điểm neo.");
    }

    private static CheckResult CommentRule(dynamic doc, CheckArgs a)
    {
        var comments = MosRequirementChecks.Items((object)doc.Comments).ToList();
        if (a.Str("after") != null)
        {
            dynamic scope = Scope((object)doc, a);
            if (scope == null) return CheckResult.Fail("Không tìm thấy phần chứa bình luận.");
            int start = Com.Int(scope.Start), end = Com.Int(scope.End);
            comments = comments.Where(c => Com.Int(((dynamic)c).Scope.Start) >= start && Com.Int(((dynamic)c).Scope.Start) < end).ToList();
        }
        if (a.Str("anchor") is string anchor) comments = comments.Where(c => Com.Str(((dynamic)c).Scope.Text).Contains(anchor, StringComparison.OrdinalIgnoreCase)).ToList();
        if (a.Int("page") is int page) { if (page == -1) page = Com.Int((object)doc.ComputeStatistics(2)); comments = comments.Where(c => PageAtStart((object)((dynamic)c).Scope) == page).ToList(); }
        if (a.Str("action") == "absent") return comments.Count == 0 ? CheckResult.Ok() : CheckResult.Fail("Bình luận cần xóa vẫn còn.");
        if (comments.Count == 0) return CheckResult.Fail("Không tìm thấy đúng bình luận cần xử lý.");
        foreach (dynamic comment in comments)
        {
            if (a.Str("action") == "resolved" && Com.True(comment.Done)) return CheckResult.Ok();
            if (a.Str("action") == "add" && Com.Str(comment.Range.Text).Trim().Equals(a.Str("text"), StringComparison.OrdinalIgnoreCase)) return CheckResult.Ok();
            if (a.Str("action") == "reply")
                foreach (dynamic reply in comment.Replies)
                    if (Com.Str(reply.Range.Text).Trim().Equals(a.Str("text"), StringComparison.OrdinalIgnoreCase)) return CheckResult.Ok();
        }
        return CheckResult.Fail("Bình luận chưa có nội dung hoặc trạng thái được yêu cầu.");
    }

    private static CheckResult BookmarkRule(dynamic doc, CheckArgs a)
    {
        string name = a.Str("name");
        if (!Com.True(doc.Bookmarks.Exists(name))) return CheckResult.Fail($"Chưa có bookmark {name}.");
        dynamic range = Com.Item(doc.Bookmarks, name).Range;
        if (a.Str("text") is string text && !Com.Str(range.Text).Trim().Equals(text, StringComparison.OrdinalIgnoreCase)) return CheckResult.Fail("Bookmark chưa bao đúng văn bản.");
        if (a.Str("at_start") is string start)
        {
            dynamic paragraph = range.Paragraphs[1].Range;
            string actual = NormalizeBookmarkParagraph(Com.Str(paragraph.Text));
            string expected = NormalizeBookmarkParagraph(start);
            int paragraphStart = Com.Int(paragraph.Start);
            int bookmarkStart = Com.Int(range.Start);
            if (Com.Int(range.StoryType) != 1 || !actual.StartsWith(expected, StringComparison.OrdinalIgnoreCase) ||
                (paragraphStart != bookmarkStart && !string.IsNullOrWhiteSpace(Com.Str(doc.Range(paragraphStart, bookmarkStart).Text))))
                return CheckResult.Fail("Bookmark chưa đặt đúng đầu đoạn.");
        }
        return CheckResult.Ok();
    }

    private static string NormalizeBookmarkParagraph(string text) =>
        Regex.Replace(text, @"[\s\p{Pd}]+", " ").Trim();

    private static CheckResult TableRule(dynamic doc, CheckArgs a)
    {
        var target = a.Get("target") ?? System.Text.Json.JsonSerializer.SerializeToElement(new { kind = "word.table" });
        var tables = MosRequirementChecks.Targets((object)doc, target).ToList();
        if (tables.Count == 0) return CheckResult.Fail("Chưa tìm thấy bảng cần kiểm tra.");
        if (a.Int("expected_tables") is int expected && tables.Count != expected)
            return CheckResult.Fail($"Bài này cần giữ đủ {expected} bảng gốc; hiện có {tables.Count} bảng.");
        if (tables.Count > 1 && a.Bool("all") != true) return CheckResult.Review("Cần xác định rõ bảng nào được yêu cầu.");
        if (a.Bool("header_row") == true)
        {
            var missing = new List<int>();
            for (int index = 0; index < tables.Count; index++)
            {
                dynamic table = tables[index];
                // Modern Accessibility Assistant uses Header Row. Older Word
                // versions can mark the same first row through Repeat Header Rows.
                bool header = Com.True(Com.Item(table.Rows, 1).HeadingFormat) || Com.True(table.ApplyStyleHeadingRows);
                if (!header) missing.Add(index + 1);
            }
            if (missing.Count > 0)
                return CheckResult.Fail($"Còn {missing.Count}/{tables.Count} bảng thiếu hàng tiêu đề (bảng {string.Join(", ", missing)}). Chọn Use first row as header cho các bảng này.");
        }
        foreach (dynamic table in tables)
        {
            if (a.Int("rows") is int rows && Com.Int((object)table.Rows.Count) != rows) return CheckResult.Fail($"Bảng chưa có đúng {rows} hàng.");
            if (a.Int("cols") is int cols && Com.Int((object)table.Columns.Count) != cols) return CheckResult.Fail($"Bảng chưa có đúng {cols} cột.");
            if (a.Bool("first_row_merged") == true && Com.Int(Com.Item(table.Rows, 1).Cells.Count) != 1) return CheckResult.Fail("Hàng đầu tiên chưa gộp thành một ô.");
            if (a.Bool("all_merged") == true && Com.Int(table.Range.Cells.Count) != 1) return CheckResult.Fail("Chưa gộp toàn bộ bảng vào một ô.");
            if (a.Bool("repeat_header") == true && !Com.True(Com.Item(table.Rows, 1).HeadingFormat)) return CheckResult.Fail("Hàng đầu chưa đặt Repeat Header Rows.");
            if (a.Dbl("column_width") is double width)
                foreach (dynamic cell in table.Range.Cells)
                    if (Math.Abs(Com.Dbl(cell.Width) - width) > 1) return CheckResult.Fail("Độ rộng cột chưa đúng yêu cầu.");
            if (a.Dbl("spacing") is double spacing && Math.Abs(Com.Dbl(table.Spacing) - spacing) > 0.05) return CheckResult.Fail("Khoảng cách giữa các ô chưa đúng.");
            if (a.Str("title") is string title && !Com.Str(table.Title).Equals(title, StringComparison.OrdinalIgnoreCase)) return CheckResult.Fail("Alt Text Title của bảng chưa đúng.");
            if (a.Str("style") is string style)
            {
                dynamic actual = table.Style;
                string name = actual is string s ? s : Com.Str(actual.NameLocal);
                if (!name.Replace(" ", "").Equals(style.Replace(" ", ""), StringComparison.OrdinalIgnoreCase)) return CheckResult.Fail("Kiểu bảng chưa đúng yêu cầu.");
            }
            if (a.Get("sort") is System.Text.Json.JsonElement sort)
            {
                var keys = sort.EnumerateArray().Select(x => x.GetString()).ToList();
                var headers = MosRequirementChecks.Items((object)Com.Item(table.Rows, 1).Cells).Select(c => Clean(Com.Str(((dynamic)c).Range.Text))).ToList();
                var indexes = keys.Select(key => headers.FindIndex(h => h.Equals(key, StringComparison.OrdinalIgnoreCase)) + 1).ToList();
                if (indexes.Any(index => index == 0)) return CheckResult.Fail("Không tìm thấy cột cần sắp xếp.");
                if (a.Get("baseline_rows") is System.Text.Json.JsonElement baseline)
                {
                    var expectedRows = baseline.EnumerateArray().Select(r => r.EnumerateArray().Select(v => v.GetString()).ToArray()).ToList();
                    var actualRows = MosRequirementChecks.Items((object)table.Rows).Skip(1)
                        .Select(r => MosRequirementChecks.Items((object)((dynamic)r).Cells).Select(c => Clean(Com.Str((object)((dynamic)c).Range.Text))).ToArray()).ToList();
                    foreach (var row in actualRows)
                    {
                        int match = expectedRows.FindIndex(r => r.SequenceEqual(row, StringComparer.Ordinal));
                        if (match < 0) return CheckResult.Fail("Dữ liệu trong bảng đã thay đổi; cần sắp xếp và giữ nguyên đủ các hàng gốc.");
                        expectedRows.RemoveAt(match);
                    }
                    if (expectedRows.Count != 0) return CheckResult.Fail("Bảng bị thiếu hàng dữ liệu gốc.");
                }
                var records = new List<string[]>();
                for (int row = 2; row <= Com.Int(table.Rows.Count); row++) records.Add(indexes.Select(column => Clean(Com.Str((object)table.Cell(row, column).Range.Text))).ToArray());
                var dateOrders = a.List("date_orders");
                if (dateOrders.Count == 0) dateOrders.Add("dmy");
                if (!dateOrders.Any(order => Sorted(records, keys, order))) return CheckResult.Fail("Thứ tự sắp xếp các cột chưa đúng. Date phải tăng dần; trong cùng ngày, Score phải tăng dần.");
            }
        }
        return CheckResult.Ok();
    }

    private static CheckResult FieldRule(dynamic doc, CheckArgs a)
    {
        foreach (dynamic field in doc.Fields)
        {
            string code = Com.Str(field.Code.Text);
            if (!Regex.IsMatch(code, @"\b" + Regex.Escape(a.Str("field")) + @"\b", RegexOptions.IgnoreCase)) continue;
            if (a.Str("code_contains") is string value && !code.Contains(value, StringComparison.OrdinalIgnoreCase)) continue;
            if (a.Str("anchor") is string anchor)
            {
                int start = Com.Int(field.Code.Start);
                string before = Com.Str(doc.Range(Math.Max(0, start - anchor.Length - 15), start).Text);
                if (!before.Contains(anchor, StringComparison.OrdinalIgnoreCase)) continue;
            }
            return CheckResult.Ok();
        }
        return CheckResult.Fail("Chưa có trường tự động đúng loại, nội dung và điểm đặt.");
    }

    private static CheckResult FormatMatch(dynamic doc, CheckArgs a)
    {
        dynamic source = Scope((object)doc, new CheckArgs(a.Get("source").Value));
        dynamic destination = Scope((object)doc, new CheckArgs(a.Get("destination").Value));
        if (source == null || destination == null) return CheckResult.Fail("Không tìm thấy vùng nguồn và vùng đích cần so định dạng.");
        foreach (string path in new[] { "Font.Name", "Font.Size", "Font.Bold", "Font.Italic", "Font.Underline", "Font.Color", "ParagraphFormat.Alignment", "ParagraphFormat.LeftIndent", "ParagraphFormat.FirstLineIndent", "ParagraphFormat.SpaceBefore", "ParagraphFormat.SpaceAfter", "ParagraphFormat.LineSpacingRule", "ParagraphFormat.LineSpacing" })
        {
            object expected = MosRequirementChecks.Read((object)source, path);
            if (expected == null || Com.Str(expected) == "9999999") return CheckResult.Review("Vùng nguồn có định dạng hỗn hợp; cần so từng đoạn ký tự: " + path + ".");
            if (Com.Str(expected) != Com.Str(MosRequirementChecks.Read((object)destination, path))) return CheckResult.Fail("Định dạng vùng đích chưa giống vùng nguồn: " + path + ".");
        }
        return CheckResult.Ok();
    }

    private static CheckResult SectionRule(dynamic doc, CheckArgs a)
    {
        dynamic anchor = Heading((object)doc, a.Str("before"));
        if (anchor == null) return CheckResult.Fail("Không tìm thấy điểm đặt ngắt phần.");
        if (a.Int("page") is int page && PageAtStart((object)anchor) != page) return CheckResult.Fail("Ngắt phần chưa ở đúng trang yêu cầu.");
        int start = Com.Int(anchor.Paragraphs[1].Range.Start);
        foreach (dynamic section in doc.Sections)
            if (Math.Abs(Com.Int(section.Range.Start) - start) <= 1 && Com.Int(section.PageSetup.SectionStart) == (a.Int("section_start") ?? 0)) return CheckResult.Ok();
        return CheckResult.Fail("Chưa có đúng loại Section Break ngay trước tiêu đề yêu cầu.");
    }

    private static string Clean(string value) => value.Trim('\r', '\a', ' ', '\n');
    private static bool Sorted(List<string[]> records, List<string> keys, string dateOrder)
    {
        for (int row = 1; row < records.Count; row++)
            for (int key = 0; key < keys.Count; key++)
            {
                int cmp = Compare(records[row - 1][key], records[row][key], keys[key], dateOrder);
                if (cmp > 0) return false;
                if (cmp < 0) break;
            }
        return true;
    }
    private static int Compare(string left, string right, string key, string dateOrder)
    {
        if (double.TryParse(left, NumberStyles.Any, CultureInfo.InvariantCulture, out double l) && double.TryParse(right, NumberStyles.Any, CultureInfo.InvariantCulture, out double r)) return l.CompareTo(r);
        if (key.Equals("Date", StringComparison.OrdinalIgnoreCase) || key.Contains("Ngày", StringComparison.OrdinalIgnoreCase))
        {
            if (Date(left, dateOrder, out var dateLeft) && Date(right, dateOrder, out var dateRight)) return dateLeft.CompareTo(dateRight);
        }
        if (DateTime.TryParse(left, CultureInfo.InvariantCulture, DateTimeStyles.None, out var ld) && DateTime.TryParse(right, CultureInfo.InvariantCulture, DateTimeStyles.None, out var rd)) return ld.CompareTo(rd);
        return string.Compare(left, right, StringComparison.OrdinalIgnoreCase);
    }
    private static bool Date(string value, string order, out DateTime result)
    {
        // Word's English Date sort reads ambiguous dates as month/day, while
        // still recognising unambiguous values such as 19/03. Use one consistent
        // interpretation for the whole table, never a different one per row pair.
        string[] dmy = { "d/M/yyyy", "dd/MM/yyyy", "d-M-yyyy", "dd-MM-yyyy", "yyyy-MM-dd" };
        string[] mdy = { "M/d/yyyy", "MM/dd/yyyy", "M-d-yyyy", "MM-dd-yyyy", "yyyy-MM-dd" };
        if (order == "mdy" && DateTime.TryParseExact(value, mdy, CultureInfo.InvariantCulture, DateTimeStyles.None, out result)) return true;
        return DateTime.TryParseExact(value, dmy, CultureInfo.InvariantCulture, DateTimeStyles.None, out result);
    }
}
