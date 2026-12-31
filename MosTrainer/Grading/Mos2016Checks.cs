using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using MosTrainer.Office;
using static MosTrainer.Grading.CheckResult;

namespace MosTrainer.Grading;

internal static partial class Mos2016Checks
{
    internal static void Register(IDictionary<string, Grader.CheckFn> checks)
    {
        checks["2016.cells"] = Cells;
        checks["2016.file"] = Output;
        checks["2016.word"] = Word;
        checks["2016.layout"] = Layout;
        checks["2016.ppt"] = Slides;
        checks["2016.sheet"] = Sheet;
        checks["2016.practice"] = Practice;
        checks["2016.detail"] = Detail;
    }

    private static string Norm(object x) => Regex.Replace(Com.Str(x).Trim(), @"\s+", " ");
    private static bool Same(object x, object y) => Norm(x).Equals(Norm(y), StringComparison.OrdinalIgnoreCase);
    private static CheckResult Check(bool valid, string message) => valid ? Ok() : Fail(message);
    private static object At(object v, int i, int j) => v is Array a ? a.GetValue(a.GetLowerBound(0) + i, a.GetLowerBound(1) + j) : v;
    private static bool Matches(object v, JsonElement e)
    {
        if (e.ValueKind == JsonValueKind.Null) return string.IsNullOrEmpty(Com.Str(v));
        if (v == null || v is DBNull) return false;
        if (e.ValueKind == JsonValueKind.Number)
            return v is not (string or bool) && Math.Abs(Com.Dbl(v) - e.GetDouble()) <= 1e-7 * Math.Max(1, Math.Abs(e.GetDouble()));
        if (e.ValueKind is JsonValueKind.True or JsonValueKind.False) return v is bool b && b == e.GetBoolean();
        return Same(v, e.GetString());
    }

    // Read both arrays in bulk. A pasted answer is not a formula, even if its value matches.
    private static CheckResult Cells(dynamic book, CheckArgs a)
    {
        string sheet = a.Str("sheet"), address = a.Str("range"), label = sheet + "!" + address;
        dynamic ws = FindSheet((object)book, sheet);
        if (ws == null) return Fail("Chưa tìm thấy trang tính " + sheet + ".");
        if (a.Str("header") is string header)
        {
            int row = a.Int("headerRow").Value, col = 1;
            while (col <= 20 && !Same((object)ws.Cells[row, col].Value2, header)) col++;
            if (col > 20) return Fail("Thiếu cột " + header + ".");
            address = Regex.Replace(address, "[A-Z]+", ((char)('A' + col - 1)).ToString());
        }
        dynamic range = ws.Range[address];
        int height = range.Rows.Count, width = range.Columns.Count;
        object data = range.Value2, formulas = range.Formula;
        var expected = a.Get("values");
        if (expected.HasValue && expected.Value.GetArrayLength() != height * width)
            return Review("Kích thước đáp án chưa khớp " + label + ".");
        string pattern = a.Str("pattern");
        if (a.Bool("formula") == true && !Com.True((object)range.HasFormula))
            return Fail("Cần công thức trong toàn bộ vùng " + label + ".");
        for (int r = 0; r < height; r++)
            for (int c = 0; c < width; c++)
            {
                object v = At(data, r, c);
                string formula = Com.Str(At(formulas, r, c));
                string where = label + " (dòng " + (r + 1) + ", cột " + (c + 1) + " trong vùng)";
                if (a.Bool("formula") == true && (v == null || v is int err && err < 0 || !formula.StartsWith("=")))
                    return Fail("Công thức thiếu hoặc trả về lỗi tại " + where + ".");
                if (expected.HasValue && (!Matches(v, expected.Value[r * width + c]) || a.Bool("caseSensitive") == true && Norm(v) != Norm(expected.Value[r * width + c].ToString())))
                    return Fail("Kết quả chưa khớp tại " + where + ".");
                if (pattern != null && !Regex.IsMatch(Regex.Replace(formula, "\"[^\"]*\"", "").Replace("$", "").Replace(" ", ""), pattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                    return Fail("Kiểm tra lại hàm và tham chiếu tại " + where + ".");
                if (a.Int("sequence") is int first && (v == null || !double.TryParse(Com.Str(v), out double number) || number != first + r * width + c))
                    return Fail("Dãy số chưa đúng tại " + where + ".");
            }
        return Ok();
    }

    private static object FindSheet(object book, string name)
    {
        dynamic wb = book;
        try { return wb.Worksheets[name]; }
        catch (Exception ex) when (!Com.IsBusy(ex))
        {
            return ExcelRequirementChecks.Sheets(book).FirstOrDefault(s => Same(((dynamic)s).Name, name));
        }
    }

    // R1C1 retains absolute references and adjusts relative references when copied.
    private static bool Copied(object workbook, object worksheet, CheckArgs a)
    {
        dynamic sourceSheet = FindSheet(workbook, a.Str("sourceSheet", a.Str("sheet")));
        if (sourceSheet == null) return false;
        dynamic source = sourceSheet.Range[a.Str("source")], dest = ((dynamic)worksheet).Range[a.Str("range")];
        int h = source.Rows.Count, w = source.Columns.Count;
        if (dest.Rows.Count % h != 0 || dest.Columns.Count % w != 0) return false;
        bool formula = a.Str("mode") == "copyFormula", anyFormula = false;
        object src = source.FormulaR1C1, dst = dest.FormulaR1C1;
        for (int i = 0; i < dest.Rows.Count; i++)
        for (int j = 0; j < dest.Columns.Count; j++)
        {
            dynamic x = source.Cells[i % h + 1, j % w + 1], y = dest.Cells[i + 1, j + 1];
            if (formula)
            {
                bool expected = Com.True((object)x.HasFormula);
                if (expected != Com.True((object)y.HasFormula) || !Same(At(src,i%h,j%w), At(dst,i,j))) return false;
                if (a.Bool("numberFormat") == true && !Same((object)x.NumberFormat, (object)y.NumberFormat)) return false;
                anyFormula |= expected;
            }
            else
            {
                if (!Same((object)x.NumberFormat, (object)y.NumberFormat) ||
                    x.Font.Name != y.Font.Name || x.Font.Size != y.Font.Size || x.Font.Bold != y.Font.Bold ||
                    x.Font.Italic != y.Font.Italic || x.Font.Color != y.Font.Color || x.Font.Underline != y.Font.Underline ||
                    x.Interior.Color != y.Interior.Color || x.Interior.Pattern != y.Interior.Pattern ||
                    x.HorizontalAlignment != y.HorizontalAlignment || x.VerticalAlignment != y.VerticalAlignment ||
                    x.WrapText != y.WrapText) return false;
            }
        }
        return !formula || anyFormula;
    }

    private static CheckResult Sheet(dynamic book, CheckArgs a)
    {
        string name = a.Str("sheet"), mode = a.Str("mode"), addr = a.Str("range");
        if (mode is "saved" or "saveAs")
        {
            string file = Com.Str((object)book.FullName);
            if (!Com.True((object)book.Saved) || !File.Exists(file)) return Fail("Nhấn Ctrl+S để lưu các thay đổi của bước này.");
            using var hash = System.Security.Cryptography.SHA256.Create();
            using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            return Check(!Same(BitConverter.ToString(hash.ComputeHash(stream)).Replace("-", ""), a.Str("original")), "Tệp vẫn giống bài gốc. Hãy lưu thay đổi trước khi kiểm tra.");
        }
        object primary = book;
        if (a.Str("workbook") is string companion)
        {
            string folder = Com.Str((object)book.Path);
            book = Items((object)book.Application.Workbooks).FirstOrDefault(candidate =>
                Same((object)candidate.Name, companion) && Same((object)candidate.Path, folder));
            if (book == null) return Fail("Mở và lưu " + companion + " trong thư mục bài làm rồi chấm lại bước này.");
        }
        dynamic ws = FindSheet((object)book, name);
        if (mode == "absent") return Check(ws == null, "Trang tính " + name + " vẫn còn.");
        if (ws == null) return Fail("Chưa tìm thấy trang tính " + name + ".");
        string msg = "Chưa đúng yêu cầu trên trang tính " + name + " " + addr + ".";
        switch (mode)
        {
            case "copyFormula":
            case "copyFormat":
                return Check(Copied((object)book, (object)ws, a), msg);
            case "comment":
                dynamic comment = ws.Range[addr].Comment, original = ws.Range[a.Str("source")].Comment;
                return Check(comment != null && original != null && Same((object)comment.Text(), (object)original.Text()), msg);
            case "widths":
                object measured = ws.Range[addr].ColumnWidth;
                return Check(measured != null && measured is not DBNull && Math.Abs(Com.Dbl(measured) - ws.Range[a.Str("source")].ColumnWidth) < .1, msg);
            case "records": return Records((object)ws, a, msg);
            case "allVisible":
                return Check(Items((object)book.Worksheets).All(t => t.Visible == -1), msg);
            case "tabs":
                var colors = Items((object)book.Worksheets).Select(t =>
                    t.Tab.ColorIndex == -4142 ? -1 : Com.Int((object)t.Tab.Color)).ToArray();
                return Check(colors.Length >= (a.Int("min") ?? 1) && !colors.Contains(-1) &&
                    (a.Bool("same") == true ? colors.Distinct().Count() == 1 : colors.Distinct().Count() == colors.Length), msg);
            case "style":
                try { return Check(Same((object)book.Styles[a.Str("style")].Name, a.Str("style")), msg); }
                catch (System.Runtime.InteropServices.COMException ex) when (!Com.IsBusy(ex)) { return Fail(msg); }
            case "break":
                if (ws.Rows[a.Int("row").Value].PageBreak == -4135) return Ok();
                return Fail(msg);
            case "empty": return Check(Com.Dbl((object)book.Application.WorksheetFunction.CountA(ws.Range[addr])) == 0, msg);
            case "exists": return Ok();
            case "last": return Check(ws.Index == book.Sheets.Count, msg);
            case "after":
            case "before":
                dynamic other = FindSheet((object)book, a.Str("other"));
                return Check(other != null && ws.Index == other.Index + (mode == "after" ? 1 : -1), msg);
            case "named":
                foreach (dynamic item in book.Names)
                    if (Same(Com.Str((object)item.Name).Split('!').Last(), a.Str("name")))
                    {
                        dynamic target = item.RefersToRange;
                        return Check(Same((object)target.Worksheet.Name, name) && Same((object)target.Address, (object)ws.Range[addr].Address), msg);
                    }
                return Fail("Thiếu tên vùng " + a.Str("name") + ".");
            case "table":
                foreach (dynamic table in ws.ListObjects)
                {
                    if (addr != null && !Same((object)table.Range.Address, (object)ws.Range[addr].Address)) continue;
                    if (a.Str("style") is string style)
                    {
                        object applied=table.TableStyle;
                        if(applied==null || !Same(applied is string ? applied : (object)((dynamic)applied).Name,style))continue;
                    }
                    if (a.Bool("headers") is bool headers && Com.True((object)table.ShowHeaders) != headers) continue;
                    return Ok();
                }
                return Fail("Chưa có bảng đúng vùng và định dạng trên " + name + " " + addr + ".");
            case "merged":
                dynamic block = ws.Range[addr];
                return Check(Com.True((object)block.MergeCells) && Same((object)block.Cells[1, 1].MergeArea.Address, (object)block.Address), msg);
            case "same":
                dynamic fromSheet = a.Str("sourceSheet") is string originalName ? FindSheet(primary, originalName) : ws;
                if (fromSheet == null) return Fail(msg);
                dynamic src = fromSheet.Range[a.Str("from")], dst = ws.Range[addr];
                object values = src.Value2, copy = dst.Value2;
                bool transpose = a.Bool("transpose") == true, populated = false;
                int h = src.Rows.Count, w = src.Columns.Count;
                if (dst.Rows.Count != (transpose ? w : h) || dst.Columns.Count != (transpose ? h : w)) return Review("Cần kiểm tra kích thước vùng sao chép.");
                for (int i = 0; i < h; i++) for (int j = 0; j < w; j++)
                    {
                        object v = At(values, i, j); populated |= v != null;
                        if (!Same(v, At(copy, transpose ? j : i, transpose ? i : j))) return Fail(msg);
                    }
                return Check(populated, msg);
            case "lastCell":
                dynamic last = ws.Cells.SpecialCells(11);
                return Check(Same((object)book.ActiveSheet.Name, name) && Same((object)book.Application.ActiveCell.Address, (object)last.Address), msg);
            case "choice":
                string yes = Norm((object)ws.Cells[a.Int("row").Value, 12].Value2);
                string no = Norm((object)ws.Cells[a.Int("row").Value, 13].Value2);
                bool Marked(string v, string digit) => Same(v, "x") || v == "✓" || v == "✔" || v == digit;
                return Check(a.Bool("yes") == true ? Marked(yes, "1") && no.Length == 0 : Marked(no, "0") && yes.Length == 0,
                    "Đánh dấu X vào đúng một cột 1 hoặc 0 tại dòng " + a.Int("row") + ".");
            case "commentFormat":
                var cells = a.List("cells");
                return Check(cells.Count > 0 && cells.All(cell => Com.True((object)ws.Range[cell].Font.Italic)), msg);
            case "sameTabs":
                int? firstColor = null;
                foreach (string tab in a.List("tabs"))
                {
                    dynamic member = FindSheet((object)book, tab);
                    if (member == null || member.Tab.ColorIndex == -4142) return Fail(msg);
                    int color = Com.Int((object)member.Tab.Color);
                    if (firstColor.HasValue && firstColor.Value != color) return Fail(msg);
                    firstColor = color;
                }
                return Check(firstColor.HasValue, msg);
            case "format":
                dynamic originalSheet = FindSheet((object)book, a.Str("sourceSheet", name));
                if (originalSheet == null) return Fail(msg);
                dynamic sample = originalSheet.Range[a.Str("source")], dest = ws.Range[addr];
                foreach (var key in new[]{"NumberFormat","Font.Name","Font.Size","Font.Bold","Font.Italic","Font.Color",
                    "Font.Underline","Interior.Color","Interior.Pattern","HorizontalAlignment","VerticalAlignment","WrapText"})
                {
                    object expected = MosRequirementChecks.Read((object)sample, key);
                    object current = MosRequirementChecks.Read((object)dest, key);
                    if (current == null || current is DBNull || !Same(expected, current)) return Fail(msg + " Kiểm tra " + key + ".");
                }
                return Ok();
            case "columnWidths":
                dynamic copyFrom = FindSheet((object)book, a.Str("sourceSheet"));
                if (copyFrom == null) return Fail(msg);
                dynamic columns = ws.Range[addr].Columns;
                for (int j = 1; j <= columns.Count; j++)
                    if (Math.Abs(columns[j].ColumnWidth - copyFrom.Range[addr].Columns[j].ColumnWidth) > .1) return Fail(msg);
                return Ok();
            case "caseText":
                bool any = false;
                foreach (object v in (Array)ws.Range[addr].Value2)
                {
                    string val = Com.Str(v);
                    if (val.IndexOf(a.Str("before"), StringComparison.Ordinal) >= 0) return Fail(msg);
                    any |= val.IndexOf(a.Str("after"), StringComparison.Ordinal) >= 0;
                }
                return Check(any, msg);
            case "goto":
                dynamic selection = book.Application.Selection;
                return Check(Same((object)book.ActiveSheet.Name, name) && Same((object)selection.Address, (object)ws.Range[addr].Address), msg);
            case "sparks":
                dynamic groups = ws.Range[addr].SparklineGroups;
                foreach (dynamic g in groups)
                    if (Same((object)g.Location.Address, (object)ws.Range[addr].Address) && g.Type == a.Int("style").Value &&
                        Com.Str((object)g.SourceData).Replace("$", "").Split('!').Last().Equals(a.Str("from"), StringComparison.OrdinalIgnoreCase)) return Ok();
                return Fail(msg);
            case "object":
                int found = 0;
                int ordinal = 0;
                foreach (dynamic shape in Items((object)ws.Shapes))
                {
                    if (shape.Type != a.Int("kind").Value) continue;
                    ordinal++;
                    if (a.Int("index") is int position && ordinal != position) continue;
                    if (a.Bool("pie") == true && !new[] { 5, -4102, 68, 69, 70, 71 }.Contains((int)shape.Chart.ChartType)) continue;
                    if (a.Str("title") is string title && !Same((object)shape.Title, title)) continue;
                    if (a.Str("alt") is string alt && !Same((object)shape.AlternativeText, alt)) continue;
                    if (a.Dbl("width") is double width && Math.Abs(shape.Width - width * 72) > 2) continue;
                    if (a.Dbl("height") is double height && Math.Abs(shape.Height - height * 72) > 2) continue;
                    if (addr != null)
                    {
                        dynamic area = ws.Range[addr];
                        if (Math.Abs(shape.Top - area.Top) > 4 || Math.Abs(shape.Left - area.Left) > 4) continue;
                        if (addr.Contains(":") && (Math.Abs(shape.Width - area.Width) > 5 || Math.Abs(shape.Height - area.Height) > 5)) continue;
                    }
                    found++;
                }
                return Check(found >= (a.Int("min") ?? 1), msg);
            case "chartSheet":
                foreach (dynamic chart in Items((object)book.Charts)) if (Same((object)chart.Name, a.Str("name"))) return Ok();
                return Fail(msg);
            case "conditional":
                foreach (dynamic cf in Items((object)ws.Range[addr].FormatConditions))
                {
                    if (cf.Type != a.Int("kind").Value) continue;
                    if (a.Bool("green")==true && !IsGreen(Com.Int((object)cf.BarColor.Color))) continue;
                    if (a.Str("condition") is string expected)
                    {
                        // Across several columns, each row must use its own value in the same score column.
                        string formula=Regex.Replace(Com.Str((object)cf.Formula1),@"[\s()]","").TrimStart('=');
                        if (!Same(formula,"$"+expected)) continue;
                    }
                    if (a.Str("substring") is string substring && (!Same((object)cf.Text, substring) || cf.TextOperator != a.Int("where").Value)) continue;
                    if (a.Int("operator") is int op && cf.Operator != op) continue;
                    if (a.Str("value2") is string v2 && !Same(Com.Str((object)cf.Formula2).TrimStart('='), v2)) continue;
                    if (a.Int("fill") is int color && cf.Interior.Color != color) continue;
                    if (a.Int("font") is int font && cf.Font.Color != font) continue;
                    if (a.Int("icon") is int icon && cf.IconSet.ID != icon) continue;
                    if (a.Int("bar") is int bar && cf.BarFillType != bar) continue;
                    if (a.Str("value") is string limit && !Same(Com.Str((object)cf.Formula1).TrimStart('='), limit)) continue;
                    if (a.Int("above") is int above && cf.AboveBelow != above) continue;
                    dynamic area = book.Application.Intersect(cf.AppliesTo, ws.Range[addr]);
                    if (area != null && area.Cells.Count == ws.Range[addr].Cells.Count) return Ok();
                }
                return Fail(msg);
            case "subtotal":
                if (a.Int("groupBy")!=null) return Check(Subtotals((object)ws,a),msg);
                object expressions = ws.Range[addr].Formula;
                if (expressions is not Array matrix) return Fail(msg);
                int totals = 0;
                foreach (object val in matrix)
                    if (Com.Str(val).StartsWith("=SUBTOTAL(" + a.Int("function") + ",", StringComparison.OrdinalIgnoreCase)) totals++;
                return Check(totals >= 2, msg);
            case "chart":
                foreach (dynamic co in ws.ChartObjects())
                {
                    dynamic chart = co.Chart;
                    if (a.Int("palette") is int palette && chart.ChartColor != palette) continue;
                    if (a.Int("axisFont") is int size && (!Com.True((object)chart.Axes(1).HasTitle) ||
                        !Com.True((object)chart.Axes(2).HasTitle) || chart.Axes(1).AxisTitle.Font.Size!=size || chart.Axes(2).AxisTitle.Font.Size!=size)) continue;
                    if (a.Bool("orange")==true && !Items((object)chart.SeriesCollection()).Any(series =>
                    {
                        if(!Same((object)series.Name,a.Str("series")) || !IsOrange(Com.Int((object)series.Format.Fill.ForeColor.RGB)))return false;
                        // SERIES(name, categories, values, order). The requested range must supply TOTAL itself.
                        string formula=Com.Str((object)series.Formula).Replace("$","").Replace("'","");
                        return Regex.IsMatch(formula,@",\s*"+Regex.Escape(name+"!"+addr)+@",\s*\d+\s*\)$",RegexOptions.IgnoreCase);
                    })) continue;
                    if (a.Bool("percent")==true && !Items((object)chart.SeriesCollection()).Any(series =>
                        Com.True((object)series.HasDataLabels) && Com.True((object)series.DataLabels().ShowPercentage))) continue;
                    if (a.Int("decimals") == 0 && Regex.IsMatch(Com.Str((object)chart.Axes(2).TickLabels.NumberFormat), @"\.[0#]")) continue;
                    if (a.Int("index") is int index && co.Index != index) continue;
                    if (a.Int("design") is int design && chart.ChartStyle != design) continue;
                    if (a.Int("plot") is int plot && chart.PlotBy != plot) continue;
                    if (a.Int("legend") is int pos && (!Com.True((object)chart.HasLegend) || chart.Legend.Position != pos)) continue;
                    if (a.Str("x") is string xTitle && (!Com.True((object)chart.Axes(1).HasTitle) || !Same((object)chart.Axes(1).AxisTitle.Text, xTitle))) continue;
                    if (a.Str("y") is string yTitle && (!Com.True((object)chart.Axes(2).HasTitle) || !Same((object)chart.Axes(2).AxisTitle.Text, yTitle))) continue;
                    if (a.Int("units") is int units && chart.Axes(2).DisplayUnit != units) continue;
                    if (a.Int("max") is int max && (chart.Axes(2).MaximumScale != max || chart.Axes(2).MinimumScale != 0 || chart.Axes(2).MajorUnit != a.Int("step").Value)) continue;
                    if (a.Str("series") is string series && !Items((object)chart.SeriesCollection()).Any(s => Same((object)s.Name, series))) continue;
                    if (a.Int("style") is int kind && chart.ChartType != kind) continue;
                    if (a.Str("title") is string title && (!Com.True((object)chart.HasTitle) || !Same((object)chart.ChartTitle.Text, title))) continue;
                    if (a.Int("count") is int count && chart.SeriesCollection().Count != count) continue;
                    if (addr != null)
                    {
                        string formulas = string.Join(" ", MosRequirementChecks.Items((object)chart.SeriesCollection()).Select(s => Com.Str((object)((dynamic)s).Formula))).Replace("$", "");
                        if (!addr.Split(',').All(part => formulas.Contains(part, StringComparison.OrdinalIgnoreCase))) continue;
                    }
                    return Ok();
                }
                return Fail(msg);
            case "sort":
                object data = ws.Range[addr].Value2;
                if (data is not Array array) return Fail(msg);
                bool distinct = false;
                for (int i = 1; i < array.GetLength(0); i++)
                {
                    object v = At(data, i - 1, 0), next = At(data, i, 0);
                    if (v == null || next == null) return Fail(msg);
                    int cmp = v is double x && next is double y ? x.CompareTo(y) : string.Compare(Norm(v), Norm(next), true, CultureInfo.GetCultureInfo("vi-VN"));
                    if (a.Bool("desc") == true ? cmp < 0 : cmp > 0) return Fail(msg);
                    distinct |= cmp != 0;
                }
                return Check(distinct, msg);
        }
        return Review("Cần đối chiếu " + name + ".");
    }


    // Compare a contiguous result with the original records, including duplicates.
    // Sorting uses independent keys so ties can be kept in any valid order.
    private static CheckResult Records(object sheet, CheckArgs a, string message)
    {
        dynamic ws = sheet;
        string address = a.Str("range");
        dynamic scope = address == null ? ws.UsedRange : ws.Range[address];
        if (scope.Cells.CountLarge > 500000) return Review("Thu hẹp vùng dữ liệu cần kiểm tra.");
        object raw = scope.Value2;
        if (raw is not Array rows) return Fail(message);
        var records = a.Get("records").Value;
        int height = records.GetArrayLength(), width = records[0].GetArrayLength();
        var columns = a.List("sort").Select(int.Parse).ToArray();
        var custom = a.List("order");
        bool Sorted(int r, int c)
        {
            foreach (int key in columns)
            {
                int offset = c + Math.Abs(key) - 1;
                object x = At(rows, r - 1, offset), y = At(rows, r, offset);
                int cmp;
                if (key == columns[0] && custom.Count > 0)
                {
                    int l = custom.FindIndex(s => Same(s, x)), h = custom.FindIndex(s => Same(s, y));
                    cmp = (l < 0 ? custom.Count : l).CompareTo(h < 0 ? custom.Count : h);
                }
                else cmp = x is double d && y is double f ? d.CompareTo(f) : string.Compare(Norm(x), Norm(y), true, CultureInfo.GetCultureInfo("vi-VN"));
                if (cmp != 0) return key > 0 ? cmp < 0 : cmp > 0;
            }
            return true;
        }
        if (a.Bool("filtered") == true)
        {
            if (!Com.True((object)ws.FilterMode)) return Fail(message);
            var remaining = records.EnumerateArray().ToList();
            for (int r = 0; r < rows.GetLength(0); r++)
            {
                if (Com.True((object)scope.Rows[r + 1].Hidden)) continue;
                int idx = remaining.FindIndex(record => Matches(At(rows, r, 0), record[0]));
                if (idx < 0) return Fail(message);
                remaining.RemoveAt(idx);
            }
            return Check(remaining.Count == 0, message);
        }
        var byFirst = records.EnumerateArray().GroupBy(r => r[0].ValueKind == JsonValueKind.Number ? Norm(r[0].GetDouble()) : Norm(r[0].ToString()), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => g.ToList(), StringComparer.OrdinalIgnoreCase);
        var keys = new HashSet<string>(a.List("keys").Select(k => k.EndsWith(".0") ? k.Substring(0, k.Length - 2) : k), StringComparer.OrdinalIgnoreCase);
        int endRow = rows.GetLength(0) - height, endCol = rows.GetLength(1) - width;
        for (int start = 0; start <= endRow; start++)
            for (int col = 0; col <= endCol; col++)
            {
                if (!byFirst.ContainsKey(Norm(At(rows, start, col)))) continue;
                if (a.Bool("isolated") == true && (start > 0 && keys.Contains(Norm(At(rows, start - 1, col))) || start < endRow && keys.Contains(Norm(At(rows, start + height, col))))) continue;
                var taken = new HashSet<JsonElement>();
                for (int j = 0; j < height; j++)
                {
                    int r = start + j;
                    if (j > 0 && !Sorted(r, col)) break;
                    if (!byFirst.TryGetValue(Norm(At(rows, r, col)), out var choices)) break;
                    bool match = false;
                    foreach (var choice in choices)
                    {
                        if (taken.Contains(choice)) continue;
                        bool same = true;
                        for (int k = 0; k < width; k++)
                            if (!Matches(At(rows, r, col + k), choice[k]) && !Same(At(rows, r, col + k), choice[k].ToString())) { same = false; break; }
                        if (same) { taken.Add(choice); match = true; break; }
                    }
                    if (!match) break;
                }
                if (taken.Count == height) return Ok();
            }
        return Fail(message);
    }

    private static CheckResult Output(dynamic doc, CheckArgs a)
    {
        string dir = Com.Str((object)doc.Path), name = a.Str("name");
        if (!Directory.Exists(dir)) return Review("Cần mở thư mục bài làm để kiểm tra tệp xuất.");
        bool student = a.Str("folder") == "student";
        var folders = student ? StudentFolders(dir) : new[] { dir };
        foreach (string file in folders.SelectMany(folder => Directory.EnumerateFiles(folder)))
        {
            string leaf = Path.GetFileName(file);
            if ((File.GetAttributes(file) & FileAttributes.ReparsePoint) != 0 || leaf.StartsWith("~$") || !Same(leaf, name) && !(name.StartsWith("*.") && Same(Path.GetExtension(file), name.Substring(1)))) continue;
            using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            if (stream.Length < 16) continue;
            if (a.Str("original") is string original)
            {
                using var hash = System.Security.Cryptography.SHA256.Create();
                if (Same(BitConverter.ToString(hash.ComputeHash(stream)).Replace("-", ""), original)) continue;
                stream.Position = 0;
            }
            if (name.EndsWith(".doc", StringComparison.OrdinalIgnoreCase) || name.EndsWith(".xls", StringComparison.OrdinalIgnoreCase))
            {
                byte[] prefix = new byte[8]; stream.Read(prefix, 0, 8);
                if (BitConverter.ToString(prefix) != "D0-CF-11-E0-A1-B1-1A-E1") continue;
            }
            if (name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
            {
                var bytes = new byte[5]; stream.Read(bytes, 0, 5);
                if (System.Text.Encoding.ASCII.GetString(bytes) != "%PDF-") continue;
            }
            if (new[] { ".docx", ".xlsx", ".ppsx", ".xps" }.Contains(Path.GetExtension(file).ToLowerInvariant()))
            {
                try
                {
                    using var z = new System.IO.Compression.ZipArchive(stream);
                    if (z.GetEntry("[Content_Types].xml") == null) continue;
                    string ext = Path.GetExtension(file).ToLowerInvariant();
                    if (ext == ".xps")
                    {
                        if (!z.Entries.Any(e => e.FullName.EndsWith(".fpage", StringComparison.OrdinalIgnoreCase))) continue;
                    }
                    else
                    {
                        var (part, mime) = ext switch
                        {
                            ".docx" => ("word/document.xml", "wordprocessingml.document.main+xml"),
                            ".xlsx" => ("xl/workbook.xml", "spreadsheetml.sheet.main+xml"),
                            _ => ("ppt/presentation.xml", "presentationml.slideshow.main+xml")
                        };
                        if (z.GetEntry(part) == null) continue;
                        if (a.Bool("image") == true && !z.Entries.Any(e => e.FullName.StartsWith("word/media/") && e.Length > 0)) continue;
                        using var reader = new StreamReader(z.GetEntry("[Content_Types].xml").Open());
                        if (!reader.ReadToEnd().Contains(mime)) continue;
                    }
                }
                catch (InvalidDataException) { continue; }
            }
            return Ok();
        }
        return Fail("Chưa tìm thấy " + name + (student ? " trong thư mục T2_HOTEN_MSSV của câu 1." : " trong thư mục bài làm."));
    }

    private static IEnumerable<dynamic> Items(object collection) => MosRequirementChecks.Items(collection);
    private static string SlideText(object s)
    {
        dynamic slide = s;
        var lines = new List<string>();
        foreach (dynamic shape in Items((object)slide.Shapes))
            if (Com.True((object)shape.HasTextFrame)) lines.Add(Norm((object)shape.TextFrame.TextRange.Text));
        return string.Join(" ", lines);
    }
    private static bool LinkTo(object deck, object slide, int n, string label = null)
    {
        dynamic doc = deck, current = slide;
        if (doc.Slides.Count < n) return false;
        dynamic target = doc.Slides[n];
        foreach (dynamic link in Items((object)current.Hyperlinks))
        {
            if (Norm((object)link.Address).Length != 0) continue;
            string[] parts = Com.Str((object)link.SubAddress).Split(',');
            if (parts[0] != Com.Str((object)target.SlideID) && !(parts.Length == 1 && (parts[0] == n.ToString() || Same(parts[0], (object)target.Name)))) continue;
            if (label == null || Same((object)link.TextToDisplay, label)) return true;
        }
        return false;
    }
    private static CheckResult Slides(dynamic doc, CheckArgs a)
    {
        int count = doc.Slides.Count, need = a.Int("count") ?? 1;
        string msg = "Kiểm tra lại " + a.Str("label", "nội dung và thiết lập trình chiếu") + ".";
        if (count < need) return Fail("Bài cần ít nhất " + need + " slide.");
        int offset = a.Bool("outline") == true && SlideText((object)doc.Slides[1]).Contains("Bài giảng Powerpoint", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
        int index = (a.Int("slide") ?? 1) + offset;
        if (index > count) return Fail("Thiếu slide " + index + ".");
        dynamic s = doc.Slides[index];
        switch (a.Str("mode"))
        {
            case "cover":
                var lines = a.List("texts");
                if (s.Layout != a.Int("layout").Value || !Com.True((object)s.Shapes.HasTitle) ||
                    !Same((object)s.Shapes.Title.TextFrame.TextRange.Text, lines[0])) return Fail(msg);
                foreach (dynamic placeholder in Items((object)s.Shapes.Placeholders))
                {
                    if (placeholder.PlaceholderFormat.Type != 4) continue;
                    string subtitle = Com.Str((object)placeholder.TextFrame.TextRange.Text);
                    var parts = subtitle.Split(new[] { '\r','\n' }, StringSplitOptions.RemoveEmptyEntries);
                    if (parts.Length == 2 && Same(parts[0], lines[1]) && Same(parts[1], lines[2])) return Ok();
                }
                return Fail(msg);
            case "topic":
                string text = SlideText((object)s);
                return Check((a.Bool("exact") != true || count == need) && a.List("texts").All(t => text.Contains(t, StringComparison.OrdinalIgnoreCase)) &&
                    (a.Int("layout") == null || s.Layout == a.Int("layout").Value) && text.Length >= (a.Int("length") ?? 0), msg);
            case "master":
                dynamic title = doc.SlideMaster.Shapes.Title, font = title.TextFrame.TextRange.Font;
                return Check(Same((object)font.Name, "Arial") && font.Size == 44 && Com.True((object)font.Bold) && Com.True((object)title.Line.Visible), msg);
            case "outline":
                int j = offset;
                foreach (string heading in a.List("texts"))
                    if (++j > count || !Com.True((object)doc.Slides[j].Shapes.HasTitle) ||
                        !Same((object)doc.Slides[j].Shapes.Title.TextFrame.TextRange.Text, heading))
                        return Fail("Thiếu tiêu đề đúng vị trí ở slide " + j + ".");
                return Ok();
            case "times":
                int k = 0;
                foreach (string time in a.List("times"))
                {
                    dynamic tr = doc.Slides[++k].SlideShowTransition;
                    if (!Com.True((object)tr.AdvanceOnTime) || Math.Abs(tr.AdvanceTime - int.Parse(time)) > .1) return Fail("Kiểm tra thời gian tự chuyển slide " + k + ".");
                }
                return Check(count == need, msg);
            case "layoutProperty":
                foreach (dynamic layout in Items((object)doc.SlideMaster.CustomLayouts))
                {
                    if (!a.List("names").Any(name => Same(name, (object)layout.Name))) continue;
                    switch (a.Str("property"))
                    {
                        case "texture":
                            dynamic fill = layout.Background.Fill;
                            if (fill.Type == 4 && (fill.PresetTexture == 5 ||
                                fill.PresetTexture == -2 && HasWaterDroplets((object)doc,(string)layout.Name))) return Ok();
                            break;
                        case "footer":
                            string content = SlideText((object)layout);
                            if (!content.Contains("Trung Tâm Tin Học", StringComparison.OrdinalIgnoreCase)) continue;
                            var placeholders = Items((object)layout.Shapes.Placeholders).Select(p => (int)p.PlaceholderFormat.Type).ToList();
                            if (placeholders.Contains(13) && placeholders.Contains(16)) return Ok();
                            break;
                        case "animation":
                            if (layout.TimeLine.MainSequence.Count > 0) return Ok();
                            break;
                        case "buttons":
                            double mid = doc.PageSetup.SlideWidth / 2.0, y = doc.PageSetup.SlideHeight / 2.0;
                            var shapes = Items((object)layout.Shapes).Where(sh => sh.Top > y).ToList();
                            if (shapes.Any(sh => sh.Left > mid && sh.ActionSettings[1].Action == 1) &&
                                shapes.Any(sh => sh.Left < mid && sh.ActionSettings[1].Action == 2)) return Ok();
                            break;
                    }
                }
                return Fail(msg);
            case "media":
                foreach (dynamic sh in Items((object)s.Shapes))
                {
                    if (sh.Type != 16 || sh.MediaType != a.Int("media").Value) continue;
                    if (a.Bool("left") == true && sh.Left + sh.Width / 2 >= doc.PageSetup.SlideWidth / 2) continue;
                    if (a.Bool("auto") != true) return Ok();
                    dynamic play = sh.AnimationSettings.PlaySettings;
                    if (Com.True((object)play.PlayOnEntry) && (a.Bool("hide") != true || Com.True((object)play.HideWhileNotPlaying))) return Ok();
                }
                return Fail(msg);
            case "layout":
                foreach (string number in a.List("slides"))
                {
                    int pos = int.Parse(number) + offset;
                    if (pos > count) return Fail(msg);
                    dynamic item = doc.Slides[pos];
                    if (item.Layout != a.Int("layout").Value && !Same((object)item.CustomLayout.Name, a.Str("name"))) return Fail("Sai bố cục slide " + pos + ".");
                }
                return Ok();
            case "web":
                foreach (dynamic link in Items((object)s.Hyperlinks))
                    if (Uri.TryCreate(Com.Str((object)link.Address), UriKind.Absolute, out var uri) && Same(uri.Host, a.Str("host")) && Same((object)link.TextToDisplay, a.Str("text"))) return Ok();
                return Fail(msg);
            case "return":
                if (count < 3 + offset) return Fail(msg);
                for (int n = 2; n <= 3; n++)
                {
                    dynamic source = doc.Slides[n + offset];
                    if (!Com.True((object)source.Shapes.HasTitle) ||
                        !LinkTo((object)doc, (object)source, 1 + offset, Norm((object)source.Shapes.Title.TextFrame.TextRange.Text))) return Fail(msg);
                }
                return Ok();
            case "links":
                var labels = a.List("labels");
                var targets = a.List("destinations");
                for (int i = 0; i < labels.Count; i++)
                {
                    int dest = targets.Count == 0 ? index + i + 1 : int.Parse(targets[i]) + offset;
                    if (!LinkTo((object)doc, (object)s, dest, labels[i])) return Fail("Thiếu liên kết đến slide " + dest + ".");
                }
                if (a.Bool("end") != true) return Ok();
                foreach (dynamic sh in Items((object)s.Shapes))
                {
                    if (!Com.True((object)sh.HasTextFrame)) continue;
                    dynamic txt = sh.TextFrame.TextRange;
                    if (!Norm((object)txt.Text).Contains("Kết thúc", StringComparison.OrdinalIgnoreCase)) continue;
                    if (sh.ActionSettings[1].Action == 6) return Ok();
                    dynamic end = txt.Find("Kết thúc");
                    if (end != null && end.ActionSettings[1].Action == 6) return Ok();
                }
                return Fail(msg);
            case "ink":
                return Check(Items((object)s.Shapes).Count(shape => shape.Type == 22 || shape.Type == 23) >= 2, msg);
            case "all":
                for (int n = 1; n <= count; n++)
                {
                    dynamic slide = doc.Slides[n];
                    string why = "Slide " + n + ". " + msg;
                    switch (a.Str("test"))
                    {
                        case "transition": if (slide.SlideShowTransition.EntryEffect == 0) return Fail(why); break;
                        case "background":
                            dynamic fill = slide.Background.Fill;
                            if (fill.Type == 1 && fill.ForeColor.RGB == 16777215) return Fail(why); break;
                        case "footer":
                            dynamic f = slide.HeadersFooters;
                            if (n == 1)
                            {
                                if (Com.True((object)f.SlideNumber.Visible) || Com.True((object)f.Footer.Visible) || Com.True((object)f.DateAndTime.Visible)) return Fail(why);
                            }
                            else if (!Com.True((object)f.SlideNumber.Visible) || !Com.True((object)f.Footer.Visible) || !Com.True((object)f.DateAndTime.Visible) ||
                                Com.True((object)f.DateAndTime.UseFormat) || Norm((object)f.Footer.Text) == "" || Norm((object)f.DateAndTime.Text) == "") return Fail(why);
                            break;
                        case "buttons":
                            if (n > 1 && Items((object)slide.Shapes).Concat(Items((object)slide.CustomLayout.Shapes)).Concat(Items((object)slide.Master.Shapes))
                                .Count(sh => sh.ActionSettings[1].Action >= 1 && sh.ActionSettings[1].Action <= 5 ||
                                    sh.ActionSettings[1].Action == 7 && Norm((object)sh.ActionSettings[1].Hyperlink.Address) == "" &&
                                    Norm((object)sh.ActionSettings[1].Hyperlink.SubAddress) != "") < 5) return Fail(why); break;
                        case "animate":
                            if (n == 1) break;
                            var entered = new HashSet<int>();
                            var exited = new HashSet<int>();
                            foreach (dynamic effect in Items((object)slide.TimeLine.MainSequence))
                            {
                                if (Com.True((object)effect.Exit)) exited.Add(effect.Shape.Id);
                                else entered.Add(effect.Shape.Id);
                            }
                            if (entered.Count == 0 || Items((object)slide.Shapes).Any(sh =>
                                !entered.Contains((int)sh.Id) || !exited.Contains((int)sh.Id))) return Fail(why);
                            break;
                    }
                }
                return Ok();
        }
        return Review(msg);
    }

    // Word's own page rendering is compared with low-resolution ink maps of the
    // teacher's PDF. Use two tests so a large matching background cannot mask
    // absent text. Borderline comparisons remain pending for human inspection.
    private static CheckResult Layout(dynamic doc, CheckArgs a)
    {
        var expected = a.Get("pages").Value;
        doc.Repaginate();
        dynamic pages = doc.ActiveWindow.Panes[1].Pages;
        if (pages.Count != expected.GetArrayLength())
            return Fail("Số trang cần có theo mẫu là " + expected.GetArrayLength() + ".");
        int ambiguous = 0;
        for (int i = 0; i < expected.GetArrayLength(); i++)
        {
            var spec = new CheckArgs(expected[i]);
            int width = spec.Int("width").Value, height = width == 48 ? 64 : 48;
            byte[] ink = new byte[width * height * 3];
            using var input = new MemoryStream(Convert.FromBase64String(spec.Str("ink")));
            using var compressed = new System.IO.Compression.DeflateStream(input, System.IO.Compression.CompressionMode.Decompress);
            int pos = 0;
            while (pos < ink.Length)
            {
                int n = compressed.Read(ink, pos, ink.Length - pos);
                if (n == 0) return Review("Thiếu dữ liệu đối chiếu PDF.");
                pos += n;
            }
            byte[] bits = pages[i + 1].EnhMetaFileBits;
            using var stream = new MemoryStream(bits);
            using var page = new System.Drawing.Imaging.Metafile(stream);
            if (Math.Abs((double)page.Width / page.Height - spec.Dbl("ratio").Value) > .02)
                return Fail("Kiểm tra khổ giấy và hướng trang " + (i + 1) + ".");
            using var bitmap = new Bitmap(width * 16, height * 16, System.Drawing.Imaging.PixelFormat.Format24bppRgb);
            using (var graphics = Graphics.FromImage(bitmap))
            {
                graphics.Clear(Color.White);
                graphics.DrawImage(page, 0, 0, bitmap.Width, bitmap.Height);
            }
            var data = bitmap.LockBits(new Rectangle(0, 0, bitmap.Width, bitmap.Height), System.Drawing.Imaging.ImageLockMode.ReadOnly, bitmap.PixelFormat);
            int stride = data.Stride;
            var pixels = new byte[stride * bitmap.Height];
            try { System.Runtime.InteropServices.Marshal.Copy(data.Scan0, pixels, 0, pixels.Length); }
            finally { bitmap.UnlockBits(data); }
            var actual = new int[ink.Length];
            for (int y = 0; y < bitmap.Height; y++)
                for (int x = 0; x < bitmap.Width; x++)
                {
                    int k = (y / 16 * width + x / 16) * 3;
                    int b = y * stride + x * 3;
                    for (int ch = 0; ch < 3; ch++) actual[k + ch] += 255 - pixels[b + 2 - ch];
                }
            double diff = 0, total = 0, edge = 0, contrast = 0;
            for (int k = 0; k < ink.Length; k++)
            {
                actual[k] = (actual[k] + 128) / 256;
                diff += Math.Abs(actual[k] - ink[k]); total += Math.Max(ink[k], actual[k]);
                void Compare(int other)
                {
                    int left = ink[k] - ink[other], right = actual[k] - actual[other];
                    edge += Math.Abs(left - right);
                    contrast += Math.Max(Math.Abs(left), Math.Abs(right));
                }
                if (k >= width * 3) Compare(k - width * 3);
                if (k % (width * 3) >= 3) Compare(k - 3);
            }
            double distance = diff / Math.Max(1, total), lines = edge / Math.Max(1, contrast);
            if (distance > .46 || lines > .70) return Fail("Bố cục hoặc nội dung trang " + (i + 1) + " khác nhiều so với PDF mẫu.");
            if (distance > .25 || lines > .40) ambiguous = i + 1;
        }
        return ambiguous == 0 ? Ok() : Review("Đối chiếu trang " + ambiguous + " với PDF. Kết quả có thể khác do phông chữ hoặc ngắt dòng.");
    }

    private static bool SortedTable(object document, CheckArgs a)
    {
        var expected = a.Get("rows").Value.EnumerateArray()
            .Select(row => row.EnumerateArray().Select(v => Norm(v.GetString())).ToArray()).ToList();
        int[] keys = a.List("keys").Select(int.Parse).ToArray();
        var culture = CultureInfo.GetCultureInfo("vi-VN");
        int Compare(string[] x, string[] y)
        {
            foreach (int key in keys)
            {
                int i = Math.Abs(key) - 1;
                int cmp = string.Compare(x[i], y[i], true, culture);
                if (cmp == 0) continue;
                // Word can order a space before a nonbreaking space followed by "(".
                // Norm folds both spaces, so allow the order without the parentheses too.
                int plain = string.Compare(x[i].Replace("(", ""), y[i].Replace("(", ""), true, culture);
                if (Math.Sign(cmp) != Math.Sign(plain)) return 0;
                return key < 0 ? -cmp : cmp;
            }
            return 0;
        }
        foreach (dynamic table in Items((object)((dynamic)document).Tables))
        {
            var xml = System.Xml.Linq.XDocument.Parse((string)table.Range.WordOpenXML);
            System.Xml.Linq.XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            var rows = xml.Descendants(w + "tbl").First().Elements(w + "tr")
                .Select(row => row.Elements(w + "tc").Take(expected[0].Length)
                    .Select(cell => Norm(string.Concat(cell.Descendants(w + "t").Select(t => t.Value)))).ToArray()).ToList();
            if (rows.Count != expected.Count || !rows[0].SequenceEqual(expected[0])) continue;
            var remaining = expected.Skip(1).ToList();
            for (int i = 1; i < rows.Count; i++)
            {
                int match = remaining.FindIndex(row => row.SequenceEqual(rows[i]));
                if (match < 0 || i > 1 && Compare(rows[i-1], rows[i]) > 0) return false;
                remaining.RemoveAt(match);
            }
            return true;
        }
        return false;
    }

    private static CheckResult Word(dynamic doc, CheckArgs a)
    {
        string msg = "Kiểm tra lại " + a.Str("label", "yêu cầu trong văn bản") + ".";
        int n = a.Int("n") ?? 1;
        switch (a.Str("mode"))
        {
            case "plainList":
                foreach (string fragment in a.List("texts"))
                {
                    dynamic match = WordRequirementChecks.Find((object)doc, fragment);
                    if (match == null || match.ListFormat.ListType != 0) return Fail(msg);
                }
                return Ok();
            case "sortedTable":
                return Check(SortedTable((object)doc, a), msg);
            case "alignColumns":
                foreach (dynamic table in Items((object)doc.Tables))
                {
                    if (table.Rows.Count < 2) continue;
                    var titles = a.List("titles");
                    foreach (dynamic col in Items((object)table.Columns))
                    {
                        string heading = Norm(Com.Str((object)col.Cells[1].Range.Text).TrimEnd('\r','\a'));
                        if (!titles.Contains(heading)) continue;
                        if (Items((object)col.Cells).Skip(1).All(cell =>
                            cell.Range.ParagraphFormat.Alignment == a.Int("align").Value)) titles.Remove(heading);
                    }
                    if (titles.Count == 0) return Ok();
                }
                return Fail(msg);
            case "headings":
            case "tocEntries":
                var missing = a.List("texts");
                bool toc = a.Str("mode") == "tocEntries";
                if (toc && doc.TablesOfContents.Count == 0) return Fail(msg);
                dynamic paragraphs = toc ? doc.TablesOfContents[1].Range.Paragraphs : doc.Content.Paragraphs;
                foreach (dynamic paragraph in Items((object)paragraphs))
                {
                    if (!toc && paragraph.OutlineLevel != a.Int("level").Value) continue;
                    string heading = Norm(Com.Str((object)paragraph.Range.Text).Split('\t')[0]);
                    missing.RemoveAll(t => Same(heading, t));
                }
                return Check(missing.Count == 0, msg);
            case "navigate":
                dynamic current = doc.ActiveWindow.Selection.Range;
                if (a.Str("bookmark") is string mark) return Check(Com.True((object)doc.Bookmarks.Exists(mark)) && current.Start == doc.Bookmarks[mark].Range.Start, msg);
                if (a.Int("page") is int p) return Check(current.Information[3] == p, msg);
                if (a.Int("section") is int sect) return Check(current.Sections[1].Index == sect, msg);
                return Check(Norm((object)current.Paragraphs[1].Range.Text).StartsWith(a.Str("text"), StringComparison.OrdinalIgnoreCase), msg);
            case "page":
                foreach (string value in a.List("texts"))
                {
                    dynamic target = WordRequirementChecks.Find((object)doc, value);
                    if (target == null || target.Start == 0) return Fail(msg);
                    string before = Com.Str((object)doc.Range(Math.Max(0, (int)target.Start - 3), target.Start).Text);
                    if (before.TrimEnd('\r', ' ').LastOrDefault() != '\f' && !Com.True((object)target.ParagraphFormat.PageBreakBefore)) return Fail(msg);
                }
                return Ok();
            case "exception":
                dynamic ac = doc.Application.AutoCorrect;
                foreach (dynamic group in new dynamic[] { ac.FirstLetterExceptions, ac.TwoInitialCapsExceptions, ac.OtherCorrectionsExceptions })
                {
                    try { if (!Same((object)group["Contoso"].Name, "Contoso")) return Fail(msg); }
                    catch (System.Runtime.InteropServices.COMException ex) when (!Com.IsBusy(ex)) { return Fail(msg); }
                }
                return Ok();
            case "folder": return Check(RecoveryFolder((string)doc.Path, (string)doc.Application.Options.DefaultFilePath[5], false), msg);
            case "entry":
                try { return Check(Same((object)doc.Application.AutoCorrect.Entries[a.Str("name")].Value, a.Str("value")), msg); }
                catch (System.Runtime.InteropServices.COMException ex) when (!Com.IsBusy(ex)) { return Fail(msg); }
            case "orientation":
                return Check(doc.Sections.Count >= n && doc.Sections[n].PageSetup.Orientation == 1, msg);
            case "section":
                dynamic range = WordRequirementChecks.Find((object)doc, a.Str("text"));
                if (range == null) return Fail(msg);
                dynamic part = range.Sections[1];
                return Check(part.Index > 1 && part.Range.Start == range.Start && part.PageSetup.SectionStart == 2, msg);
            case "highlight":
                string needle = a.Str("text");
                string content = Com.Str((object)doc.Content.Text);
                int pos = 0, hits = 0;
                while ((pos = content.IndexOf(needle, pos, StringComparison.OrdinalIgnoreCase)) >= 0)
                {
                    int color = doc.Range(pos, pos + needle.Length).HighlightColorIndex;
                    if (color == 0 || color == 9999999 || a.Int("color") is int wanted && wanted != color) return Fail(msg);
                    pos += needle.Length; hits++;
                }
                return Check(hits > 0, msg);
            case "category":
                foreach (dynamic label in Items((object)doc.Application.CaptionLabels)) if (Same((object)label.Name, a.Str("name"))) return Ok();
                return Fail(msg);
            case "content":
                string text = Norm((object)doc.Content.Text);
                return Check(a.List("texts").All(s => text.Contains(Norm(s), StringComparison.OrdinalIgnoreCase)) &&
                    a.List("exclude").All(s => !text.Contains(s, StringComparison.OrdinalIgnoreCase)), msg);
            case "columns":
                foreach (dynamic section in Items((object)doc.Sections))
                    if (section.PageSetup.TextColumns.Count == n) return Ok();
                return Fail(msg);
            case "field":
                int fields = 0;
                foreach (dynamic field in Items((object)doc.Fields))
                    if (Norm((object)field.Code.Text).StartsWith(a.Str("code"), StringComparison.OrdinalIgnoreCase)) fields++;
                return Check(fields >= n, msg);
            case "link":
                foreach (dynamic link in Items((object)doc.Hyperlinks))
                {
                    if (a.Bool("image")==true && link.Type==0 && link.Range.InlineShapes.Count==0) continue;
                    if (a.Str("url") is string url && !Same(Regex.Replace(Com.Str((object)link.Address).TrimEnd('/'), "^https?://", ""), Regex.Replace(url, "^https?://", ""))) continue;
                    if (a.Str("tip") is string tip && !Same((object)link.ScreenTip, tip)) continue;
                    if (a.Str("bookmark") is string b && !Same((object)link.SubAddress, b)) continue;
                    if (a.Str("text") is string label && !Same((object)link.Range.Text, label)) continue;
                    return Ok();
                }
                return Fail(msg);
            case "mark":
                foreach (dynamic b in Items((object)doc.Bookmarks))
                    if (Same((object)b.Name, a.Str("name")) && Norm((object)b.Range.Text).Contains(a.Str("text", ""), StringComparison.OrdinalIgnoreCase)
                        && (!a.Has("also") || Norm((object)b.Range.Text).Contains(a.Str("also"),StringComparison.OrdinalIgnoreCase))
                        && (a.Bool("table")!=true || b.Range.Tables.Count==1 && b.Range.Start<=b.Range.Tables[1].Range.Start && b.Range.End>=b.Range.Tables[1].Range.End-1)) return Ok();
                return Fail(msg);
            case "watermark":
                foreach (dynamic section in Items((object)doc.Sections))
                    foreach (dynamic header in Items((object)section.Headers))
                        foreach (dynamic obj in Items((object)header.Shapes))
                            if (obj.Type == 15 && Same((object)obj.TextEffect.Text, a.Str("text")) && (a.Int("size") == null || obj.TextEffect.FontSize == a.Int("size").Value)) return Ok();
                return Fail(msg);
            case "picture":
                int count = 0;
                foreach (dynamic obj in doc.Shapes)
                {
                    if (obj.Type != (a.Int("kind") ?? 13)) continue;
                    if (a.Str("content") is string required)
                    {
                        dynamic textRange = obj.TextFrame.TextRange;
                        string value = Com.Str((object)textRange.Text).Replace("\u0001", "");
                        if (!Same(value, required) || textRange.Font.Size != a.Int("size").Value) continue;
                    }
                    if (a.Dbl("width") is double w && Math.Abs(obj.Width - w * 72) > 1) continue;
                    if (a.Dbl("height") is double h && Math.Abs(obj.Height - h * 72) > 1) continue;
                    if (a.Int("angle") is int angle && Math.Abs(obj.Rotation - angle) > .5) continue;
                    if (a.Int("wrap") is int wrap && obj.WrapFormat.Type != wrap) continue;
                    if (a.Bool("locked")==true && !Com.True((object)obj.LockAspectRatio))continue;
                    if (a.Int("group") is int grouped && obj.GroupItems.Count < grouped) continue;
                    if (a.Str("title") is string title && !Same((object)obj.Title, title)) continue;
                    if (a.Str("alt") is string alt && !Same((object)obj.AlternativeText, alt)) continue;
                    count++;
                }
                if (a.Int("kind") == null && !a.Has("wrap") && !a.Has("angle"))
                    foreach (dynamic obj in doc.InlineShapes)
                    {
                        if (obj.Type != 3 && obj.Type != 4) continue;
                        if (a.Bool("locked")==true && !Com.True((object)obj.LockAspectRatio))continue;
                        if (a.Dbl("width") is double w && Math.Abs(obj.Width - w * 72) > 1) continue;
                        if (a.Dbl("height") is double h && Math.Abs(obj.Height - h * 72) > 1) continue;
                        if (a.Str("title") is string title && !Same((object)obj.Title, title)) continue;
                        if (a.Str("alt") is string alt && !Same((object)obj.AlternativeText, alt)) continue;
                        count++;
                    }
                return Check(count >= n, msg);
        }
        return Review(msg);
    }
}

