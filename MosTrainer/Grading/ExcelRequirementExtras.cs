using System.Text.Json;
using System.Text.RegularExpressions;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class ExcelRequirementExtras
{
    public static void Register(IDictionary<string, Grader.CheckFn> checks)
    {
        checks["excel.view_rule"] = View;
        checks["excel.total_rule"] = Total;
        checks["excel.fill_rule"] = Fill;
        checks["excel.page_break_rule"] = PageBreak;
        checks["excel.header_rotation_rule"] = HeaderRotation;
        checks["excel.aggregate_find_rule"] = AggregateFind;
        checks["excel.replace_rule"] = Replace;
        checks["excel.import_rule"] = Import;
        checks["excel.shift_rule"] = Shift;
        checks["office.personal_info_rule"] = PersonalInfo;
    }
    private static List<object> Targets(object doc, CheckArgs a) => MosRequirementChecks.Targets(doc, a.Get("target").Value).ToList();
    private static bool Same(object left, object right) => Com.Str(left).Trim().Equals(Com.Str(right).Trim(),StringComparison.OrdinalIgnoreCase);

    private static CheckResult View(dynamic book, CheckArgs a)
    {
        dynamic window = book.Windows[1];
        if (!Same(window.ActiveSheet.Name,a.Str("sheet"))) return CheckResult.Review("Đang xem worksheet khác; mở " + a.Str("sheet") + " để kiểm tra trạng thái View mà không đổi trang đang làm.");
        if (a.Bool("formulas") is bool formulas && Com.True(window.DisplayFormulas) != formulas) return CheckResult.Fail("Show Formulas chưa đúng yêu cầu.");
        if (a.Int("view") is int view && Com.Int(window.View) != view) return CheckResult.Fail("Chế độ xem worksheet chưa đúng.");
        if (a.Int("freeze_rows") is int rows && (!Com.True(window.FreezePanes) || Com.Int(window.SplitRow) != rows || Com.Int(window.SplitColumn) != (a.Int("freeze_cols") ?? 0))) return CheckResult.Fail("Freeze Panes chưa giữ đúng số hàng/cột.");
        if (a.Int("split_row") is int split && Com.Int(window.SplitRow) != split) return CheckResult.Fail("Vị trí tách hàng chưa đúng.");
        if (a.Int("split_column") is int col && Com.Int(window.SplitColumn) != col) return CheckResult.Fail("Vị trí tách cột chưa đúng.");
        if (a.Bool("frozen") is bool frozen && Com.True(window.FreezePanes) != frozen) return CheckResult.Fail("Split và Freeze Panes chưa đúng chế độ.");
        return CheckResult.Ok();
    }
    private static CheckResult Total(dynamic book, CheckArgs a)
    {
        var tables = ExcelRequirementChecks.Resolve((object)book,new CheckArgs(JsonSerializer.SerializeToElement(new {kind="excel.table",sheet=a.Str("sheet"),name=a.Str("table"),column=a.Str("column")}))).ToList();
        if (tables.Count != 1) return tables.Count == 0 ? CheckResult.Fail("Chưa có bảng cần thêm Total Row.") : CheckResult.Review("Có nhiều bảng; cần xác định bảng Total Row.");
        dynamic table = tables[0];
        if (!Com.True(table.ShowTotals)) return CheckResult.Fail("Chưa bật Total Row.");
        var columns = a.List("columns"); if (a.Str("column") is string one) columns.Add(one);
        if (columns.Count == 0) return CheckResult.Review("Chưa xác định cột cần tính tổng.");
        foreach (string name in columns)
        {
            dynamic column = ExcelRequirementChecks.FindTableColumn((object)table,name);
            if (column == null || Com.Int(column.TotalsCalculation) != (a.Int("calculation") ?? 1)) return CheckResult.Fail("Total Row chưa tính Sum cho cột " + name + ".");
            if (!Com.True(table.TotalsRowRange.Cells[1, column.Index].HasFormula)) return CheckResult.Fail("Ô tổng chưa dùng công thức tự động.");
        }
        return CheckResult.Ok();
    }
    private static CheckResult Fill(dynamic book, CheckArgs a)
    {
        var ranges = Targets((object)book,a);
        if (ranges.Count != 1) return CheckResult.Review("Chưa xác định duy nhất vùng điền công thức.");
        dynamic range = ranges[0], seed = range.Worksheet.Range[a.Str("seed")];
        if (!Com.True(seed.HasFormula)) return CheckResult.Fail("Ô nguồn chưa có công thức.");
        string pattern = Com.Str(seed.FormulaR1C1);
        if (a.Str("seed_formula") is string formula && !Com.Str(seed.Formula).Replace(" ","").Equals(formula.Replace(" ",""),StringComparison.OrdinalIgnoreCase)) return CheckResult.Fail("Công thức nguồn đã khác công thức trong mẫu.");
        if (a.Bool("mixed") == true && !Regex.IsMatch(Com.Str(seed.Formula), @"\$[A-Z]+[0-9]+|[A-Z]+\$[0-9]+",RegexOptions.IgnoreCase)) return CheckResult.Fail("Công thức chưa dùng tham chiếu hỗn hợp.");
        // Clearing the named range after filling the column removes the overlapping formulas.
        dynamic cleared = a.Str("cleared_range") is string address ? range.Worksheet.Range[address] : null;
        bool empty = cleared != null && Com.Int(book.Application.WorksheetFunction.CountA(cleared)) == 0;
        int count = 0;
        foreach (dynamic cell in range.Cells)
        {
            if (++count > 20000) return CheckResult.Review("Vùng công thức vượt quá phạm vi dữ liệu cho phép.");
            if (empty && book.Application.Intersect(cell, cleared) != null) continue;
            if (!Com.True(cell.HasFormula) || !Com.Str(cell.FormulaR1C1).Equals(pattern,StringComparison.OrdinalIgnoreCase)) return CheckResult.Fail("Chưa điền công thức đúng tham chiếu tương đối/hỗn hợp xuống toàn bộ cột.");
        }
        return count > 0 ? CheckResult.Ok() : CheckResult.Fail("Vùng điền công thức trống.");
    }
    private static CheckResult PageBreak(dynamic book, CheckArgs a)
    {
        dynamic sheet = Com.Item(book.Worksheets,a.Str("sheet"));
        foreach (dynamic br in sheet.HPageBreaks)
            if (Com.Int(br.Location.Row) == a.Int("row") && Com.Int(br.Type) == -4135) return CheckResult.Ok();
        return CheckResult.Fail("Chưa chèn ngắt trang thủ công trước đúng hàng.");
    }
    private static CheckResult HeaderRotation(dynamic book, CheckArgs a)
    {
        dynamic sheet = Com.Item(book.Worksheets,a.Str("sheet"));
        foreach (string text in a.List("headers"))
        {
            var headers = MosRequirementChecks.Items((object)sheet.UsedRange.Cells).Where(c => Same(((dynamic)c).Value2,text)).ToList();
            if (headers.Count == 0) return CheckResult.Fail("Thiếu tiêu đề cột " + text + ".");
            foreach (dynamic cell in headers) if (Com.Int(cell.Orientation) != a.Int("orientation")) return CheckResult.Fail("Góc xoay tiêu đề " + text + " chưa đúng.");
        }
        return CheckResult.Ok();
    }
    private static CheckResult AggregateFind(dynamic book, CheckArgs a)
    {
        dynamic sheet = Com.Item(book.Worksheets,a.Str("sheet"));
        // Formatting can extend UsedRange almost to XFD. Only formula cells can match.
        dynamic candidates;
        try { candidates = sheet.UsedRange.SpecialCells(-4123); } // xlCellTypeFormulas
        catch (System.Runtime.InteropServices.COMException ex) when (ex.HResult == unchecked((int)0x800A03EC))
        { return CheckResult.Fail("Chưa có ô công thức trên trang tính."); }
        int count = 0;
        foreach (dynamic cell in candidates.Cells)
        {
            if (++count > 20000) return CheckResult.Review("Vùng dữ liệu quá rộng; cần xác định ô kết quả.");
            if (!Com.True(cell.HasFormula) || a.Int("result_column") is int col && Com.Int(cell.Column) != col) continue;
            string formula = Com.Str(cell.Formula);
            if (!Regex.IsMatch(formula,@"\b"+Regex.Escape(a.Str("function"))+@"\s*\(",RegexOptions.IgnoreCase)) continue;
            string sourceRange = a.Str("source_range");
            var config = JsonSerializer.SerializeToElement(new {target=new{kind="excel.range",sheet=a.Str("sheet"),range=Com.Str((object)cell.Address)},operation=a.Str("operation"),function=a.Str("function"),sources=sourceRange == null ? new[]{a.Str("column")} : Array.Empty<string>(),source_range=sourceRange});
            var result = ExcelRequirementChecks.Formula((object)book,new CheckArgs(config));
            if (result.Passed) return result;
        }
        return CheckResult.Fail("Chưa có hàm đúng loại, nguồn dữ liệu và kết quả.");
    }
    private static CheckResult Replace(dynamic book, CheckArgs a)
    {
        int found = 0;
        foreach (dynamic sheet in book.Worksheets)
        {
            int count = 0;
            foreach (dynamic cell in sheet.UsedRange.Cells)
            {
                if (++count > 20000) return CheckResult.Review("Vùng dữ liệu quá rộng để đối chiếu thay thế toàn workbook.");
                string value = Com.Str(cell.Value2);
                if (Regex.IsMatch(value,@"\b"+Regex.Escape(a.Str("old"))+@"\b",RegexOptions.IgnoreCase)) return CheckResult.Fail("Vẫn còn nội dung cần thay thế.");
                if (value.Contains(a.Str("new"),StringComparison.OrdinalIgnoreCase)) found++;
            }
        }
        return found > 0 ? CheckResult.Ok() : CheckResult.Fail("Chưa có nội dung thay thế mới.");
    }
    private static CheckResult Import(dynamic book, CheckArgs a)
    {
        if (a.Get("expected_rows") is not JsonElement rows) return CheckResult.Review("Thiếu tệp nguồn " + a.Str("filename") + " để đối chiếu dữ liệu nhập.");
        foreach (dynamic sheet in book.Worksheets)
        {
            if (a.Str("sheet") is string name && !Same(sheet.Name,name)) continue;
            bool same = true; int r = 0;
            foreach (var row in rows.EnumerateArray())
            {
                r++; int c = 0;
                foreach (var value in row.EnumerateArray()) { c++; same &= Same(sheet.Cells[r,c].Value2,value.GetString()); }
            }
            if (!same) continue;
            if (a.Bool("table") == true)
            {
                int width = rows[0].GetArrayLength();
                bool found = false;
                foreach (dynamic table in sheet.ListObjects)
                {
                    if (Com.True(table.ShowHeaders) && Com.Int(table.Range.Row) == 1 && Com.Int(table.Range.Column) == 1 &&
                        Com.Int(table.ListRows.Count) == r - 1 && Com.Int(table.ListColumns.Count) == width)
                    { found = true; break; }
                }
                if (!found) return CheckResult.Fail("Bảng có tiêu đề phải bao phủ đúng dữ liệu nhập từ A1.");
            }
            if (a.Bool("data_model") == true) return CheckResult.Review("Dữ liệu nhập đúng; cần đối chiếu thêm kết nối Data Model.");
            return CheckResult.Ok();
        }
        return CheckResult.Fail("Dữ liệu nhập tại A1 hoặc dòng header chưa khớp tệp nguồn.");
    }
    private static CheckResult Shift(dynamic book, CheckArgs a)
    {
        if (a.Get("expected_cells") is not JsonElement cells) return CheckResult.Review("Thiếu dữ liệu gốc để kiểm tra dịch ô và bảo toàn các cột khác.");
        if (cells.EnumerateArray().All(c => c.GetProperty("value").ValueKind == JsonValueKind.Null))
            return CheckResult.Review("Vùng nguồn trong mẫu trống nên không thể xác nhận thao tác dịch ô.");
        dynamic sheet = Com.Item(book.Worksheets,a.Str("sheet"));
        foreach (var cell in cells.EnumerateArray())
            if (!MosRequirementChecks.Equal((object)sheet.Range[cell.GetProperty("cell").GetString()].Value2,cell.GetProperty("value"))) return CheckResult.Fail("Các ô sau khi dịch lên chưa khớp dữ liệu mẫu.");
        return CheckResult.Ok();
    }
    private static CheckResult PersonalInfo(dynamic doc, CheckArgs a)
    {
        int readable = 0;
        foreach (string name in new[]{"Title","Subject","Author","Keywords","Comments","Last author","Category","Manager","Company"})
        {
            try { object value = Com.Item(doc.BuiltInDocumentProperties,name).Value; readable++; if (!string.IsNullOrWhiteSpace(Com.Str(value))) return CheckResult.Fail("Thông tin cá nhân/thuộc tính " + name + " vẫn còn."); }
            catch (Exception ex) when (!Com.IsBusy(ex)) { /* Optional property absent in this Office application. */ }
        }
        return readable > 0 ? CheckResult.Ok() : CheckResult.Review("Office chưa cung cấp các thuộc tính để kiểm tra thông tin cá nhân.");
    }
}
