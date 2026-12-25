using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using MosTrainer.Office;

namespace MosTrainer.Grading;

/// <summary>
/// Các tiêu chí chấm cho Excel. doc = Excel.Workbook.
/// "sheet" là số thứ tự (1, 2...) hoặc tên sheet; mặc định 1. Range.Formula luôn trả về
/// công thức tiếng Anh (SUM, IF...) kể cả trên Excel tiếng Việt.
/// </summary>
internal static class ExcelChecks
{
    private const int XlCenter = -4108;

    public static void Register(IDictionary<string, Grader.CheckFn> d)
    {
        d["excel.cell_value"] = CellValue;
        d["excel.has_formula"] = HasFormula;
        d["excel.formula_contains"] = FormulaContains;
        d["excel.number_format"] = NumberFormat;
        d["excel.font"] = Font;
        d["excel.merged"] = Merged;
        d["excel.table"] = Table;
        d["excel.chart"] = Chart;
        d["excel.sheet_name"] = SheetName;
        d["excel.freeze_panes"] = FreezePanes;
        d["excel.conditional_format"] = ConditionalFormat;
    }

    // { "cell": "E4" | ["E4","E11"], "value": 30000000 | "Đạt", "tolerance": 0.01 }
    private static CheckResult CellValue(dynamic wb, CheckArgs a)
    {
        dynamic ws = Sheet(wb, a);
        var want = a.Get("value");
        if (want == null) return CheckResult.Fail("Tiêu chí thiếu \"value\".");

        var errors = new List<string>();
        foreach (dynamic cell in TargetCells((object)ws, a))
        {
            object v = cell.Value2;
            bool ok;
            string wantText;
            if (want.Value.ValueKind == System.Text.Json.JsonValueKind.Number)
            {
                double w = want.Value.GetDouble();
                ok = v is double d && Math.Abs(d - w) <= (a.Dbl("tolerance") ?? 0.01);
                wantText = w.ToString("#,##0.##", CultureInfo.InvariantCulture);
            }
            else
            {
                wantText = want.Value.GetString();
                ok = Com.Str(v).Trim().Equals(wantText, StringComparison.OrdinalIgnoreCase);
            }
            if (!ok) errors.Add($"ô {Address(cell)} đang là \"{Show(v)}\", yêu cầu {wantText}");
        }
        return errors.Count == 0 ? CheckResult.Ok() : CheckResult.Fail(Capitalize(string.Join("; ", errors)) + ".");
    }

    // { "range": "E4:E11" } — mọi ô trong vùng đều phải là công thức
    private static CheckResult HasFormula(dynamic wb, CheckArgs a)
    {
        dynamic ws = Sheet(wb, a);
        string range = a.Str("range");
        object hf = Rng(ws, range).HasFormula; // true / false / DBNull (lẫn lộn)
        return hf is bool b && b
            ? CheckResult.Ok()
            : CheckResult.Fail($"Vùng {range} chưa dùng công thức ở tất cả các ô.");
    }

    // { "cell": "E12", "text": "SUM(" | ["SUM(", "SUBTOTAL("] }
    private static CheckResult FormulaContains(dynamic wb, CheckArgs a)
    {
        dynamic ws = Sheet(wb, a);
        var wants = a.List("text");
        if (wants.Count == 0 || wants.Any(string.IsNullOrWhiteSpace)) return CheckResult.Fail("Tiêu chí thiếu nội dung công thức cần kiểm tra.");
        foreach (dynamic cell in TargetCells((object)ws, a))
        {
            string formula = Com.Str(cell.Formula);
            string code = FormulaCode(formula, false);
            var functions = Regex.Matches(FormulaCode(formula, true), @"(?<![A-Za-z0-9_.])([A-Za-z_][A-Za-z0-9_.]*)\s*\(")
                .Select(m => FunctionName(m.Groups[1].Value)).ToHashSet(StringComparer.OrdinalIgnoreCase);
            bool matches = wants.Any(w =>
            {
                var call = Regex.Match(w.Trim(), @"^([A-Za-z_][A-Za-z0-9_.]*)\s*\($");
                return call.Success ? functions.Contains(FunctionName(call.Groups[1].Value)) : Norm(code).Contains(Norm(w));
            });
            if (!Com.True(cell.HasFormula) || !matches)
                return CheckResult.Fail($"Ô {Address(cell)} đang là \"{formula}\", yêu cầu công thức có {string.Join(" hoặc ", wants)}.");
        }
        return CheckResult.Ok();
    }

    // Các thuộc tính decimal_places/thousands_separator/category chỉ kiểm tra khi đề khai báo.
    private static CheckResult NumberFormat(dynamic wb, CheckArgs a)
    {
        dynamic ws = Sheet(wb, a);
        string want = a.Str("contains");
        int? decimals = a.Int("decimal_places");
        bool? thousands = a.Bool("thousands_separator");
        string category = a.Str("category")?.Trim().ToLowerInvariant();
        if (category is not (null or "number")) return CheckResult.Fail($"Loại định dạng không hợp lệ trong tiêu chí: {category}.");
        if (decimals is < 0 or > 30) return CheckResult.Fail("Số chữ số thập phân trong tiêu chí phải từ 0 đến 30.");
        if (string.IsNullOrEmpty(want) && decimals == null && thousands == null && category == null)
            return CheckResult.Fail("Tiêu chí chưa khai báo định dạng số cần kiểm tra.");
        foreach (dynamic cell in TargetCells((object)ws, a))
        {
            string nf = Com.Str(cell.NumberFormat);
            if (want != null && !nf.Contains(want, StringComparison.OrdinalIgnoreCase))
                return CheckResult.Fail($"Ô {Address(cell)} đang có định dạng \"{nf}\", chưa đúng yêu cầu.");
            if (decimals != null || thousands != null || category != null)
            {
                string error = ExcelNumberFormat.Mismatch(nf, decimals, thousands, category);
                if (error != null) return CheckResult.Fail($"Ô {Address(cell)} {error} (đang dùng \"{nf}\").");
            }
        }
        return CheckResult.Ok();
    }

    // { "cell": "A3:E3", "bold": true, "italic": false, "size": 12 }
    private static CheckResult Font(dynamic wb, CheckArgs a)
    {
        dynamic ws = Sheet(wb, a);
        var errors = new List<string>();
        foreach (dynamic cell in TargetCells((object)ws, a))
        {
            dynamic font = cell.Font;
            string address = Address(cell);
            if (a.Bool("bold") is bool bold && !UniformToggle((object)font.Bold, bold)) errors.Add($"{address} {(bold ? "chưa in đậm toàn bộ" : "chưa bỏ in đậm toàn bộ")}");
            if (a.Bool("italic") is bool italic && !UniformToggle((object)font.Italic, italic)) errors.Add($"{address} {(italic ? "chưa in nghiêng toàn bộ" : "chưa bỏ in nghiêng toàn bộ")}");
            if (a.Dbl("size") is double size)
            {
                double actual = Com.Dbl(font.Size);
                if (Math.Abs(actual - size) > 0.1) errors.Add($"{address} cỡ chữ {actual}, yêu cầu {size}");
            }
        }
        return errors.Count == 0 ? CheckResult.Ok() : CheckResult.Fail(string.Join("; ", errors) + ".");
    }

    // { "range": "A1:E1", "center": true }
    private static CheckResult Merged(dynamic wb, CheckArgs a)
    {
        dynamic ws = Sheet(wb, a);
        string range = a.Str("range");
        dynamic wanted = Rng(ws, range);
        dynamic first = Com.Item(wanted.Cells, 1);
        bool merged = Com.Int(wanted.Areas.Count) == 1 && Com.True(first.MergeCells) && SameRange((object)first.MergeArea, (object)wanted);
        if (!merged) return CheckResult.Fail($"Vùng {range} chưa được gộp đúng (Merge).");
        if (a.Bool("center") == true && Com.Int(first.HorizontalAlignment) != XlCenter)
            return CheckResult.Fail($"Vùng {range} đã gộp nhưng chưa căn giữa.");
        return CheckResult.Ok();
    }

    // { "sheet": 1, "min_count": 1, "style": "TableStyleMedium4", "range": "A3:E11", "headers": true }
    private static CheckResult Table(dynamic wb, CheckArgs a)
    {
        var sheets = a.Has("sheet") ? new List<dynamic> { Sheet(wb, a) } : AllSheets(wb);
        int count = 0;
        string wantStyle = a.Str("style");
        string range = a.Str("range");
        bool? headers = a.Bool("headers");
        foreach (dynamic ws in sheets)
        {
            foreach (dynamic lo in ws.ListObjects)
            {
                if (wantStyle != null && !TableStyleName(lo).Equals(wantStyle, StringComparison.OrdinalIgnoreCase)) continue;
                if (range != null && !SameRange((object)lo.Range, (object)Rng(ws, range))) continue;
                if (headers is bool show && Com.True(lo.ShowHeaders) != show) continue;
                count++;
            }
        }

        int min = a.Int("min_count") ?? 1;
        if (count < min) return CheckResult.Fail($"Có {count} Table đáp ứng các yêu cầu về vùng dữ liệu, kiểu và tiêu đề; cần ít nhất {min}.");
        return CheckResult.Ok();
    }

    // { "chart_type": 51 | [51, 57], "title_contains": "Doanh thu" }
    // XlChartType: 51 cột nhóm, 52 cột chồng, 57 thanh ngang, 4 đường, 65 đường có điểm, 5 tròn, -4120 doughnut
    private static CheckResult Chart(dynamic wb, CheckArgs a)
    {
        var types = a.List("chart_type").Select(int.Parse).ToList();
        string title = a.Str("title_contains");
        string exactTitle = a.Str("title");
        int? seriesCount = a.Int("series_count");
        string categories = a.Str("categories"), values = a.Str("values");
        dynamic dataSheet = categories != null || values != null ? Sheet(wb, a) : null;
        var charts = new List<dynamic>();

        foreach (dynamic ws in a.Has("sheet") ? new List<dynamic> { Sheet(wb, a) } : AllSheets(wb))
        {
            dynamic cos = ws.ChartObjects();
            int n = Com.Int(cos.Count);
            for (int i = 1; i <= n; i++) charts.Add(Com.Item(cos, i).Chart);
        }
        if (!a.Has("sheet"))
            foreach (dynamic ch in wb.Charts) charts.Add(ch); // biểu đồ trên chart sheet riêng

        if (charts.Count == 0) return CheckResult.Fail("Chưa có biểu đồ nào.");

        var seen = new List<string>();
        foreach (dynamic ch in charts)
        {
            int type = Com.Int(ch.ChartType);
            string t = Com.True(ch.HasTitle) ? Com.Str(ch.ChartTitle.Text) : "";
            bool typeOk = types.Count == 0 || types.Contains(type);
            bool titleOk = title == null || t.Contains(title, StringComparison.OrdinalIgnoreCase);
            titleOk &= exactTitle == null || t.Equals(exactTitle, StringComparison.OrdinalIgnoreCase);
            dynamic series = ch.SeriesCollection();
            bool countOk = seriesCount == null || Com.Int(series.Count) == seriesCount;
            bool dataOk = categories == null && values == null;
            if (!dataOk)
            {
                foreach (dynamic s in series)
                {
                    bool xOk = categories == null || SameValues((object)s.XValues, (object)Rng(dataSheet, categories).Value2);
                    bool yOk = values == null || SameValues((object)s.Values, (object)Rng(dataSheet, values).Value2);
                    if (xOk && yOk) { dataOk = true; break; }
                }
            }
            if (typeOk && titleOk && countOk && dataOk) return CheckResult.Ok();
            seen.Add($"loại {type}, tiêu đề \"{t}\"");
        }
        return CheckResult.Fail($"Biểu đồ chưa đúng loại, tiêu đề hoặc dữ liệu được yêu cầu (đang có: {string.Join("; ", seen)}).");
    }

    // { "index": 1, "name": "BaoCao" }
    private static CheckResult SheetName(dynamic wb, CheckArgs a)
    {
        int index = a.Int("index") ?? 1;
        string want = a.Str("name");
        string actual = Com.Str(Com.Item(wb.Worksheets, index).Name);
        return actual.Equals(want, StringComparison.OrdinalIgnoreCase)
            ? CheckResult.Ok()
            : CheckResult.Fail($"Sheet thứ {index} đang tên \"{actual}\", yêu cầu \"{want}\".");
    }

    // { "rows": 3, "cols": 0 }
    private static CheckResult FreezePanes(dynamic wb, CheckArgs a)
    {
        dynamic ws = Sheet(wb, a);
        dynamic previous = wb.ActiveSheet;
        bool frozen;
        int rows, cols;
        try
        {
            ws.Activate();
            dynamic w = wb.Application.ActiveWindow;
            frozen = Com.True(w.FreezePanes);
            rows = Com.Int(w.SplitRow);
            cols = Com.Int(w.SplitColumn);
        }
        finally { try { previous.Activate(); } catch { } }

        int wantRows = a.Int("rows") ?? 0, wantCols = a.Int("cols") ?? 0;
        if (!frozen) return CheckResult.Fail("Chưa cố định (Freeze Panes).");
        return rows == wantRows && cols == wantCols
            ? CheckResult.Ok()
            : CheckResult.Fail($"Đang cố định {rows} dòng, {cols} cột; yêu cầu {wantRows} dòng, {wantCols} cột.");
    }

    // { "range": "E4:E11", "min": 1 }
    private static CheckResult ConditionalFormat(dynamic wb, CheckArgs a)
    {
        dynamic ws = Sheet(wb, a);
        string range = a.Str("range");
        int count = Com.Int(Rng(ws, range).FormatConditions.Count);
        return count >= (a.Int("min") ?? 1)
            ? CheckResult.Ok()
            : CheckResult.Fail($"Vùng {range} chưa có định dạng có điều kiện.");
    }

    // ---------- helpers ----------

    private static dynamic Sheet(dynamic wb, CheckArgs a) => Com.Item(wb.Worksheets, a.Key("sheet", 1));

    private static dynamic Rng(dynamic ws, string address) => ws.Range[address];

    private static IEnumerable<object> TargetCells(object worksheet, CheckArgs a)
    {
        var addresses = a.List("cell");
        if (addresses.Count == 0 || addresses.Any(string.IsNullOrWhiteSpace)) throw new ArgumentException("Tiêu chí thiếu ô/vùng cần kiểm tra (cell).");
        dynamic ws = worksheet;
        foreach (string address in addresses)
            foreach (dynamic cell in Rng(ws, address).Cells) yield return (object)cell;
    }

    private static string Address(dynamic cell) => Com.Str(cell.Address).Replace("$", "");

    private static bool UniformToggle(object value, bool expected)
    {
        if (value is null or DBNull) return false;
        return value is bool b ? b == expected : expected ? Com.Int(value) is -1 or 1 : Com.Int(value) == 0;
    }

    private static bool SameRange(object actual, object expected)
    {
        dynamic x = actual, y = expected;
        return Com.Int(x.Areas.Count) == 1 && Com.Int(y.Areas.Count) == 1 &&
            Com.Int(x.Row) == Com.Int(y.Row) && Com.Int(x.Column) == Com.Int(y.Column) &&
            Com.Int(x.Rows.Count) == Com.Int(y.Rows.Count) && Com.Int(x.Columns.Count) == Com.Int(y.Columns.Count) &&
            Com.Str(x.Parent.Name).Equals(Com.Str(y.Parent.Name), StringComparison.OrdinalIgnoreCase);
    }

    private static bool SameValues(object actual, object expected)
    {
        var x = actual is Array xa ? xa.Cast<object>().ToArray() : new[] { actual };
        var y = expected is Array ya ? ya.Cast<object>().ToArray() : new[] { expected };
        if (x.Length != y.Length) return false;
        for (int i = 0; i < x.Length; i++)
        {
            if (x[i] is double n && y[i] is double m)
            {
                if (Math.Abs(n - m) > 0.000001) return false;
            }
            else if (!Com.Str(x[i]).Equals(Com.Str(y[i]), StringComparison.OrdinalIgnoreCase)) return false;
        }
        return true;
    }

    private static string FunctionName(string name) => Regex.Replace(name, @"^(?:_xlfn\.|_xlws\.)+", "", RegexOptions.IgnoreCase);

    private static string FormulaCode(string formula, bool hideColumns)
    {
        var code = new StringBuilder();
        char quote = '\0';
        int brackets = 0;
        for (int i = 0; i < formula.Length; i++)
        {
            char c = formula[i];
            if (quote != '\0')
            {
                if (c == quote)
                {
                    if (i + 1 < formula.Length && formula[i + 1] == quote) i++;
                    else quote = '\0';
                }
                code.Append(' ');
            }
            else if (c is '"' or '\'') { quote = c; code.Append(' '); }
            else if (hideColumns && c == '[') { brackets++; code.Append(' '); }
            else if (hideColumns && c == ']') { brackets--; code.Append(' '); }
            else code.Append(brackets > 0 ? ' ' : c);
        }
        return code.ToString();
    }

    private static List<dynamic> AllSheets(dynamic wb)
    {
        var list = new List<dynamic>();
        foreach (dynamic ws in wb.Worksheets) list.Add(ws);
        return list;
    }

    private static string TableStyleName(dynamic lo)
    {
        object style = lo.TableStyle;
        return style switch
        {
            null => "",
            string s => s,
            _ => Com.Str(((dynamic)style).Name)
        };
    }

    private static string Norm(string formula) =>
        formula.Replace(" ", "").Replace("$", "").ToUpperInvariant();

    private static string Show(object v) => v switch
    {
        null => "(trống)",
        double d => d.ToString("#,##0.##", CultureInfo.InvariantCulture),
        _ => v.ToString()
    };

    private static string Capitalize(string s) => s.Length == 0 ? s : char.ToUpper(s[0]) + s[1..];
}
