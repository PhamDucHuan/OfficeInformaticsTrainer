using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class ExcelRequirementChecks
{
    public static void Register(IDictionary<string, Grader.CheckFn> checks)
    {
        checks["excel.named_range_rule"] = NamedRange;
        checks["excel.formula_rule"] = Formula;
        checks["excel.filter_rule"] = Filter;
        checks["excel.sort_rule"] = Sort;
        checks["excel.conditional_rule"] = Conditional;
        checks["excel.hyperlink_rule"] = Hyperlink;
        checks["excel.sparkline_rule"] = Sparkline;
        checks["excel.chart_rule"] = Chart;
        checks["excel.data_rule"] = Data;
        checks["excel.format_match"] = FormatMatch;
    }

    internal static IEnumerable<object> Sheets(object book)
    {
        dynamic wb = book;
        return MosRequirementChecks.Items((object)wb.Worksheets);
    }
    internal static string Normalize(string value) => Regex.Replace((value ?? "").Replace('\u00a0', ' '), @"\s+", " ").Trim();
    private static bool Same(string a, string b) => Normalize(a).Equals(Normalize(b), StringComparison.OrdinalIgnoreCase);
    internal static IEnumerable<object> Resolve(object book, CheckArgs a)
    {
        dynamic wb = book;
        string kind = a.Str("kind");
        if (kind == "excel.named_range")
        {
            foreach (dynamic name in wb.Names)
                if (Same(Com.Str((object)name.Name).Split('!').Last().Trim('\''), a.Str("name")))
                { yield return name.RefersToRange; yield break; }
            yield break;
        }
        var sheets = Sheets(book).Where(s => a.Str("sheet") == null || Same(Com.Str(((dynamic)s).Name), a.Str("sheet"))).ToList();
        foreach (dynamic sheet in sheets)
        {
            if (kind == "excel.sheet") { yield return sheet; continue; }
            if (kind == "excel.range") { yield return sheet.Range[a.Str("range")]; continue; }
            if (kind == "excel.table")
            {
                foreach (dynamic table in sheet.ListObjects)
                {
                    if (a.Str("name") is string name && !Same(Com.Str(table.Name), name)) continue;
                    if (a.Str("column") is string column && FindTableColumn((object)table, column) == null) continue;
                    yield return table;
                }
                continue;
            }
            if (kind == "excel.column")
            {
                foreach (var column in Columns((object)sheet, a.Str("column"))) yield return column;
                continue;
            }
            if (kind == "excel.chart" && !a.Has("chart_sheet"))
                foreach (dynamic chartObject in sheet.ChartObjects())
                {
                    dynamic chart = chartObject.Chart;
                    if (a.Str("title") is string title && (!Com.True(chart.HasTitle) || !Same(Com.Str(chart.ChartTitle.Text), title))) continue;
                    yield return chart;
                }
        }
        if (kind == "excel.chart")
            foreach (dynamic chart in wb.Charts)
            {
                if (a.Str("chart_sheet") is string chartSheet && !Same(Com.Str(chart.Name), chartSheet)) continue;
                if (a.Str("sheet") != null && a.Str("chart_sheet") == null) continue;
                if (a.Str("title") is string title && (!Com.True(chart.HasTitle) || !Same(Com.Str(chart.ChartTitle.Text), title))) continue;
                yield return chart;
            }
    }

    internal static object FindTableColumn(object table, string name)
    {
        dynamic lo = table;
        foreach (dynamic column in lo.ListColumns) if (Same(Com.Str(column.Name), name)) return column;
        return null;
    }

    internal static IEnumerable<object> Columns(object worksheet, string header)
    {
        dynamic sheet = worksheet;
        bool found = false;
        foreach (dynamic table in sheet.ListObjects)
        {
            dynamic column = FindTableColumn((object)table, header);
            if (column == null || column.DataBodyRange == null) continue;
            found = true; yield return column.DataBodyRange;
        }
        if (found) yield break;
        dynamic used = sheet.UsedRange;
        int bottom = Com.Int(used.Row) + Com.Int(used.Rows.Count) - 1;
        if (bottom > 20000) yield break;
        dynamic search = sheet.Range[sheet.Cells[1, 1], sheet.Cells[Math.Min(bottom, 30), Math.Min(Com.Int(used.Column) + Com.Int(used.Columns.Count), 200)]];
        foreach (dynamic cell in search.Cells)
            if (Same(Com.Str(cell.Value2), header))
            {
                int first = Com.Int(cell.Row) + 1;
                if (first <= bottom) yield return sheet.Range[sheet.Cells[first, Com.Int(cell.Column)], sheet.Cells[bottom, Com.Int(cell.Column)]];
            }
    }

    private static JsonElement Target(CheckArgs a, string kind) => a.Get("target") ?? JsonSerializer.SerializeToElement(new { kind, sheet = a.Str("sheet"), column = a.Str("column"), name = a.Str("table") });
    private static List<object> FormulaColumns(object worksheet, string header, object destination)
    {
        dynamic sheet = worksheet, cell = destination;
        if (Same(Com.Str(sheet.Name), Com.Str(cell.Worksheet.Name)))
            foreach (dynamic table in sheet.ListObjects)
            {
                dynamic range = table.Range;
                if (Com.Int(cell.Row) < Com.Int(range.Row) || Com.Int(cell.Row) >= Com.Int(range.Row) + Com.Int(range.Rows.Count) || Com.Int(cell.Column) < Com.Int(range.Column) || Com.Int(cell.Column) >= Com.Int(range.Column) + Com.Int(range.Columns.Count)) continue;
                dynamic column = FindTableColumn((object)table, header);
                if (column != null && column.DataBodyRange != null) return new() { column.DataBodyRange };
            }
        return Columns(worksheet, header).ToList();
    }
    private static List<object> ResolveTarget(object wb, CheckArgs a, string kind) => MosRequirementChecks.Targets(wb, Target(a, kind)).ToList();
    private static CheckResult MissingOrAmbiguous(int count, string label) => count == 0 ? CheckResult.Fail("Không tìm thấy " + label + ".") : CheckResult.Review("Có nhiều " + label + "; cần xác định đúng đối tượng của câu hỏi.");

    private static CheckResult NamedRange(dynamic wb, CheckArgs a)
    {
        var found = MosRequirementChecks.Items((object)wb.Names).Where(n => Same(Com.Str((object)((dynamic)n).Name).Split('!').Last(), a.Str("name"))).ToList();
        if (found.Count != 1) return MissingOrAmbiguous(found.Count, "tên vùng " + a.Str("name"));
        dynamic name = found[0];
        dynamic range;
        try { range = name.RefersToRange; }
        catch (Exception ex) when (!Com.IsBusy(ex)) { return CheckResult.Fail("Tên vùng đang bị lỗi tham chiếu."); }
        if (a.Bool("empty") == true)
            foreach (dynamic cell in range.Cells)
            {
                if (cell.Value2 == null && !Com.True(cell.HasFormula)) continue;
                // A later Fill Down task can repopulate part of the cleared range.
                if (a.Get("allowed_fill") is JsonElement fill && Com.True((object)cell.HasFormula) &&
                    fill.TryGetProperty(NormalizeAddress(Com.Str((object)cell.Address)), out var formula) &&
                    Same(Com.Str((object)cell.Formula), formula.GetString())) continue;
                return CheckResult.Fail("Vùng được đặt tên chưa được xóa hết nội dung.");
            }
        if (a.List("areas").Count > 0)
        {
            var expected = a.List("areas").Select(NormalizeAddress).Order().ToList();
            var actual = MosRequirementChecks.Items((object)range.Areas).Select(r => NormalizeAddress(Com.Str(((dynamic)r).Address))).Order().ToList();
            if (!expected.SequenceEqual(actual)) return CheckResult.Fail("Tên vùng chưa tham chiếu đúng các vùng ô yêu cầu.");
        }
        if (a.Str("sheet") is string sheet && !Same(Com.Str(range.Worksheet.Name), sheet)) return CheckResult.Fail("Tên vùng trỏ sang trang tính khác.");
        return CheckResult.Ok();
    }

    internal static CheckResult Formula(dynamic wb, CheckArgs a)
    {
        var ranges = ResolveTarget((object)wb, a, "excel.column");
        if (ranges.Count != 1) return MissingOrAmbiguous(ranges.Count, "cột hoặc vùng công thức đích");
        dynamic target = ranges[0], sheet = target.Worksheet;
        var cells = MosRequirementChecks.Items((object)target.Cells).ToList();
        if (cells.Count > 20000) return CheckResult.Review("Vùng công thức quá rộng; cần xác định phạm vi dữ liệu thực tế.");
        if (cells.Count == 0) return CheckResult.Fail("Chưa có ô công thức cần chấm.");
        if (a.Str("source_sheet") != null) sheet = Com.Item(wb.Worksheets, a.Str("source_sheet"));
        var names = a.List("names");
        if (names.Count > 0)
        {
            var defined = MosRequirementChecks.Items((object)wb.Names)
                .Select(n => Com.Str((object)((dynamic)n).Name).Split('!').Last()).ToList();
            foreach (string name in names)
                if (!defined.Any(n => Same(n, name))) return CheckResult.Fail("Chưa định nghĩa tên vùng " + name + ".");
        }
        foreach (dynamic cell in cells)
        {
            if (!Com.True(cell.HasFormula)) return CheckResult.Fail("Ô " + Com.Str(cell.Address) + " chưa dùng công thức.");
            string formula = Com.Str(cell.Formula);
            string function = a.Str("function");
            foreach (string name in names)
                if (!Regex.IsMatch(StripStrings(formula), @"(?<![A-Za-z0-9_])" + Regex.Escape(name) + @"(?![A-Za-z0-9_\]])", RegexOptions.IgnoreCase)) return CheckResult.Fail("Công thức chưa dùng tên vùng " + name + ".");
            if (function != null && !HasFunction(formula, function)) return CheckResult.Fail("Công thức chưa gọi hàm " + function + ".");
            object expected = null;
            string operation = a.Str("operation");
            var sourceColumns = a.List("sources");
            var sourceValues = new List<object>();
            var sourceCells = new List<object>();
            bool aggregate = operation is "sum" or "average" or "max" or "countblank" or "countzero";
            foreach (string sourceName in sourceColumns)
            {
                if (aggregate && a.Bool("per_row") != true) continue;
                var columns = FormulaColumns((object)sheet, sourceName, (object)cell);
                if (columns.Count != 1) return MissingOrAmbiguous(columns.Count, "cột nguồn " + sourceName);
                dynamic column = columns[0];
                int row = Com.Int(cell.Row);
                if (row < Com.Int(column.Row) || row >= Com.Int(column.Row) + Com.Int(column.Rows.Count)) return CheckResult.Fail("Ô công thức không cùng hàng với dữ liệu nguồn.");
                dynamic source = sheet.Cells[row, Com.Int(column.Column)];
                if (!References(formula, sourceName, (object)source, Com.Str((object)cell.Worksheet.Name))) return CheckResult.Fail("Công thức chưa tham chiếu đúng cột " + sourceName + " cùng hàng.");
                sourceCells.Add(source); sourceValues.Add(source.Value2);
            }
            if (a.Str("source_cell") is string address)
            {
                dynamic source = sheet.Range[address];
                if (!References(formula, null, (object)source, Com.Str((object)cell.Worksheet.Name))) return CheckResult.Fail("Công thức chưa tham chiếu đúng ô nguồn.");
                sourceCells.Add(source); sourceValues.Add(source.Value2);
            }
            switch (operation)
            {
                case "if":
                {
                    if (sourceValues.Count != 1) return CheckResult.Review("Chưa xác định được cột cho điều kiện IF.");
                    var arguments = Arguments(formula, "IF");
                    if (arguments.Count != 3) return CheckResult.Fail("Cấu trúc hàm IF chưa đúng.");
                    var condition = Regex.Match(arguments[0], @"^\s*(.*?)\s*(>=|<=|<>|>|<|=)\s*(.*?)\s*$");
                    if (!condition.Success) return CheckResult.Fail("Điều kiện IF chưa đúng yêu cầu.");
                    double threshold = a.Dbl("threshold") ?? 0;
                    string comparator = a.Str("operator", ">");
                    string yes = a.Str("true"), no = a.Str("false");
                    if (Unquote(arguments[1]) == no && Unquote(arguments[2]) == yes)
                    {
                        comparator = comparator switch { ">" => "<=", "<" => ">=", ">=" => "<", "<=" => ">", "=" => "<>", _ => "=" };
                        (yes, no) = (no, yes);
                    }
                    bool direct = References(condition.Groups[1].Value, sourceColumns.FirstOrDefault(), sourceCells[0]) && Constant(condition.Groups[3].Value) is double number && Math.Abs(number - threshold) < 0.000001 && condition.Groups[2].Value == comparator;
                    bool reverse = References(condition.Groups[3].Value, sourceColumns.FirstOrDefault(), sourceCells[0]) && Constant(condition.Groups[1].Value) is double reversed && Math.Abs(reversed - threshold) < 0.000001 && Reverse(condition.Groups[2].Value) == comparator;
                    if (!direct && !reverse) return CheckResult.Fail("Toán tử hoặc ngưỡng IF chưa đúng.");
                    if (Unquote(arguments[1]) != yes || Unquote(arguments[2]) != no) return CheckResult.Fail("Hai nhánh kết quả IF chưa đúng.");
                    double value = Com.Dbl(sourceValues[0]);
                    bool test = comparator switch { ">" => value > threshold, "<" => value < threshold, ">=" => value >= threshold, "<=" => value <= threshold, "=" => value == threshold, _ => value != threshold };
                    expected = test ? yes : no; break;
                }
                case "left":
                {
                    var arguments = Arguments(formula, "LEFT");
                    int count = a.Int("characters") ?? 2;
                    if (arguments.Count != 2 || Constant(arguments[1]) != count) return CheckResult.Fail("Số ký tự lấy bên trái chưa đúng.");
                    string value = Com.Str(sourceValues[0]); expected = value[..Math.Min(count, value.Length)]; break;
                }
                case "upper": expected = Com.Str(sourceValues[0]).ToUpperInvariant(); break;
                case "concat":
                    if (!HasFunction(formula, "CONCAT") && !HasFunction(formula, "CONCATENATE") && !HasFunction(formula, "TEXTJOIN")) return CheckResult.Fail("Chưa dùng hàm nối chuỗi.");
                    expected = string.Join(a.Str("separator", ""), sourceValues.Select(Com.Str)) + a.Str("suffix", ""); break;
                case "multiply":
                {
                    if (!StripStrings(formula).Contains('*')) return CheckResult.Fail("Công thức chưa thực hiện phép nhân yêu cầu.");
                    if (sourceValues.Count != 1 || names.Count != 1) return CheckResult.Review("Chưa xác định được hai thừa số.");
                    dynamic factor = Com.Item(wb.Names, names[0]).RefersToRange;
                    // Excel intersects a single-column name (e.g. Fee) with the formula row.
                    if (Com.Dbl(factor.CountLarge) > 1)
                    {
                        int offset = Com.Int(cell.Row) - Com.Int(factor.Row) + 1;
                        if (Com.Int(factor.Areas.Count) != 1 || Com.Int(factor.Columns.Count) != 1 ||
                            offset < 1 || offset > Com.Int(factor.Rows.Count))
                            return CheckResult.Review("Không xác định được giá trị của tên vùng trên cùng dòng.");
                        factor = factor.Cells[offset, 1];
                    }
                    expected = Com.Dbl(sourceValues[0]) * Com.Dbl(factor.Value2); break;
                }
                case "sum_names":
                    expected = names.Sum(name => NumericValues((object)Com.Item(wb.Names, name).RefersToRange).Sum()); break;
                case "sum": case "average": case "max": case "countblank": case "countzero":
                {
                    var values = a.Bool("per_row") == true ? new List<object>(sourceValues) : new List<object>();
                    foreach (string sourceName in sourceColumns.Where(_ => a.Bool("per_row") != true))
                    {
                        var columns = FormulaColumns((object)sheet, sourceName, (object)cell);
                        if (columns.Count != 1) return MissingOrAmbiguous(columns.Count, "cột nguồn " + sourceName);
                        foreach (dynamic source in ((dynamic)columns[0]).Cells)
                        {
                            if (!References(formula, sourceName, (object)source, Com.Str((object)cell.Worksheet.Name))) return CheckResult.Fail("Công thức chưa tham chiếu đủ vùng dữ liệu nguồn.");
                            values.Add(source.Value2);
                        }
                    }
                    if (a.Str("source_range") is string sourceRange)
                        foreach (dynamic source in sheet.Range[sourceRange].Cells)
                        {
                            if (!References(formula, null, (object)source, Com.Str((object)cell.Worksheet.Name)))
                                return CheckResult.Fail("Công thức chưa tham chiếu đủ vùng dữ liệu nguồn.");
                            values.Add(source.Value2);
                        }
                    if (operation == "countzero")
                    {
                        var args = Arguments(formula, "COUNTIF");
                        string criteria = args.Count == 2 ? Unquote(args[1]) : "";
                        if (criteria.StartsWith("=", StringComparison.Ordinal)) criteria = criteria.Substring(1);
                        if (Constant(criteria) != 0) return CheckResult.Fail("COUNTIF chưa dùng điều kiện bằng 0.");
                        if (a.Bool("per_row") == true && sourceCells.Count > 0)
                        {
                            // A positive Total column can hide a range one column too wide.
                            int row = Com.Int(cell.Row);
                            int first = Com.Int(((dynamic)sourceCells[0]).Column);
                            int last = Com.Int(((dynamic)sourceCells[^1]).Column);
                            foreach (int col in new[] { first - 1, last + 1 })
                            {
                                if (col < 1 || col > Com.Int(sheet.Columns.Count)) continue;
                                dynamic neighbor = sheet.Cells[row, col];
                                string header = Com.Str(sheet.Cells[Com.Int(target.Row) - 1, col].Value2);
                                if (References(args[0], header, (object)neighbor, Com.Str((object)cell.Worksheet.Name)))
                                    return CheckResult.Fail("COUNTIF đang tính cả cột ngoài các tháng yêu cầu.");
                            }
                        }
                    }
                    if (values.Count == 0) return CheckResult.Review("Không xác định được dữ liệu nguồn để tính kết quả.");
                    var numeric = values.Where(IsNumber).Select(v => Convert.ToDouble(v)).ToList();
                    expected = operation switch { "sum" => numeric.Sum(), "average" => numeric.Count == 0 ? null : numeric.Average(), "max" => numeric.Count == 0 ? null : numeric.Max(), "countblank" => values.Count(v => v == null || Com.Str(v) == ""), _ => values.Count(v => IsNumber(v) && Com.Dbl(v) == 0) };
                    break;
                }
                case "fill":
                    if (a.Str("r1c1") is string pattern && !Com.Str(cell.FormulaR1C1).Equals(pattern, StringComparison.OrdinalIgnoreCase)) return CheckResult.Fail("Công thức điền xuống chưa giữ đúng tham chiếu tương đối/hỗn hợp.");
                    break;
            }
            if (expected == null && operation != "fill") return CheckResult.Review("Chưa tính được kết quả mong đợi từ dữ liệu nguồn.");
            if (expected != null && !SameValue(cell.Value2, expected)) return CheckResult.Fail("Kết quả công thức tại " + Com.Str(cell.Address) + " chưa đúng dữ liệu nguồn.");
        }
        return CheckResult.Ok();
    }

    private static CheckResult Filter(dynamic wb, CheckArgs a)
    {
        var ranges = ResolveTarget((object)wb, a, "excel.column");
        if (ranges.Count != 1) return MissingOrAmbiguous(ranges.Count, "cột cần lọc");
        dynamic range = ranges[0], sheet = range.Worksheet;
        int visible = 0;
        double average = NumericValues((object)range).DefaultIfEmpty().Average();
        foreach (dynamic cell in range.Cells)
        {
            bool valid = a.Str("mode") == "above_average" ? IsNumber(cell.Value2) && Com.Dbl(cell.Value2) > average : SameValue(cell.Value2, a.Get("value")?.Deserialize<object>());
            if (Com.True(cell.EntireRow.Hidden)) { if (valid) return CheckResult.Fail("Bộ lọc đang ẩn cả dòng thỏa điều kiện."); continue; }
            visible++;
            if (!valid) return CheckResult.Fail("Các dòng đang hiển thị chưa thỏa điều kiện lọc.");
        }
        if (visible == 0) return CheckResult.Fail("Bộ lọc đang ẩn toàn bộ dữ liệu.");
        bool filterOn = false;
        try { filterOn = Com.True(sheet.FilterMode); } catch { }
        foreach (dynamic table in sheet.ListObjects) { try { filterOn |= Com.True(table.AutoFilter.FilterMode); } catch { } }
        return filterOn ? CheckResult.Ok() : CheckResult.Fail("Chưa áp dụng bộ lọc dữ liệu.");
    }

    private static CheckResult Sort(dynamic wb, CheckArgs a)
    {
        var tables = ResolveTarget((object)wb, a, "excel.table");
        if (tables.Count != 1) return MissingOrAmbiguous(tables.Count, "bảng cần sắp xếp");
        dynamic table = tables[0];
        var keys = a.Get("keys").Value.EnumerateArray().ToList();
        var columns = keys.Select(k => FindTableColumn((object)table, k.GetProperty("column").GetString())).ToList();
        if (columns.Any(c => c == null)) return CheckResult.Fail("Không tìm thấy đủ cột sắp xếp.");
        int count = Com.Int(table.ListRows.Count);
        for (int row = 2; row <= count; row++)
            for (int key = 0; key < keys.Count; key++)
            {
                dynamic column = columns[key];
                object left = column.DataBodyRange.Cells[row - 1, 1].Value2, right = column.DataBodyRange.Cells[row, 1].Value2;
                int cmp = Compare(left, right);
                bool descending = keys[key].TryGetProperty("descending", out var d) && d.GetBoolean();
                if ((descending ? -cmp : cmp) > 0) return CheckResult.Fail("Thứ tự sắp xếp nhiều cấp chưa đúng.");
                if (cmp != 0) break;
            }
        return count > 0 ? CheckResult.Ok() : CheckResult.Fail("Bảng không còn dữ liệu để kiểm tra sắp xếp.");
    }

    private static CheckResult Conditional(dynamic wb, CheckArgs a)
    {
        var ranges = ResolveTarget((object)wb, a, "excel.range");
        if (ranges.Count != 1) return MissingOrAmbiguous(ranges.Count, "vùng định dạng có điều kiện");
        dynamic range = ranges[0];
        if (a.Bool("absent") == true) return Com.Int(range.FormatConditions.Count) == 0 ? CheckResult.Ok() : CheckResult.Fail("Quy tắc Conditional Formatting vẫn còn.");
        foreach (dynamic condition in range.FormatConditions)
        {
            if (a.Int("icon_set") is int id && (Com.Int(condition.Type) != 6 || Com.Int(condition.IconSet.ID) != id)) continue;
            if (a.Bool("exact_range") == true && NormalizeAddress(Com.Str(condition.AppliesTo.Address)) != NormalizeAddress(Com.Str(range.Address))) continue;
            return CheckResult.Ok();
        }
        return CheckResult.Fail("Chưa có đúng bộ biểu tượng hoặc phạm vi áp dụng.");
    }

    private static CheckResult Hyperlink(dynamic wb, CheckArgs a)
    {
        var targets = ResolveTarget((object)wb, a, "excel.range");
        if (targets.Count != 1) return MissingOrAmbiguous(targets.Count, "ô có liên kết");
        dynamic target = targets[0];
        if (a.Bool("absent") == true)
            return Com.Int(target.Hyperlinks.Count) == 0 && (a.Str("preserve_text") == null || Same(Com.Str(target.Value2), a.Str("preserve_text"))) ? CheckResult.Ok() : CheckResult.Fail("Liên kết chưa xóa hoặc văn bản đã bị thay đổi.");
        foreach (dynamic link in target.Hyperlinks)
            if ((a.Str("address") == null || Same(Com.Str(link.Address), a.Str("address"))) && (a.Str("sub_address") == null || Same(Com.Str(link.SubAddress).Replace("'", ""), a.Str("sub_address")))) return CheckResult.Ok();
        return CheckResult.Fail("Liên kết chưa trỏ đúng địa chỉ.");
    }

    private static CheckResult Sparkline(dynamic wb, CheckArgs a)
    {
        var targets = ResolveTarget((object)wb, a, "excel.range");
        if (targets.Count != 1) return MissingOrAmbiguous(targets.Count, "vùng sparkline");
        dynamic range = targets[0];
        foreach (dynamic cell in range.Cells)
        {
            bool found = false;
            foreach (dynamic group in cell.SparklineGroups)
            {
                if (a.Int("spark_type") is int type && Com.Int(group.Type) != type) continue;
                foreach (dynamic spark in MosRequirementChecks.Items((object)group))
                {
                    if (NormalizeAddress(Com.Str(spark.Location.Address)) != NormalizeAddress(Com.Str(cell.Address))) continue;
                    if (a.Str("source") is string source && !NormalizeAddress(Com.Str(spark.SourceData)).EndsWith(NormalizeAddress(source))) continue;
                    if (a.Str("source_columns") is string sourceColumns)
                    {
                        var ends = sourceColumns.Split(':');
                        string want = ends[0] + Com.Int(cell.Row) + ":" + ends[^1] + Com.Int(cell.Row);
                        string data = Com.Str(spark.SourceData);
                        int separator = data.LastIndexOf('!');
                        if (separator >= 0)
                        {
                            string sheet = data.Substring(0, separator).Trim('\'').Replace("''", "'");
                            if (!Same(sheet.Substring(sheet.LastIndexOf(']') + 1), Com.Str(range.Worksheet.Name))) continue;
                        }
                        if (NormalizeAddress(data.Substring(separator + 1)) != NormalizeAddress(want)) continue;
                    }
                    found = true;
                }
            }
            if (!found) return CheckResult.Fail("Sparkline chưa đúng kiểu, ô đích hoặc nguồn dữ liệu.");
        }
        return CheckResult.Ok();
    }

    private static CheckResult Chart(dynamic wb, CheckArgs a)
    {
        var charts = ResolveTarget((object)wb, a, "excel.chart");
        if (charts.Count != 1) return MissingOrAmbiguous(charts.Count, "biểu đồ cần chấm");
        dynamic chart = charts[0];
        if (a.Int("plot_by") is int plotBy && Com.Int(chart.PlotBy) != plotBy) return CheckResult.Fail("Chưa hoán đổi hàng và cột của biểu đồ.");
        if (a.Int("series_count") is int count && Com.Int(chart.SeriesCollection().Count) != count) return CheckResult.Fail("Số chuỗi dữ liệu của biểu đồ chưa đúng.");
        if (a.Str("source_sheet") is string sourceSheet)
        {
            if (Com.Int(chart.SeriesCollection().Count) == 0) return CheckResult.Fail("Biểu đồ không còn dữ liệu.");
            foreach (dynamic series in chart.SeriesCollection())
                if (!Com.Str((object)series.Formula).Replace("'", "").Contains(sourceSheet + "!", StringComparison.OrdinalIgnoreCase))
                    return CheckResult.Fail("Biểu đồ cần lấy dữ liệu từ " + sourceSheet + ".");
        }
        if (a.Int("chart_type") is int type && Com.Int(chart.ChartType) != type) return CheckResult.Fail("Loại biểu đồ chưa đúng.");
        if (a.Int("style") is int style && Com.Int(chart.ChartStyle) != style) return CheckResult.Fail("Chart Style chưa đúng.");
        if (a.Int("color") is int color && Com.Int(chart.ChartColor) != color) return CheckResult.Fail("Bảng màu biểu đồ chưa đúng.");
        if (a.Bool("monochromatic") == true && Com.Int(chart.ChartColor) < 5) return CheckResult.Fail("Chưa chọn nhóm màu Monochromatic.");
        if (a.Bool("legend") is bool legend && Com.True(chart.HasLegend) != legend) return CheckResult.Fail("Trạng thái chú giải chưa đúng.");
        if (a.Int("legend_position") is int position && (!Com.True(chart.HasLegend) || Com.Int(chart.Legend.Position) != position)) return CheckResult.Fail("Vị trí chú giải chưa đúng.");
        if (a.Bool("data_table") is bool dataTable && Com.True(chart.HasDataTable) != dataTable) return CheckResult.Fail("Bảng dữ liệu dưới biểu đồ chưa đúng.");
        if (a.Bool("legend_keys") is bool keys && (!Com.True(chart.HasDataTable) || Com.True(chart.DataTable.ShowLegendKey) != keys)) return CheckResult.Fail("Legend Keys của Data Table chưa đúng.");
        if (a.Str("axis_title") is string axisTitle)
        {
            dynamic axis = chart.Axes(a.Int("axis") ?? 2, 1);
            if (!Com.True(axis.HasTitle) || !Same(Com.Str(axis.AxisTitle.Text), axisTitle)) return CheckResult.Fail("Tiêu đề trục chưa đúng.");
        }
        if (a.Str("chart_sheet") is string chartSheet && !Same(Com.Str(chart.Name), chartSheet)) return CheckResult.Fail("Chưa chuyển sang Chart Sheet đúng tên.");
        if (a.List("series").Count > 0)
        {
            var series = MosRequirementChecks.Items((object)chart.SeriesCollection()).ToList();
            var names = series.Select(s => Com.Str(((dynamic)s).Name).Trim('=', '"')).ToList();
            foreach (string expected in a.List("series")) if (!names.Any(name => Same(name, expected))) return CheckResult.Fail("Chưa có đúng series " + expected + ".");
            if (a.Bool("only_series") == true && series.Count != a.List("series").Count) return CheckResult.Fail("Biểu đồ còn series ngoài yêu cầu.");
        }
        if (a.Str("category_contains") is string category)
        {
            bool found = false;
            foreach (dynamic series in chart.SeriesCollection())
                if (series.XValues is Array values) found |= values.Cast<object>().Any(v => Same(Com.Str(v), category));
            if (!found) return CheckResult.Fail("Biểu đồ chưa chứa nhãn nhóm " + category + ".");
        }
        if (a.Bool("values_only") == true)
            foreach (dynamic series in chart.SeriesCollection())
            {
                if (!Com.True(series.HasDataLabels)) return CheckResult.Fail("Chưa có Data Labels.");
                foreach (dynamic label in series.DataLabels())
                    if (!Com.True(label.ShowValue) || Com.True(label.ShowSeriesName) || Com.True(label.ShowCategoryName) || Com.True(label.ShowPercentage) || Com.True(label.ShowLegendKey)) return CheckResult.Fail("Data Labels chưa chỉ hiển thị Values.");
            }
        return CheckResult.Ok();
    }

    private static CheckResult Data(dynamic wb, CheckArgs a)
    {
        var targets = ResolveTarget((object)wb, a, "excel.range");
        if (a.Bool("table_absent") == true)
        {
            foreach (dynamic target in targets)
            {
                dynamic sheet = target.Worksheet;
                foreach (dynamic table in sheet.ListObjects)
                    if (sheet.Application.Intersect(target, table.Range) != null) return CheckResult.Fail("Vùng vẫn còn là Table.");
            }
        }
        if (targets.Count == 0 && !a.Has("cells")) return CheckResult.Fail("Không tìm thấy vùng dữ liệu cần kiểm tra.");
        if (a.Str("not_contains") is string text)
            foreach (dynamic target in targets)
                foreach (dynamic cell in BoundedCells((object)target))
                    if (Same(Com.Str(cell.Value2), text)) return CheckResult.Fail("Bản ghi cần xóa/thay thế vẫn còn: " + text + ".");
        if (a.Bool("empty") == true)
            foreach (dynamic target in targets)
                foreach (dynamic cell in BoundedCells((object)target))
                    if (cell.Value2 != null || Com.True(cell.HasFormula)) return CheckResult.Fail("Vùng chưa được xóa nội dung.");
        if (a.Get("cells") is JsonElement cells)
            foreach (var cell in cells.EnumerateArray())
            {
                dynamic sheet = Com.Item(wb.Worksheets, cell.GetProperty("sheet").GetString());
                dynamic range = sheet.Range[cell.GetProperty("cell").GetString()];
                if (!MosRequirementChecks.Equal((object)range.Value2, cell.GetProperty("value"))) return CheckResult.Fail("Dữ liệu ngoài phạm vi sửa đã bị thay đổi.");
            }
        return CheckResult.Ok();
    }

    private static CheckResult FormatMatch(dynamic wb, CheckArgs a)
    {
        var source = MosRequirementChecks.Targets((object)wb, a.Get("source").Value).ToList();
        var destination = MosRequirementChecks.Targets((object)wb, a.Get("destination").Value).ToList();
        if (source.Count != 1 || destination.Count != 1) return CheckResult.Review("Chưa xác định duy nhất vùng sao chép định dạng.");
        dynamic from = source[0], to = destination[0];
        int sourceRows = Com.Int(from.Rows.Count), sourceColumns = Com.Int(from.Columns.Count);
        foreach (dynamic cell in to.Cells)
        {
            int row = (Com.Int(cell.Row) - Com.Int(to.Row)) % sourceRows + 1;
            int column = (Com.Int(cell.Column) - Com.Int(to.Column)) % sourceColumns + 1;
            dynamic reference = from.Cells[row, column];
            foreach (string property in new[] { "NumberFormat", "Font.Name", "Font.Size", "Font.Bold", "Font.Italic", "Font.Color", "Interior.Color", "HorizontalAlignment", "VerticalAlignment", "WrapText", "Orientation", "IndentLevel" })
                if (Com.Str(MosRequirementChecks.Read((object)reference, property)) != Com.Str(MosRequirementChecks.Read((object)cell, property))) return CheckResult.Fail("Định dạng ô đích chưa giống nguồn: " + property + ".");
        }
        return CheckResult.Ok();
    }

    private static IEnumerable<object> BoundedCells(object target)
    {
        dynamic range = target;
        dynamic used = range.Worksheet.UsedRange;
        dynamic intersection = range.Application.Intersect(range, used);
        if (intersection == null) return Array.Empty<object>();
        if (Com.Dbl(intersection.CountLarge) > 20000) throw new InvalidOperationException("V?ng d? li?u qu? r?ng ?? ki?m tra t?ng ?.");
        return MosRequirementChecks.Items((object)intersection.Cells);
    }

    private static string NormalizeAddress(string value) => value.Replace("$", "").Replace(" ", "").ToUpperInvariant();
    private static bool IsNumber(object value) => value is byte or short or int or long or float or double or decimal;
    private static bool SameValue(object actual, object expected)
    {
        if (expected is JsonElement json) return MosRequirementChecks.Equal(actual, json);
        if (IsNumber(actual) && IsNumber(expected)) return Math.Abs(Com.Dbl(actual) - Com.Dbl(expected)) <= 0.000001 * Math.Max(1, Math.Abs(Com.Dbl(expected)));
        return Same(Com.Str(actual), Com.Str(expected));
    }
    private static IEnumerable<double> NumericValues(object range)
    {
        foreach (dynamic cell in ((dynamic)range).Cells) if (IsNumber(cell.Value2)) yield return Com.Dbl(cell.Value2);
    }
    private static int Compare(object left, object right) => IsNumber(left) && IsNumber(right) ? Com.Dbl(left).CompareTo(Com.Dbl(right)) : string.Compare(Com.Str(left), Com.Str(right), StringComparison.OrdinalIgnoreCase);
    private static string StripStrings(string formula) => Regex.Replace(formula, "\"(?:\"\"|[^\"])*\"", "\"\"");
    private static bool HasFunction(string formula, string function) => Regex.IsMatch(StripStrings(formula), @"(?<![A-Za-z0-9_])(?:_xlfn\.)?" + Regex.Escape(function) + @"\s*\(", RegexOptions.IgnoreCase);
    private static bool References(string formula, string column, object cell, string formulaSheet = null)
    {
        dynamic range = cell;
        string sourceSheet = Com.Str(range.Worksheet.Name);
        string clean = StripStrings(formula);
        if (column != null)
        {
            foreach (var token in StructuredTokens(clean))
            {
                foreach (dynamic table in range.Worksheet.ListObjects)
                {
                    if (token.Name.Length > 0 ? !Same(Com.Str(table.Name), token.Name) : formulaSheet != null && !Same(sourceSheet, formulaSheet)) continue;
                    dynamic current = FindTableColumn((object)table, column);
                    if (current == null || current.DataBodyRange == null || Com.Int(current.Range.Column) != Com.Int(range.Column) || Com.Int(range.Row) < Com.Int(current.DataBodyRange.Row) || Com.Int(range.Row) >= Com.Int(current.DataBodyRange.Row) + Com.Int(current.DataBodyRange.Rows.Count)) continue;
                    if (Regex.IsMatch(Normalize(token.Reference), @"\[+@?\[?" + Regex.Escape(Normalize(column)) + @"\]+", RegexOptions.IgnoreCase)) return true;
                    foreach (Match span in Regex.Matches(token.Reference, @"\[([^\[\]]+)\]\s*:\s*\[([^\[\]]+)\]"))
                    {
                        dynamic first = FindTableColumn((object)table, span.Groups[1].Value), last = FindTableColumn((object)table, span.Groups[2].Value);
                        if (first != null && last != null && Com.Int(current.Index) >= Com.Int(first.Index) && Com.Int(current.Index) <= Com.Int(last.Index)) return true;
                    }
                }
            }
        }
        int row = Com.Int(range.Row), col = Com.Int(range.Column);
        const string address = @"\$?([A-Z]{1,3})\$?([0-9]+)";
        foreach (Match m in Regex.Matches(clean, @"(?<![A-Za-z0-9_])(?:(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_]*))!)?" + address + @"(?::" + address + @")?(?![A-Za-z0-9_])", RegexOptions.IgnoreCase))
        {
            string sheet = m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Success ? m.Groups[2].Value : formulaSheet ?? sourceSheet;
            if (!Same(sheet,sourceSheet)) continue;
            int left = ColumnNumber(m.Groups[3].Value), top = int.Parse(m.Groups[4].Value);
            int right = m.Groups[5].Success ? ColumnNumber(m.Groups[5].Value) : left, bottom = m.Groups[6].Success ? int.Parse(m.Groups[6].Value) : top;
            if (row >= top && row <= bottom && col >= left && col <= right) return true;
        }
        return false;
    }
    private static IEnumerable<(string Name, string Reference)> StructuredTokens(string formula)
    {
        for (int start = 0; start < formula.Length; start++)
        {
            if (formula[start] != '[') continue;
            int depth = 1, end = start + 1;
            while (end < formula.Length && depth > 0) { if (formula[end] == '[') depth++; if (formula[end] == ']') depth--; end++; }
            if (depth != 0) yield break;
            int before = start - 1;
            while (before >= 0 && (char.IsLetterOrDigit(formula[before]) || formula[before] is '_' or '.')) before--;
            yield return (formula[(before + 1)..start], formula[start..end]);
            start = end - 1;
        }
    }
    private static int ColumnNumber(string value) => value.ToUpperInvariant().Aggregate(0,(n,c) => n*26+c-'A'+1);
    private static List<string> Arguments(string formula, string function)
    {
        var match = Regex.Match(formula, @"(?<![A-Za-z0-9_])(?:_xlfn\.)?" + Regex.Escape(function) + @"\s*\(", RegexOptions.IgnoreCase);
        var result = new List<string>(); if (!match.Success) return result;
        int depth = 0, brackets = 0, start = match.Index + match.Length; bool quote = false;
        for (int i = start; i < formula.Length; i++)
        {
            char c = formula[i];
            if (c == '"') { if (quote && i + 1 < formula.Length && formula[i + 1] == '"') i++; else quote = !quote; }
            if (quote) continue;
            if (c == '[') brackets++; else if (c == ']') brackets--;
            if (brackets > 0) continue;
            if (c == '(') depth++;
            else if (c == ')') { if (depth-- == 0) { result.Add(formula[start..i].Trim()); return result; } }
            else if (c is ',' or ';' && depth == 0) { result.Add(formula[start..i].Trim()); start = i + 1; }
        }
        return new();
    }
    private static double? Constant(string text)
    {
        text = text.Trim();
        if (text.EndsWith("%", StringComparison.Ordinal) && double.TryParse(text[..^1], NumberStyles.Float, CultureInfo.InvariantCulture, out var percent)) return percent / 100;
        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) return number;
        if (text.Split('/') is { Length: 2 } parts && Constant(parts[0]) is double numerator && Constant(parts[1]) is double denominator && denominator != 0) return numerator / denominator;
        return null;
    }
    private static string Unquote(string text) => text.Trim().Trim('"').Replace("\"\"", "\"");
    private static string Reverse(string op) => op switch { ">" => "<", "<" => ">", ">=" => "<=", "<=" => ">=", _ => op };
}
