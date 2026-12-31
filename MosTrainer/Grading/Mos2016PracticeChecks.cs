using System.Text.RegularExpressions;
using MosTrainer.Office;
using static MosTrainer.Grading.CheckResult;

namespace MosTrainer.Grading;

internal static partial class Mos2016Checks
{
    private static IEnumerable<string> StudentFolders(string root)
    {
        return Directory.EnumerateDirectories(root).Where(path =>
            (File.GetAttributes(path) & FileAttributes.ReparsePoint) == 0 &&
            Regex.IsMatch(Path.GetFileName(path), @"^T2_[\p{L}][\p{L} ._-]*_[A-Za-z0-9]*\d[A-Za-z0-9]*$", RegexOptions.IgnoreCase));
    }

    private static bool RecoveryFolder(string root, string selected, bool student)
    {
        if (string.IsNullOrWhiteSpace(root) || !Directory.Exists(selected)) return false;
        var dir = new DirectoryInfo(selected);
        if ((dir.Attributes & FileAttributes.ReparsePoint) != 0 ||
            !string.Equals(dir.Parent?.FullName, new DirectoryInfo(root).FullName, StringComparison.OrdinalIgnoreCase)) return false;
        return student ? Regex.IsMatch(dir.Name, @"^CLC_T2_[\p{L}][\p{L} ._-]*_[A-Za-z0-9]*\d[A-Za-z0-9]*$", RegexOptions.IgnoreCase)
            : dir.Name.Equals("Van ban", StringComparison.OrdinalIgnoreCase);
    }

    private static CheckResult Practice(dynamic doc, CheckArgs a)
    {
        string msg = a.Str("message", "Kiểm tra lại yêu cầu của bước này.");
        string mode = a.Str("mode");
        switch (mode)
        {
            case "developer":
            case "quick":
            case "customTab":
            case "qat":
                return Check(CheckRibbonExport((string)doc.Path,a), msg);
            case "ribbon":
                if (!Same((object)doc.Application.Selection.Text,a.Str("anchor"))) return Fail(msg);
                return Check(Com.True((object)doc.Application.CommandBars.GetPressedMso("MinimizeRibbon")) == a.Bool("folded").Value,msg);
            case "otherDoc":
                foreach (dynamic other in Items((object)doc.Application.Documents))
                {
                    if (!Same((object)other.Path,(object)doc.Path) || !Same((object)other.Name,a.Str("file"))) continue;
                    if (!Com.True((object)other.Saved) || a.Int("format") is int format && other.SaveFormat != format) return Fail(msg);
                    foreach (string titleText in a.List("texts"))
                    {
                        dynamic range=WordRequirementChecks.Find((object)other,titleText);
                        if (range==null || a.Bool("headings")==true && range.Paragraphs[1].OutlineLevel!=1) return Fail(msg);
                        if (a.Bool("center")==true && titleText==a.List("texts")[0] &&
                            (!Com.True((object)range.Font.Bold) || range.ParagraphFormat.Alignment!=1)) return Fail(msg);
                    }
                    return Ok();
                }
                return Fail(msg);
            case "arrange":
            case "switchWindow":
                if (doc.Windows.Count < 2) return Fail(msg);
                if (mode=="switchWindow") return Check(doc.ActiveWindow.WindowNumber==2 &&
                    Same((object)doc.Application.Selection.Text,"Biên bản ghi nhớ"), msg);
                dynamic first=doc.Windows[1],second=doc.Windows[2];
                return Check(first.Visible && second.Visible &&
                    (first.Left+first.Width<=second.Left+12 || second.Left+second.Width<=first.Left+12 ||
                     first.Top+first.Height<=second.Top+12 || second.Top+second.Height<=first.Top+12),msg);
            case "diagramFrame":
                var diagrams=Items((object)doc.Shapes).Where(s=>s.Type==24)
                    .Concat(Items((object)doc.InlineShapes).Where(s=>s.Type==15)).ToList();
                return Check(diagrams.Count>=2 && diagrams.Any(s=>s.Line.ForeColor.RGB==255 && Math.Abs(s.Line.Weight-3)<.1 &&
                    Items((object)s.SmartArt.AllNodes).Any(node=>Same((object)node.TextFrame2.TextRange.Text,a.Str("anchor")))),msg);
            case "folder":
                string dir = Com.Str((object)doc.Path);
                return Check(Directory.Exists(dir) && StudentFolders(dir).Any(), msg);
            case "normalView":
                if (doc.Windows.Count == 0) return Fail(msg);
                return Check(doc.Slides.Count >= 24 && doc.Windows[1].ViewType == 9 &&
                    FooterLayoutEdited((object)doc), msg);
            case "customDays":
                for (int i = 1; i <= doc.Application.CustomListCount; i++)
                {
                    var list = (Array)doc.Application.GetCustomListContents(i);
                    if (list.Cast<object>().Select(Norm).SequenceEqual(a.List("days"), StringComparer.OrdinalIgnoreCase)) return Ok();
                }
                return Fail(msg);
            case "closed":
                return Check(Items((object)doc.Application.Workbooks).All(b =>
                    !Same((object)b.Path, (object)doc.Path) ||
                    !Same((object)b.Name, a.Str("file")) && Com.True((object)b.Saved)), msg);
            case "saveAs":
                if (doc.FileFormat != a.Int("format").Value || !Same(Path.GetExtension((string)doc.FullName), a.Str("extension"))) return Fail(msg);
                return Sheet(doc, a);
            case "calendar":
                return Check(Calendar((object)doc, a.Int("step").Value), msg);
            case "marks":
                dynamic view = doc.ActiveWindow.View;
                return Check(Same((object)doc.Application.Selection.Text,a.Str("anchor")) && view.ShowTabs &&
                    view.ShowSpaces == a.Bool("spaces").Value && !view.ShowAll && !view.ShowParagraphs &&
                    !view.ShowHiddenText && !view.ShowHyphens && !view.ShowObjectAnchors, msg);
            case "evenSection":
                dynamic heading = WordRequirementChecks.Find((object)doc,a.Str("anchor"));
                return Check(heading != null && heading.Sections[1].Index > 1 &&
                    heading.Sections[1].Range.Start == heading.Start && heading.Sections[1].PageSetup.SectionStart == 3,msg);
            case "list":
                return Check(MatchesList((object)doc,a),msg);
            case "endnote":
            case "footnote":
            case "removeNote":
                bool attached = false;
                foreach (dynamic note in Items(mode=="endnote" ? (object)doc.Endnotes : (object)doc.Footnotes))
                {
                    int start = note.Reference.Start;
                    string prev = Norm((object)doc.Range(Math.Max(0,start-75),start).Text);
                    if (!prev.EndsWith(a.Str("anchor"), StringComparison.OrdinalIgnoreCase)) continue;
                    if(a.Has("after"))
                    {
                        dynamic earlier=WordRequirementChecks.Find((object)doc,a.Str("after"));
                        if(earlier==null || earlier.End>=start)continue;
                    }
                    if (a.Bool("first")==true)
                    {
                        dynamic firstMatch=WordRequirementChecks.Find((object)doc,a.Str("anchor"));
                        if(firstMatch==null || firstMatch.End!=start)continue;
                    }
                    attached = true;
                    if (mode != "removeNote" && Same(Com.Str((object)note.Range.Text).TrimStart('\x02',' ')
                        .Replace("Tố chức Giáo dục","Tổ chức Giáo dục"),a.Str("text"))) return Ok();
                }
                return Check(mode == "removeNote" && !attached && WordRequirementChecks.Find((object)doc,a.Str("anchor")) != null, msg);
            case "citation":
                foreach (dynamic source in Items((object)doc.Bibliography.Sources))
                {
                    var xml = System.Xml.Linq.XDocument.Parse((string)source.XML);
                    string all = Norm(string.Join(" ", xml.Descendants().Where(v => !v.HasElements).Select(v => v.Value)));
                    if (a.Str("author").Split(' ').All(word => all.Contains(word,StringComparison.OrdinalIgnoreCase)) &&
                        xml.Descendants().Any(e => e.Name.LocalName == "Year" && e.Value == a.Str("year"))) return Ok();
                }
                return Fail(msg);
            case "tocLevels":
                if (doc.TablesOfContents.Count < 1) return Fail(msg);
                var levels = new HashSet<int>();
                foreach (dynamic entry in Items((object)doc.TablesOfContents[1].Range.Paragraphs))
                {
                    string style = Com.Str((object)entry.Range.get_Style().NameLocal);
                    var number = Regex.Match(style, @"\d+$");
                    if (number.Success) levels.Add(int.Parse(number.Value));
                }
                return Check(levels.SetEquals(new[] {1,3}),msg);
            case "outlineNumbers":
                var found = new HashSet<int>();
                foreach (dynamic p in Items((object)doc.Paragraphs))
                {
                    int level = p.OutlineLevel;
                    if (level < 1 || level > 3) continue;
                    string label = Norm((object)p.Range.ListFormat.ListString).TrimEnd('.');
                    if (!Regex.IsMatch(label, @"^\d+(\.\d+)*$") || label.Split('.').Length != level) return Fail(msg);
                    found.Add(level);
                }
                return Check(found.Count == 3,msg);
            case "tabs":
                dynamic title = WordRequirementChecks.Find((object)doc,"lịch hoạt động");
                if (title == null) return Fail(msg);
                dynamic para = title.Paragraphs[1];
                for (int i=0;i<4;i++)
                {
                    para = para.Next();
                    if (para == null || Math.Abs(para.LeftIndent-72)>1) return Fail(msg);
                    var stops = Items((object)para.TabStops).ToList();
                    if (!stops.Any(t => Math.Abs(t.Position-180)<1 && t.Alignment==0 && (i==0 || t.Leader==1)) ||
                        !stops.Any(t => Math.Abs(t.Position-396)<1 && t.Alignment==1 && (i==0 || t.Leader==2))) return Fail(msg);
                }
                return Ok();
            case "columns":
                if (doc.Tables.Count < 1) return Fail(msg);
                dynamic table = doc.Tables[1];
                if (table.Columns.Count < 5 || table.Rows.Count < 2) return Fail(msg);
                foreach (dynamic cell in Items((object)table.Range.Cells))
                {
                    int col = cell.ColumnIndex;
                    if (cell.RowIndex == 1) continue;
                    if (col==1 && Math.Abs(cell.Width-36)>1 || col==2 && Math.Abs(cell.Width-158.4)>1) return Fail(msg);
                    if (cell.VerticalAlignment != 1 || col != 2 && cell.Range.ParagraphFormat.Alignment != (col==5?2:1)) return Fail(msg);
                }
                return Ok();
            case "vertical":
                if (doc.Tables.Count == 0) return Fail(msg);
                foreach (string word in new[]{"Toán","Lý","Hoá"})
                {
                    dynamic hit = WordRequirementChecks.Find((object)doc, word);
                    if (hit == null || !hit.Information[12] || hit.Cells.Count < 1) return Fail(msg);
                    dynamic cell = hit.Cells[1];
                    if (cell.Range.Orientation == 0 || cell.Shading.BackgroundPatternColor == -16777216) return Fail(msg);
                }
                return Ok();
        }
        dynamic ws = FindSheet((object)doc, a.Str("sheet"));
        if (ws == null) return Fail(msg);
        switch (mode)
        {
            case "selection":
                dynamic selected = doc.Application.ActiveCell;
                return Check(selected!=null && Same((object)selected.Worksheet.Parent.FullName,(object)doc.FullName) &&
                    Same((object)selected.Worksheet.Name, a.Str("sheet")) &&
                    doc.Application.Intersect(selected,ws.Range[a.Str("range")]) != null &&
                    Norm((object)selected.Value2).Contains(a.Str("needle"),StringComparison.OrdinalIgnoreCase),msg);
            case "noBreaks":
                return Check(!Items((object)ws.HPageBreaks).Any(b=>b.Type==-4135) &&
                    !Items((object)ws.VPageBreaks).Any(b=>b.Type==-4135) && ws.Rows[21].PageBreak!=-4135,msg);
            case "shadow":
                if (ws.ChartObjects().Count==0) return Fail(msg);
                dynamic font=ws.ChartObjects(1).Chart.ChartArea.Format.TextFrame2.TextRange.Font;
                return Check(font.Fill.ForeColor.RGB==0 && Com.True((object)font.Shadow.Visible),msg);
            case "examTable":
                int row = a.Int("row").Value;
                dynamic heading = ws.Range[$"A{row}:J{row+1}"];
                return Check(heading.Interior.Color == 65535 && Com.True((object)heading.Font.Bold) &&
                    Com.True((object)ws.Range[$"A{row-1}"].Font.Bold) &&
                    Com.True((object)ws.Range[$"A{row-1}"].MergeCells) &&
                    Borders((object)ws.Range[$"A{row+2}:J{row+6}"],a), msg);
            case "delivery":
                return Check(Com.True((object)ws.Range["A3"].MergeCells) && Com.True((object)ws.Range["A3"].Font.Bold) &&
                    ws.Range["B15:D15"].Interior.Color == 255 && ws.Range["B15:D15"].Font.Color == 65535 &&
                    ws.Range["B14"].Interior.Color == 65535 && ws.Range["F14"].Interior.Color == 65535 &&
                    Borders((object)ws.Range["A6:F11"],a), msg);
            case "borders":
                if (a.Str("diagonal") is string diagonal && ws.Range[diagonal].Borders[5].LineStyle == -4142) return Fail(msg);
                return Check(Borders((object)ws.Range[a.Str("range")],a),msg);
            case "lineSeries":
                foreach (dynamic chart in Items((object)ws.ChartObjects()))
                    if (chart.Chart.ChartType is 4 or 65 && Items((object)chart.Chart.SeriesCollection()).Any(s =>
                        Same((object)s.Name,"SL") && Com.Str((object)s.Formula).Replace("$","").Contains(a.Str("source")))) return Ok();
                return Fail(msg);
            case "points":
                foreach (dynamic group in Items((object)ws.Range[a.Str("range")].SparklineGroups))
                {
                    if (a.List("marks").All(mark => Com.True(MosRequirementChecks.Read((object)group,"Points."+mark+".Visible"))) &&
                        (group.Type != 1 || group.Points.Highpoint.Color.Color == 255 && group.Points.Lowpoint.Color.Color == 65535)) return Ok();
                }
                return Fail(msg);
            case "pieLabels":
                foreach (dynamic chart in Items((object)ws.ChartObjects()))
                foreach (dynamic series in Items((object)chart.Chart.SeriesCollection()))
                    if (Com.True((object)series.HasDataLabels) && Com.True((object)series.DataLabels().ShowPercentage) &&
                        series.DataLabels().Position == 3) return Ok();
                return Fail(msg);
            case "behind":
                if (Norm((object)ws.Range["D17"].Value2).Length != 0) return Fail(msg);
                var objects = Items((object)ws.Shapes).ToList();
                foreach (dynamic shape in objects)
                    if (shape.Type == 1 && !Com.True((object)shape.Fill.Visible) && Same((object)shape.TextFrame2.TextRange.Text,"Hình 1") &&
                        objects.Any(img => img.Type == 13 && img.ZOrderPosition < shape.ZOrderPosition &&
                            img.Left < shape.Left+shape.Width && img.Left+img.Width > shape.Left && img.Top < shape.Top+shape.Height && img.Top+img.Height > shape.Top)) return Ok();
                return Fail(msg);
            case "outlineTotals":
                int periods=0,regions=0;
                for (int r=2;r<=ws.UsedRange.Rows.Count && r<300;r++)
                {
                    if (!Com.Str((object)ws.Cells[r,3].Formula).StartsWith("=SUBTOTAL(",StringComparison.OrdinalIgnoreCase)) continue;
                    bool hidden = Com.True((object)ws.Rows[r].Hidden);
                    if (Norm((object)ws.Cells[r,2].Value2).Length>0) { if (hidden) return Fail(msg); regions++; }
                    else if (hidden) periods++;
                }
                return Check(periods>0 && regions>0,msg);
        }
        return Review("Chưa hỗ trợ tiêu chí " + mode);
    }

    private static bool MatchesList(object document, CheckArgs args)
    {
        dynamic doc = document;
        var texts = args.List("texts");
        var labels = args.List("labels");
        int index = 0;
        foreach (dynamic paragraph in Items((object)doc.Paragraphs))
        {
            dynamic range = paragraph.Range;
            if (!Norm((object)range.Text).StartsWith(texts[index],StringComparison.OrdinalIgnoreCase)) continue;
            if (args.Bool("outside")==true && range.Information[12]) continue;
            int type = range.ListFormat.ListType;
            if (type!=args.Int("kind").Value && !(type==4 && args.Int("kind")==3)) continue;
            if (args.Int("spacing") is int spacing && paragraph.LineSpacingRule!=spacing) return false;
            if (labels.Count>0)
            {
                string label=Norm((object)range.ListFormat.ListString);
                bool match = labels[index] switch
                {
                    "o" => label is "o" or "○" or "\uf06f",
                    "➢" => label is "➢" or "➤" or "→" or "\uf0d8" or "\uf0e0",
                    "▪" => label is "▪" or "■" or "\uf0a7",
                    "a." => label is "a." or "a)",
                    _ => label==labels[index]
                };
                if (!match) return false;
            }
            if (++index==texts.Count) return true;
        }
        return false;
    }

    private static bool FooterLayoutEdited(object deck)
    {
        dynamic doc = deck;
        foreach (dynamic layout in Items((object)doc.SlideMaster.CustomLayouts))
            if (SlideText((object)layout).Contains("Trung Tâm Tin Học",StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    private static bool Borders(object range,CheckArgs a)
    {
        dynamic block=range;
        for(int i=7;i<=12;i++)
        {
            dynamic edge = block.Borders[i];
            object line = edge.LineStyle;
            if (line == null || line is DBNull || Com.Int(line)==-4142) return false;
            if (a.Int("theme") is int theme && (edge.ThemeColor != theme || Math.Abs(edge.TintAndShade-a.Dbl("tint").Value)>.02)) return false;
        }
        return true;
    }

    private static bool Calendar(object primary,int step)
    {
        dynamic original = primary;
        dynamic book = Items((object)original.Application.Workbooks).FirstOrDefault(b =>
            Same((object)b.Name,"CalendarVer2016.xlsx") && Same((object)b.Path,(object)original.Path));
        if (book == null) return false;
        var months = System.Globalization.CultureInfo.InvariantCulture.DateTimeFormat.MonthNames.Take(12).ToArray();
        for(int i=0;i<months.Length;i++)
        {
            dynamic ws=FindSheet((object)book,months[i]);
            if(ws==null || !Same((object)ws.Range["B2"].Value2,"SUNDAY") || !Same((object)ws.Range["H2"].Value2,"SATURDAY")) return false;
            // E13:H14 is one merged notes field, not a Saturday entry.
            if(step==5 && (Com.Int((object)ws.Range["B2:B14"].Font.Color)!=255 ||
                Com.Int((object)ws.Range["H2:H12"].Font.Color)!=255)) return false;
            if(step==6 && Com.Int((object)ws.Tab.Color)!=new[]{5287936,255,65535,6299648}[i/3]) return false;
        }
        if (step is 4 or 5 or 6) return true;
        dynamic jan=book.Worksheets["January"], cal=FindSheet((object)book,"Calendar");
        switch(step)
        {
            case 7: return FindSheet((object)book,"New") != null;
            case 8: return Same((object)book.Worksheets[1].Name,"Yeu cau") && book.Worksheets[1].UsedRange.Rows.Count >= 20;
            case 9: return cal!=null && cal.Index==book.Sheets.Count && FindSheet(primary,"Calendar")==null;
            case 10:
                var sheets=new[]{"Yeu cau","New","Calendar"}.Select(s=>FindSheet((object)book,s)).ToArray();
                return sheets.All(s=>s!=null && ((dynamic)s).Tab.ColorIndex!=-4142) &&
                    sheets.Select(s=>Com.Int((object)((dynamic)s).Tab.Color)).Distinct().Count()==1;
            case 11: return cal!=null && Same((object)cal.Range["C1"].Value2,"January");
            case 12: return cal!=null && Same((object)cal.Range["C150"].Value2,"Teacher's Day");
            case 13: return Com.Int((object)jan.Range["J1:K3"].Font.Underline)==2;
            case 14: return Same((object)jan.Range["K14"].Value2,"Last cell");
            case 15:
                dynamic area=jan.Range["Print_Area"];
                return Com.True((object)area.Font.Bold) && Com.True((object)area.Font.Italic);
            case 19: return cal!=null && Enumerable.Range(0,12).All(i=>Same((object)cal.Cells[13+i*14,4].Value2,"Quotes:"));
            case 20: return Com.True((object)book.Windows[1].DisplayFormulas);
        }
        return false;
    }
}
