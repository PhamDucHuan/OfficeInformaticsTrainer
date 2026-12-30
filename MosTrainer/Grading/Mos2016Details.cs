using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using MosTrainer.Office;
using static MosTrainer.Grading.CheckResult;

namespace MosTrainer.Grading;

internal static partial class Mos2016Checks
{
    private static bool IsGreen(int rgb) => ((rgb>>8)&255) > Math.Max(rgb&255,(rgb>>16)&255)+15;
    private static bool IsOrange(int rgb) => (rgb&255)>185 && ((rgb>>8)&255) is >60 and <210 && ((rgb>>16)&255)<125;

    private static CheckResult Detail(dynamic doc, CheckArgs a)
    {
        object root=doc;
        string mode=a.Str("mode");
        string message=a.Str("message","Kiểm tra lại phần yêu cầu bổ sung của câu này.");
        if (mode=="pdf") return Check(PrintFile(root,a),message);
        if (mode=="xps") return Check(XpsFile(root,a),message);
        if (mode=="twoSaved")
            return Check(Com.True((object)doc.Saved) && Items((object)doc.Application.Workbooks).Any(book=>
                Same((object)book.Path,(object)doc.Path) && Same((object)book.Name,a.Str("file")) && Com.True((object)book.Saved)),message);
        if (a.Str("sheet") is string sheet)
        {
            object ws=FindSheet(root,sheet);
            return Check(ws!=null && SheetDetail(ws,a),message);
        }
        if (mode is "student" or "quiz" or "bevel" or "entrance" or "circles" or "handout")
            return Check(DeckDetail(root,a),message);
        return WordDetail(root,a);
    }

    private static bool Subtotals(object worksheet,CheckArgs a)
    {
        dynamic ws=worksheet;
        int group=a.Int("groupBy").Value, start=a.Int("first").Value;
        string col=a.Str("range").Substring(0,1);
        int target=col[0]-'A'+1;
        int end=Math.Min(1000,(int)ws.UsedRange.Row+(int)ws.UsedRange.Rows.Count-1);
        if(end<=start)return false;
        object data=ws.Range["A1:"+col+end].Formula;
        if (data is not Array cells) return false;
        var keys=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        string key=null;
        int first=0, fn=a.Int("function").Value, records=0;
        for(int row=start;row<=end;row++)
        {
            string name=Norm(cells.GetValue(row,group)), formula=Norm(cells.GetValue(row,target)).Replace("$","").ToUpperInvariant();
            if (formula.StartsWith("=SUBTOTAL("))
            {
                if(key==null) continue;
                if (!formula.Equals($"=SUBTOTAL({fn},{col}{first}:{col}{row-1})") || !keys.Add(key)) return false;
                key=null;
            }
            else if(name.Length>0 && formula.Length>0)
            {
                records++;
                if(key==null){first=row;key=name;}
                if(!Same(name,key))return false;
            }
        }
        return key==null && keys.Count>=2 && records==a.Int("records");
    }

    private static bool EqualStyle(object x, object y,bool borders,bool lastRow=false,bool lastColumn=false)
    {
        dynamic s=x,d=y;
        if(!Same((object)s.NumberFormat,(object)d.NumberFormat) || s.Font.Name!=d.Font.Name || s.Font.Size!=d.Font.Size ||
            s.Font.Bold!=d.Font.Bold || s.Font.Italic!=d.Font.Italic || s.Font.Underline!=d.Font.Underline ||
            s.Font.Color!=d.Font.Color || s.Interior.Color!=d.Interior.Color || s.Interior.Pattern!=d.Interior.Pattern ||
            s.HorizontalAlignment!=d.HorizontalAlignment || s.VerticalAlignment!=d.VerticalAlignment || s.WrapText!=d.WrapText) return false;
        if (borders)
            // Excel exposes the shared edge of the neighbouring cell. Compare
            // internal lines once, excluding outlines outside the copied area.
            for(int edge=9;edge<=10;edge++)
            {
                if(edge==9 && lastRow || edge==10 && lastColumn)continue;
                dynamic b=s.Borders[edge],other=d.Borders[edge];
                if(b.LineStyle!=other.LineStyle || b.LineStyle!=-4142 && (b.Weight!=other.Weight || b.Color!=other.Color))return false;
            }
        return true;
    }

    private static bool SheetDetail(object worksheet,CheckArgs a)
    {
        dynamic ws=worksheet;
        string addr=a.Str("range"),mode=a.Str("mode");
        switch(mode)
        {
            case "totals":
                foreach(dynamic table in Items((object)ws.ListObjects))
                {
                    if (!Com.True((object)table.ShowTotals)) continue;
                    bool all=true;
                    foreach(char col in a.Str("cols"))
                    {
                        int index=col-'A'+2-table.Range.Column;
                        if(index<1 || index>table.ListColumns.Count || table.ListColumns[index].TotalsCalculation!=1 ||
                            !Com.True((object)table.TotalsRowRange.Cells[1,index].HasFormula)){all=false;break;}
                    }
                    if(all)return true;
                }
                return false;
            case "unlisted":
                dynamic data=ws.Range[addr];
                if(ws.ListObjects.Count!=0 || ws.Application.WorksheetFunction.CountA(data.Rows[1])<2 ||
                    ws.Application.WorksheetFunction.CountA(data.Rows[2])<2)return false;
                dynamic header=data.Cells[1,2],body=data.Cells[2,2];
                return header.Interior.Color!=body.Interior.Color || header.Font.Bold!=body.Font.Bold ||
                    header.Font.Color!=body.Font.Color || header.Borders[9].LineStyle!=-4142;
            case "gradient":
                dynamic fill=ws.Range[addr].Cells[1,1].Interior;
                if(fill.Pattern!=4000)return false;
                double angle=fill.Gradient.Degree%180;
                if(a.Bool("vertical")==true)
                    return (angle==0 || angle==180) && Same((object)ws.Range[addr].Cells[1,1].Style.Name,"Good") &&
                        ws.Parent.Styles["Good"].Interior.Pattern==4000;
                return angle==90 && fill.Gradient.ColorStops.Count>=2 && fill.Gradient.ColorStops[2].ThemeColor==a.Int("theme").Value;
            case "styleLike":
                foreach (dynamic style in Items((object)ws.Parent.Styles))
                {
                    if(!Same((object)style.Name,a.Str("style")))continue;
                    if(!EqualStyle((object)ws.Range[a.Str("source")],(object)style,false))return false;
                    if(addr!=null)foreach(dynamic cell in Items((object)ws.Range[addr].Cells))
                        if(!Same((object)cell.Style.Name,a.Str("style")) || !EqualStyle((object)cell,(object)style,false))return false;
                    return true;
                }
                return false;
            case "copyHeader":
            case "copyAll":
                dynamic src=ws.Parent.Worksheets[a.Str("sourceSheet")].Range[a.Str("source")],dst=ws.Range[addr];
                object original=src.FormulaR1C1,copy=dst.FormulaR1C1;
                for(int r=0;r<src.Rows.Count;r++)
                for(int c=0;c<src.Columns.Count;c++)
                {
                    if(!Same(At(original,r,c),At(copy,r,c)))return false;
                    dynamic cell=src.Cells[r+1,c+1],to=dst.Cells[r+1,c+1];
                    if(mode=="copyHeader"){if(Math.Abs(cell.ColumnWidth-to.ColumnWidth)>.1)return false;}
                    else if(!EqualStyle((object)cell,(object)to,a.Bool("skipBorders")!=true,r==src.Rows.Count-1,c==src.Columns.Count-1))return false;
                }
                return true;
            case "keepFormats":
                for(int i=6;i<=29;i++)
                {
                    dynamic cell=ws.Cells[i,2];
                    if(cell.Borders[10].LineStyle==-4142 ||
                        (cell.Borders[8].LineStyle!=-4142)!=(i is 6 or 16 or 21 or 26) ||
                        (cell.Borders[9].LineStyle!=-4142)!=(i is 15 or 20 or 25 or 29))return false;
                }
                return true;
            case "shapeText":
                foreach(dynamic shape in Items((object)ws.Shapes))
                {
                    if(shape.Type!=1 || shape.AutoShapeType!=a.Int("shape").Value ||
                        !Same((object)shape.TextFrame2.TextRange.Text,a.Str("text")))continue;
                    if(a.Int("font") is int font && shape.TextFrame2.TextRange.Font.Fill.ForeColor.RGB!=font)continue;
                    if(a.Int("fill") is int color && shape.Fill.ForeColor.RGB!=color)continue;
                    if(a.Int("theme") is int theme && shape.Fill.ForeColor.ObjectThemeColor!=theme)continue;
                    if(a.Int("size") is int size && Math.Abs(shape.TextFrame2.TextRange.Font.Size-size)>.1)continue;
                    if(a.Str("within") is string within && ws.Application.Intersect(ws.Range[within],shape.TopLeftCell)==null)continue;
                    return true;
                }
                return false;
            case "smart":
                var layouts=new HashSet<string>();
                foreach(dynamic shape in Items((object)ws.Shapes))
                {
                    if(shape.Type!=24)continue;
                    if(a.Str("title") is string title && !Same((object)shape.Title,title))continue;
                    dynamic art=shape.SmartArt;
                    if(a.Str("layout") is string layout && !Same((object)art.Layout.Name,layout))continue;
                    if(a.Int("accent")==3 && !Regex.IsMatch((string)art.Color.Name,@"(?i)fill.*3"))continue;
                    var labels=Items((object)art.AllNodes).Select(x=>Norm((object)x.TextFrame2.TextRange.Text)).ToList();
                    if(a.List("labels").All(v=>labels.Any(t=>Same(v,t))))layouts.Add(art.Layout.Id);
                }
                return layouts.Count>=(a.Int("count")??1);
            case "alignedPictures":
                var pics=Items((object)ws.Shapes).Where(x=>x.Type==13).Take(4).ToList();
                if(pics.Count!=4)return false;
                return Math.Abs(pics[1].Width-360)<2 && Math.Abs(pics[1].Height-216)<2 &&
                    Math.Abs(pics[0].Top-pics[1].Top)<2 && Math.Abs(pics[0].Left-pics[2].Left)<2 &&
                    Math.Abs(pics[1].Left+pics[1].Width-pics[3].Left-pics[3].Width)<2;
            case "sparkDetails":
                foreach(dynamic spark in Items((object)ws.Range[addr].SparklineGroups))
                {
                    dynamic p=spark.Points;
                    if(a.Bool("markers")==true)
                    {
                        if(Com.True((object)p.Markers.Visible) && !Com.True((object)p.Firstpoint.Visible) &&
                            !Com.True((object)p.Lastpoint.Visible) && !Com.True((object)p.Highpoint.Visible) &&
                            !Com.True((object)p.Lowpoint.Visible) && !Com.True((object)p.Negative.Visible) &&
                            spark.SeriesColor.ThemeColor==10 && spark.SeriesColor.TintAndShade<0)return true;
                    }
                    else if(Com.True((object)p.Negative.Visible) && p.Negative.Color.Color==255 &&
                        spark.SeriesColor.ThemeColor==6 && Math.Abs(spark.SeriesColor.TintAndShade-.4)<.02)return true;
                }
                return false;
            case "chartValues":
                foreach(dynamic co in Items((object)ws.ChartObjects()))
                {
                    dynamic chart=co.Chart;
                    if(chart.ChartType!=a.Int("kind").Value || chart.SeriesCollection().Count!=1 ||
                        !Com.True((object)chart.HasTitle) || !Same((object)chart.ChartTitle.Text,a.Str("title"))) continue;
                    dynamic series=chart.SeriesCollection(1);
                    var values=((Array)series.Values).Cast<object>().ToList();
                    var labels=((Array)series.XValues).Cast<object>().ToList();
                    var rows=a.List("rows").Select(int.Parse).ToList();
                    if(values.Count==rows.Count && labels.Count==rows.Count && rows.Select((r,i)=>
                        Same(values[i],(object)ws.Range[a.Str("source")+r].Value2) && Same(labels[i],(object)ws.Cells[r,2].Value2)).All(v=>v))return true;
                }
                return false;
            case "regions":
                foreach(dynamic co in Items((object)ws.ChartObjects()))
                {
                    dynamic chart=co.Chart;
                    if(chart.ChartType!=60 || !Com.True((object)chart.HasTitle) || !Same((object)chart.ChartTitle.Text,"Targets by Region"))continue;
                    var found=new List<double>();
                    foreach(dynamic series in Items((object)chart.SeriesCollection()))
                        if(series.Values is Array cells)found.AddRange(cells.Cast<object>().Select(Com.Dbl));
                    if(found.Count!=6)continue;
                    foreach(int row in new[]{6,7,9})for(int col=2;col<=3;col++)
                    {
                        double target=Com.Dbl((object)ws.Cells[row,col].Value2);
                        int index=found.FindIndex(v=>Math.Abs(v-target)<.00001);
                        if(index>=0)found.RemoveAt(index);
                    }
                    if(found.Count==0)return true;
                }
                return false;
            case "rightPie":
                var plots=Items((object)ws.ChartObjects()).ToList();
                return plots.Any(p=>p.Chart.ChartType==-4102 && plots.Any(l=>l.Chart.ChartType==4 && p.Left>=l.Left+l.Width-2));
            case "pages":return ws.PageSetup.Pages.Count==a.Int("pages").Value;
            case "pageBreakView":
                return Same((object)ws.Parent.ActiveSheet.Name,(object)ws.Name) && ws.Parent.Windows[1].View==2 &&
                    !Items((object)ws.VPageBreaks).Any(b=>b.Location.Column<=a.Int("cols").Value);
            case "twoLines":
                int lineIndex=2;
                foreach(string expected in a.List("texts"))
                {
                    string value=Com.Str((object)ws.Cells[lineIndex++,1].Value2);
                    if(value.Split('\n').Count(s=>s.Trim().Length>0)!=2 || !Same(value,expected))return false;
                }
                return true;
            default:throw new InvalidOperationException("Unknown sheet criterion: "+mode);
        }
    }

    private static XDocument ReadPart(ZipArchiveEntry entry)
    {
        using var stream=entry.Open();
        using var reader=XmlReader.Create(stream,new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=24_000_000});
        return XDocument.Load(reader);
    }

    private static bool XpsFile(object document,CheckArgs a)
    {
        dynamic doc=document;
        string file=Path.Combine((string)doc.Path,a.Str("name"));
        if(!File.Exists(file))return false;
        try
        {
            using var stream=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
            using var zip=new ZipArchive(stream,ZipArchiveMode.Read);
            var pages=zip.Entries.Where(e=>e.FullName.EndsWith(".fpage",StringComparison.OrdinalIgnoreCase)).ToList();
            int logical=((int)doc.ComputeStatistics(2)+(a.Bool("even")==true?0:1))/2;
            int expected=a.Bool("single")==true?1:(logical+1)/2;
            if(pages.Count!=expected || pages.Count==0)return false;
            var text=string.Join(" ",pages.SelectMany(e=>ReadPart(e).Descendants().Where(v=>v.Name.LocalName=="Glyphs")
                .Select(v=>(string)v.Attribute("UnicodeString"))));
            if(text.Trim().Length==0)return false;
            return MatchesPrintedPages(document,text,a.Bool("even")==true);
        }
        catch (Exception e) when (e is InvalidDataException or XmlException) {return false;}
    }

    private static bool MatchesPrintedPages(object document,string text,bool even)
    {
        dynamic doc=document;
        string Simplify(string s)=>Regex.Replace(s.Normalize(),@"[^\p{L}\p{Nd}]","").ToLowerInvariant();
        string printed=Simplify(text);
        int hits=0,count=doc.ComputeStatistics(2);
        for(int i=1;i<=count;i++)
        {
            int start=doc.GoTo(1,1,i).Start;
            int end=i==count?doc.Content.End:doc.GoTo(1,1,i+1).Start;
            string source=Simplify((string)doc.Range(start,end).Text);
            if(source.Length<25)continue;
            bool match=false;
            for(int k=0;k+24<=source.Length;k+=24)
                if(printed.Contains(source.Substring(k,24))){match=true;break;}
            if(match && (i%2==0)!=even)return false;
            if(match)hits++;
        }
        return hits>0;
    }

    private static bool PrintFile(object document,CheckArgs a)
    {
        dynamic doc=document;
        string dir=doc.Path;
        string file=Path.Combine(dir,a.Str("name"));
        if(!File.Exists(file))return false;
        int pages=a.Int("pages")??0,actual=0;
        // Count physical PDF pages, not the /Pages catalogue or text in a content stream.
        using var stream=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
        using var reader=new StreamReader(stream,Encoding.GetEncoding(28591),false);
        if(stream.Length<50 || stream.Length>128*1024*1024 || !reader.ReadLine().StartsWith("%PDF-"))return false;
        string data=reader.ReadToEnd();
        if(!data.TrimEnd().EndsWith("%%EOF"))return false;
        actual=Regex.Matches(data,@"/Type\s*/Page\b").Count;
        if(actual==0)
        {
            foreach(Match match in Regex.Matches(data,@"/Count\s+(\d{1,5})\b"))
                actual=Math.Max(actual,int.Parse(match.Groups[1].Value));
        }
        if(actual<1 || pages>0 && actual!=pages)return false;
        if(a.Str("scope")=="handout")return doc.Slides.Count==6 && doc.PrintOptions.OutputType==8;
        if(a.Str("scope")=="odd")return actual==((int)doc.ComputeStatistics(2)+3)/4;
        if(a.Str("book") is string companion)
        {
            doc=Items((object)doc.Application.Workbooks).FirstOrDefault(b=>Same((object)b.Name,companion) && Same((object)b.Path,dir));
            if(doc==null)return false;
        }
        if(a.Str("scope")=="sheet")
        {
            dynamic ws=FindSheet((object)doc,a.Str("sheet"));
            return ws!=null && ws.PageSetup.Pages.Count==actual;
        }
        int sum=0;
        foreach(dynamic ws in Items((object)doc.Worksheets))
            if(ws.Visible==-1)sum+=(int)ws.PageSetup.Pages.Count;
        return actual==sum;
    }

    // Some PowerPoint builds return msoPresetTextureMixed even for a single
    // preset. Check the tiled background of this layout in a temporary copy.
    private static bool HasWaterDroplets(object document,string layout)
    {
        string temp=Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString("N")+".pptx");
        try
        {
            ((dynamic)document).SaveCopyAs(temp,24);
            using var zip=ZipFile.OpenRead(temp);
            XNamespace p="http://schemas.openxmlformats.org/presentationml/2006/main";
            XNamespace a="http://schemas.openxmlformats.org/drawingml/2006/main";
            XNamespace rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            foreach(var entry in zip.Entries.Where(e=>Regex.IsMatch(e.FullName,@"^ppt/slideLayouts/slideLayout\d+\.xml$")))
            {
                var slide=ReadPart(entry).Root?.Element(p+"cSld");
                if(!Same((string)slide?.Attribute("name"),layout))continue;
                var fill=slide.Element(p+"bg")?.Element(p+"bgPr")?.Element(a+"blipFill");
                var id=(string)fill?.Element(a+"blip")?.Attribute(rel+"embed");
                if(id==null || fill.Element(a+"tile")==null)continue;
                var links=zip.GetEntry("ppt/slideLayouts/_rels/"+entry.Name+".rels");
                if(links==null)continue;
                string target=(string)ReadPart(links).Root.Elements().FirstOrDefault(e=>(string)e.Attribute("Id")==id)?.Attribute("Target");
                if(target==null || !target.StartsWith("../media/",StringComparison.Ordinal))continue;
                var image=zip.GetEntry("ppt/"+target.Substring(3));
                if(image==null || image.Length!=4204)continue;
                using var hash=System.Security.Cryptography.SHA256.Create();
                using var stream=image.Open();
                if(BitConverter.ToString(hash.ComputeHash(stream)).Replace("-","").Equals(
                    "868a9536ef0e8030569690cb183700036c86582117d1f22fea0ebb72bb7402e7",StringComparison.OrdinalIgnoreCase))return true;
            }
            return false;
        }
        finally { if(File.Exists(temp))File.Delete(temp); }
    }

    private static bool DeckDetail(object document,CheckArgs a)
    {
        dynamic doc=document;
        switch(a.Str("mode"))
        {
            case "student":
                if(doc.Slides.Count!=8)return false;
                string text=SlideText((object)doc.Slides[1]);
                return Regex.IsMatch(text,@"(?i)Họ (?:và )?tên\s*:\s*\p{L}[\p{L} ]{2,}\s+Tổ\s*:\s*\d+");
            case "quiz":
                if(doc.Slides.Count!=6)return false;
                string[][] terms={new[]{"Trắc nghiệm"},new[]{"Câu 1","bộ nhớ","Đúng","Sai"},
                    new[]{"Câu 2","Control Panel","Đúng","Sai"},new[]{"Ctrl","Cut","Copy","Paste","Delete"},
                    new[]{"Câu 10","phát biểu","máy tính"},new[]{"Câu 11","Windows Explorer","thanh tiêu đề"}};
                for(int i=1;i<=6;i++)
                {
                    string line=SlideText((object)doc.Slides[i]);
                    if(!terms[i-1].All(t=>line.Contains(t,StringComparison.OrdinalIgnoreCase)))return false;
                }
                return true;
            case "bevel":
                foreach(dynamic layout in Items((object)doc.SlideMaster.CustomLayouts))
                {
                    if(!Com.True((object)layout.Shapes.HasTitle))continue;
                    dynamic font=layout.Shapes.Title.TextFrame2.TextRange.Font;
                    if(font.Fill.ForeColor.ObjectThemeColor!=8 || layout.Shapes.Title.TextFrame2.ThreeD.BevelTopType!=2)return false;
                }
                return doc.SlideMaster.Shapes.Title.TextFrame2.ThreeD.BevelTopType==2;
            case "entrance":
                foreach(dynamic layout in Items((object)doc.SlideMaster.CustomLayouts))
                {
                    if(!new[]{"Title and Text","Title and Content","Tiêu đề và Nội dung"}.Any(t=>Same(t,(object)layout.Name)))continue;
                    foreach(dynamic fx in Items((object)layout.TimeLine.MainSequence))
                        if(!Com.True((object)fx.Exit) && fx.EffectType>=1 && fx.EffectType<=52 &&
                            fx.Shape.Type==14 && fx.Shape.PlaceholderFormat.Type is 2 or 7)return true;
                }
                return false;
            case "circles":
                if(doc.Slides.Count==0)return false;
                var shapes=Items((object)doc.Slides[1].Shapes).ToList();
                var strokes=shapes.Where(s=>s.Type is 22 or 23).ToList();
                foreach(string label in new[]{"Trường ĐH Tôn Đức Thắng","Trung Tâm Tin Học"})
                {
                    bool hit=false;
                    foreach(dynamic s in shapes)
                    {
                        if(!Com.True((object)s.HasTextFrame))continue;
                        dynamic match=s.TextFrame.TextRange.Find(label);
                        if(match==null)continue;
                        int i=strokes.FindIndex(x=>x.Left<=match.BoundLeft+8 && x.Top<=match.BoundTop+8 &&
                            x.Left+x.Width>=match.BoundLeft+match.BoundWidth-8 && x.Top+x.Height>=match.BoundTop+match.BoundHeight-8);
                        if(i<0)continue;
                        strokes.RemoveAt(i);hit=true;break;
                    }
                    if(!hit)return false;
                }
                return true;
            case "handout":
                string file=Path.Combine((string)doc.Path,"MyHandout.docx");
                if(!File.Exists(file))return false;
                try
                {
                    using var stream=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
                    using var zip=new ZipArchive(stream,ZipArchiveMode.Read);
                    var entry=zip.GetEntry("word/document.xml");
                    if(entry==null)return false;
                    var xml=ReadPart(entry);
                    XNamespace w="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                    int objects=xml.Descendants().Count(e=>e.Name==w+"object" || e.Name==w+"drawing");
                    int lines=xml.Descendants(w+"p").Count(e=>e.Value.Contains("___") || e.Descendants(w+"pBdr").Any() || e.Descendants(w+"tab").Any());
                    return objects>0 && objects>=doc.Slides.Count && lines>=objects && !xml.Descendants(w+"tr").Any(r=>r.Elements(w+"tc").Count()>1);
                }
                catch(Exception e) when(e is InvalidDataException or XmlException){return false;}
        }
        return false;
    }
}
