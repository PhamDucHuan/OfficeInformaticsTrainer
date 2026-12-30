
using System.Globalization;
using System.IO.Compression;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using MosTrainer.Office;
using static MosTrainer.Grading.CheckResult;

namespace MosTrainer.Grading;

internal static partial class Mos2016Checks
{
    private static readonly XNamespace WordNs="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly ConditionalWeakTable<object,HashSet<string>> StartedSteps=new();

    private static string WordText(object text) => Norm(Com.Str(text).Replace('\a',' ').Replace("\u200b","")
        .Replace('–','-').Replace('—','-').Normalize()).ToLowerInvariant();
    private static string CompactText(object text) => Regex.Replace(WordText(text),@"[^\p{L}\p{Nd}]","");

    private static CheckResult WordDetail(object document,CheckArgs a)
    {
        dynamic doc=document;
        string mode=a.Str("mode");
        string msg=a.Str("message","Kiểm tra lại vị trí, nội dung và định dạng theo đề.");
        switch(mode)
        {
            case "poem":
                return Check(PoemFile(Path.Combine((string)doc.Path,a.Str("file")),a),"Kiểm tra bốn dòng thơ trong tệp đã lưu.");
            case "recovery":
                string path=doc.Application.Options.DefaultFilePath[5];
                return Check(Regex.IsMatch(path.TrimEnd('\\'),@"^E:\\CLC_T2_[^\\]+_[^\\]+$",RegexOptions.IgnoreCase),msg);
            case "transition":
                string setting=a.Str("setting");
                dynamic window=doc.ActiveWindow;
                int actual=setting=="view" ? (int)window.View.Type : setting=="zoom" ?
                    (int)window.View.Zoom.Percentage : (Com.True((object)window.DisplayRulers)?1:0);
                var started=StartedSteps.GetOrCreateValue(document);
                if(actual==a.Int("begin"))
                {
                    started.Add(setting);
                    return Fail("Đã ghi nhận bước đầu. Thực hiện bước tiếp theo và bấm Chấm câu này lần nữa.");
                }
                return Check(actual==a.Int("end") && started.Remove(setting),"Chấm lần lượt cả hai trạng thái trong cùng tài liệu.");
            case "insertion":
                string body=WordText((object)doc.Content.Text);
                int pos=body.IndexOf(WordText(a.Str("after")),StringComparison.Ordinal);
                foreach(string key in new[]{"first","last","before"})
                {
                    if(pos<0)return Fail(msg);
                    if(a.Str(key)!=null)pos=body.IndexOf(WordText(a.Str(key)),pos,StringComparison.Ordinal);
                }
                return Check(pos>=0,msg);
            case "columnBlock":
                foreach(dynamic section in Items((object)doc.Sections))
                {
                    dynamic cols=section.PageSetup.TextColumns;
                    if(cols.Count!=2 || !Com.True((object)cols.LineBetween))continue;
                    string block=WordText((object)section.Range.Text);
                    if(!block.Contains(WordText(a.Str("start"))) || !block.Contains(WordText(a.Str("end"))) ||
                        a.Has("outside") && block.Contains(WordText(a.Str("outside"))))continue;
                    int j=1;
                    if(a.List("widths").All(v=>Math.Abs((double)cols[j++].Width-double.Parse(v,CultureInfo.InvariantCulture))<1.5))return Ok();
                }
                return Fail(msg);
            case "watermarkDetail":
                foreach(dynamic shape in Items((object)doc.Sections[1].Headers[1].Shapes))
                {
                    if(shape.Type!=15 || a.Has("font") && !Same((object)shape.TextEffect.FontName,a.Str("font")))continue;
                    if(a.Int("color") is int rgb && shape.Fill.ForeColor.RGB!=rgb)continue;
                    double angle=shape.Rotation;
                    if(Math.Abs(angle-(a.Bool("diagonal")==true?315:0))<1)return Ok();
                }
                return Fail(msg);
            case "paragraphList":
                return Check(ParagraphList(document,a),msg);
            case "headingNumbers":
                int top=0,child=0;
                foreach(dynamic para in Items((object)doc.Paragraphs))
                {
                    int level=para.OutlineLevel;
                    if(level!=1 && level!=2)continue;
                    string expected=level==1 ? (++top).ToString() : top+"."+(++child);
                    if(level==1)child=0;
                    if(!Same(Com.Str((object)para.Range.ListFormat.ListString).TrimEnd('.'),expected))return Fail(msg);
                }
                return Check(top>=2,msg);
            case "overlap":
                var photos=Items((object)doc.Shapes).Where(s=>s.Type==13).ToList();
                return Check(photos.Any(s=>photos.Any(t=>s.ZOrderPosition<t.ZOrderPosition &&
                    s.Left<t.Left+t.Width && t.Left<s.Left+s.Width && s.Top<t.Top+t.Height && t.Top<s.Top+s.Height)),msg);
            case "wordSmart":
                foreach(dynamic item in Items((object)doc.Shapes).Where(s=>s.Type==24)
                    .Concat(Items((object)doc.InlineShapes).Where(s=>s.Type==15)))
                {
                    dynamic diagram=item.SmartArt;
                    if(a.Has("layout"))
                    {
                        if(!Same((object)diagram.Layout.Name,a.Str("layout")) ||
                           Math.Abs((double)item.Width-432)>1 || Math.Abs((double)item.Height-252)>1)continue;
                    }
                    else if(item.Type!=24 || item.WrapFormat.Type!=0)continue;
                    if(WordText((object)diagram.QuickStyle.Name).Contains(WordText(a.Str("style"))) &&
                        WordText((object)diagram.Color.Name).Contains(a.Str("color")))return Ok();
                }
                return Fail(msg);
            case "headingLinks":
                var remaining=a.List("texts");
                foreach(dynamic hyperlink in Items((object)doc.Hyperlinks))
                {
                    string bookmark=hyperlink.SubAddress;
                    if(string.IsNullOrEmpty(bookmark) || !doc.Bookmarks.Exists(bookmark))continue;
                    string label=WordText((object)hyperlink.Range.Text);
                    dynamic target=doc.Bookmarks[bookmark].Range;
                    string heading=WordText((object)target.Paragraphs[1].Range.Text);
                    if(target.Start>hyperlink.Range.Start && heading.Contains(label.Replace("xe tay côn","xe côn tay")))
                        remaining.RemoveAll(t=>WordText(t)==label);
                }
                return Check(remaining.Count==0,msg);
            case "copyTable":
            case "splitTable":
            case "tableData":
                return Check(WordTables(document,a),"Kiểm tra số dòng, nội dung ô, thứ tự và vị trí của bảng.");
            case "margin":
                return Check(HeaderOrFooter(document,a),"Kiểm tra đầu trang, chân trang và số trang trong phân vùng "+a.Int("section")+".");
            case "contents":
            case "figures":
                return Check(WordIndex(document,a),"Kiểm tra vị trí, các mục, cấp tiêu đề và số trang trong mục lục.");
            case "sources":
            case "citations":
            case "references":
                return Check(WordSources(document,a),"Kiểm tra nguồn, vị trí trích dẫn và danh mục tài liệu tham khảo.");
            case "captions":
                return Check(WordCaptions(document,a),"Kiểm tra hình, trường đánh số tự động và nội dung chú thích.");
            default: return Fail("Chưa nhận dạng được yêu cầu chấm Word.");
        }
    }

    private static bool PoemFile(string file,CheckArgs a)
    {
        if(!File.Exists(file))return false;
        try
        {
            using var stream=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
            using var zip=new ZipArchive(stream,ZipArchiveMode.Read);
            var entry=zip.GetEntry("word/document.xml");
            if(entry==null)return false;
            var xml=ReadPart(entry);
            string poem=Norm(string.Join(" ",xml.Descendants(WordNs+"p").Select(p=>string.Concat(p.Descendants()
                .Where(e=>e.Name==WordNs+"t" || e.Name==WordNs+"br").Select(e=>e.Name==WordNs+"br"?" ":e.Value)))));
            return new[]{"texts","encoded"}.Any(k=>poem.Contains(Norm(string.Join(" ",a.List(k)))));
        }
        catch(Exception e) when(e is XmlException or InvalidDataException){return false;}
    }

    private static bool ParagraphList(object document,CheckArgs a)
    {
        int i=0;
        float left=0;
        foreach(string text in a.List("texts"))
        {
            dynamic r=WordRequirementChecks.Find(document,text);
            if(r==null)return false;
            dynamic list=r.ListFormat;
            int type=list.ListType;
            if(a.Int("after") is int space && Math.Abs((double)r.ParagraphFormat.SpaceAfter-space)>0.5)return false;
            if(a.Str("kind")=="bullet")
            {
                if(i==0)left=r.ParagraphFormat.LeftIndent;
                if(i>0 && a.Bool("picture")==true)
                {
                    if(type!=6 || r.ParagraphFormat.LeftIndent<=left)return false;
                }
                else if(type!=2 && type!=4)return false;
            }
            else
            {
                int expected=a.Int("start").Value+i;
                if(type!=3 && type!=4 || list.ListValue!=expected)return false;
                if(a.Str("kind")=="letters" && (!WordText((object)list.ListString).Contains(((char)('a'+expected-1)).ToString()) ||
                    r.ParagraphFormat.LeftIndent<35))return false;
            }
            i++;
        }
        return i>0;
    }

    private static bool WordTables(object document,CheckArgs a)
    {
        dynamic doc=document;
        string mode=a.Str("mode");
        int count=mode=="tableData"?1:mode=="copyTable"?2:3;
        if(doc.Tables.Count<count)return false;
        var w=WordNs;
        List<string[]> Rows(int index)
        {
            var tbl=XDocument.Parse((string)doc.Tables[index].Range.WordOpenXML).Descendants(w+"tbl").First();
            return tbl.Elements(w+"tr").Select(row=>row.Elements(w+"tc").Select(tc=>
                Norm(string.Concat(tc.Descendants(w+"t").Select(t=>t.Value)))).ToArray()).ToList();
        }
        var first=Rows(1);
        string JoinRow(string[] cells)=>string.Join("\t",cells);
        if(mode=="tableData")
        {
            var expected=a.Get("rows").Value.EnumerateArray().Select(row=>row.EnumerateArray().Select(v=>Norm(v.GetString())).ToArray());
            return first.Select(JoinRow).SequenceEqual(expected.Select(JoinRow));
        }
        bool Titled(int n)=>WordText((object)doc.Range(doc.Tables[n-1].Range.End,doc.Tables[n].Range.Start).Text).EndsWith("bảng "+n);
        if(!Titled(2))return false;
        var second=Rows(2);
        if(mode=="copyTable")return doc.Tables.Count==2 && second.Select(JoinRow).SequenceEqual(first.Select(JoinRow));
        if(!Titled(3) || !Com.True((object)doc.Tables[2].Rows[1].HeadingFormat))return false;
        var third=Rows(3);
        var originals=first.Skip(1).Where(row=>row.Length==5).Select(JoinRow).OrderBy(x=>x);
        if(!second[0].SequenceEqual(first[0]))return false;
        if(third[0].SequenceEqual(first[0]))third.RemoveAt(0);
        if(second.Count<2 || third.Count==0)return false;
        var sorted=second.Skip(1).Concat(third).ToList();
        if(!originals.SequenceEqual(sorted.Select(JoinRow).OrderBy(x=>x)))return false;
        int last=0;
        for(int j=0;j<sorted.Count;j++)
        {
            if(!int.TryParse(Regex.Replace(sorted[j].Last(),@"[.,\s]",""),out int value) ||
                value<last || (value<=60000)!=(j<second.Count-1))return false;
            last=value;
        }
        return true;
    }

    private static bool HeaderOrFooter(object document,CheckArgs a)
    {
        dynamic doc=document;
        int index=a.Int("section").Value;
        if(doc.Sections.Count<index)return false;
        dynamic section=doc.Sections[index];
        bool footer=a.Bool("footer")==true;
        dynamic margins=footer?section.Footers:section.Headers;
        dynamic setup=section.PageSetup;
        if(a.Bool("skipFirst") is bool skip && Com.True((object)setup.DifferentFirstPageHeaderFooter)!=skip)return false;
        if(a.Has("even") && !Com.True((object)setup.OddAndEvenPagesHeaderFooter))return false;
        dynamic margin=margins[a.Bool("even")==true?3:1];
        if(!Com.True((object)margin.Exists) || a.Bool("unlink")==true && Com.True((object)margin.LinkToPrevious))return false;
        if(a.Bool("continuation")==true && Com.True((object)margin.PageNumbers.RestartNumberingAtSection))return false;
        dynamic range=margin.Range;
        string text=WordText((object)range.Text);
        if(a.Has("title") && !text.Contains(WordText(a.Str("title"))))return false;
        if(a.Bool("skipFirst")==true && Com.True((object)margins[2].Exists) &&
            (WordText((object)margins[2].Range.Text).Length>0 || margins[2].Range.Fields.Count>0))return false;
        if(a.Bool("onlyEven")==true && WordText((object)margins[1].Range.Text).Contains(WordText(a.Str("title"))))return false;
        if(a.Bool("orange")==true)
        {
            dynamic border=range.Paragraphs[1].Borders[-3];
            if(border.LineStyle==0 || !IsOrange((int)border.Color))return false;
        }
        if(a.Bool("decor")==true && margin.Shapes.Count==0 && range.InlineShapes.Count==0 && range.Tables.Count==0)
        {
            var xml=XDocument.Parse((string)range.WordOpenXML);
            if(!xml.Descendants().Any(e=>e.Name==WordNs+"pBdr" || e.Name==WordNs+"shd" || e.Name==WordNs+"drawing"))return false;
        }
        bool Field(string name)=>Items((object)range.Fields).Any(f=>Same(Norm((object)f.Code.Text).Split(' ')[0],name));
        if(a.Bool("date")==true && !Field("DATE") && !Regex.IsMatch(text,@"\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}|\b(?:19|20)\d\d\b"))return false;
        if(a.Bool("pages")==true && !(Field("PAGE") && Field("NUMPAGES") && text.Contains("|")))return false;
        if(a.Bool("page")==true && !Field("PAGE") && margin.PageNumbers.Count==0)return false;
        if(a.Int("alignment") is int align && !Items((object)range.Fields).Any(f=>f.Type==33 && f.Result.ParagraphFormat.Alignment==align))return false;
        return true;
    }

    private static bool WordIndex(object document,CheckArgs a)
    {
        dynamic doc=document;
        bool figures=a.Str("mode")=="figures";
        foreach(dynamic index in Items(figures?(object)doc.TablesOfFigures:(object)doc.TablesOfContents))
        {
            dynamic range=index.Range;
            int start=range.Start;
            string text=CompactText((object)range.Text);
            if(text.Length<6 || text.Contains("noentriesfound") || text.Contains("notableofcontentsentriesfound"))continue;
            if(a.Int("page") is int page && doc.Range(start,start).Information[3]!=page)continue;
            if(a.Has("title") && !CompactText((object)doc.Range(Math.Max(start-130,0),start).Text).Contains(CompactText(a.Str("title"))))continue;
            if(a.Int("levels") is int levels && (index.UpperHeadingLevel!=1 || index.LowerHeadingLevel!=levels))continue;
            if(a.Int("leader") is int leader && index.TabLeader!=leader)continue;
            if(a.Has("label") && !Same((object)index.Caption,a.Str("label")))continue;
            int mark=0;
            foreach(string item in a.List("texts"))
            {
                mark=text.IndexOf(CompactText(item),mark,StringComparison.Ordinal);
                if(mark<0)break;
            }
            if(mark<0)continue;
            if(a.Bool("updated")!=true)return true;
            bool valid=true;
            int pages=0;
            foreach(dynamic paragraph in Items((object)range.Paragraphs))
            {
                string line=Norm((object)paragraph.Range.Text);
                if(line.Length==0)continue;
                var number=Regex.Match(line,@"\d+$");
                if(!number.Success)continue;
                foreach(dynamic hyperlink in Items((object)paragraph.Range.Hyperlinks))
                {
                    string target=hyperlink.SubAddress;
                    if(string.IsNullOrEmpty(target) || !doc.Bookmarks.Exists(target))continue;
                    if(doc.Bookmarks[target].Range.Information[1]!=int.Parse(number.Value))valid=false;
                    pages++;
                    break;
                }
            }
            if(valid && pages>0)return true;
        }
        return false;
    }

    private static bool WordSources(object document,CheckArgs a)
    {
        dynamic doc=document;
        string mode=a.Str("mode");
        if(mode=="references")
        {
            foreach(dynamic f in Items((object)doc.Fields))
            {
                if(!WordText((object)f.Code.Text).StartsWith("bibliography"))continue;
                int start=f.Code.Start-1;
                if(a.Has("title") && !CompactText((object)doc.Range(Math.Max(0,start-150),start).Text).Contains(CompactText(a.Str("title"))))continue;
                if(!a.Has("title") && WordText((object)doc.Range(f.Result.End+1,doc.Content.End).Text).Length>5)continue;
                if(a.Int("size") is int size && f.Result.Font.Size!=size)continue;
                string result=WordText((object)f.Result.Text);
                if(result.Length>5 && !result.Contains("no sources"))return true;
            }
            return false;
        }
        var sources=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
        foreach(dynamic source in Items((object)doc.Bibliography.Sources))
        {
            var xml=XDocument.Parse((string)source.XML);
            string tag=xml.Descendants().FirstOrDefault(e=>e.Name.LocalName=="Tag")?.Value;
            if(!string.IsNullOrEmpty(tag))sources[tag]=WordText(string.Join(" ",xml.Descendants().Where(e=>!e.HasElements).Select(e=>e.Value)));
        }
        bool MatchAuthor(string value,string label)=>WordText(label).Replace("thủy","thùy").Split(' ')
            .All(token=>value.Replace("thủy","thùy").Contains(token));
        if(mode=="sources")
        {
            foreach(var row in a.Get("rows").Value.EnumerateArray())
            {
                var parts=row.EnumerateArray().Select(v=>v.GetString()).ToArray();
                if(!sources.Values.Any(source=>MatchAuthor(source,parts[0]) && parts.Skip(1).All(p=>source.Contains(WordText(p)))))return false;
            }
            return true;
        }
        if(sources.Count==0)return false;
        if(a.Bool("ieee")==true && !Regex.IsMatch((string)doc.WordOpenXML,@"(?:StyleName|SelectedStyle)=""[^""]*IEEE",RegexOptions.IgnoreCase))return false;
        var authors=a.List("texts");
        var required=authors.ToList();
        var anchors=a.List("anchors");
        foreach(dynamic field in Items((object)doc.Fields))
        {
            string code=Norm((object)field.Code.Text);
            if(!code.StartsWith("CITATION ",StringComparison.OrdinalIgnoreCase))continue;
            int start=field.Code.Start-1;
            string before=CompactText((object)doc.Range(Math.Max(0,start-110),start).Text);
            if(a.Has("anchor") && !before.EndsWith(CompactText(a.Str("anchor"))))continue;
            foreach(string tag in code.Split(' '))
                if(sources.TryGetValue(tag.Trim('"'),out string source))
                    required.RemoveAll(s=>MatchAuthor(source,s) && (anchors.Count==0 ||
                        before.EndsWith(CompactText(anchors[authors.IndexOf(s)]))));
        }
        return required.Count==0;
    }

    private static bool WordCaptions(object document,CheckArgs a)
    {
        dynamic doc=document;
        int number=a.Int("number")??1;
        var expected=a.List("texts");
        bool roman=a.Bool("roman")==true;
        int previous=0;
        foreach(dynamic field in Items((object)doc.Fields))
        {
            if(field.Type!=12)continue;
            string code=WordText((object)field.Code.Text).Replace("\"","");
            if(!code.StartsWith("seq "+WordText(a.Str("label"))+" ") && code!="seq "+WordText(a.Str("label")))continue;
            string value=roman?new[]{"I","II","III"}[number-1]:number.ToString();
            if(Norm((object)field.Result.Text)!=value)continue;
            dynamic paragraph=field.Result.Paragraphs[1].Range;
            int start=paragraph.Start;
            string text=CompactText((object)paragraph.Text);
            if(!text.StartsWith(CompactText(a.Str("label")+value+expected[0])))continue;
            if(a.Int("page") is int page && paragraph.Information[3]!=page)continue;
            dynamic nearby=doc.Range(Math.Max(previous,start-180),start);
            if(a.Has("after") && !CompactText((object)doc.Range(0,start).Text).Contains(CompactText(a.Str("after"))))continue;
            bool smart=a.Bool("smart")==true;
            bool inline=Items((object)nearby.InlineShapes).Any(s=>smart?s.Type==15:s.Type==3 || s.Type==4);
            if(!inline && !Items((object)doc.Shapes).Any(s=>(smart?s.Type==24:s.Type==13) &&
                s.Anchor.Start>=previous && Math.Abs((int)s.Anchor.Information[3]-(int)paragraph.Information[3])<=1))continue;
            previous=paragraph.End;
            expected.RemoveAt(0);
            if(expected.Count==0)return true;
            number++;
        }
        return false;
    }
}
