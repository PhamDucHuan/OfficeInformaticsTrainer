using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class PowerPointRequirementExtras
{
    public static void Register(IDictionary<string, Grader.CheckFn> checks)
    {
        checks["ppt.slides_rule"] = Slides;
        checks["ppt.aspect_rule"] = Aspect;
        checks["ppt.footer_rule"] = Footer;
        checks["ppt.print_range_rule"] = PrintRange;
        checks["ppt.text_format_rule"] = TextFormat;
        checks["ppt.baseline_geometry_rule"] = BaselineGeometry;
        checks["ppt.zorder_rule"] = ZOrder;
        checks["ppt.artistic_rule"] = Artistic;
        checks["ppt.chart_source_rule"] = ChartSource;
        checks["ppt.zoom_rule"] = Zoom;
        checks["ppt.import_slides_rule"] = ImportedSlides;
        checks["ppt.picture_bullet_rule"] = PictureBullet;
        checks["ppt.animation_order_rule"] = AnimationOrder;
        checks["ppt.middle_picture_rule"] = MiddlePicture;
    }
    private static CheckResult Slides(dynamic pres, CheckArgs a)
    {
        var slides = PowerPointRequirementChecks.Slides((object)pres,new CheckArgs(JsonSerializer.SerializeToElement(new {slide_title=a.Str("title")}))).ToList();
        return slides.Count == a.Int("count") ? CheckResult.Ok() : CheckResult.Fail("Số slide đúng tiêu đề chưa khớp yêu cầu.");
    }
    private static CheckResult Aspect(dynamic pres, CheckArgs a) => Math.Abs(Com.Dbl(pres.PageSetup.SlideWidth)/Com.Dbl(pres.PageSetup.SlideHeight)-(a.Dbl("ratio")??0)) < .005 ? CheckResult.Ok() : CheckResult.Fail("Tỷ lệ slide chưa đúng yêu cầu.");
    private static CheckResult Footer(dynamic pres, CheckArgs a)
    {
        int count = Com.Int(pres.Slides.Count);
        if (count == 0) return CheckResult.Fail("Bài chưa có slide.");
        for (int i=1;i<=count;i++)
        {
            dynamic slide = pres.Slides[i];
            dynamic hf = slide.HeadersFooters;
            int layout = Com.Int((object)slide.Layout);
            bool title = a.Bool("exclude_title") == true && (i == 1 || layout == 1 ||
                (layout == 32 && Com.Str((object)slide.CustomLayout.Name).Equals("Title", StringComparison.OrdinalIgnoreCase)));
            if (Com.True(hf.Footer.Visible) == title || a.Bool("number") == true && Com.True(hf.SlideNumber.Visible) == title) return CheckResult.Fail("Footer/Slide Number chưa hiển thị đúng trên mọi slide trừ title slide.");
            if (!title && a.Str("text") is string text && !Com.Str(hf.Footer.Text).Equals(text,StringComparison.OrdinalIgnoreCase)) return CheckResult.Fail("Nội dung Footer chưa đúng.");
        }
        return CheckResult.Ok();
    }
    private static CheckResult PrintRange(dynamic pres, CheckArgs a)
    {
        dynamic options = pres.PrintOptions;
        if (Com.Int(options.OutputType) != a.Int("output") || Com.Int(options.RangeType) != 4) return CheckResult.Fail("Chưa chọn Print Range và Full Page Slides đúng yêu cầu.");
        var actual = new List<int>();
        foreach (dynamic range in options.Ranges)
            for (int i=Com.Int(range.Start);i<=Com.Int(range.End);i++) actual.Add(i);
        var expected = a.List("slides").Select(int.Parse).ToList();
        return actual.SequenceEqual(expected) ? CheckResult.Ok() : CheckResult.Fail("Danh sách slide cần in chưa đúng.");
    }
    private static CheckResult TextFormat(dynamic pres, CheckArgs a)
    {
        foreach (string text in a.List("text"))
        {
            var matches = new List<object>();
            foreach (dynamic slide in PowerPointRequirementChecks.Slides((object)pres,a))
                foreach (dynamic shape in slide.Shapes)
                {
                    if (!Com.True(shape.HasTextFrame)) continue;
                    dynamic found = shape.TextFrame.TextRange.Find(text,0,0,0);
                    if (found != null) matches.Add(found);
                }
            if (matches.Count != 1) return matches.Count==0 ? CheckResult.Fail("Không tìm thấy văn bản " + text + ".") : CheckResult.Review("Có nhiều vùng văn bản " + text + "; cần xác định đúng đích.");
            dynamic range=matches[0];
            if (a.Int("rgb") is int rgb && Com.Int(range.Font.Color.RGB)!=rgb) return CheckResult.Fail("Màu chữ chưa đúng.");
            if (a.Int("theme_color") is int theme && Com.Int(range.Font.Color.ObjectThemeColor)!=theme) return CheckResult.Fail("Theme Color của chữ chưa đúng.");
            if (a.Bool("equalize")==true && !Com.True(range.Font.Equalize)) return CheckResult.Fail("Chưa bật Equalize Character Height.");
        }
        return CheckResult.Ok();
    }
    private static CheckResult BaselineGeometry(dynamic pres, CheckArgs a)
    {
        if (a.Get("baseline_shapes") is not JsonElement shapes) return CheckResult.Review("Thiếu kích thước đối tượng trong mẫu gốc.");
        var targets=MosRequirementChecks.Targets((object)pres,a.Get("target").Value).ToList();
        if (targets.Count!=1) return CheckResult.Review("Cần xác định đúng đối tượng so kích thước.");
        dynamic target=targets[0];
        var baseline=shapes.EnumerateArray().Where(s=>s.GetProperty("name").GetString()==Com.Str((object)target.Name)).ToList();
        if(baseline.Count!=1) return CheckResult.Review("Không còn nhận diện duy nhất đối tượng theo mẫu gốc.");
        double original=baseline[0].GetProperty("height").GetDouble();
        return Math.Abs(Com.Dbl(target.Height)-original*(a.Dbl("height_factor")??1))<1 ? CheckResult.Ok():CheckResult.Fail("Chiều cao chưa thay đổi đúng tỷ lệ so với mẫu.");
    }
    private static CheckResult ZOrder(dynamic pres,CheckArgs a)
    {
        var slides=PowerPointRequirementChecks.Slides((object)pres,a).ToList();
        if(slides.Count!=1) return CheckResult.Review("Cần xác định duy nhất slide sắp xếp shape.");
        dynamic slide=slides[0]; int last=int.MaxValue;
        foreach(string name in a.List("order"))
        {
            var shapes=MosRequirementChecks.Items((object)slide.Shapes).Where(s=>Com.Str(((dynamic)s).Name).Contains(name,StringComparison.OrdinalIgnoreCase)).ToList();
            if(shapes.Count!=1) return CheckResult.Review("Chưa xác định duy nhất shape "+name+"; cần đối chiếu tên/màu gốc.");
            int position=Com.Int(((dynamic)shapes[0]).ZOrderPosition);
            if(position>=last) return CheckResult.Fail("Thứ tự trước/sau của các shape chưa đúng.");
            last=position;
        }
        return CheckResult.Ok();
    }
    private static CheckResult Artistic(dynamic pres,CheckArgs a)
    {
        var shapes=MosRequirementChecks.Targets((object)pres,a.Get("target").Value).ToList();
        if(shapes.Count!=1) return shapes.Count==0?CheckResult.Fail("Chưa có đúng hình ảnh cần kiểm tra."):CheckResult.Review("Có nhiều ảnh; cần xác định đúng ảnh đích.");
        dynamic shape=shapes[0];
        using var package=new Snapshot((object)pres);
        var slide=package.Slide(Com.Int((object)shape.Parent.SlideIndex));
        string id=Com.Str(shape.Id);
        var picture=slide.Descendants().Where(e=>e.Name.LocalName=="pic" && e.Descendants().Any(n=>n.Name.LocalName=="cNvPr" && (string)n.Attribute("id")==id)).ToList();
        return picture.Count==1 && picture[0].Descendants().Any(e=>e.Name.LocalName==a.Str("effect"))?CheckResult.Ok():CheckResult.Fail("Artistic Effect chưa đúng trên hình ảnh yêu cầu.");
    }
    private static CheckResult ChartSource(dynamic pres,CheckArgs a)
    {
        var slides=PowerPointRequirementChecks.Slides((object)pres,a).ToList();
        if(slides.Count!=1) return CheckResult.Review("Cần xác định duy nhất slide chứa bảng và biểu đồ nguồn.");
        dynamic slide=slides[0];
        var tables=MosRequirementChecks.Items((object)slide.Shapes).Where(s=>Com.True(((dynamic)s).HasTable)).ToList();
        var charts=MosRequirementChecks.Items((object)slide.Shapes).Where(s=>Com.True(((dynamic)s).HasChart)).ToList();
        if(tables.Count!=1 || charts.Count!=1) return CheckResult.Review("Cần đúng một bảng nguồn và một biểu đồ để so dữ liệu.");
        dynamic table=((dynamic)tables[0]).Table,chart=((dynamic)charts[0]).Chart;
        int rows=Com.Int(table.Rows.Count),cols=Com.Int(table.Columns.Count);
        if(rows<2 || cols<2) return CheckResult.Review("Bảng nguồn chưa đủ hàng/cột dữ liệu.");
        var series=MosRequirementChecks.Items((object)chart.SeriesCollection()).ToList();
        if(series.Count!=cols-1) return CheckResult.Fail("Biểu đồ có series ngoài bảng hoặc thiếu cột dữ liệu.");
        for(int c=2;c<=cols;c++)
        {
            string name=Com.Str(table.Cell(1,c).Shape.TextFrame.TextRange.Text).Trim();
            dynamic match=series.SingleOrDefault(s=>Com.Str(((dynamic)s).Name).Trim().Equals(name,StringComparison.OrdinalIgnoreCase));
            if(match==null) return CheckResult.Fail("Series chưa đúng tiêu đề cột của bảng.");
            var values=((Array)match.Values).Cast<object>().ToArray();
            var categories=((Array)match.XValues).Cast<object>().ToArray();
            if(values.Length!=rows-1 || categories.Length!=rows-1) return CheckResult.Fail("Biểu đồ chưa dùng đúng số hàng dữ liệu.");
            for(int r=2;r<=rows;r++)
            {
                string category=Com.Str(table.Cell(r,1).Shape.TextFrame.TextRange.Text).Trim();
                string value=Com.Str(table.Cell(r,c).Shape.TextFrame.TextRange.Text).Trim();
                if(!Com.Str(categories[r-2]).Trim().Equals(category,StringComparison.OrdinalIgnoreCase) || !double.TryParse(value,System.Globalization.NumberStyles.Any,System.Globalization.CultureInfo.InvariantCulture,out double expected) || Math.Abs(Com.Dbl(values[r-2])-expected)>.001) return CheckResult.Fail("Dữ liệu/nhãn nhóm của biểu đồ chưa khớp bảng trên slide.");
            }
        }
        return CheckResult.Ok();
    }
    private static CheckResult Zoom(dynamic pres,CheckArgs a)
    {
        var slides=PowerPointRequirementChecks.Slides((object)pres,a).ToList();
        if(a.Str("after_title") is string after)
        {
            var anchors=PowerPointRequirementChecks.Slides((object)pres,new CheckArgs(JsonSerializer.SerializeToElement(new{slide_title=after}))).ToList();
            if(anchors.Count!=1) return CheckResult.Review("Không xác định được slide trước Summary Zoom.");
            int index=Com.Int(((dynamic)anchors[0]).SlideIndex)+1;
            slides=index<=Com.Int(pres.Slides.Count)?new(){pres.Slides[index]}:new();
        }
        if(slides.Count!=1) return CheckResult.Review("Cần xác định đúng slide chứa Zoom.");
        using var package=new Snapshot((object)pres);
        var xml=package.Slide(Com.Int((object)((dynamic)slides[0]).SlideIndex));
        string kind=a.Str("kind"), element=kind=="summary"?"summaryZm":kind=="section"?"sectionZm":"sldZm";
        var objects=xml.Descendants().Where(e=>e.Name.LocalName==element).ToList();
        if(objects.Count==0) return CheckResult.Fail("Chưa có đúng loại Zoom trên slide yêu cầu.");
        if(kind=="summary")
        {
            var children=objects.SelectMany(e=>e.Descendants().Where(n=>n.Name.LocalName=="summaryZmObj")).ToList();
            if(a.Int("count") is int count && children.Count!=count) return CheckResult.Fail("Số liên kết Summary Zoom chưa đúng.");
            return CheckResult.Review("Đã có Summary Zoom; cần đối chiếu các section/slide đích và các thiết lập mặc định.");
        }
        if(a.Int("count") is int expectedCount && objects.Count!=expectedCount) return CheckResult.Fail("Số đối tượng Zoom chưa đúng.");
        if(a.List("destinations").Count>0)
        {
            var ids=objects.SelectMany(e=>e.DescendantsAndSelf().Attributes("sldId")).Select(x=>x.Value).ToHashSet();
            foreach(string title in a.List("destinations"))
            {
                var destinations=PowerPointRequirementChecks.Slides((object)pres,new CheckArgs(JsonSerializer.SerializeToElement(new{slide_title=title}))).ToList();
                if(destinations.Count!=1 || !ids.Contains(Com.Str(((dynamic)destinations[0]).SlideID))) return CheckResult.Fail("Zoom chưa liên kết đúng slide "+title+".");
            }
        }
        return CheckResult.Ok();
    }
    private static CheckResult ImportedSlides(dynamic pres,CheckArgs a)
    {
        if(a.Get("expected_slides") is not JsonElement expected || expected.ValueKind!=JsonValueKind.Array) return CheckResult.Review("Thiếu nguồn "+a.Str("filename")+" để đối chiếu các slide được nhập.");
        static string NormalizeText(string text) => System.Text.RegularExpressions.Regex.Replace(text, @"\s+", " ").Trim();
        static bool IsContent(object item)
        {
            dynamic shape = item;
            // Slide numbers, dates and headers/footers change with the destination presentation.
            return Com.Int((object)shape.Type) != 14 || Com.Int((object)shape.PlaceholderFormat.Type) is not (13 or 14 or 15 or 16);
        }
        var wanted=expected.EnumerateArray().Select(e=>NormalizeText(e.GetString())).ToList();
        var actual=MosRequirementChecks.Items((object)pres.Slides).ToList();
        int start=a.Bool("append")==true?actual.Count-wanted.Count:a.Int("after_slide")??0;
        if(a.Str("after_title") is string title)
        {
            var match=PowerPointRequirementChecks.Slides((object)pres,new CheckArgs(JsonSerializer.SerializeToElement(new{slide_title=title}))).ToList();
            if(match.Count!=1) return CheckResult.Review("Không xác định duy nhất slide trước nội dung nhập.");
            start=Com.Int(((dynamic)match[0]).SlideIndex);
        }
        if(start<0 || start+wanted.Count>actual.Count) return CheckResult.Fail("Chưa có đủ slide nhập từ nguồn.");
        for(int i=0;i<wanted.Count;i++)
        {
            string text=string.Join("\n",MosRequirementChecks.Items((object)((dynamic)actual[start+i]).Shapes).Where(IsContent).Select(PowerPointRequirementChecks.Text).Where(t=>t.Length>0));
            if(!NormalizeText(text).Equals(wanted[i],StringComparison.OrdinalIgnoreCase)) return CheckResult.Fail("Nội dung/thứ tự các slide nhập chưa khớp nguồn.");
        }
        return CheckResult.Review("Nội dung văn bản và vị trí slide nhập đã khớp; cần đối chiếu hình ảnh, theme và định dạng với nguồn.");
    }
    private static CheckResult PictureBullet(dynamic pres,CheckArgs a)
    {
        foreach(dynamic slide in PowerPointRequirementChecks.Slides((object)pres,a))
            foreach(dynamic shape in slide.Shapes)
            {
                if(!Com.True(shape.HasTextFrame)) continue;
                dynamic range=shape.TextFrame.TextRange.Find(a.Str("text"),0,0,0);
                if(range!=null) return Com.Int(range.ParagraphFormat.Bullet.Type)==3?CheckResult.Ok():CheckResult.Fail("Danh sách chưa dùng Picture Bullet.");
            }
        return CheckResult.Fail("Không tìm thấy đúng danh sách cần Picture Bullet.");
    }
    private static CheckResult AnimationOrder(dynamic pres,CheckArgs a)
    {
        return CheckResult.Review("Cần đối chiếu thứ tự từng mục danh sách trong Animation Pane: "+string.Join(" → ",a.List("text"))+". Chưa suy ra thứ tự này chỉ từ thứ tự văn bản.");
    }
    private static CheckResult MiddlePicture(dynamic pres,CheckArgs a) => CheckResult.Review("Cần mẫu gốc để nhận diện ảnh giữa trước khi so Align Middle và thứ tự trước/sau.");

    private sealed class Snapshot:IDisposable
    {
        private readonly string _path;
        private readonly ZipArchive _archive;
        private readonly List<string> _slides;
        public Snapshot(object presentation)
        {
            _path=Path.Combine(Path.GetTempPath(),"MosTrainer-check-"+Guid.NewGuid().ToString("N")+".pptx");
            try
            {
                ((dynamic)presentation).SaveCopyAs(_path,24,0);
                _archive=ZipFile.OpenRead(_path);
                XNamespace p="http://schemas.openxmlformats.org/presentationml/2006/main",r="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                var rel=Read("ppt/_rels/presentation.xml.rels").Root.Elements().ToDictionary(e=>(string)e.Attribute("Id"),e=>(string)e.Attribute("Target"));
                _slides=Read("ppt/presentation.xml").Descendants(p+"sldId").Select(e=>"ppt/"+rel[(string)e.Attribute(r+"id")].TrimStart('/')).ToList();
            }
            catch { if(File.Exists(_path)) File.Delete(_path);throw; }
        }
        private XDocument Read(string path) { using var stream=_archive.GetEntry(path).Open();return XDocument.Load(stream); }
        public XDocument Slide(int index)=>Read(_slides[index-1]);
        public void Dispose(){_archive.Dispose();File.Delete(_path);}
    }
}
