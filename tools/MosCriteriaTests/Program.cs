using System.Globalization;
using System.Text;
using System.Text.Json;
using System.IO.Compression;
using System.Xml.Linq;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;

internal static class Program
{
    static readonly List<object> Rows=new();
    static List<Exam> Bank;
    static string Root;
    static int Failures;
    static bool SweepEnabled;
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding=Encoding.UTF8;
        Root=Path.GetFullPath(args[0]);
        SweepEnabled=args.Contains("--sweep");
        var errors=new List<string>();
        Bank=ExamLoader.LoadAll(Path.Combine(Root,"MosTrainer","Exams"),errors);
        Assert("Bank loads",errors.Count==0);
        var imported=Bank.Where(e=>e.OfficeVersionKey=="2019").ToList();
        Assert("All 402 questions have criteria",imported.Count==66 && imported.Sum(e=>e.Tasks.Count)==402 && imported.All(e=>e.Tasks.All(t=>t.Checks.Count>0)));
        Assert("Every criterion is registered",imported.SelectMany(e=>e.Tasks).SelectMany(t=>t.Checks).All(c=>Grader.KnownChecks.Contains(c.GetProperty("type").GetString())));
        Assert("Original Office 365 stays graded",Bank.Count(e=>e.OfficeVersionKey=="365"&&!e.StudyOnly)==3);
        Assert("Incomplete bank cannot produce a full score",imported.All(e=>e.StudyOnly));
        Assert("Manual criteria need no Office document",!Grader.NeedsDocument(Task(new{type="manual.review",reason="Thiếu địa chỉ đích"})));
        Check("Manual criterion is neutral",null,Task(new{type="manual.review",reason="Thiếu địa chỉ đích"}),null);
        Check("Wrong with a remaining review stays wrong",false,Task(new{type="office.properties",target=new{kind="root"},assert=new[]{new{path="Count",equals=3}},mosRequirement=true},new{type="manual.review",reason="Còn một phần"}),new Fake{Count=2});
        Check("Correct with a remaining review stays neutral",null,Task(new{type="office.properties",target=new{kind="root"},assert=new[]{new{path="Count",equals=3}},mosRequirement=true},new{type="manual.review",reason="Còn một phần"}),new Fake{Count=3});
        var culture=CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture=CultureInfo.GetCultureInfo("vi-VN");
        Check("Numeric properties respect Vietnamese locale",true,Task(new{type="office.properties",target=new{kind="root"},assert=new[]{new{path="Width",equals=12.75}}}),new Fake{Width=12.75});
        Check("Mixed Word property cannot equal true",false,Task(new{type="office.properties",target=new{kind="root"},assert=new[]{new{path="Count",equals=true}}}),new Fake{Count=9999999});
        CultureInfo.CurrentCulture=culture;
        if(args.Contains("--office"))
        {
            if(!args.Contains("--excel-only"))Run("Word",Word);
            Run("Excel",Excel);
            if(!args.Contains("--excel-only"))Run("PowerPoint",PowerPoint);
        }
        string reports = Environment.GetEnvironmentVariable("MOS_BUILD_ROOT") ?? Path.Combine(Root, "artifacts");
        string directory = Directory.CreateDirectory(Path.Combine(reports, "mos-criteria")).FullName;
        string output=Path.Combine(directory,args.Contains("--excel-only")?"excel-tests.json":"tests.json");
        File.WriteAllText(output,JsonSerializer.Serialize(new{failures=Failures,observations=Rows.Count,results=Rows},new JsonSerializerOptions{WriteIndented=true}));
        Console.WriteLine($"DONE {Rows.Count} observations; {Failures} failures. {output}");
        return Failures==0?0:1;
    }
    public class Fake { public int Count{get;set;} public double Width{get;set;} }
    static ExamTask Task(params object[] checks)=>new(){Title="Fixture",Checks=checks.Select(c=>{var node=JsonSerializer.SerializeToNode(c).AsObject();node["mosRequirement"]=true;return JsonSerializer.SerializeToElement(node);}).ToList()};
    static ExamTask Q(string app,string group,int project,int question)=>Bank.Single(e=>e.Id==$"mos-2019-{app}-{group}-{project:00}").Tasks[question-1];
    static void Assert(string name,bool passed){Rows.Add(new{name,passed});if(!passed)Failures++;Console.WriteLine($"{(passed?"OK":"FAIL")} {name}");}
    static void Check(string name,bool? expected,ExamTask task,object doc)
    {
        var result=Grader.CheckQuestion(0,task,doc);bool ok=result.Passed==expected;
        Rows.Add(new{name,expected,actual=result.Passed,passed=ok,result.Message});if(!ok)Failures++;
        Console.WriteLine($"{(ok?"OK":"FAIL")} {name}: {result.Passed?.ToString()??"review"} {result.Message}");
    }
    static void Run(string app,Action<OfficeSession> body)
    {
        try
        {
            var exam=Bank.Single(e=>e.Id==(app=="Word"?"word-01":app=="Excel"?"excel-01":"ppt-01"));
            using var session=new IsolatedTestSession(exam.App,exam.TemplatePath);session.Start();body(session);
            if(SweepEnabled) Sweep(session,exam.App);
        }
        catch(Exception ex){Assert(app+" infrastructure: "+ex,false);}
    }
    static void Sweep(OfficeSession session,string app)
    {
        dynamic application=session.Doc.Application;
        foreach(var exam in Bank.Where(e=>e.OfficeVersionKey=="2019"&&e.App==app&&e.HasTemplate))
        {
            string folder=Path.Combine(Path.GetTempPath(),"MosTrainer-criteria-sweep-"+Guid.NewGuid().ToString("N"));Directory.CreateDirectory(folder);
            string copy=Path.Combine(folder,Path.GetFileName(exam.TemplatePath));File.Copy(exam.TemplatePath,copy);
            dynamic doc=null;
            try
            {
                doc=app=="word"?application.Documents.Open(copy,false,true,false):app=="excel"?application.Workbooks.Open(copy,0,true):application.Presentations.Open(copy,-1,0,0);
                string fullName=Com.Str((object)doc.FullName);int size=app=="word"?Com.Int((object)doc.Content.End):app=="excel"?Com.Int((object)doc.Worksheets.Count):Com.Int((object)doc.Slides.Count);
                for(int index=0;index<exam.Tasks.Count;index++)
                {
                    var result=Grader.CheckQuestion(index,exam.Tasks[index],(object)doc);
                    bool error=result.Message.Contains("Không kiểm tra được bằng Office:")||result.Message.Contains("Office chưa cung cấp thuộc tính")||result.Message.Contains("Chưa xác định được đối tượng đích:");
                    Rows.Add(new{name=$"Sweep {exam.Id} Q{index+1}",actual=result.Passed,message=result.Message,executionError=error});
                    if(error) Console.WriteLine($"SWEEP API {exam.Id} Q{index+1}: {result.Message}");
                }
                int after=app=="word"?Com.Int((object)doc.Content.End):app=="excel"?Com.Int((object)doc.Worksheets.Count):Com.Int((object)doc.Slides.Count);
                Assert("Grading preserves document identity/structure "+exam.Id,Com.Str((object)doc.FullName)==fullName&&size==after);
            }
            finally
            {
                if(doc!=null){if(app=="word")doc.Close(0);else if(app=="excel")doc.Close(false);else doc.Close();Com.Release((object)doc);}
                Directory.Delete(folder,true);
            }
        }
    }
    static object Find(dynamic doc,string text)
    {dynamic r=doc.Content.Duplicate;r.Find.Text=text;r.Find.Wrap=0;if(!Com.True(r.Find.Execute()))throw new Exception("Missing fixture anchor "+text);return r;}
    static void Word(OfficeSession session)
    {
        dynamic doc=session.Doc;
        doc.Content.Text="Rosa\rBanksianae\rCaninae\rCarolinae\rChinensis\rGallicanae\rContact Us\rFounder Information\rFounder detail\r";
        Check("Word note absent",false,Q("word","practice",1,3),(object)doc);
        dynamic wrong=Find(doc,"Rosa");wrong.Collapse(0);doc.Footnotes.Add(wrong,Type.Missing,"includes Address");
        Check("Word same note at wrong anchor",false,Q("word","practice",1,3),(object)doc);
        doc.Footnotes[1].Delete();dynamic right=Find(doc,"Contact Us");right.Collapse(0);doc.Footnotes.Add(right,Type.Missing,"includes Address");
        Check("Word correct note on unsaved document",true,Q("word","practice",1,3),(object)doc);
        var bullet=Task(new{type="word.list_rule",text="Banksianae",count=5,list="bullet",indent=0});
        Check("Word unformatted list",false,bullet,(object)doc);
        dynamic start=Find(doc,"Banksianae"),end=Find(doc,"Gallicanae");dynamic range=doc.Range(start.Start,end.End);
        range.ListFormat.ApplyBulletDefault();range.ParagraphFormat.LeftIndent=18;range.ParagraphFormat.FirstLineIndent=-18;
        Check("Word all five list items",true,bullet,(object)doc);
        doc.Paragraphs[4].Range.ListFormat.RemoveNumbers();
        Check("Word one item missing bullet",false,bullet,(object)doc);
        var keep=Q("word","practice",5,4);Check("Word keep with next absent",false,keep,(object)doc);
        ((dynamic)Find(doc,"Founder Information")).ParagraphFormat.KeepWithNext=-1;
        Check("Word keep with next correct heading",true,keep,(object)doc);
        var bookmark=Task(new{type="word.bookmark_rule",name="Fixture",at_start="Contact Us"});
        doc.Bookmarks.Add("Fixture",Find(doc,"Rosa"));Check("Word bookmark wrong target",false,bookmark,(object)doc);
        doc.Bookmarks.Add("Fixture",Find(doc,"Contact Us"));Check("Word bookmark correct target",true,bookmark,(object)doc);
        var headers=Task(new{type="word.header_rule",absent=true});
        foreach(dynamic section in doc.Sections){foreach(dynamic h in section.Headers)h.Range.Text="";foreach(dynamic f in section.Footers)f.Range.Text="";}
        Check("Word empty headers and footers",true,headers,(object)doc);
        doc.Sections[1].Footers[1].Range.Text="Must remove";Check("Word footer still present",false,headers,(object)doc);
        dynamic table=doc.Tables.Add(doc.Range(doc.Content.End-1,doc.Content.End-1),2,2);
        var tableRule=Task(new{type="word.table_rule",target=new{kind="word.table",index=1},rows=2,cols=2,repeat_header=true});
        table.Rows[1].HeadingFormat=0;Check("Word repeat header absent",false,tableRule,(object)doc);
        table.Rows[1].HeadingFormat=-1;Check("Word correct table header",true,tableRule,(object)doc);
        var margins=Q("word","practice",8,2);doc.PageSetup.TopMargin=54;doc.PageSetup.BottomMargin=54;doc.PageSetup.LeftMargin=36;doc.PageSetup.RightMargin=36;
        Check("Word assigned bank margins",true,margins,(object)doc);
        doc.PageSetup.RightMargin=72;Check("Word one incorrect margin",false,margins,(object)doc);
        dynamic picture=doc.InlineShapes.AddPicture(Path.Combine(Root,"MosTrainer","Assets","tin-hoc-can-tho-symbol.png"),false,true,doc.Range(doc.Content.End-1,doc.Content.End-1));
        var wrap=Task(new{type="office.properties",target=new{kind="word.shape",shape="picture"},assert=new[]{new{path="WrapFormat.Type",equals=0}}});
        Check("Word inline picture is not Square",false,wrap,(object)doc);
        picture=picture.ConvertToShape();picture.WrapFormat.Type=0;Check("Word floating picture Square",true,wrap,(object)doc);
        var art=Task(new{type="word.artistic_rule",effect="artisticPencilSketch",target=new{kind="word.shape",shape="picture"}});
        Check("Word original picture is not Pencil Sketch",false,art,(object)doc);
        picture.Fill.PictureEffects.Insert(21);Check("Word exact artistic effect on target picture",true,art,(object)doc);
        var comment=Task(new{type="word.comment_rule",action="resolved",after="Founder Information"});
        dynamic added=doc.Comments.Add(Find(doc,"Founder detail"),"Fixture comment");added.Done=false;
        Check("Word section comment unresolved",false,comment,(object)doc);
        string commentCopy=Path.Combine(Path.GetTempPath(),"MosTrainer-resolved-"+Guid.NewGuid().ToString("N")+".docx");
        File.Copy(Bank.Single(e=>e.Id=="mos-2019-word-practice-05").TemplatePath,commentCopy);
        try
        {
            using(var package=ZipFile.Open(commentCopy,ZipArchiveMode.Update))
            {
                var entry=package.GetEntry("word/commentsExtended.xml");XDocument xml;
                using(var input=entry.Open())xml=XDocument.Load(input);
                XNamespace w15="http://schemas.microsoft.com/office/word/2012/wordml";
                foreach(var item in xml.Descendants(w15+"commentEx"))item.SetAttributeValue(w15+"done","1");
                entry.Delete();using var output=package.CreateEntry("word/commentsExtended.xml").Open();xml.Save(output);
            }
            dynamic resolved=doc.Application.Documents.Open(commentCopy,false,true,false);
            try{Check("Word resolved source comment under correct section",true,Q("word","practice",5,6),(object)resolved);}finally{resolved.Close(0);Com.Release((object)resolved);}
        }
        finally{File.Delete(commentCopy);}
        doc.Content.InsertAfter("\rWith the vision of sharing our knowledge\r");
        dynamic symbolAnchor=Find(doc,"With the vision of sharing our knowledge");int at=Com.Int(symbolAnchor.Start);
        dynamic symbol=doc.Range(at,at);symbol.InsertBefore("~");symbol.Font.Name="Arial";
        Check("Word wrong symbol font",false,Q("word","practice",1,5),(object)doc);
        symbol.Font.Name="Webdings";Check("Word exact symbol font code and location",true,Q("word","practice",1,5),(object)doc);
    }
    static void Excel(OfficeSession session)
    {
        dynamic book=session.Doc,sheet=book.Worksheets.Add();sheet.Name="Fixture";
        sheet.Range["A1:D1"].Value2=new object[,]{{"Quantity in Stock","Discount","First Name","Email Address"}};
        sheet.Range["A2:A4"].Value2=new object[,]{{6000},{6001},{5999}};sheet.Range["C2:C4"].Value2=new object[,]{{"An"},{"Binh"},{"Chi"}};
        dynamic table=sheet.ListObjects.Add(1,sheet.Range["A1:D4"],Type.Missing,1);table.Name="FixtureData";
        var rule=Task(new{type="excel.formula_rule",target=new{kind="excel.column",sheet="Fixture",column="Discount"},operation="if",function="IF",sources=new[]{"Quantity in Stock"},threshold=6000,@operator=">",@true="Yes",@false="No"});
        sheet.Range["B2:B4"].Formula="=IF(A2>=6000,\"Yes\",\"No\")";book.Application.Calculate();Check("Excel incorrect IF boundary",false,rule,(object)book);
        sheet.Range["B2:B4"].Formula="=IF(A2>6000,\"Yes\",\"No\")";book.Application.Calculate();Check("Excel correct IF every row",true,rule,(object)book);
        sheet.Range["B4"].Value2="No";Check("Excel hardcoded matching answer rejected",false,rule,(object)book);
        sheet.Range["B4"].Formula="=IF(A4>6000,\"Yes\",\"No\")";
        var concat=Task(new{type="excel.formula_rule",target=new{kind="excel.column",sheet="Fixture",column="Email Address"},operation="concat",sources=new[]{"First Name"},suffix="@tinhoccantho.vn"});
        sheet.Range["D2:D4"].Formula="=CONCAT(C2,\"@tinhoccantho.vn\")";book.Application.Calculate();Check("Excel correct CONCAT sources",true,concat,(object)book);
        sheet.Range["D3"].Formula="=CONCAT(C3,\" @tinhoccantho.vn\")";book.Application.Calculate();Check("Excel unwanted space rejected",false,concat,(object)book);
        sheet.Range["F1:J1"].Value2=new object[,]{{"January","February","March","April","Monthly Average"}};
        sheet.Range["F2:I3"].Value2=new object[,]{{1,3,5,7},{2,4,6,8}};
        sheet.ListObjects.Add(1,sheet.Range["F1:J3"],Type.Missing,1);
        var avg=Task(new{type="excel.formula_rule",target=new{kind="excel.column",sheet="Fixture",column="Monthly Average"},operation="average",function="AVERAGE",sources=new[]{"January","February","March","April"},per_row=true});
        sheet.Range["J2:J3"].Formula="=AVERAGE(F2:I2)";book.Application.Calculate();Check("Excel AVERAGE contiguous reference",true,avg,(object)book);
        sheet.Range["J3"].Formula="=AVERAGE(F3:H3)";book.Application.Calculate();Check("Excel omitted April rejected",false,avg,(object)book);
        var named=Task(new{type="excel.named_range_rule",name="Prices",sheet="Fixture",areas=new[]{"F2:F3","H2:H3"}});
        book.Names.Add("Prices","=Fixture!$F$2:$F$3,Fixture!$H$2:$H$3");Check("Excel disjoint named range",true,named,(object)book);
        book.Names.Item("Prices").RefersTo="=Fixture!$F$2:$H$3";Check("Excel incorrect contiguous named range",false,named,(object)book);
        sheet.Activate();var view=Task(new{type="excel.view_rule",sheet="Fixture",freeze_rows=2,freeze_cols=0});
        book.Windows[1].FreezePanes=false;book.Windows[1].SplitColumn=0;book.Windows[1].SplitRow=2;book.Windows[1].FreezePanes=true;Check("Excel two frozen rows",true,view,(object)book);
        book.Windows[1].FreezePanes=false;book.Windows[1].SplitRow=1;book.Windows[1].FreezePanes=true;Check("Excel only first row frozen",false,view,(object)book);
        var spark=Task(new{type="excel.sparkline_rule",target=new{kind="excel.range",sheet="Fixture",range="K2:K3"},spark_type=2,source_columns="F:I"});
        sheet.Range["K2:K3"].SparklineGroups.Add(2,"Fixture!F2:I3");Check("Excel sparkline row source and type",true,spark,(object)book);
        sheet.Range["K3"].SparklineGroups.Item(1).Type=1;Check("Excel wrong sparkline type",false,spark,(object)book);
        var total=Task(new{type="excel.total_rule",sheet="Fixture",table="FixtureData",columns=new[]{"Quantity in Stock"},calculation=1});
        Check("Excel total row absent",false,total,(object)book);table.ShowTotals=true;table.ListColumns[1].TotalsCalculation=1;Check("Excel Sum in Total Row",true,total,(object)book);
        var filter=Task(new{type="excel.filter_rule",target=new{kind="excel.column",sheet="Fixture",column="Quantity in Stock"},value=6000});
        table.Range.AutoFilter(1,6000);Check("Excel exact ID filter",true,filter,(object)book);table.Range.AutoFilter(1,6001);Check("Excel wrong ID filter",false,filter,(object)book);
        table.AutoFilter.ShowAllData();
        sheet.Range["J2:J3"].Formula="=AVERAGE([@[January]:[April]])";book.Application.Calculate();Check("Excel structured reference span",true,avg,(object)book);
        sheet.Range["N1:R3"].Value2=sheet.Range["F1:J3"].Value2;
        dynamic wrongMonths=sheet.ListObjects.Add(1,sheet.Range["N1:R3"],Type.Missing,1);wrongMonths.Name="WrongMonths";
        sheet.Range["J2:J3"].Formula="=AVERAGE(WrongMonths[@[January]:[April]])";book.Application.Calculate();
        var avgExplicit=Task(new{type="excel.formula_rule",target=new{kind="excel.range",sheet="Fixture",range="J2:J3"},operation="average",function="AVERAGE",sources=new[]{"January","February","March","April"},per_row=true});
        Check("Excel other table with coincidentally equal values rejected",false,avgExplicit,(object)book);
        wrongMonths.Delete();sheet.Range["N:R"].Clear();
        book.Names.Add("Factor","=Fixture!$F$2");
        var multiply=Task(new{type="excel.formula_rule",target=new{kind="excel.range",sheet="Fixture",range="L2:L4"},operation="multiply",sources=new[]{"Quantity in Stock"},names=new[]{"Factor"}});
        sheet.Range["L2:L4"].Formula="=A2*Factor";book.Application.Calculate();Check("Excel named multiplier every row",true,multiply,(object)book);
        sheet.Range["L4"].Formula="=A4*(1+Factor)";book.Application.Calculate();Check("Excel extra one in named multiplier rejected",false,multiply,(object)book);
        var condition=Task(new{type="excel.conditional_rule",target=new{kind="excel.range",sheet="Fixture",range="A2:A4"},icon_set=4,exact_range=true});
        dynamic icons=sheet.Range["A2:A4"].FormatConditions.AddIconSetCondition();icons.IconSet=book.IconSets.Item(4);Check("Excel exact icon set and range",true,condition,(object)book);
        icons.IconSet=book.IconSets.Item(3);Check("Excel flags are not traffic lights",false,condition,(object)book);
        dynamic chart=sheet.ChartObjects().Add(300,100,300,200).Chart;chart.SetSourceData(sheet.Range["F1:I3"]);chart.HasDataTable=true;chart.DataTable.ShowLegendKey=false;
        var chartRule=Task(new{type="excel.chart_rule",target=new{kind="excel.chart",sheet="Fixture"},data_table=true,legend_keys=false});
        Check("Excel chart data table without legend keys",true,chartRule,(object)book);chart.DataTable.ShowLegendKey=true;Check("Excel unexpected legend keys",false,chartRule,(object)book);
    }
    static void PowerPoint(OfficeSession session)
    {
        dynamic pres=session.Doc;
        while(Com.Int(pres.Slides.Count)>0)pres.Slides[1].Delete();
        dynamic slide=pres.Slides.Add(1,12),next=pres.Slides.Add(2,12);
        dynamic heart=slide.Shapes.AddShape(21,50,50,100,100),other=slide.Shapes.AddShape(1,200,50,100,100);heart.Name="Heart";other.Name="Other";
        var anim=Task(new{type="ppt.animation_rule",target=new{kind="ppt.shape",slide=1,name="Heart"},effect=19,entrance=true});
        slide.TimeLine.MainSequence.AddEffect(other,19);Check("PowerPoint effect on wrong shape",false,anim,(object)pres);
        dynamic effect=slide.TimeLine.MainSequence.AddEffect(heart,19);Check("PowerPoint correct entrance and shape",true,anim,(object)pres);
        effect.Exit=-1;Check("PowerPoint exit Swivel rejected",false,anim,(object)pres);effect.Exit=0;
        var direction=Task(new{type="ppt.animation_rule",target=new{kind="ppt.shape",slide=1,name="Other"},effect=2,direction=12,duration=2,entrance=true});
        dynamic fly=slide.TimeLine.MainSequence.AddEffect(other,2);fly.EffectParameters.Direction=4;fly.Timing.Duration=2;Check("PowerPoint wrong Fly In direction",false,direction,(object)pres);
        fly.EffectParameters.Direction=12;fly.Timing.Duration=2;
        Console.WriteLine($"Fly fixture type={fly.EffectType} direction={fly.EffectParameters.Direction} duration={fly.Timing.Duration} exit={fly.Exit} shape={fly.Shape.Id}/{other.Id}");
        Check("PowerPoint From Top Left and duration",true,direction,(object)pres);fly.Timing.Duration=1.5;Check("PowerPoint wrong duration",false,direction,(object)pres);
        var transition=Q("powerpoint","practice",5,8);slide.SlideShowTransition.Duration=2;next.SlideShowTransition.Duration=2;Check("PowerPoint every transition duration",true,transition,(object)pres);
        next.SlideShowTransition.Duration=1;Check("PowerPoint one wrong transition",false,transition,(object)pres);
        var geometry=Task(new{type="ppt.geometry_rule",target=new{kind="ppt.shape",slide=1},count=2,equal=new[]{"Top"}});
        Check("PowerPoint aligned shapes",true,geometry,(object)pres);other.Top=75;Check("PowerPoint one misaligned shape",false,geometry,(object)pres);
        var section=Task(new{type="ppt.section_rule",name="Fixture",first=1,count=2});pres.SectionProperties.AddBeforeSlide(1,"Fixture");Check("PowerPoint exact section range",true,section,(object)pres);
        pres.SectionProperties.AddBeforeSlide(2,"Other");Check("PowerPoint incomplete section",false,section,(object)pres);
        var show=Task(new{type="ppt.custom_show_rule",name="Test",slides=new[]{1,2}});pres.SlideShowSettings.NamedSlideShows.Add("Test",new int[]{Com.Int(slide.SlideID),Com.Int(next.SlideID)});
        Console.WriteLine("Custom show IDs="+string.Join(",",((Array)pres.SlideShowSettings.NamedSlideShows.Item("Test").SlideIDs).Cast<object>())+" actual="+slide.SlideID+","+next.SlideID);
        Check("PowerPoint custom show slide IDs",true,show,(object)pres);
        pres.SlideShowSettings.NamedSlideShows.Item("Test").Delete();pres.SlideShowSettings.NamedSlideShows.Add("Test",new int[]{Com.Int(next.SlideID),Com.Int(slide.SlideID)});Check("PowerPoint reversed custom show",false,show,(object)pres);
        var aspect=Task(new{type="ppt.aspect_rule",ratio=16.0/9});pres.PageSetup.SlideWidth=960;pres.PageSetup.SlideHeight=540;Check("PowerPoint widescreen",true,aspect,(object)pres);pres.PageSetup.SlideHeight=720;Check("PowerPoint wrong aspect",false,aspect,(object)pres);
        dynamic picture=next.Shapes.AddPicture(Path.Combine(Root,"MosTrainer","Assets","tin-hoc-can-tho-symbol.png"),0,-1,30,30,100,100);picture.Name="Fixture picture";
        var art=Task(new{type="ppt.artistic_rule",target=new{kind="ppt.shape",slide=2,name="Fixture picture"},effect="artisticPaintBrush"});
        Check("PowerPoint original picture is not Paint Brush",false,art,(object)pres);
        picture.Fill.PictureEffects.Insert(17);string path=Com.Str((object)pres.FullName);int saved=Com.Int((object)pres.Saved);
        Check("PowerPoint artistic effect reads unsaved snapshot",true,art,(object)pres);
        Assert("PowerPoint snapshot preserves path and Saved flag",path==Com.Str((object)pres.FullName)&&saved==Com.Int((object)pres.Saved));
        dynamic smart=slide.Shapes.AddSmartArt(pres.Application.SmartArtLayouts.Item(1),300,200,300,200);
        string layout=Com.Str((object)smart.SmartArt.Layout.Name);
        var smartRule=Task(new{type="ppt.smartart_rule",target=new{kind="ppt.shape",slide=1,shape="smartart"},layout=layout,count=Com.Int((object)smart.SmartArt.AllNodes.Count)});
        Check("PowerPoint exact SmartArt layout and count",true,smartRule,(object)pres);
        smart.SmartArt.AllNodes[1].TextFrame2.TextRange.Text="Wrong";
        var textRule=Task(new{type="ppt.smartart_rule",target=new{kind="ppt.shape",slide=1,shape="smartart"},text=new[]{"Required"}});
        Check("PowerPoint missing SmartArt node text",false,textRule,(object)pres);smart.SmartArt.AllNodes[1].TextFrame2.TextRange.Text="Required";Check("PowerPoint required SmartArt node text",true,textRule,(object)pres);
    }
}

// PowerPoint can reuse an existing application instance. Close only the document
// created by this test, and leave the application open if other documents remain.
internal sealed class IsolatedTestSession : OfficeSession
{
    private readonly string _app;
    public IsolatedTestSession(string app, string template) : base(template) => _app = app;
    protected override string ProgId => _app switch { "word" => "Word.Application", "excel" => "Excel.Application", _ => "PowerPoint.Application" };
    protected override string AppName => _app;
    protected override dynamic OpenDocument(string path)
    {
        if (_app == "word") { App.Visible = true; return App.Documents.Open(path, false, false, false); }
        if (_app == "excel") { App.Visible = true; return App.Workbooks.Open(path, 0, false); }
        App.Visible = -1; return App.Presentations.Open(path, 0, 0, -1);
    }
    protected override void CloseDocument()
    {
        if (_app == "word") Doc.Close(0);
        else if (_app == "excel") Doc.Close(false);
        else { Doc.Saved = -1; Doc.Close(); }
    }
    protected override void QuitApp()
    {
        int count = Com.Int(_app == "word" ? App.Documents.Count : _app == "excel" ? App.Workbooks.Count : App.Presentations.Count);
        if (count != 0) return;
        if (_app == "word") App.Quit(0); else App.Quit();
    }
    public override IntPtr GetWindowHandle() => IntPtr.Zero;
}
