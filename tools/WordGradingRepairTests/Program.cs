using System.Runtime.InteropServices;
using System.Text.Json;
using System.Xml.Linq;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.UI;

internal static class Program
{
    [DllImport("oleaut32.dll",PreserveSig=false)]static extern void GetActiveObject(ref Guid clsid,IntPtr reserved,[MarshalAs(UnmanagedType.IUnknown)]out object app);
    static List<object> Rows=new();static int Failed;static string Root;static Exam Exam;static List<Exam> Bank;
    [STAThread]static int Main(string[] args)
    {
        Console.OutputEncoding=System.Text.Encoding.UTF8;Root=Path.GetFullPath(args[0]);
        var errors=new List<string>();Bank=ExamLoader.LoadAll(Path.Combine(Root,"MosTrainer","Exams"),errors);Exam=Bank.Single(e=>e.Id=="mos-2019-word-practice-01");
        if(!args.Contains("--skip-live"))Live(args.Contains("--ui-only"));
        if(args.Contains("--ui-only")){WriteReport("word-live-ui-tests.json");return Failed==0?0:1;}
        dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        if(Com.Int(app.Documents.Count)!=0)throw new Exception("The test requires a separate empty Word instance.");
        string folder=Path.Combine(Root,"artifacts","grading-repair","fixtures");Directory.CreateDirectory(folder);
        string file=Path.Combine(folder,"Word-Project-01.docx");File.Copy(Exam.TemplatePath,file,true);
        dynamic doc=null;
        try
        {
            app.DisplayAlerts=0;doc=app.Documents.Open(file,false,false,false);
            Record("Original picture has no Pencil Sketch",false,Exam.Tasks[5],(object)doc);
            doc.Shapes["Picture 8"].Fill.PictureEffects.Insert(21);
            Record("Pencil Sketch on other picture does not pass Rosa",false,Exam.Tasks[5],(object)doc);
            doc.InlineShapes[1].Fill.PictureEffects.Insert(21);
            Record("Pencil Sketch on original inline Rosa picture",true,Exam.Tasks[5],(object)doc);
            Record("Original style set differs from Lines Stylish",false,Exam.Tasks[0],(object)doc);
            string styles=Path.Combine(Com.Str((object)app.Path),"1033","QuickStyles");
            ApplySet(doc,"Lines (Stylish)","linesstylish");
            Record("Actual Word Lines Stylish gallery style",true,Exam.Tasks[0],(object)doc);
            ApplySet(doc,"Lines (Simple)","linessimple");
            Record("Lines Simple is not Lines Stylish",false,Exam.Tasks[0],(object)doc);
            var simple=Task(new{type="word.style_set",preset="linessimple",label="Lines (Simple)"});
            Record("Actual Word Lines Simple gallery style",true,simple,(object)doc);
            dynamic first=Find(doc,"Banksianae"),last=Find(doc,"Chinensis");dynamic list=doc.Range(first.Paragraphs[1].Range.Start,last.Paragraphs[1].Range.End);
            list.ListFormat.ApplyBulletDefault();list.ParagraphFormat.LeftIndent=18;list.ParagraphFormat.FirstLineIndent=-18;
            Record("Five bullets in the actual source project",true,Exam.Tasks[1],(object)doc);
            list.ParagraphFormat.FirstLineIndent=0;Record("Bullets away from left margin",false,Exam.Tasks[1],(object)doc);
            dynamic contact=Find(doc,"Contact Us");contact.Collapse(0);doc.Footnotes.Add(contact,Type.Missing,"includes Address");
            Record("Footnote at original Contact Us heading",true,Exam.Tasks[2],(object)doc);
            dynamic symbolAt=Find(doc,"With the vision of sharing our knowledge");symbolAt.Collapse(1);symbolAt.InsertSymbol(126,"Webdings",true);
            Record("Real Insert Symbol dialog equivalent",true,Exam.Tasks[4],(object)doc);
            app.Templates.LoadBuildingBlocks();
            bool inserted=false;
            foreach(dynamic template in Items((object)app.Templates))
            {
                foreach(dynamic block in Items((object)template.BuildingBlockEntries))
                {
                    if(Com.Str(block.Name)!="Integral"||Com.Int(block.Type.Index)!=5)continue;
                    block.Insert(doc.Sections[1].Headers[1].Range,true);inserted=true;break;
                }
                if(inserted)break;
            }
            if(!inserted)throw new Exception("Integral Header building block unavailable.");
            doc.Sections[1].PageSetup.DifferentFirstPageHeaderFooter=-1;doc.Sections[1].Headers[2].Range.Text="";
            File.WriteAllText(Path.Combine(Root,"artifacts","grading-repair","integral-header.xml"),Com.Str((object)doc.Sections[1].Headers[1].Range.WordOpenXML));
            Record("Actual Integral header except first page",true,Exam.Tasks[3],(object)doc);
            dynamic wrapper=doc.ContentControls.Add(0,doc.Sections[1].Headers[1].Range);
            Record("Integral inside gallery content-control wrapper",true,Exam.Tasks[3],(object)doc);
            doc.Sections[1].Headers[2].Range.Text="Should be blank";
            Record("Integral incorrectly displayed on first page",false,Exam.Tasks[3],(object)doc);
            doc.Sections[1].Headers[2].Range.Text="";
            doc.Tables[1].Rows[1].Cells.Merge();Record("Merge original table's first row",true,Exam.Tasks[6],(object)doc);
            dynamic newSection=doc.Sections.Add(doc.Range(doc.Content.End-1,doc.Content.End-1),2);
            newSection.PageSetup.DifferentFirstPageHeaderFooter=0;newSection.Headers[1].LinkToPrevious=true;
            Record("Later section may show header on its own first page",true,Exam.Tasks[3],(object)doc);
            dynamic dateDoc=app.Documents.Add();
            try
            {
                dynamic dateTable=dateDoc.Tables.Add(dateDoc.Range(0,0),4,2);
                dateTable.Cell(1,1).Range.Text="Date";dateTable.Cell(1,2).Range.Text="Score";
                foreach(var pair in new[]{(2,"12/02/2023"),(3,"19/03/2023"),(4,"02/04/2023")}){dateTable.Cell(pair.Item1,1).Range.Text=pair.Item2;dateTable.Cell(pair.Item1,2).Range.Text="900";}
                var sort=Task(new{type="word.table_rule",target=new{kind="word.table",index=1},sort=new[]{"Date","Score"}});
                Record("Vietnamese day/month dates in ascending order",true,sort,(object)dateDoc);
                dateTable.Cell(2,1).Range.Text="02/04/2023";Record("Incorrect day/month date order",false,sort,(object)dateDoc);
            }
            finally{dateDoc.Close(0);Com.Release((object)dateDoc);}
            var project2=Bank.Single(e=>e.Id=="mos-2019-word-practice-02");
            string project2Copy=Path.Combine(folder,"Word-Project-02.docx");File.Copy(project2.TemplatePath,project2Copy,true);
            dynamic doc2=app.Documents.Open(project2Copy,false,false,false);
            try
            {
                dynamic paragraph=Find(doc2,"We are very proud");paragraph=paragraph.Paragraphs[1].Range.Duplicate;paragraph.End--;
                paragraph.Style=Com.Item(doc2.Styles,-262);
                Record("Intense Emphasis applied to text excluding paragraph mark",true,project2.Tasks[7],(object)doc2);
            }
            finally{doc2.Close(0);Com.Release((object)doc2);}
            foreach(int number in new[]{4,6})
            {
                var project=Bank.Single(e=>e.Id==$"mos-2019-word-practice-{number:00}");
                string copy=Path.Combine(folder,$"Word-Project-{number:00}.docx");File.Copy(project.TemplatePath,copy,true);
                dynamic otherDoc=app.Documents.Open(copy,false,false,false);
                try
                {
                    foreach(dynamic image in otherDoc.InlineShapes)if(Com.Int(image.Type) is 3 or 4)image.Fill.PictureEffects.Insert(21);
                    foreach(dynamic image in otherDoc.Shapes)if(Com.Int(image.Type) is 11 or 13)image.Fill.PictureEffects.Insert(21);
                    Record($"Original project {number}: picture identification and artistic effect",true,project.Tasks[number==4?3:0],(object)otherDoc);
                }
                finally{otherDoc.Close(0);Com.Release((object)otherDoc);}
            }
        }
        catch(Exception ex){Failed++;Console.WriteLine("ERROR "+ex);Rows.Add(new{error=ex.ToString()});}
        finally{if(doc!=null)doc.Close(0);app.Quit(0);Com.Release((object)doc);Com.Release((object)app);}
        WriteReport("word-tests.json");
        Console.WriteLine($"DONE {Rows.Count} observations; {Failed} failures.");return Failed==0?0:1;
    }
    static ExamTask Task(params object[] checks)=>new(){Checks=checks.Select(c=>{var n=JsonSerializer.SerializeToNode(c).AsObject();n["mosRequirement"]=true;return JsonSerializer.SerializeToElement(n);}).ToList()};
    static void Record(string name,bool? expected,ExamTask task,object doc){var r=Grader.CheckQuestion(0,task,doc);bool passed=r.Passed==expected;Rows.Add(new{name,expected,actual=r.Passed,passed,r.Message});if(!passed)Failed++;Console.WriteLine($"{(passed?"OK":"FAIL")} {name}: {r.Message}");}
    static object Find(dynamic doc,string text){dynamic r=doc.Content.Duplicate;r.Find.Text=text;r.Find.Wrap=0;if(!Com.True(r.Find.Execute()))throw new Exception("Missing source text "+text);return r;}
    static void WriteReport(string name)=>File.WriteAllText(Path.Combine(Root,"artifacts","grading-repair",name),JsonSerializer.Serialize(new{failures=Failed,observations=Rows.Count,results=Rows},new JsonSerializerOptions{WriteIndented=true}));
    static IEnumerable<Control> Controls(Control root){foreach(Control c in root.Controls){yield return c;foreach(var child in Controls(c))yield return child;}}
    static IEnumerable<object> Items(object collection){int count=Com.Int(Com.Get(collection,"Count"));for(int i=1;i<=count;i++)yield return Com.Item(collection,i);}
    static void ApplySet(dynamic doc,string label,string file)
    {
        foreach(string name in new[]{label,file,file+".dotx"})
        {
            try{doc.ApplyQuickStyleSet2(name);Console.WriteLine("APPLIED "+name);return;}
            catch(Exception ex)when(!Com.IsBusy(ex)){Console.WriteLine("STYLE LOOKUP "+name+": "+ex.Message);}
        }
        throw new Exception("Could not apply style set through the Word API.");
    }
    static void Live(bool ui)
    {
        var clsid=Type.GetTypeFromProgID("Word.Application").GUID;GetActiveObject(ref clsid,IntPtr.Zero,out object running);dynamic app=running;
        int inspected=0;
        foreach(dynamic doc in app.Documents)
        {
            string path=Com.Str((object)doc.FullName);if(!path.Contains("MOS Trainer")||!path.Contains(Exam.Id))continue;
            inspected++;
            string before=Com.Str((object)doc.WordOpenXML),text=Com.Str((object)doc.Content.Text);bool saved=Com.True((object)doc.Saved);int shapes=Com.Int((object)doc.Shapes.Count),inline=Com.Int((object)doc.InlineShapes.Count);
            // The user may keep editing this live document between runs. Golden
            // fixtures above verify correct/incorrect answers; here verify that
            // the UI grades the exact current document without changing it.
            var liveResult=Grader.CheckQuestion(0,Exam.Tasks[5],(object)doc);
            bool responded=!string.IsNullOrWhiteSpace(liveResult.Message);
            Rows.Add(new{name="Current live Word answer produces a grading response",passed=responded,actual=liveResult.Passed,liveResult.Message});if(!responded)Failed++;
            string after=Com.Str((object)doc.WordOpenXML);
            File.WriteAllText(Path.Combine(Root,"artifacts","grading-repair","live-before.xml"),before);File.WriteAllText(Path.Combine(Root,"artifacts","grading-repair","live-after.xml"),after);
            bool intact=text==Com.Str((object)doc.Content.Text)&&saved==Com.True((object)doc.Saved)&&shapes==Com.Int((object)doc.Shapes.Count)&&inline==Com.Int((object)doc.InlineShapes.Count);
            Rows.Add(new{name="Read-only grading preserves user's unsaved document",passed=intact});if(!intact)Failed++;
            using var launcher=new OfficeStudyApplicationLauncher();
            launcher.Open(Exam,Path.GetDirectoryName(path),path);
            object attached=launcher.GetDocument(Exam,path);
            bool same=attached!=null&&Com.Str(((dynamic)attached).FullName)==path&&saved==Com.True((object)doc.Saved)&&Com.Str(((dynamic)attached).Content.Text)==text;
            Rows.Add(new{name="Reattaches to exact existing unsaved document",passed=same});if(!same)Failed++;
            using var session=new StudyPracticeSession(Exam,new StudyLaunchOptions{ResumeDocuments=new Dictionary<string,string>{{Exam.Id,path}}});
            var resumed=session.FilesFor(Exam);bool samePath=resumed.Document==path&&resumed.Folder==Path.GetDirectoryName(path);
            Rows.Add(new{name="Resumed project retains existing workspace",passed=samePath});if(!samePath)Failed++;
            if(ui)
            {
                using var study=new StudyProjectForm(new[]{Exam},Exam,true,launchOptions:new StudyLaunchOptions{ResumeDocuments=new Dictionary<string,string>{{Exam.Id,path}}});
                study.Show();Application.DoEvents();
                Controls(study).OfType<Button>().Single(b=>b.AccessibleName=="Câu 6").PerformClick();
                Controls(study).OfType<Button>().Single(b=>b.AccessibleName=="Chấm câu này").PerformClick();Application.DoEvents();
                var feedback=Controls(study).OfType<Label>().Single(c=>c.AccessibleName=="Kết quả kiểm tra câu");
                bool pass=feedback.Visible&&feedback.Text==liveResult.Message;
                Console.WriteLine((pass?"OK ":"FAIL ")+"Live question button: "+feedback.Text);
                Rows.Add(new{name="Question bar matches grading of the exact current Word document",passed=pass,feedback=feedback.Text});if(!pass)Failed++;
                using var bitmap=new Bitmap(study.Width,study.Height);study.DrawToBitmap(bitmap,new Rectangle(Point.Empty,study.Size));bitmap.Save(Path.Combine(Root,"artifacts","grading-repair","live-question-6.png"));
                study.Close();
            }
        }
        Rows.Add(new{name="Existing Word practice document was found",passed=inspected>0});if(inspected==0)Failed++;
        // Never close or quit the user's application.
    }
}
