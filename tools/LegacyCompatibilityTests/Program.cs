using System.Text.Json;
using MosTrainer.Compatibility;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.UI;

internal static class Program
{
    static string Root, Output;
    static List<Exam> Bank;
    static readonly List<object> Rows = new List<object>();
    static int Failures;
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
#if !NETFRAMEWORK
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
#endif
        Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
        Root=Path.GetFullPath(args[0]);Output=Path.Combine(Root,"artifacts","legacy-tests",Guid.NewGuid().ToString("N"));Directory.CreateDirectory(Output);
        var errors=new List<string>();Bank=ExamLoader.LoadAll(Path.Combine(Root,"MosTrainer","Exams"),errors);
#if NETFRAMEWORK
        Check("Tests execute on .NET Framework CLR 4",Environment.Version.Major==4);
#else
        Check("Tests execute on modern .NET",Environment.Version.Major>=8);
#endif
        Check("All exam files load on the selected runtime",errors.Count==0&&Bank.Count(e=>e.OfficeVersionKey=="2019")==66&&Bank.Where(e=>e.OfficeVersionKey=="2019").Sum(e=>e.QuestionCount)==402);
        try { if(args.Contains("--office")) Native(args.Contains("--word-only")); else { Compatibility(); Catalog(); Submission(); } }
        catch(Exception ex){Check("Run completes: "+ex,false);}
        File.WriteAllText(Path.Combine(Output,"results.json"),JsonSerializer.Serialize(new{runtime=Environment.Version.ToString(),os=Environment.OSVersion.VersionString,bits=IntPtr.Size*8,checks=Rows.Count,failures=Failures,results=Rows},new JsonSerializerOptions{WriteIndented=true}));
        Console.WriteLine("DONE "+Rows.Count+" checks; "+Failures+" failures. "+Output);return Failures==0?0:1;
    }
    static void Check(string name,bool pass){Rows.Add(new{name,pass});if(!pass)Failures++;Console.WriteLine((pass?"OK ":"FAIL ")+name);}
    static IEnumerable<Control> All(Control root){foreach(Control c in root.Controls){yield return c;foreach(var child in All(c))yield return child;}}
    static Button Button(Control form,string name)=>All(form).OfType<Button>().Single(b=>b.AccessibleName==name||b.Text==name);
    static StudyLaunchOptions Options(string name,Func<IStudyApplicationLauncher> factory)=>new StudyLaunchOptions{LauncherFactory=factory,WorkspaceRoot=Path.Combine(Output,name,"work"),CheckpointRoot=Path.Combine(Output,name,"saved"),HistoryPath=Path.Combine(Output,name,"history.csv"),SubmissionReaderFactory=()=>new Reader()};
    static void Compatibility()
    {
        string directory=Path.Combine(Output,"Thư mục # %");Directory.CreateDirectory(directory);
        Check("Relative path preserves Unicode, spaces, # and literal percent",RuntimeCompat.RelativePath(directory,Path.Combine(directory,"ảnh %20.png"))=="ảnh %20.png");
        Check("Relative path handles parent and equal directories",RuntimeCompat.RelativePath(directory,directory)=="."&&RuntimeCompat.RelativePath(directory,Path.Combine(Output,"other.txt"))=="..\\other.txt");
        string target=Path.Combine(directory,"atomic.json"),source=target+".tmp";File.WriteAllText(target,"old");File.WriteAllText(source,"new");RuntimeCompat.MoveOverwrite(source,target);
        Check("Atomic overwrite retains the new contents",File.ReadAllText(target)=="new"&&!File.Exists(source));
        int[] numbers={1,2};RuntimeCompat.Clear(numbers);Check("Reset clears arrays",numbers.All(n=>n==0));
        using(var shortRead=new MemoryStream(new byte[]{1,2,3,4,5})){byte[] bytes=new byte[5];ReadAll(shortRead,bytes);Check("ReadExactly reads export file signatures",bytes[4]==5);}
        Check("Windows 8 cue text property is available",new CueTextBox{PlaceholderText="Họ và tên"}.PlaceholderText=="Họ và tên");
    }
    static void ReadAll(Stream stream,byte[] bytes){int at=0;while(at<bytes.Length){int read=stream.Read(bytes,at,bytes.Length-at);if(read==0)throw new EndOfStreamException();at+=read;}}
    static void Catalog()
    {
        var fake=new Fake();var options=Options("ui",()=>fake);
        using(var main=new MainForm(Path.Combine(Root,"MosTrainer","Exams"),initialOfficeVersion:"2019",studyLaunchOptions:options))
        {
            main.Show();Application.DoEvents();
            Check("Catalog renders all 24 practice projects",All(main).Count(c=>c.GetType().Name=="ExamTile")==24);
            All(main).OfType<Button>().Single(b=>(string)b.Tag=="mock-1").PerformClick();
            Check("Catalog groups the mock test into three subject cards",All(main).Count(c=>c.GetType().Name=="ExamTile")==3);
            All(main).OfType<Button>().Single(b=>(string)b.Tag=="word").PerformClick();
            Check("Word mock card has 7 projects and 35 questions",All(main).Count(c=>c.GetType().Name=="ExamTile")==1&&All(main).Any(c=>(c.AccessibleName??"").Contains("7 project, 35 câu")));
            using(var image=new Bitmap(main.Width,main.Height)){main.DrawToBitmap(image,new Rectangle(Point.Empty,main.Size));image.Save(Path.Combine(Output,"catalog.png"));}main.Close();
        }
        foreach(string app in new[]{"word","excel","powerpoint"})
        {
            var group=MosMockExams.ForCatalog(Bank.Where(e=>e.ProgramKey=="mos"&&e.OfficeVersionKey=="2019"&&e.App==app&&e.Category=="mock-1")).Single();
            using(var form=new StudyProjectForm(group.MosProjects,group.MosProjects[0],false,launchOptions:Options(app,()=>new Fake()),mockExam:group,startFresh:true))
            {
                form.Show();Application.DoEvents();var picker=All(form).OfType<ComboBox>().Single();Button(form,"Câu 3").PerformClick();picker.SelectedIndex=6;Application.DoEvents();picker.SelectedIndex=0;Application.DoEvents();
                Check(app+": project selector, remembered question and Complete work",picker.Visible&&picker.Items.Count==7&&All(form).OfType<RichTextBox>().Single().Text==group.MosProjects[0].Tasks[2].Prompt&&Button(form,"Hoàn thành").Visible);
                foreach(int width in new[]{960,1180,1600}){form.Width=width;Application.DoEvents();var grade=Button(form,"Chấm câu này");Check(app+": header fits at "+width,picker.Parent.ClientRectangle.Contains(picker.Bounds)&&grade.Parent.ClientRectangle.Contains(grade.Bounds));}
                if(app=="word"){using(var image=new Bitmap(form.Width,form.Height)){form.DrawToBitmap(image,new Rectangle(Point.Empty,form.Size));image.Save(Path.Combine(Output,"mock-dock.png"));}}form.Close();
            }
        }
    }
    static ExamTask Question()=>new ExamTask{Title="Đáp án",Text="Đặt Answer = correct",Checks=new List<JsonElement>{JsonSerializer.SerializeToElement(new{type="office.properties",target=new{kind="root"},assert=new[]{new{path="Answer",equals="correct"}}})}};
    static void Submission()
    {
        var exam=new Exam{Id="framework-practice",OfficeVersion="2019",App="word",StudyOnly=true,Category="practice",Tasks=Enumerable.Range(0,8).Select(_=>Question()).ToList()};var fake=new Fake();var options=Options("submission",()=>fake);
        StudySubmission submission;
        using(var session=new StudyPracticeSession(exam,options,startFresh:true)){session.Open(exam);fake.Answers[fake.Last]="correct";submission=session.Submit(exam,TimeSpan.Zero);}
        Check("Submission closes all managed documents before grading",fake.Closed);
        var results=submission.Grade();var score=ExamScoring.Evaluate(exam,results);
        Check("Framework grading produces 100/100 with the 70-point threshold",score.Score==100&&score.Threshold==70&&score.Passed==true);
        ResultStore.Save(exam,"Kiểm thử",true,results,TimeSpan.Zero,options.HistoryPath);
        Check("History preserves Vietnamese and the 100-point scale",File.ReadAllText(options.HistoryPath).Contains("Kiểm thử")&&File.ReadAllText(options.HistoryPath).Contains("100 / 100"));
        using(var result=new ResultForm(exam,"Kiểm thử",results,TimeSpan.Zero)){result.Show();Application.DoEvents();Check("Result view renders the completed exam",All(result).Any(c=>c.Text=="100 / 100")&&All(result).OfType<ListView>().Single().Items.Count==8);result.Close();}
        fake=new Fake();using(var resumed=new StudyPracticeSession(exam,options)){resumed.Open(exam);Check("Saved answer reopens under CLR 4",File.ReadAllText(resumed.FilesFor(exam).Document)=="correct");resumed.ResetProject(exam);Check("Reset creates a fresh file",fake.Answers[fake.Last]=="wrong");resumed.SaveProject();}
        using(var again=new StudyPracticeSession(exam,options))Check("A second save atomically replaces the checkpoint index",File.ReadAllText(again.FilesFor(exam).Document)=="wrong");
    }
    static void Native(bool wordOnly=false)
    {
        foreach(string app in new[]{"word","excel","powerpoint"})
        {
            if(wordOnly&&app!="word")continue;
            string id=app=="word"?"mos-2019-word-practice-01":app=="excel"?"mos-2019-excel-practice-01":"mos-2019-powerpoint-practice-03";
            var exam=Bank.Single(e=>e.Id==id);using(var launcher=new OfficeStudyApplicationLauncher())
            {
                var options=Options("native-"+app,()=>launcher);using(var session=new StudyPracticeSession(exam,options,startFresh:true))
                {
                    session.Open(exam);var files=session.FilesFor(exam);dynamic doc=launcher.GetDocument(exam,files.Document);
                    if(app=="word")doc.Shapes["Picture 7"].WrapFormat.Type=0;
                    var live=exam.Tasks.Select((task,index)=>session.CheckQuestion(exam,index)).ToList();
                    var submission=session.Submit(exam,TimeSpan.Zero);Check(app+": Framework saves and closes live Office",launcher.OpenedDocuments.Count==0);
                    var nativeSubmission=new StudySubmission(submission.Exam,submission.Folder,submission.Elapsed,submission.Projects,()=>new OfficeSubmissionReader());
                    var results=nativeSubmission.Grade();
                    if(app=="word")
                    {
                        using(var probe=new OfficeSubmissionReader())
                        {
                            dynamic read=probe.Open(exam,submission.Projects[0].Path);
                            Check("Word submission reader keeps its application hidden",!Com.True((object)read.Application.Visible));
                        }
                    }
                    File.WriteAllText(Path.Combine(Output,app+"-grading.json"),JsonSerializer.Serialize(new{live=live.Select((r,i)=>new{question=i+1,r.Passed,r.Message}),submitted=results.Select(r=>new{question=r.Index+1,r.Passed,r.RequiresReview,r.Messages})},new JsonSerializerOptions{WriteIndented=true}));
                    foreach(var result in results.Where(r=>r.RequiresReview))Console.WriteLine("REVIEW "+app+" Q"+(result.Index+1)+": "+string.Join("; ",result.Messages));
                    Check(app+": all 8 questions grade without missing Framework APIs",results.Count==8&&!results.Any(r=>r.Messages.Any(m=>m.Contains("Không kiểm tra được bằng Office")||m.Contains("Chưa mở được bản bài nộp"))));
                    if(app=="word")Check("Word: saved Square on the right picture still passes",results[7].Passed&&live[7].Passed==true);
                    Check(app+": submitted score uses the 100-point practice scale",ExamScoring.Evaluate(exam,results).Maximum==100);
                }
            }
        }
    }
    sealed class Fake:IStudyApplicationLauncher
    {
        public Dictionary<string,string> Answers=new Dictionary<string,string>();public string Last;public bool Closed;
        public IReadOnlyList<string> OpenDocumentPaths=>Answers.Keys.ToList();public string DocumentFileName(string path)=>Path.GetFileName(path);
        public void Open(Exam exam,string folder,string document){Last=document;if(!Answers.ContainsKey(document)){if(!File.Exists(document))File.WriteAllText(document,"wrong");Answers[document]=File.ReadAllText(document);}}
        public void Arrange(Exam part,string document,Rectangle bounds,int dpi,bool activate){}public object GetDocument(Exam exam,string path)=>null;
        public void SaveDocuments(IReadOnlyDictionary<string,string> paths){foreach(var pair in paths)if(Answers.TryGetValue(pair.Key,out string text))File.WriteAllText(pair.Value,text);}
        public void CloseDocuments(){Closed=true;Answers.Clear();}public void Dispose(){}
    }
    public class AnswerDocument{public string Answer{get;set;}}
    sealed class Reader:ISubmissionDocumentReader
    {public object Open(Exam exam,string path)=>new AnswerDocument{Answer=File.ReadAllText(path)};public void PrepareQuestion(Exam exam,ExamTask task,object doc){}public void Dispose(){} }
}
