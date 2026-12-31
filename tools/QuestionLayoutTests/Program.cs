using System.Text.Json;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.UI;

internal static class Program
{
    static readonly List<object> Results=new();static int Failed;static string Root,Output;
    [STAThread]static int Main(string[] args)
    {
        Console.OutputEncoding=System.Text.Encoding.UTF8;Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);Application.EnableVisualStyles();
        // Pin the fixture language in this process only.
        typeof(MainForm).Assembly.GetType("MosTrainer.UiLanguage").GetProperty("English").SetValue(null, false);
        Root=Path.GetFullPath(args[0]);Output=Path.Combine(Root,"artifacts","question-layout");Directory.CreateDirectory(Output);
        var errors=new List<string>();var exams=ExamLoader.LoadAll(Path.Combine(Root,"MosTrainer","Exams"),errors);Check("Exam bank loads",errors.Count==0);
        foreach(string app in new[]{"word","excel","powerpoint"})foreach(bool training in new[]{true,false})
        {
            var projects=exams.Where(e=>e.OfficeVersionKey=="2019"&&e.App==app&&e.Category==(training?"practice":"mock-1")).OrderBy(e=>e.ProjectNumber).ToList();
            RunStudy(projects,projects[0],training,null,$"MOS-{app}-{training}");
        }
        foreach(string program in new[]{ExamPrograms.Basic,ExamPrograms.Advanced})
        {
            var combined=exams.First(e=>e.ProgramKey==program);var parts=combined.Sections.Select((s,i)=>s.ToStudyExam(combined,i)).ToList();
            RunStudy(parts,parts.First(p=>p.Tasks.Count>0),true,combined,program);
        }
        Failure(exams.First(e=>e.Id=="mos-2019-word-practice-01"));
        Preview(exams.First(e=>e.Id=="mos-2019-word-practice-01"));
        foreach(bool training in new[]{true,false})
        {
            using var session=new LayoutSession();using var bar=new TaskBarForm(exams.First(e=>e.Id=="word-01"),session,training,"Layout");bar.Show();Application.DoEvents();
            Check($"365/{training}: no file menu or project selector",!All(bar).Any(c=>c.AccessibleName=="Tệp bài làm")&&!All(bar).OfType<ComboBox>().Any(c=>c.Visible));
            Footer(bar,$"365/{training}");bar.Dispose();
        }
        File.WriteAllText(Path.Combine(Output,"results.json"),JsonSerializer.Serialize(new{observations=Results.Count,failures=Failed,results=Results},new JsonSerializerOptions{WriteIndented=true}));
        Console.WriteLine($"DONE {Results.Count} observations; {Failed} failures.");return Failed==0?0:1;
    }
    static void Check(string name,bool passed){Results.Add(new{name,passed});if(!passed)Failed++;Console.WriteLine((passed?"OK ":"FAIL ")+name);}
    static IEnumerable<Control> All(Control root){foreach(Control c in root.Controls){yield return c;foreach(var child in All(c))yield return child;}}
    static bool NoQuestions(Control form)=>All(form).OfType<RichTextBox>().All(c=>!c.Visible)&&All(form).OfType<PictureBox>().Where(c=>c.AccessibleName!="Logo Tin Học Cần Thơ").All(c=>!c.Visible)&&All(form).OfType<Button>().Where(c=>c.AccessibleName?.StartsWith("Câu ")==true||c.AccessibleName?.StartsWith("Yêu cầu ")==true).All(c=>!c.Visible);
    static bool SourceVisible(Control form)=>All(form).OfType<RichTextBox>().Any(c=>c.Visible)||All(form).OfType<PictureBox>().Any(c=>c.Visible&&c.Image!=null&&c.AccessibleName!="Logo Tin Học Cần Thơ");
    static Button CheckButton(Control form)=>All(form).OfType<Button>().Single(c=>c.AccessibleName=="Chấm câu này");
    static void Footer(Control form,string name)
    {
        var check=CheckButton(form);var siblings=check.Parent.Controls.Cast<Control>().Where(c=>c.Visible).ToList();
        if (name.StartsWith("MOS-") && name.EndsWith("-False"))
        {
            Check(name+": testing hides question grading", !check.Visible);
            Check(name+": exam summary available",All(form).OfType<Button>().Any(b=>b.Visible&&b.Enabled&&b.AccessibleName=="Tổng hợp bài thi MOS"));
            return;
        }
        var hint=siblings.OfType<Button>().FirstOrDefault(c=>c.Text is "Xem hướng dẫn" or "Ẩn hướng dẫn" || c.Text.StartsWith("Gợi ý"));
        var mark=siblings.OfType<Button>().FirstOrDefault(c=>c.Text.StartsWith("Đánh dấu"));
        var save=siblings.OfType<Button>().FirstOrDefault(c=>c.AccessibleName=="Lưu project");
        Check(name+": grading follows save or marking controls",check.Visible&&check.Enabled==(name.Contains("365/False")?false:true)&&(save!=null?check.Left>=save.Right:mark!=null&&check.Left>mark.Left&&(hint==null||check.Left>hint.Left)));
        Check(name+": grading action fits on screen",check.Parent.ClientRectangle.Contains(check.Bounds)&&Screen.FromControl(form).WorkingArea.Contains(check.RectangleToScreen(check.ClientRectangle)));
    }
    static void RunStudy(IReadOnlyList<Exam> projects,Exam selected,bool training,Exam combined,string label)
    {
        StudyProjectForm form=null;var launcher=new RecordingLauncher();int loadingChecks=0;
        launcher.BeforeOpen=()=>{loadingChecks++;Check(label+": questions hidden until Open completes",form.Visible&&NoQuestions(form)&&!CheckButton(form).Visible&&!CheckButton(form).Enabled);};
        launcher.AfterOpenArrange=()=>Check(label+": questions stay hidden while positioning the newly opened file",NoQuestions(form));
        using(form=new StudyProjectForm(projects,selected,training,combined,new StudyLaunchOptions{LauncherFactory=()=>launcher,WorkspaceRoot=Path.Combine(Output,"workspaces")}))
        {
            Check(label+": not opened in constructor",launcher.Opens==0);
            form.Show();Application.DoEvents();
            Check(label+": opened before questions become visible",launcher.Opens==1&&loadingChecks==1&&SourceVisible(form));
            Check(label+": no file menu, dropdown or project arrows",!All(form).Any(c=>c.AccessibleName=="Tệp bài làm")&&All(form).OfType<ComboBox>().Where(c=>c.AccessibleName is "Project trong bộ đề" or "Phần trong bộ đề CNTT").All(c=>!c.Visible)&&!All(form).Any(c=>c.AccessibleName is "Project trước" or "Project tiếp"));
            Footer(form,label);
            if(combined!=null)
            {
                foreach(var part in projects.Where(p=>p!=selected&&p.Tasks.Count>0))
                {
                    All(form).OfType<Button>().Single(c=>c.AccessibleName==part.Title).PerformClick();Application.DoEvents();
                    Check(label+"/"+part.App+": new file opens before showing its source",launcher.LastApp==part.App&&SourceVisible(form));
                }
            }
            using var bitmap=new Bitmap(form.Width,form.Height);form.DrawToBitmap(bitmap,new Rectangle(Point.Empty,form.Size));bitmap.Save(Path.Combine(Output,label+".png"));form.Close();
        }
    }
    static void Failure(Exam exam)
    {
        StudyProjectForm form=null;var launcher=new RecordingLauncher{FailOnce=true};
        launcher.BeforeOpen=()=>Check("Retry: no stale questions during an open attempt",NoQuestions(form)&&!CheckButton(form).Visible);
        using(form=new StudyProjectForm(new[]{exam},exam,true,launchOptions:new StudyLaunchOptions{LauncherFactory=()=>launcher,WorkspaceRoot=Path.Combine(Output,"failure-workspace")}))
        {
            form.Show();Application.DoEvents();
            var retry=All(form).OfType<Button>().Single(c=>c.AccessibleName=="Thử mở tệp thực hành");
            Check("Failed open never reveals questions or grading",NoQuestions(form)&&!CheckButton(form).Enabled&&retry.Visible);
            retry.PerformClick();Application.DoEvents();
            Check("Successful retry reveals questions once",launcher.Opens==2&&All(form).OfType<RichTextBox>().Single().Visible&&CheckButton(form).Enabled&&!retry.Visible);
            form.Close();
        }
    }
    static void Preview(Exam exam)
    {
        using var form=new StudyProjectForm(new[]{exam},exam,true,previewOnly:true);form.Show();Application.DoEvents();
        Check("Sample preview still reads without opening Office",All(form).OfType<RichTextBox>().Single().Visible&&!CheckButton(form).Visible);
        form.Close();
    }
    sealed class RecordingLauncher:IStudyApplicationLauncher
    {
        public Action BeforeOpen,AfterOpenArrange;public int Opens;public string LastApp;public bool FailOnce;bool JustOpened;
        public void Open(Exam part,string folder,string document){Opens++;LastApp=part.App;BeforeOpen?.Invoke();if(FailOnce){FailOnce=false;throw new IOException("Fixture open error");}JustOpened=true;}
        public void Arrange(Exam part,string document,Rectangle bounds,int dpi,bool activate){if(JustOpened){AfterOpenArrange?.Invoke();JustOpened=false;}}
        public void Dispose(){}
    }
    sealed class LayoutSession:OfficeSession
    {
        public LayoutSession():base(""){}protected override string ProgId=>"";protected override string AppName=>"";
        protected override dynamic OpenDocument(string path)=>null;protected override void CloseDocument(){}protected override void QuitApp(){}public override IntPtr GetWindowHandle()=>IntPtr.Zero;
    }
}
