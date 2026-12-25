using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.UI;
using System.Reflection;
using System.Text.Json;
class Program
{
 static int failed; static readonly List<object> rows = new(); static string output;
 static void Check(string name,bool pass) {rows.Add(new{name,pass});if(!pass)failed++;Console.WriteLine((pass?"OK ":"FAIL ")+name);}
 static object Field(object o,string name)=>o.GetType().GetField(name,BindingFlags.Instance|BindingFlags.NonPublic).GetValue(o);
 static void Call(object o,string name,params object[] args)=>o.GetType().GetMethod(name,BindingFlags.Instance|BindingFlags.NonPublic).Invoke(o,args);
 static IEnumerable<Control> All(Control p) {foreach(Control c in p.Controls){yield return c;foreach(var child in All(c))yield return child;}}
 static void Image(Form form,string name,int width,int height){form.Size=new Size(width,height);Application.DoEvents();using var b=new Bitmap(form.Width,form.Height);form.DrawToBitmap(b,new Rectangle(Point.Empty,b.Size));b.Save(Path.Combine(output,name+".png"));}
 [STAThread] static int Main(string[] args)
 {
  Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);Application.EnableVisualStyles();Console.OutputEncoding=System.Text.Encoding.UTF8;
  string root=args[0];output=Path.Combine(root,"artifacts/mos-video-ui",Guid.NewGuid().ToString("N"));Directory.CreateDirectory(output);
  var errors=new List<string>();var bank=ExamLoader.LoadAll(Path.Combine(root,"MosTrainer/Exams"),errors);Check("Bank loads",errors.Count==0);
  var options=new StudyLaunchOptions{WorkspaceRoot=Path.Combine(output,"work"),CheckpointRoot=Path.Combine(output,"saved"),LauncherFactory=()=>new Fake()};
  try {
   using(var main=new MainForm(Path.Combine(root,"MosTrainer/Exams"),initialOfficeVersion:"2019",studyLaunchOptions:options)){
    main.Show();Application.DoEvents();Image(main,"home",1280,720);
    Check("Subject chooser visible",All(main).Any(c=>c.AccessibleName=="Chọn môn thi MOS"&&c.Visible));
    Check("Tin Hoc Can Tho logo visible",All(main).Any(c=>c is PictureBox && c.AccessibleName?.Contains("Tin Học Cần Thơ")==true&&c.Visible));
    Call(main,"Filter","word");Image(main,"catalog",1280,720);Check("Projects remain available",All(main).OfType<Button>().Count(c=>c.GetType().Name=="ExamTile"&&c.Visible)==8);
    main.Close();
   }
   var group=MosMockExams.ForCatalog(bank).First(e=>e.IsMosMock&&e.App=="word");
   using(var setup=new MosSetupDialog(group,false,"Học viên",false)){setup.Show();Application.DoEvents();Image(setup,"setup",940,620);Check("Setup defaults to testing",!setup.Training);Check("Mode switch works",All(setup).OfType<ComboBox>().Any(c=>{c.SelectedIndex=0;return setup.Training;}));setup.Close();}
   var projects=bank.Where(e=>e.Id.StartsWith("mos-2019-word-practice-")).OrderBy(e=>e.ProjectNumber).ToList();
   using(var dock=new StudyProjectForm(projects,projects[0],true,launchOptions:options,startFresh:true)){
    dock.Show();for(int i=0;i<6;i++)Application.DoEvents();Call(dock,"SelectDockQuestion",0);Application.DoEvents();Image(dock,"dock",1280,230);
    var next=(Button)Field(dock,"_mosNext");next.PerformClick();Check("Next task changes question",((ListBox)Field(dock,"_questions")).SelectedIndex==1);
    var review=(Button)Field(dock,"_mosReviewButton");review.PerformClick();Check("Review marker set",((Dictionary<string,bool[]>)Field(dock,"_mosReview"))[projects[0].Id][1]);
    Call(dock,"SelectDockQuestion",0);Call(dock,"SelectDockQuestion",1);Check("Review marker survives navigation",review.Text.Contains("Bỏ"));
    var selector=(ComboBox)Field(dock,"_project");selector.SelectedIndex=1;Application.DoEvents();selector.SelectedIndex=0;Application.DoEvents();Check("Review marker survives project switch",((Dictionary<string,bool[]>)Field(dock,"_mosReview"))[projects[0].Id][1]);
    Check("Clock visible",((Label)Field(dock,"_mosClock")).Text.Length==8);
    Check("Prompt stays scrollable",((RichTextBox)Field(dock,"_text")).ScrollBars==RichTextBoxScrollBars.Vertical);
    Call(dock,"SelectDockQuestion",1);Image(dock,"dock-review",1280,230);
    Image(dock,"dock-narrow",960,230);
    var viewed=(Dictionary<string,bool[]>)Field(dock,"_mosViewed");var reviewed=(Dictionary<string,bool[]>)Field(dock,"_mosReview");var complete=(Dictionary<string,bool[]>)Field(dock,"_completed");
    using(var summary=new MosSummaryDialog(projects,viewed,reviewed,complete)){
     summary.Show();Application.DoEvents();Image(summary,"summary",640,640);var tree=All(summary).OfType<TreeView>().Single();Check("Summary includes all projects",tree.Nodes.Count==8);tree.SelectedNode=tree.Nodes[1].Nodes[0];All(summary).OfType<Button>().Single(b=>b.Text=="Đi đến câu").PerformClick();Check("Summary chooses exact project/task",summary.SelectedProject==projects[1]&&summary.SelectedQuestion==0);
    }
    dock.Close();
   }
   using(var testing=new StudyProjectForm(group.MosProjects,group.MosProjects[0],false,launchOptions:options,startFresh:true,mockExam:group)){
    testing.Show();Application.DoEvents();Call(testing,"SelectDockQuestion",0);Application.DoEvents();Check("Testing hides hint",!((Button)Field(testing,"_hint")).Visible);Check("Testing counts down",((Label)Field(testing,"_mosClock")).Text.StartsWith("00:49")||((Label)Field(testing,"_mosClock")).Text=="00:50:00");testing.Close();
   }
  }catch(Exception ex){Check(ex.ToString(),false);}
  File.WriteAllText(Path.Combine(output,"results.json"),JsonSerializer.Serialize(new{failures=failed,checks=rows.Count,results=rows},new JsonSerializerOptions{WriteIndented=true}));Console.WriteLine($"DONE {rows.Count} checks, {failed} failures. {output}");return failed==0?0:1;
 }
 sealed class Fake:IStudyApplicationLauncher {public void Open(Exam e,string f,string d){}public void Dispose(){} }
}
