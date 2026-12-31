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
 static (int Left,int Right) Corners(Button button)
 {
  using var image=new Bitmap(button.Width,button.Height);
  button.DrawToBitmap(image,new Rectangle(Point.Empty,image.Size));
  return (image.GetPixel(2,2).ToArgb(),image.GetPixel(image.Width-3,2).ToArgb());
 }
 static void Image(Form form,string name,int width,int height){form.Size=new Size(width,height);Application.DoEvents();using var b=new Bitmap(form.Width,form.Height);form.DrawToBitmap(b,new Rectangle(Point.Empty,b.Size));b.Save(Path.Combine(output,name+".png"));}
 [STAThread] static int Main(string[] args)
 {
  Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);Application.EnableVisualStyles();
        // Pin the fixture language in this process only.
        typeof(MainForm).Assembly.GetType("MosTrainer.UiLanguage").GetProperty("English").SetValue(null, false);Console.OutputEncoding=System.Text.Encoding.UTF8;
  string root=args[0];output=Path.Combine(root,"artifacts/mos-video-ui",Guid.NewGuid().ToString("N"));Directory.CreateDirectory(output);
  var errors=new List<string>();var bank=ExamLoader.LoadAll(Path.Combine(root,"MosTrainer/Exams"),errors);Check("Bank loads",errors.Count==0);
  var options=new StudyLaunchOptions{WorkspaceRoot=Path.Combine(output,"work"),CheckpointRoot=Path.Combine(output,"saved"),LauncherFactory=()=>new Fake()};
  if(args.Contains("--office")) {
   var exam=bank.Single(e=>e.Id=="mos-2019-word-practice-06");
   byte[] original=File.ReadAllBytes(exam.TemplatePath);
   var native=new OfficeStudyApplicationLauncher();
   var liveOptions=new StudyLaunchOptions{WorkspaceRoot=Path.Combine(output,"native-work"),CheckpointRoot=Path.Combine(output,"native-saved"),LauncherFactory=()=>native};
   using(var dock=new StudyProjectForm(new[]{exam},exam,true,launchOptions:liveOptions,startFresh:true)) {
    dock.Show();Application.DoEvents();Call(dock,"SelectDockQuestion",6);Application.DoEvents();
    string path=native.OpenDocumentPaths.Single();dynamic doc=native.GetDocument(exam,path);
    dynamic range=doc.Content.Duplicate;range.Find.ClearFormatting();range.Find.Text="awarded to";range.Find.Wrap=0;range.Find.Execute();range.Select();doc.Application.Selection.ClearFormatting();
    Call(dock,"CheckCurrent");
    var checks=(Dictionary<string,MosTrainer.Grading.QuestionCheckResult[]>)Field(dock,"_questionChecks");
    Check("Real Word answer grades through new toolbar",checks[exam.Id][6].Passed==true);
    Image(dock,"native-word-dock",1280,230);
    ((Button)Field(dock,"_saveProject")).PerformClick();Application.DoEvents();
    Check("Save closes owned Word documents",native.OpenDocumentPaths.Count==0);
    Check("Saved answer exists for resume",StudyPracticeSession.HasSavedProject(exam,liveOptions));
   }
   Check("Native interface test leaves source unchanged",original.SequenceEqual(File.ReadAllBytes(exam.TemplatePath)));
   File.WriteAllText(Path.Combine(output,"results.json"),JsonSerializer.Serialize(new{failures=failed,checks=rows.Count,results=rows}));Console.WriteLine($"DONE native {rows.Count} checks, {failed} failures. {output}");return failed==0?0:1;
  }
  try {
   using(var main=new MainForm(Path.Combine(root,"MosTrainer/Exams"),initialOfficeVersion:"2019",studyLaunchOptions:options)){
    main.Show();Application.DoEvents();Image(main,"home",1280,720);
    Check("Subject chooser visible",All(main).Any(c=>c.AccessibleName=="Chọn môn thi MOS"&&c.Visible));
    Check("Tin Hoc Can Tho logo visible",All(main).Any(c=>c is PictureBox && c.AccessibleName?.Contains("Tin Học Cần Thơ")==true&&c.Visible));
    Call(main,"Filter","word");Image(main,"catalog",1280,720);Check("Projects remain available",All(main).OfType<Button>().Count(c=>c.GetType().Name=="ExamTile"&&c.Visible)==8);
    main.Close();
   }
   var bilingual=bank.First(e=>e.Id=="mos-2019-word-practice-01");
   using(var setup=new MosSetupDialog(bilingual,true,"Học viên",false)){
    setup.Show();Application.DoEvents();
    var picker=All(setup).OfType<ComboBox>().Single(c=>c.Items.Contains("Tiếng Việt")&&c.Items.Contains("English"));
    var mode=All(setup).OfType<ComboBox>().Single(c=>c.Items.Contains("Đào tạo"));
    foreach(int width in new[]{940,760}){
     Image(setup,$"setup-language-{width}",width,620);
     int labelWidth=picker.Items.Cast<string>().Max(label=>TextRenderer.MeasureText(label,picker.Font).Width);
     Check($"Question language field fits both choices at {width} px",picker.Visible&&picker.Width>=labelWidth+SystemInformation.VerticalScrollBarWidth&&picker.Width==mode.Width);
    }
    picker.SelectedIndex=1;
    Check("English question language can be selected",setup.EnglishQuestions);
    setup.Close();
   }
   var group=MosMockExams.ForCatalog(bank).First(e=>e.IsMosMock&&e.App=="word");
   using(var setup=new MosSetupDialog(group,false,"Học viên",false)){setup.Show();Application.DoEvents();Image(setup,"setup",940,620);Check("Setup defaults to testing",!setup.Training);Check("Mode switch works",All(setup).OfType<ComboBox>().Any(c=>{c.SelectedIndex=0;return setup.Training;}));setup.Close();}
   var projects=bank.Where(e=>e.Id.StartsWith("mos-2019-word-practice-")).OrderBy(e=>e.ProjectNumber).ToList();
   using(var dock=new StudyProjectForm(projects,projects[0],true,launchOptions:options,startFresh:true,englishQuestions:true)){
    dock.Show();for(int i=0;i<6;i++)Application.DoEvents();Call(dock,"SelectDockQuestion",0);Application.DoEvents();Image(dock,"dock",1280,230);
    Check("Practice keeps the language selected before starting",dock.EnglishQuestions&&((RichTextBox)Field(dock,"_text")).Text.StartsWith("Apply the lines",StringComparison.OrdinalIgnoreCase));
    Check("Practice exposes no question language selector",!All(dock).OfType<ComboBox>().Any(c=>c.Items.Contains("Tiếng Việt")&&c.Items.Contains("English")));
    var tabs=(FlowLayoutPanel)Field(dock,"_dockTabs");
    var collapse=(Button)Field(dock,"_dockCollapse");
    foreach(int width in new[]{1280,960,640}){
     Image(dock,$"question-tabs-{width}",width,230);
     var actions=(FlowLayoutPanel)Field(dock,"_mosActions");
     Check($"Action labels clear the scrollbar at {width} px",actions.Controls.Cast<Control>().Where(c=>c.Visible).All(c=>c.Bottom<=actions.ClientSize.Height));
     var clock=(Label)Field(dock,"_mosClock");
     Check($"Exam timer fits at {width} px",clock.Visible&&clock.Width>=TextRenderer.MeasureText(clock.Text,clock.Font).Width);
     var header=collapse.Parent;
     Check($"Collapse stays visible at {width} px",collapse.Visible&&collapse.Enabled&&collapse.Text=="Thu gọn"&&header.ClientRectangle.Contains(collapse.Bounds)&&dock.ClientRectangle.Contains(header.Bounds.Left+collapse.Right-1,0));
     Check($"All question tabs fit vertically at {width} px",tabs.Controls.Count==9&&tabs.Controls.Cast<Control>().All(tab=>tab.Bottom<=tabs.ClientRectangle.Bottom));
    }
    var next=(Button)Field(dock,"_mosNext");next.PerformClick();Check("Next task changes question",((ListBox)Field(dock,"_questions")).SelectedIndex==1);
    Call(dock,"PlaceOfficeDock",false);
    int fullHeight=dock.Height;
    collapse.PerformClick();Application.DoEvents();
    Check("Collapse hides questions and gives space back to Office",!tabs.Visible&&dock.Height<fullHeight&&collapse.Visible&&collapse.Text=="Hiện đề");
    Image(dock,"dock-collapsed",960,dock.Height);
    collapse.PerformClick();Application.DoEvents();
    Check("Show exam restores current question",tabs.Visible&&dock.Height==fullHeight&&collapse.Text=="Thu gọn"&&((ListBox)Field(dock,"_questions")).SelectedIndex==1&&dock.EnglishQuestions);
    var question=tabs.Controls.OfType<Button>().Single(b=>b.AccessibleName=="Câu 2");
    var originalCorners=Corners(question);
    string palette=File.ReadAllText(Path.Combine(root,"Webadmin","public","theme.css"));
    int Marker(string key) => ColorTranslator.FromHtml(System.Text.RegularExpressions.Regex.Match(palette, "--"+key+@":\s*(#[a-fA-F0-9]{6})").Groups[1].Value).ToArgb();
    int green=Marker("completed-corner"),yellow=Marker("review-corner");
    var review=(Button)Field(dock,"_mosReviewButton");review.PerformClick();Check("Review marker set",((Dictionary<string,bool[]>)Field(dock,"_mosReview"))[projects[0].Id][1]);
    Check("Review paints the yellow right corner",Corners(question)==(originalCorners.Left,yellow)&&question.Text=="Câu 2");
    var mark=(Button)Field(dock,"_mark");mark.PerformClick();
    Check("Completion and review show both corners",Corners(question)==(green,yellow)&&question.Text=="Câu 2");
    Image(dock,"question-corner-markers",1280,230);
    review.PerformClick();
    Check("Removing review leaves the green completion corner",Corners(question)==(green,originalCorners.Right));
    mark.PerformClick();
    Check("Clearing both marks restores plain corners",Corners(question)==originalCorners);
    review.PerformClick();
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
   string originalExportSettings=ExportFolderSettings.SettingsFile;
   try {
    ExportFolderSettings.SettingsFile=Path.Combine(output,"export-folder.txt");
    ExportFolderSettings.Folder=Path.Combine(output,"exports");
    foreach(var project in new[]{(Number:6,Filename:"Cert.dotx"),(Number:7,Filename:"Notes.dotx")}){
     var source=projects.Single(exam=>exam.ProjectNumber==project.Number);
     using var form=new StudyProjectForm(new[]{source},source,true,launchOptions:options,startFresh:true,englishQuestions:true);
     form.Show();Application.DoEvents();
     Call(form,"SelectDockQuestion",6);Application.DoEvents();
     var folderButton=(Button)Field(form,"_exportFolder");
     Check($"Project {project.Number} hides the save folder on question 7",!folderButton.Visible);
     Call(form,"SelectDockQuestion",7);Application.DoEvents();
     var prompt=(RichTextBox)Field(form,"_text");
     Check($"Project {project.Number} shows the configured save folder for {project.Filename}",folderButton.Visible&&prompt.Text.Contains(project.Filename)&&prompt.Text.Contains(ExportFolderSettings.Folder));
     if(project.Number==7) Image(form,"project-7-notes-save-folder",1280,230);
     form.Close();
    }
   } finally { ExportFolderSettings.SettingsFile=originalExportSettings; }
   using(var testing=new StudyProjectForm(group.MosProjects,group.MosProjects[0],false,launchOptions:options,startFresh:true,mockExam:group)){
    testing.Show();Application.DoEvents();Call(testing,"SelectDockQuestion",0);Application.DoEvents();Check("Testing hides hint",!((Button)Field(testing,"_hint")).Visible);Check("Testing counts down",((Label)Field(testing,"_mosClock")).Text.StartsWith("00:49")||((Label)Field(testing,"_mosClock")).Text=="00:50:00");testing.Close();
   }
  }catch(Exception ex){Check(ex.ToString(),false);}
  File.WriteAllText(Path.Combine(output,"results.json"),JsonSerializer.Serialize(new{failures=failed,checks=rows.Count,results=rows},new JsonSerializerOptions{WriteIndented=true}));Console.WriteLine($"DONE {rows.Count} checks, {failed} failures. {output}");return failed==0?0:1;
 }
 sealed class Fake:IStudyApplicationLauncher {public void Open(Exam e,string f,string d){}public void Dispose(){} }
}
