using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.Grading;
class Program
{
 static int failures, total;
 static Exam exam;
 static void Check(string title, bool ok) { total++; if(!ok) failures++; Console.WriteLine((ok?"OK ":"FAIL ")+title); }
 static void Grade(dynamic d,int q,bool expected,string title) {var result=Grader.CheckQuestion(q-1,exam.Tasks[q-1],(object)d); Check(title,result.Passed==expected);Console.WriteLine(result.Message);}
 static dynamic Find(dynamic d,string text) {dynamic r=d.Content.Duplicate;r.Find.ClearFormatting();r.Find.Text=text;r.Find.Wrap=0;r.Find.Forward=true;r.Find.MatchWildcards=false;r.Find.Format=false;if(!Com.True(r.Find.Execute()))throw new Exception("Missing text "+text);return r;}
 [STAThread] static int Main(string[] args)
 {
  Console.OutputEncoding=System.Text.Encoding.UTF8;
  string root=args[0], output=Path.Combine(root,"artifacts/certificate-tests",Guid.NewGuid().ToString("N"));Directory.CreateDirectory(output);
  exam=ExamLoader.LoadAll(Path.Combine(root,"MosTrainer/Exams"),new List<string>()).Single(e=>e.Id=="mos-2019-word-practice-06");
  ExportFolderSettings.SettingsFile=Path.Combine(output,"settings.txt");
  Check("Default folder Documents MOSTrainer",ExportFolderSettings.Folder==Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),"MOSTrainer"));
  ExportFolderSettings.Folder=Path.Combine(output,"MOSTrainer");
  Check("Folder setting persists",File.ReadAllText(ExportFolderSettings.SettingsFile)==ExportFolderSettings.Folder);
  if(args.Contains("--layout")) {
   using var form=new MosTrainer.UI.StudyProjectForm(new[]{exam},exam,true,previewOnly:true);
   form.Show();Application.DoEvents();
   var flags=System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic;
   var questions=(ListBox)typeof(MosTrainer.UI.StudyProjectForm).GetField("_questions",flags).GetValue(form);
   questions.SelectedIndex=7;Application.DoEvents();
   var text=(RichTextBox)typeof(MosTrainer.UI.StudyProjectForm).GetField("_text",flags).GetValue(form);
   var button=(Button)typeof(MosTrainer.UI.StudyProjectForm).GetField("_exportFolder",flags).GetValue(form);
   Check("Question 8 displays configured folder",text.Text.Contains(ExportFolderSettings.Folder));
   Check("Folder chooser exists with Vietnamese label",button.Text=="Thư mục lưu…" && button.Parent!=null);
   Check("Question 6 includes the exact Facebook URL",exam.Tasks[5].Prompt.Contains("https://www.facebook.com/profile.php?id=61582683428787&locale=vi_VN"));
   form.Close();Console.WriteLine($"DONE {total} checks, {failures} failures");return failures==0?0:1;
  }
  string copy=Path.Combine(output,"certificate.docx");File.Copy(exam.TemplatePath,copy);
  dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));if(Com.Int(app.Documents.Count)!=0)throw new Exception("Requires owned empty instance");app.DisplayAlerts=0;dynamic doc=null;
  try {
   doc=app.Documents.Open(copy,false,false,false);
   Grade(doc,2,false,"Initial border fails");
   int rgb=Com.Int(app.ActiveDocument.DocumentTheme.ThemeColorScheme.Colors(5).RGB);
   foreach(dynamic section in doc.Sections)foreach(int side in new[]{-1,-2,-3,-4}) {dynamic b=section.Borders[side]; b.LineStyle=1;b.LineWidth=24;b.Color=rgb;}
   Grade(doc,2,true,"Correct 3pt Accent1 border passes");doc.Sections[1].Borders[-1].LineWidth=8;Grade(doc,2,false,"Wrong border width fails");doc.Sections[1].Borders[-1].LineWidth=24;doc.Sections[1].Borders[-1].Color=0;Grade(doc,2,false,"Wrong color fails");
   Grade(doc,7,false,"Original awarded to fails");dynamic r=Find(doc,"awarded to");r.Select();app.Selection.ClearFormatting();
   Console.WriteLine("Cleared italic="+r.Font.Italic+" Style="+r.Paragraphs[1].Style.NameLocal+" Expected="+r.Paragraphs[1].Style.Font.Italic);
   Grade(doc,7,true,"Actual Clear All Formatting passes");r=Find(doc,"awarded to");r.Font.Color=65280;Grade(doc,7,false,"Remaining direct color fails");
   Grade(doc,6,false,"Logo without link fails");dynamic picture=null;
   // Supplied logo is resolved by its named drawing, independently of image order.
   foreach(dynamic sh in doc.Shapes)if(Com.Str(sh.Name)=="Picture 1")picture=sh;
   dynamic wrong=doc.Hyperlinks.Add(picture,"https://www.facebook.com/wrong");Grade(doc,6,false,"Wrong Facebook address fails");wrong.Delete();doc.Hyperlinks.Add(picture,"https://www.facebook.com/profile.php?id=61582683428787&locale=vi_VN");Grade(doc,6,true,"Exact Facebook link on logo passes");
   Grade(doc,8,false,"Missing export fails");File.Copy(copy,Path.Combine(ExportFolderSettings.Folder,"Cert.dotx"));Grade(doc,8,false,"Renamed DOCX is not DOTX");File.Delete(Path.Combine(ExportFolderSettings.Folder,"Cert.dotx"));
   doc.SaveAs2(Path.Combine(ExportFolderSettings.Folder,"Cert.dotx"),14);Grade(doc,8,true,"Valid DOTX in configured folder passes");
   ExportFolderSettings.Folder=Path.Combine(output,"Other");Grade(doc,8,false,"Wrong export directory fails");
  }catch(Exception ex){Check(ex.ToString(),false);}finally{if(doc!=null)doc.Close(0);app.Quit(0);}
  File.WriteAllText(Path.Combine(output,"results.txt"),$"{total} checks, {failures} failures");Console.WriteLine($"DONE {total} checks, {failures} failures. {output}");return failures==0?0:1;
 }
}
