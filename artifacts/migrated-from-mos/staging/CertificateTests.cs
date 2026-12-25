using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.Grading;
class Program
{
 static int failures, total;
 static Exam exam;
 static void Check(string title, bool ok) { total++; if(!ok) failures++; Console.WriteLine((ok?"OK ":"FAIL ")+title); }
 static void Grade(dynamic d,int q,bool expected,string title) {var result=Grader.CheckQuestion(q-1,exam.Tasks[q-1],(object)d); Check(title,result.Passed==expected);Console.WriteLine(result.Message);}
 static dynamic Find(dynamic d,string text) {dynamic r=d.Content.Duplicate;r.Find.ClearFormatting();r.Find.Text=text;r.Find.Wrap=0;r.Find.Execute();return r;}
 [STAThread] static int Main(string[] args)
 {
  Console.OutputEncoding=System.Text.Encoding.UTF8;
  string root=args[0], output=Path.Combine(root,"artifacts/certificate-tests",Guid.NewGuid().ToString("N"));Directory.CreateDirectory(output);
  exam=ExamLoader.LoadAll(Path.Combine(root,"MosTrainer/Exams"),new List<string>()).Single(e=>e.Id=="mos-2019-word-practice-06");
  ExportFolderSettings.SettingsFile=Path.Combine(output,"settings.txt");
  Check("Default folder Documents MOSTrainer",ExportFolderSettings.Folder==Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),"MOSTrainer"));
  ExportFolderSettings.Folder=Path.Combine(output,"MOSTrainer");
  Check("Folder setting persists",File.ReadAllText(ExportFolderSettings.SettingsFile)==ExportFolderSettings.Folder);
  string copy=Path.Combine(output,"certificate.docx");File.Copy(exam.TemplatePath,copy);
  dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));if(Com.Int(app.Documents.Count)!=0)throw new Exception("Requires owned empty instance");app.DisplayAlerts=0;dynamic doc=null;
  try {
   doc=app.Documents.Open(copy,false,false,false);
   Grade(doc,2,false,"Initial border fails");
   int rgb=Com.Int(app.ActiveDocument.DocumentTheme.ThemeColorScheme.Colors(5).RGB);
   foreach(dynamic section in doc.Sections)foreach(int side in new[]{-1,-2,-3,-4}) {dynamic b=section.Borders[side]; b.LineStyle=1;b.LineWidth=24;b.Color=rgb;}
   Grade(doc,2,true,"Correct 3pt Accent1 border passes");doc.Sections[1].Borders[-1].Color=0;Grade(doc,2,false,"Wrong color fails");
   Grade(doc,7,false,"Original awarded to fails");dynamic r=Find(doc,"awarded to");r.Select();app.Selection.ClearFormatting();
   Console.WriteLine("Cleared italic="+r.Font.Italic+" Style="+r.Paragraphs[1].Style.NameLocal+" Expected="+r.Paragraphs[1].Style.Font.Italic);
   Grade(doc,7,true,"Actual Clear All Formatting passes");r.Font.Color=255;Grade(doc,7,false,"Remaining direct color fails");
   Grade(doc,6,false,"Logo without link fails");dynamic picture=doc.InlineShapes[1];
   // Supplied logo is resolved by its named drawing, independently of image order.
   foreach(dynamic sh in doc.Shapes)if(Com.Str(sh.Name)=="Picture 1")picture=sh;
   doc.Hyperlinks.Add(picture,"https://www.facebook.com/profile.php?id=61582683428787&locale=vi_VN");Grade(doc,6,true,"Exact Facebook link on logo passes");
   Grade(doc,8,false,"Missing export fails");
   doc.SaveAs2(Path.Combine(ExportFolderSettings.Folder,"Cert.dotx"),14);Grade(doc,8,true,"Valid DOTX in configured folder passes");
   ExportFolderSettings.Folder=Path.Combine(output,"Other");Grade(doc,8,false,"Wrong export directory fails");
  }catch(Exception ex){Check(ex.ToString(),false);}finally{if(doc!=null)doc.Close(0);app.Quit(0);}
  File.WriteAllText(Path.Combine(output,"results.txt"),$"{total} checks, {failures} failures");Console.WriteLine($"DONE {total} checks, {failures} failures. {output}");return failures==0?0:1;
 }
}
