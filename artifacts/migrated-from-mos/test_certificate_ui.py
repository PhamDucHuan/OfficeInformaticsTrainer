from pathlib import Path
r=Path('D:/UNITY/APPMOSTrainer');p=r/'tools/CertificateTests/Program.cs';s=p.read_text('utf-8');s=s.replace('  string copy=Path.Combine(output,"certificate.docx");', '''  if(args.Contains("--layout")) {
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
  string copy=Path.Combine(output,"certificate.docx");''');p.write_text(s,'utf-8')
