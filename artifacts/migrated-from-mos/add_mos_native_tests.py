from pathlib import Path
p=Path('D:/UNITY/APPMOSTrainer/tools/MosVideoUiTests/Program.cs');s=p.read_text('utf-8')
start=s.index('  try {\n')
s=s[:start]+s[start:].replace('  try {\n', '''  if(args.Contains("--office")) {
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
''',1)
p.write_text(s,'utf-8')
