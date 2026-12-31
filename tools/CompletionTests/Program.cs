using System.Security.Cryptography;
using System.Text.Json;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.UI;

public static class Program
{
    static string Root, Output;
    static readonly List<object> Rows = new();
    static int Failures;
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2); Application.EnableVisualStyles();
        // Pin the fixture language in this process only.
        typeof(MainForm).Assembly.GetType("MosTrainer.UiLanguage").GetProperty("English").SetValue(null, false);
        Root = Path.GetFullPath(args[0]); Output = Path.Combine(Root, "artifacts", "completion", Guid.NewGuid().ToString("N")); Directory.CreateDirectory(Output);
        try { if (args.Contains("--view-only")) NativeView(); else if (args.Contains("--office")) Native(); else { Scoring(); Submission(); Mos2016IntermediateSteps(); Mos2016WorkspaceTests(); Ui(); Mos2016Ui(); } }
        catch (Exception ex) { Check("Run completes: " + ex, false); }
        File.WriteAllText(Path.Combine(Output, "results.json"), JsonSerializer.Serialize(new { checks = Rows.Count, failures = Failures, results = Rows }, new JsonSerializerOptions { WriteIndented = true }));
        Console.WriteLine($"DONE {Rows.Count} checks, {Failures} failures. {Output}"); return Failures == 0 ? 0 : 1;
    }
    static void Check(string name, bool pass) { Rows.Add(new { name, pass }); if (!pass) Failures++; Console.WriteLine((pass ? "OK " : "FAIL ") + name); }
    static ExamTask Question(object check) => new() { Title = "Yêu cầu kiểm thử", Text = "Đặt đáp án theo yêu cầu kiểm thử.", Hint = "Hướng dẫn kiểm thử.", Checks = new() { JsonSerializer.SerializeToElement(check) } };
    static Exam Fixture(string app, string category, int project, int count = 8, bool native = false, string template = "") => new()
    {
        Id = $"fixture-{app}-{category}-{project}", Program = "mos", OfficeVersion = "2019", App = app, Category = category, ProjectNumber = project, StudyOnly = true, Title = "Project " + project,
        Template = template, Tasks = Enumerable.Range(1, count).Select(i => native
            ? Question(app == "word" ? new { type = "word.text_exists", text = "COMPLETE" + i } : app == "excel" ? (object)new { type = "excel.cell_value", sheet = 1, cell = ((char)('A' + i - 1)).ToString() + "1", value = "COMPLETE" + i } : new { type = "ppt.text_on_slide", slide = 1, text = "COMPLETE" + i })
            : Question(new { type = "office.properties", target = new { kind = "root" }, assert = new[] { new { path = "Answer", equals = "correct" } } })).ToList()
    };
    static List<TaskResult> Results(int correct, int failed, int pending) => Enumerable.Range(0, correct + failed + pending).Select(i => new TaskResult { Index = i, Task = Question(new { type = "manual.review", reason = "Fixture" }), Passed = i < correct, RequiresReview = i >= correct + failed, HasAutomaticFailure = i >= correct && i < correct + failed }).ToList();
    static void Scoring()
    {
        var practice = Fixture("word", "practice", 1); var mock = Fixture("word", "mock-1", 1);
        foreach (var test in new[] { (7, 3, 0, 70, (bool?)true), (6, 4, 0, 60, (bool?)false), (5, 2, 1, 63, (bool?)null), (6, 1, 1, 75, (bool?)true), (4, 3, 1, 50, (bool?)false) })
        {
            var s = ExamScoring.Evaluate(practice, Results(test.Item1, test.Item2, test.Item3));
            Check($"Practice {test.Item1}/{test.Item1+test.Item2+test.Item3} pending={test.Item3}: score and 70% decision", s.Maximum == 100 && s.Threshold == 70 && s.Score == test.Item4 && s.Passed == test.Item5);
        }
        Check("Mock exactly 70% passes at 700/1000", ExamScoring.Evaluate(mock, Results(7,3,0)) is { Score:700, Maximum:1000, Threshold:700, Passed:true });
        Check("24/35 questions stays below the mock threshold", ExamScoring.Evaluate(mock, Results(24,11,0)) is { Score:686, Passed:false });
        Check("25/35 questions exceeds the mock threshold", ExamScoring.Evaluate(mock, Results(25,10,0)) is { Score:714, Passed:true });
        Check("Rounding 69.95 to 70 cannot award a pass", ExamScoring.Evaluate(practice, Results(1399,601,0)) is { Score:70, Passed:false });
        Check("Unverified questions do not fabricate a full score or failure", ExamScoring.Evaluate(mock, Results(0,0,35)) is { Score:0, Pending:35, Passed:null });
        Check("Empty result is not a pass", ExamScoring.Evaluate(practice, Results(0,0,0)).Passed == false);
        Check("Missing result rows cannot reduce the exam denominator", ExamScoring.Evaluate(practice, Results(5,0,0)) is { Total:8, Score:63, Passed:false });
    }
    static StudyLaunchOptions Options(string name, Func<IStudyApplicationLauncher> launcher, Func<ISubmissionDocumentReader> reader) => new() { WorkspaceRoot = Path.Combine(Output,name,"work"), CheckpointRoot = Path.Combine(Output,name,"saved"), HistoryPath = Path.Combine(Output,name,"history.csv"), LauncherFactory = launcher, SubmissionReaderFactory = reader };
    static void Mos2016IntermediateSteps()
    {
        var exam = Fixture("word", "practice", 1, 2);
        exam.OfficeVersion = "2016";
        exam.Tasks[0] = Question(new { type = "office.properties", live = true,
            target = new { kind = "root" }, assert = new[] { new { path = "Answer", equals = "intermediate" } } });
        var launcher = new Fake();
        var options = Options("2016", () => launcher, () => new Reader(() => { }));
        using var session = new StudyPracticeSession(exam, options, startFresh: true);
        session.Open(exam);
        launcher.Answers[launcher.Last] = "intermediate";
        Check("2016: a completed step can be checked live", session.CheckQuestion(exam, 0).Passed == true);
        session.ResetProject(exam);
        Check("2016: reset clears the previous step", session.CheckQuestion(exam, 0).Passed == false);
        launcher.Answers[launcher.Last] = "intermediate";
        session.CheckQuestion(exam, 0);
        launcher.Answers[launcher.Last] = "correct";
        var submitted = session.Submit(exam, TimeSpan.FromMinutes(1));
        var results = submitted.Grade();
        Check("2016: live and saved steps combine once", results.Count == 2 && results.All(r => r.Passed)
            && ExamScoring.Evaluate(exam, results) is { Score: 100, Maximum: 100, Passed: true });
    }

    static void Mos2016WorkspaceTests()
    {
        string parent = Path.Combine(Output, "Thư mục khác");
        string folder = Mos2016FolderSettings.Under(parent);
        Check("OfficeTrainer inside Documents, no doubled folder", Mos2016FolderSettings.DefaultFolder ==
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),"OfficeTrainer") &&
            Mos2016FolderSettings.Under(folder) == folder);
        Directory.CreateDirectory(folder);
        string unrelated = Path.Combine(folder,"MyPDF.pdf");
        File.WriteAllText(unrelated,"personal");
        var bank = ExamLoader.LoadAll(Path.Combine(Root, "MosTrainer", "Exams"), new List<string>());
        Exam Find(string app,int number) => bank.Single(e=>e.OfficeVersionKey=="2016" && e.App==app && e.ProjectNumber==number);
        var exam = Find("powerpoint",3);
        var options = new StudyLaunchOptions
        {
            Mos2016Folder = () => folder, WorkspaceRoot = Path.Combine(Output,"private"),
            LauncherFactory = () => new Fake(), SubmissionReaderFactory = () => new Reader(() => { })
        };
        if (Environment.GetCommandLineArgs().Contains("--all-workspaces"))
        {
            // Exercise actual templates and relative resources without changing or running the exam criteria.
            int tested = 0;
            foreach (var source in bank.Where(e => e.ProgramKey == "mos" && e.OfficeVersionKey == "2016"))
            {
                var copy = Fixture(source.App, "practice", source.ProjectNumber, 1, template: source.Template);
                copy.OfficeVersion = "2016";
                copy.Folder = source.Folder;
                copy.ResourcesFolder = source.ResourcesFolder;
                using var session = new StudyPracticeSession(copy, options, true);
                var work = session.FilesFor(copy);
                if (!File.Exists(work.Document) || Path.GetDirectoryName(work.Folder) != folder ||
                    Directory.EnumerateFiles(source.ResourcesPath,"*",SearchOption.AllDirectories).Any(resource =>
                        !File.Exists(Path.Combine(work.Folder, Path.GetRelativePath(source.ResourcesPath,resource)))))
                    throw new InvalidDataException(source.Id);
                var submission = session.Submit(copy,TimeSpan.Zero);
                submission.Grade();
                if (Directory.Exists(work.Folder)) throw new IOException(source.Id + " " + submission.CleanupWarning);
                tested++;
            }
            Check("All 110 MOS 2016 workspaces copy and clean", tested == 110);
        }
        string first;
        using (var study = new StudyPracticeSession(exam,options,true))
        {
            study.Open(exam);
            first = study.FilesFor(exam).Folder;
            Check("2016 folder contains template and resources", Path.GetDirectoryName(first)==folder && File.Exists(study.FilesFor(exam).Document));
            string child = Directory.CreateDirectory(Path.Combine(first, "T2_NguyenVanAn_123456")).FullName;
            File.WriteAllText(Path.Combine(first,"MyPDF.pdf"),"%PDF-1.4"+new string(' ',36));
            Check("PPT3 needs the folder from question 1", study.CheckQuestion(exam,0).Passed==true && study.CheckQuestion(exam,20).Passed==false);
            File.Copy(Path.Combine(first,"MyPDF.pdf"),Path.Combine(child,"MyPDF.pdf"));
            Check("PPT3 nested PDF passes", study.CheckQuestion(exam,20).Passed==true);
            study.SaveProject();
            Check("Saving without grading retains files",Directory.Exists(child));
        }
        using (var study = new StudyPracticeSession(exam,options))
        {
            study.Open(exam);
            string active = study.FilesFor(exam).Folder;
            Check("Resume under OfficeTrainer with the nested file", active!=first && Path.GetDirectoryName(active)==folder &&
                study.CheckQuestion(exam,20).Passed==true);
            var submitted = study.Submit(exam, TimeSpan.Zero);
            Check("Files remain until grading", Directory.Exists(active) && Directory.Exists(first));
            var results = submitted.Grade();
            Check("Grade first, then clean just this attempt", results[20].Passed && !Directory.Exists(active) &&
                !Directory.Exists(first) && Directory.Exists(folder) && File.ReadAllText(unrelated)=="personal" &&
                File.Exists(submitted.Projects.Single().Path) && File.Exists(exam.TemplatePath) && submitted.CleanupWarning.Length==0);
        }
        foreach (var (number,index,name) in new[]{(3,12,"Van ban"),(4,7,"CLC_T2_Huan_123"),(5,12,"Van ban")})
        {
            var question = Find("word",number).Tasks[index];
            var doc = new AnswerDocument { Path=Directory.CreateDirectory(Path.Combine(Output,"Word"+number)).FullName };
            doc.Application.Options.DefaultFilePath[5] = Directory.CreateDirectory(Path.Combine(parent,name)).FullName;
            Check("Wrong recovery location rejected "+number, Grader.CheckQuestion(index,question,doc).Passed==false);
            doc.Application.Options.DefaultFilePath[5] = Directory.CreateDirectory(Path.Combine(doc.Path,name)).FullName;
            Check("Recovery folder under current attempt "+number, Grader.CheckQuestion(index,question,doc).Passed==true);
        }
        var basic = Fixture("excel","practice",1,1);
        basic.OfficeVersion = "2016";
        using (var session = new StudyPracticeSession(basic, options, true))
        {
            session.Open(basic);
            string work = session.FilesFor(basic).Folder;
            var submitted = session.Submit(basic, TimeSpan.Zero);
            try { submitted.Grade((_,_) => throw new OperationCanceledException()); }
            catch (OperationCanceledException) { }
            Check("Interrupted grading does not clean",Directory.Exists(work));
            submitted.Grade();
            Check("Excel folder cleaned after grading",!Directory.Exists(work));
        }
        using (var session = new StudyPracticeSession(basic, options, true))
        {
            session.Open(basic);
            string work = session.FilesFor(basic).Folder;
            string locked = Path.Combine(work,"locked.csv");
            File.WriteAllText(locked,"test");
            var submitted = session.Submit(basic, TimeSpan.Zero);
            using (File.Open(locked,FileMode.Open,FileAccess.Read,FileShare.None))
            {
                submitted.Grade();
                Check("Locked file reported without erasing the result",submitted.CleanupWarning.Contains(work) && File.Exists(locked));
            }
            submitted.Grade();
            Check("Cleanup can retry after unlock",!Directory.Exists(work) && submitted.CleanupWarning.Length==0);
        }
    }

    static void Submission()
    {
        var projects = Enumerable.Range(1,7).Select(i => Fixture("word","mock-1",i,5)).ToList(); var group = MosMockExams.ForCatalog(projects).Single(); var fake = new Fake(); int reads=0;
        var options = Options("core", () => fake, () => new Reader(() => { Check("Grading reads only after all practice files close", fake.Closed); reads++; }));
        StudySubmission submission;
        using (var session = new StudyPracticeSession(group, options, startFresh:true)) { session.Open(projects[0]); fake.Answers[fake.Last]="correct"; session.Open(projects[6]); fake.Answers[fake.Last]="correct"; submission = session.Submit(group,TimeSpan.FromMinutes(3)); }
        Check("Submission saves and closes all live answers before grading", fake.Closed && submission.Projects.Count==7 && submission.Projects.Count(p=>p.Path!=null)==2);
        var results=submission.Grade(); var score=ExamScoring.Evaluate(group,results);
        Check("All seven projects count toward the final score", results.Count==35 && score.Score==286 && score.Correct==10 && score.Total==35 && reads==2);
        Check("Unopened projects get zero without launching Office", results.Count(r=>r.HasAutomaticFailure && r.Messages.Any(m=>m.Contains("chưa được mở")))==25);
        Check("Result rows retain project and local question identity", results[30].ProjectNumber==7 && results[30].LocalIndex==0 && results[30].Index==30);
        ResultStore.Save(group,"Kiểm thử",false,results,submission.Elapsed,options.HistoryPath);
        Check("History includes the 1000-point scale and project detail", File.ReadAllText(options.HistoryPath).Contains("286 / 1000") && File.ReadAllText(options.HistoryPath).Contains("P7.C5"));
        var practice=Fixture("word","practice",1); ResultStore.Save(practice,"Kiểm thử",true,Results(6,2,0),TimeSpan.Zero,options.HistoryPath);
        Check("Practice history records 75/100 with pass status", File.ReadAllText(options.HistoryPath).Contains("75 / 100"));
        using var form=new ResultForm(group,"Kiểm thử",results,submission.Elapsed); form.Show(); Application.DoEvents();
        var list=All(form).OfType<ListView>().Single();
        Check("Grouped result shows all 35 questions and their project numbers", list.Items.Count==35 && list.Items[30].Text=="P7.C1" && All(form).Any(c=>c.Text=="286 / 1000"));
        using var image=new Bitmap(form.Width,form.Height);form.DrawToBitmap(image,new Rectangle(Point.Empty,form.Size));image.Save(Path.Combine(Output,"mock-result.png"));form.Close();
        using var pending=new ResultForm(practice,"Kiểm thử",Results(5,2,1),TimeSpan.Zero);pending.Show();Application.DoEvents();
        Check("Pending result stays neutral and explains the incomplete score", All(pending).Any(c=>c.Text=="CẦN ĐỐI CHIẾU") && All(pending).Any(c=>c.Text.Contains("Còn 1 câu cần đối chiếu")));pending.Close();
    }
    static IEnumerable<Control> All(Control root) { foreach(Control c in root.Controls) { yield return c; foreach(var child in All(c)) yield return child; } }
    static Button Button(Control root,string name)=>All(root).OfType<Button>().Single(b=>b.AccessibleName==name||b.Text==name);
    static void Modal(Button action,Action<StudyProjectForm> inspect)
    {
        using var timer=new System.Windows.Forms.Timer { Interval=50 };int ticks=0;Exception failure=null;
        bool started = false, submitted = false;
        timer.Tick += (_, _) =>
        {
            var setup = Application.OpenForms.OfType<MosSetupDialog>().FirstOrDefault(f => f.Visible);
            var form = Application.OpenForms.OfType<StudyProjectForm>().FirstOrDefault(f => f.Visible);
            var summary = Application.OpenForms.OfType<MosSummaryDialog>().FirstOrDefault(f => f.Visible);
            try
            {
                if (++ticks > 200) throw new TimeoutException("MOS setup, practice or summary did not open.");
                if (setup != null && !started)
                {
                    started = true;
                    All(setup).OfType<ComboBox>().First().SelectedIndex = 0;
                    setup.AcceptButton.PerformClick();
                    return;
                }
                if (summary != null)
                {
                    timer.Stop();
                    Button(summary, "Kết thúc bài").PerformClick();
                    return;
                }
                if (form == null || submitted || !Button(form, "Lưu project").Enabled || !Button(form, "Chấm câu này").Visible) return;
                submitted = true;
                inspect(form);
                Button(form, "Tổng hợp bài thi MOS").PerformClick();
            }
            catch (Exception ex)
            {
                timer.Stop();
                failure = ex;
                summary?.Close(); form?.Close(); setup?.Close();
            }
        };
        timer.Start();action.PerformClick();if(failure!=null)throw failure;
    }
    static void Ui()
    {
        string bank=Path.Combine(Output,"bank");Directory.CreateDirectory(bank);
        foreach(var exam in new[]{Fixture("word","practice",1)}.Concat(Enumerable.Range(1,7).Select(i=>Fixture("word","mock-1",i,5)))) {string dir=Path.Combine(bank,exam.Id);Directory.CreateDirectory(dir);File.WriteAllText(Path.Combine(dir,"exam.json"),JsonSerializer.Serialize(exam));}
        Fake fake=null;int reads=0;var options=Options("ui",()=>fake=new Fake(),()=>new Reader(()=>{if(!fake.Closed)throw new InvalidOperationException("Live files were not closed.");reads++;}));
        using var main=new MainForm(bank,initialOfficeVersion:"2019",studyLaunchOptions:options);main.Show();Application.DoEvents();
        All(main).OfType<Button>().Single(b => b.GetType().Name == "MosAppCard" && (string)b.Tag == "word").PerformClick();
        Application.DoEvents();
        Button Tile() => All(main).OfType<Button>().Single(b => b.GetType().Name == "ExamTile" && b.Visible);
        Modal(Tile(), form => {
            Check("Training offers the current summary and submit flow", Button(form, "Tổng hợp bài thi MOS").Enabled);
            fake.Answers[fake.Last] = "correct";
        });
        WaitResult(main);
        Check("Complete exits practice, closes files and shows the embedded 100-point result", fake.Closed&&reads==1&&!Application.OpenForms.OfType<StudyProjectForm>().Any()&&All(main).OfType<ResultView>().Single().FindForm()==main&&All(main).Any(c=>c.Text=="100 / 100"));
        Check("Completed practice is written to the isolated history",File.ReadAllText(options.HistoryPath).Contains("100 / 100"));
        All(main).OfType<ResultView>().Single().ReturnButton.PerformClick();All(main).OfType<Button>().Single(b=>(string)b.Tag=="mock-1").PerformClick();
        Modal(Tile(),form=>{fake.Answers[fake.Last]="correct";All(form).OfType<ComboBox>().Single().SelectedIndex=6;fake.Answers[fake.Last]="correct";});
        WaitResult(main);
        Check("Complete grades the entire mock, including unopened projects",All(main).Any(c=>c.Text=="286 / 1000")&&All(main).OfType<ListView>().Single().Items.Count==35&&main.Enabled);
        using var image=new Bitmap(main.Width,main.Height);main.DrawToBitmap(image,new Rectangle(Point.Empty,main.Size));image.Save(Path.Combine(Output,"embedded-result.png"));main.Close();
    }
    static void Mos2016Ui()
    {
        string bank = Path.Combine(Output, "bank2016");
        Directory.CreateDirectory(bank);
        var exam = Fixture("word", "practice", 1, 10, template: "fixture.docx");
        exam.OfficeVersion = "2016";
        exam.Id = "fixture-2016";
        for (int i = 7; i < 10; i++)
            exam.Tasks[i] = Question(new { type = "office.properties", target = new { kind = "root" },
                assert = new[] { new { path = "Answer", equals = "different" } } });
        File.WriteAllText(Path.Combine(bank, exam.Template), "wrong");
        File.WriteAllText(Path.Combine(bank, "exam.json"), JsonSerializer.Serialize(exam));
        var fake = new Fake();
        var options = Options("2016-ui", () => fake, () => new Reader(() => { }));
        using var main = new MainForm(bank, initialOfficeVersion: "2016", studyLaunchOptions: options);
        main.Show();
        Application.DoEvents();
        All(main).OfType<Button>().Single(b => b.GetType().Name == "MosAppCard" && (string)b.Tag == "word").PerformClick();
        Application.DoEvents();
        var tile = All(main).OfType<Button>().Single(b => b.GetType().Name == "ExamTile" && b.Visible);
        Modal(tile, form => {
            fake.Answers[fake.Last] = "correct";
            using var closeGrade = new System.Windows.Forms.Timer { Interval = 70 };
            closeGrade.Tick += (_, _) =>
            {
                var dialog = Application.OpenForms.Cast<Form>().FirstOrDefault(f => f.Text.StartsWith("Kết quả project"));
                if (dialog == null) return;
                closeGrade.Stop();
                Check("2016: project preview shows the 70-point score and count",
                    All(dialog).Any(c => c.Text.Contains("70/100") && c.Text.Contains("7/10")));
                dialog.Close();
            };
            closeGrade.Start();
            Button(form, "Chấm project MOS").PerformClick();
            Check("2016: project preview was opened", !closeGrade.Enabled);
        });
        WaitResult(main);
        Check("2016: complete and reopen grades the same 7/10 as the preview",
            fake.Closed && All(main).Any(c => c.Text == "70 / 100") && File.ReadAllText(options.HistoryPath).Contains("70 / 100"));
        main.Close();
    }

    static void WaitResult(Control main) { for(int i=0;i<1000&&!All(main).OfType<ResultView>().Any();i++){Application.DoEvents();Thread.Sleep(10);}Application.DoEvents();if(!All(main).OfType<ResultView>().Any())throw new TimeoutException("No completion result. " + string.Join(" | ", All(main).OfType<Label>().Where(c => c.Visible).Select(c => c.Text))); }
    static void Native()
    {
        var errors=new List<string>();var bank=ExamLoader.LoadAll(Path.Combine(Root,"MosTrainer","Exams"),errors);
        foreach(string app in new[]{"word","excel","powerpoint"})
        {
            var source=bank.Single(e=>e.Id==(app=="word"?"word-01":app=="excel"?"excel-01":"ppt-01"));string sourceHash=Hash(source.TemplatePath);
            foreach(bool mock in new[]{false,true})
            {
                var projects=Enumerable.Range(1,mock?7:1).Select(i=>Fixture(app,mock?"mock-1":"practice",i,mock?5:8,true,source.TemplatePath)).ToList();var exam=mock?MosMockExams.ForCatalog(projects).Single():projects[0];using var launcher=new OfficeStudyApplicationLauncher();var options=Options(app+mock,()=>launcher,()=>new OfficeSubmissionReader());StudySubmission submission;
                using(var session=new StudyPracticeSession(exam,options,startFresh:true))
                {
                    foreach(var part in projects.Take(mock?2:1)) {session.Open(part);dynamic doc=launcher.GetDocument(part,session.FilesFor(part).Document);Put(app,doc,mock?5:8);}
                    submission=session.Submit(exam,TimeSpan.FromMinutes(2));Check(app+mock+": Complete saves and closes the owned documents",launcher.OpenedDocuments.Count==0);
                }
                var hashes=submission.Projects.Where(p=>p.Path!=null).ToDictionary(p=>p.Path,p=>Hash(p.Path));var results=submission.Grade();var score=ExamScoring.Evaluate(exam,results);
                Check(app+mock+": saved answers are graded correctly after Office closes",mock?score.Score==286&&score.Total==35&&score.Correct==10:score.Score==100&&score.Maximum==100&&score.Passed==true);
                Check(app+mock+": grading does not save changes to submitted files",hashes.All(pair=>Hash(pair.Key)==pair.Value));
            }
            Check(app+": original starter remains unchanged",Hash(source.TemplatePath)==sourceHash);
        }
    }
    static string Hash(string path)=>Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));
    static void NativeView()
    {
        var errors=new List<string>();var source=ExamLoader.LoadAll(Path.Combine(Root,"MosTrainer","Exams"),errors).Single(e=>e.Id=="excel-01");
        var exam=Fixture("excel","practice",1,1,true,source.TemplatePath);
        exam.Tasks=new(){Question(new{type="excel.view_rule",sheet="ViewTarget",freeze_rows=2,freeze_cols=0})};
        using var launcher=new OfficeStudyApplicationLauncher();var options=Options("native-view",()=>launcher,()=>new OfficeSubmissionReader());
        using var session=new StudyPracticeSession(exam,options,startFresh:true);session.Open(exam);dynamic book=launcher.GetDocument(exam,session.FilesFor(exam).Document);
        dynamic target=book.Worksheets.Add();target.Name="ViewTarget";target.Activate();book.Windows[1].FreezePanes=false;book.Windows[1].SplitRow=2;book.Windows[1].SplitColumn=0;book.Windows[1].FreezePanes=true;
        dynamic other=book.Worksheets.Add();other.Name="ViewOther";other.Activate();
        var submission=session.Submit(exam,TimeSpan.Zero);string path=submission.Projects[0].Path,hash=Hash(path);
        var results=submission.Grade();
        Check("Excel submission checks the requested sheet even when saved on another sheet",results[0].Passed&&ExamScoring.Evaluate(exam,results).Score==100);
        Check("Inspecting a different worksheet leaves the submitted workbook unchanged",Hash(path)==hash);
    }
    static void Put(string app,dynamic doc,int count)
    {
        string text=string.Join(" ",Enumerable.Range(1,count).Select(i=>"COMPLETE"+i));
        if(app=="word")doc.Content.Text=text;
        else if(app=="excel")for(int i=1;i<=count;i++)doc.Worksheets[1].Cells[1,i].Value2="COMPLETE"+i;
        else doc.Slides[1].Shapes.AddTextbox(1,10,10,400,100).TextFrame.TextRange.Text=text;
    }
    sealed class Fake:IStudyApplicationLauncher
    {
        public Dictionary<string,string> Answers=new();public bool Closed;public string Last;
        public object GetDocument(Exam exam, string document) => new AnswerDocument { Answer = Answers[document], Path = Path.GetDirectoryName(document) };
        public IReadOnlyList<string> OpenDocumentPaths=>Answers.Keys.ToList();
        public void Open(Exam exam,string folder,string document){Last=document;if(!Answers.ContainsKey(document)){if(!File.Exists(document))File.WriteAllText(document,"wrong");Answers[document]=File.ReadAllText(document);}}
        public void SaveDocuments(IReadOnlyDictionary<string,string> paths){foreach(var pair in paths)if(Answers.TryGetValue(pair.Key,out string text))File.WriteAllText(pair.Value,text);}
        public void CloseDocuments(){Closed=true;Answers.Clear();}public void Dispose(){}
    }
    public class AnswerDocument
    {
        public string Answer {get;set;}
        public string Path {get;set;}
        public AnswerDocument Application => this;
        public AnswerDocument Options => this;
        public int SaveInterval => 3;
        public string[] DefaultFilePath {get;} = new string[6];
    }
    sealed class Reader(Action onOpen):ISubmissionDocumentReader
    {public object Open(Exam project,string path){onOpen();return new AnswerDocument{Answer=File.ReadAllText(path)};}public void Dispose(){} }
}
