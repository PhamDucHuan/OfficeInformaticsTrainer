using System.Diagnostics;
using System.Text;
using System.Text.Json;
using System.Runtime.InteropServices;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;

public static class Program
{
    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
    static int failures;
    static StreamWriter report;
    static StreamWriter evidence;
    static void Test(string name, bool success)
    {
        if (success) return;
        failures++;
        Console.WriteLine("FAIL " + name);
    }

    [STAThread]
    static int Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        var root = Path.GetFullPath(args[0]);
        var errors = new List<string>();
        var exams = ExamLoader.LoadAll(Path.Combine(root, "MosTrainer", "Exams"), errors)
            .Where(e => e.OfficeVersionKey == "2016").OrderBy(e => e.ProjectNumber).ToArray();
        Test("Load all 2016 questions", !errors.Any() && exams.Length == 110 && exams.Sum(e => e.Tasks.Count) == 1475);
        Test("Every 2016 question has a file and a measurable requirement",
            exams.All(e=>e.HasTemplate && File.Exists(e.TemplatePath) && e.Tasks.All(Grader.NeedsDocument)));
        Test("2016 automatic coverage", exams.SelectMany(e=>e.Tasks).All(t=>t.GradingStatus=="automatic"));
        foreach (var e in exams)
        foreach (var task in e.Tasks)
        {
            var types = task.Checks.Select(c => new CheckArgs(c).Type).ToArray();
            Test(e.Id + " coverage " + task.Title, types.Length > 0 && types.All(Grader.KnownChecks.Contains)
                && task.GradingStatus == (!Grader.NeedsDocument(task) ? "review" : types.Contains("manual.review") ? "partial" : "automatic"));
        }
        CheckFiles(exams);
        if (args.Contains("--office"))
        {
            string output = Path.Combine(root, "artifacts", "mos2016-audit");
            Directory.CreateDirectory(output);
            string[] subjects = args.Where(x => x is "word" or "excel" or "powerpoint").ToArray();
            var selected = args.Where(arg=>arg.StartsWith("--project=")).ToArray();
            bool extraOnly=args.Contains("--extended");
            string filename = subjects.Length == 0 && selected.Length==0 && !args.Contains("--scenarios") && !extraOnly ? "baseline.jsonl" : "subset.jsonl";
            using var writer = new StreamWriter(Path.Combine(output, filename)) { AutoFlush = true };
            using var coverage = new StreamWriter(Path.Combine(output,Path.GetFileNameWithoutExtension(filename)+"-cases.jsonl")) {AutoFlush=true};
            evidence=coverage;
            report = writer;
            foreach (var (name, progId, process) in new[] { ("excel","Excel.Application","EXCEL"), ("powerpoint","PowerPoint.Application","POWERPNT"), ("word","Word.Application","WINWORD") })
            {
                if (subjects.Length > 0 && !subjects.Contains(name)) continue;
                var existing = Process.GetProcessesByName(process).Select(p => p.Id).ToHashSet();
                if (name == "word" && existing.Count != 0) throw new InvalidOperationException("Already running: " + name);
                dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID(progId, true));
                if (name == "powerpoint")
                {
                    // Word failures can strand an empty PowerPoint automation server.
                    // Reuse only when the caller identified that exact, hidden process.
                    var servers=Process.GetProcessesByName(process);
                    bool known=servers.Length==1 && args.Contains("--empty-powerpoint-pid="+servers[0].Id);
                    if(app.Visible!=0 || app.Windows.Count!=0 || app.Presentations.Count!=0 ||
                        (!known && !servers.Any(p=>!existing.Contains(p.Id))))
                        throw new InvalidOperationException("PowerPoint did not start an isolated test instance.");
                }
                if (name == "excel")
                {
                    GetWindowThreadProcessId(new IntPtr((int)app.Hwnd), out uint pid);
                    if (pid == 0 || existing.Contains((int)pid) || app.Workbooks.Count != 0)
                        throw new InvalidOperationException("Excel did not start an isolated test instance.");
                }
                try
                {
                    Console.WriteLine($"{name} {app.Version}");
                    app.AutomationSecurity = 3;
                    if (name == "word") app.DisplayAlerts = 0;
                    if (name == "excel") { app.DisplayAlerts = false; app.EnableEvents = false; app.AskToUpdateLinks = false; }
                    if (name == "powerpoint") app.DisplayAlerts = 1;
                    foreach (var exam in exams.Where(e => e.App == name))
                    {
                        if (selected.Length>0 && !selected.Contains("--project="+exam.ProjectNumber)) continue;
                        if (args.Contains("--scenarios") && (name,exam.ProjectNumber) is not
                            (("word", 3 or 14 or 16 or 18 or 31 or 35 or 37 or 39 or 48 or 52 or >=64) or ("excel", 2 or 3 or 4 or 6 or 7 or 8 or 9 or 10 or 12 or 13 or 28 or 29 or 32 or 33 or 34 or 36 or 37) or ("powerpoint", 1 or 3))) continue;
                        Console.WriteLine(exam.Id);
                        // Word 16 can crash when querying SmartArtLayouts after closing
                        // the first SmartArt document. Start a fresh isolated session.
                        if (name=="word" && exam.ProjectNumber is 34 or 67 && !args.Contains("--scenarios"))
                        {
                            if(app.Documents.Count!=0)throw new InvalidOperationException("Word has open documents.");
                            app.Quit(0);
                            app=Activator.CreateInstance(Type.GetTypeFromProgID(progId,true));
                            app.AutomationSecurity=3;
                            app.DisplayAlerts=0;
                        }
                        if (!exam.HasTemplate) { Baseline(exam, null); continue; }
                        using var folder = new Folder(Directory.CreateTempSubdirectory("Mos2016-").FullName);
                        dynamic OpenCopy(string path)
                        {
                            File.Copy(exam.TemplatePath,path);
                            return name switch {
                            "word" => app.Documents.Open(path, ReadOnly:false, AddToRecentFiles:false, Visible:true),
                            "excel" => app.Workbooks.Open(path, UpdateLinks:0, ReadOnly:false, AddToMru:false),
                            _ => app.Presentations.Open(path, 0, 0, 0)
                            };
                        }
                        void CloseCopy(dynamic copy)
                        {
                            if (name == "word") copy.Close(0);
                            else if (name == "excel") copy.Close(false);
                            else { copy.Saved = -1; copy.Close(); }
                        }
                        void Record(int q,bool passed)=>evidence.WriteLine(
                            JsonSerializer.Serialize(new {exam.App,exam.ProjectNumber,q,passed,kind="scenario"}));
                        if (!args.Contains("--scenarios"))
                        {
                            var work=Directory.CreateDirectory(Path.Combine(folder.Path,"extra"));
                            dynamic extra=OpenCopy(Path.Combine(work.FullName,Path.GetFileName(exam.TemplatePath)));
                            try { new Extended(exam,(object)extra,Test,Record).Run(); }
                            finally { CloseCopy(extra); }
                        }
                        if(extraOnly)continue;
                        dynamic doc=OpenCopy(Path.Combine(folder.Path,Path.GetFileName(exam.TemplatePath)));
                        try
                        {
                            Baseline(exam, (object)doc);
                            Scenarios.Run(exam, (object)doc, Test,Record);
                            if (name == "excel") ReferenceFormulas(root, exam, (object)doc);
                        }
                        finally
                        {
                            CloseCopy(doc);
                        }
                    }
                }
                finally
                {
                    if (name == "word" && app.Documents.Count == 0) app.Quit(0);
                    if (name == "excel" && app.Workbooks.Count == 0) app.Quit();
                    if (name == "powerpoint" && app.Presentations.Count == 0) app.Quit();
                }
            }
        }
        Console.WriteLine($"2016: {exams.Sum(e => e.Tasks.Count)} prompts, {formulas} reference ranges, {Scenarios.Count+Extended.Count} scenario assertions, {failures} failures");
        return failures == 0 ? 0 : 1;
    }

    static JsonElement[] jobs;
    static int formulas;

    public sealed record SavedDocument(string Path);
    static void CheckFiles(Exam[] exams)
    {
        using var folder = new Folder(Directory.CreateTempSubdirectory("Mos2016-output-").FullName);
        var doc = new SavedDocument(folder.Path);
        var output = Path.Combine(folder.Path, "test.docx");
        var check = JsonSerializer.SerializeToElement(new { type="2016.file", name="test.docx", mosRequirement=true });
        var task = new ExamTask { Checks = new() { check } };
        File.WriteAllText(output, "corrupt document contents");
        Test("Malformed output", Grader.CheckQuestion(0,task,doc).Passed == false);
        File.Copy(exams.First(e => e.App == "excel").TemplatePath, output, true);
        Test("Incorrect extension", Grader.CheckQuestion(0,task,doc).Passed == false);
        File.Copy(exams.First(e => e.App == "word").TemplatePath, output, true);
        Test("Valid Word package", Grader.CheckQuestion(0,task,doc).Passed == true);
    }
    static void ReferenceFormulas(string root, Exam exam, object document)
    {
        if (jobs == null)
        {
            using var generator = Process.Start(new ProcessStartInfo("python", "-B tools/Mos2016Import/criteria.py --jobs")
                { WorkingDirectory = root, UseShellExecute = false, RedirectStandardOutput = true });
            jobs = JsonSerializer.Deserialize<JsonElement[]>(generator.StandardOutput.ReadToEnd());
            generator.WaitForExit();
            Test("reference setup", generator.ExitCode == 0 && jobs.Length > 0);
        }
        dynamic wb = document;
        if (exam.ProjectNumber is 14 or 15 or 16)
            foreach (var c in exam.Tasks.SelectMany(t => t.Checks).Select(c => new CheckArgs(c)))
                if (c.Str("mode") == "named" && new[] { "x", "y", "COT_1", "DONG_1", "DATA" }.Contains(c.Str("name")))
                    wb.Worksheets[c.Str("sheet")].Range[c.Str("range")].Name = c.Str("name");
        foreach (var job in jobs.Where(j => j.GetProperty("id").GetInt32() == exam.ProjectNumber))
        {
            var key = job.GetProperty("key").GetString();
            var sheet = job.GetProperty("sheet").GetString();
            var address = job.GetProperty("address").GetString();
            var question = exam.Tasks[int.Parse(key.Split('.')[1]) - 1];
            var checks = question.Checks.Where(c => new CheckArgs(c).Type == "2016.cells" &&
                new CheckArgs(c).Str("sheet") == sheet && new CheckArgs(c).Str("range") == address).ToList();
            Test("mapping " + key, checks.Count == 1);
            if (checks.Count != 1) continue;
            var task = new ExamTask { Checks = checks };
            try
            {
                dynamic range = wb.Worksheets[sheet].Range[address];
                range.Cells[1,1].Formula = "=" + job.GetProperty("expr").GetString();
                if (range.Columns.Count > 1) range.Rows[1].FillRight();
                if (range.Rows.Count > 1) range.FillDown();
                range.Calculate();
                var r = Grader.CheckQuestion(0, task, document);
                Test(key + " " + r.Message, r.Passed == true);
                dynamic first = range.Cells[1,1];
                string formula = first.Formula;
                first.Value2 = first.Value2;
                // Project 24 explicitly allows Flash Fill for the two full-name columns.
                bool flashFill = exam.ProjectNumber == 24 && key.Split('.')[1] is "4" or "9";
                Test(key + " pasted constant", Grader.CheckQuestion(0, task, document).Passed == flashFill);
                first.Formula = "=1";
                bool rejected=Grader.CheckQuestion(0, task, document).Passed==false;
                Test(key + " wrong formula", rejected);
                first.Formula = formula;
                int q=int.Parse(key.Split('.')[1]);
                if(r.Passed==true && rejected)
                {
                    bool passed=question.Checks.Count==1 || Grader.CheckQuestion(q-1,question,document).Passed==true;
                    evidence.WriteLine(JsonSerializer.Serialize(new {exam.App,exam.ProjectNumber,q,passed,kind="formula",sheet,address}));
                }
                formulas++;
            }
            catch (Exception ex) { Test(key + " " + ex.Message, false); }
        }
    }

    static void Baseline(Exam exam, object doc)
    {
        for (int i = 0; i < exam.Tasks.Count; i++)
        {
            ExamTask task = exam.Tasks[i];
            var result = Grader.CheckQuestion(i, task, doc);
            Test($"{exam.Id} Q{i+1} untouched", result.Passed != true && (task.GradingStatus != "automatic" || result.Passed == false));
            report.WriteLine(JsonSerializer.Serialize(new {exam.App, exam.ProjectNumber, q=i+1, result.Passed, result.Message, result.Result.AutomaticPassed,result.Result.RequiresReview}));
        }
    }

    sealed record Folder(string Path) : IDisposable
    {
        public void Dispose() => Directory.Delete(Path, true);
    }

}

