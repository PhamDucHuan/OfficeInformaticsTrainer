using System.Security.Cryptography;
using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using MosTrainer.UI;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;

internal static class Program
{
    static string Root, Output;
    static List<Exam> Bank;
    static readonly List<object> Results = new();
    static int Failures;
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2); Application.EnableVisualStyles();
        Root = Path.GetFullPath(args[0]); Output = Path.Combine(Root, "artifacts", "word-project12"); Directory.CreateDirectory(Output);
        if (args.Contains("--prepare-starter"))
        {
            string folder = Path.Combine(Root, "MosTrainer", "Exams", "mos-2019", "word", "practice", "project-01");
            WordPracticeStarter.CreateSquareExercise(Path.Combine(folder, "Resources", "Word - Project 01.docx"), Path.Combine(folder, "Starter", "Word - Project 01.docx"));
            Console.WriteLine("Prepared right-hand picture as Top and Bottom; original resource retained.");
            return 0;
        }
        var errors = new List<string>(); Bank = ExamLoader.LoadAll(Path.Combine(Root, "MosTrainer", "Exams"), errors);
        if (errors.Count > 0) throw new InvalidDataException(string.Join("\n", errors));
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        if (Com.Int(app.Documents.Count) != 0) throw new InvalidOperationException("Requires a separate empty Word instance; existing documents left untouched.");
        app.DisplayAlerts = 0;
        try { if (args.Contains("--inspect")) Inspect(app); else if (args.Contains("--wrap-only")) WrapStarter(app); else Run(app); }
        finally { app.Quit(0); Com.Release((object)app); }
        File.WriteAllText(Path.Combine(Output, args.Contains("--wrap-only") ? "wrap-starter-results.json" : "results.json"), JsonSerializer.Serialize(new { checks = Results.Count, failures = Failures, results = Results }, new JsonSerializerOptions { WriteIndented = true }));
        Console.WriteLine($"DONE {Results.Count} checks; {Failures} failures.");
        return Failures == 0 ? 0 : 1;
    }
    static Exam Project(int n) => Bank.Single(e => e.Id == $"mos-2019-word-practice-{n:00}");
    static object Copy(dynamic app, int n, string suffix)
    {
        var source = Project(n); string folder = Path.Combine(Output, "fixtures", suffix); Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, Path.GetFileName(source.TemplatePath)); File.Copy(source.TemplatePath, path, true);
        return app.Documents.Open(path, false, false, false);
    }
    static void Inspect(dynamic app)
    {
        for (int n = 1; n <= 2; n++)
        {
            dynamic doc = Copy(app, n, "inspect-" + n);
            try
            {
                doc.Repaginate(); Console.WriteLine("PROJECT " + n + " PAGES " + doc.ComputeStatistics(2));
                File.WriteAllText(Path.Combine(Output, $"project-{n}-baseline.xml"), Com.Str(doc.WordOpenXML));
                doc.ExportAsFixedFormat(Path.Combine(Output, $"project-{n}-baseline.pdf"), 17);
                foreach (dynamic sh in doc.Shapes)
                {
                    Console.WriteLine(JsonSerializer.Serialize(new { name = Com.Str(sh.Name), id = Safe(() => Com.Str(sh.ID)), valid = Safe(() => Com.Str(sh.TextFrame.Valid)), type = Com.Int(sh.Type), anchor = Com.Int(sh.Anchor.Start), page = Com.Int(sh.Anchor.Information[3]), top = Com.Dbl(sh.Top), left = Com.Dbl(sh.Left), wrap = Com.Int(sh.WrapFormat.Type), text = Safe(() => Com.Str(sh.TextFrame.TextRange.Text)), color = Safe(() => Com.Str(sh.Fill.ForeColor.RGB)), theme = Safe(() => Com.Str(sh.Fill.ForeColor.ObjectThemeColor)), brightness = Safe(() => Com.Str(sh.Fill.ForeColor.Brightness)) }));
                }
            }
            finally { doc.Close(0); Com.Release((object)doc); }
        }
        app.Templates.LoadBuildingBlocks();
        foreach (dynamic template in Items((object)app.Templates))
        foreach (dynamic block in Items((object)template.BuildingBlockEntries))
        {
            string name = Com.Str(block.Name);
            if (name is not ("Automatic Table 1" or "Automatic Table 2")) continue;
            dynamic doc = Copy(app, 2, name.Replace(' ', '-'));
            try
            {
                dynamic range = doc.Content.Duplicate; range.Find.Text = "Project 2"; range.Find.Wrap = 0;
                if (!Com.True(range.Find.Execute())) throw new InvalidOperationException("Missing title.");
                range = range.Paragraphs[1].Range.Duplicate; range.Collapse(0);
                block.Insert(range, true);
                string content = Com.Str((object)doc.Content.Text);
                Console.WriteLine("GALLERY " + name + " TYPE " + block.Type.Index + " TOC " + doc.TablesOfContents.Count + " TEXT " + content[..Math.Min(160, content.Length)]);
                File.WriteAllText(Path.Combine(Output, name.Replace(' ', '-') + ".xml"), Com.Str(doc.WordOpenXML));
                doc.ExportAsFixedFormat(Path.Combine(Output, name.Replace(' ', '-') + ".pdf"), 17);
            }
            finally { doc.Close(0); Com.Release((object)doc); }
        }
    }
    static string Safe(Func<string> read) { try { return read(); } catch { return "<unavailable>"; } }
    static IEnumerable<object> Items(object collection) { for (int i = 1; i <= Com.Int(Com.Get(collection, "Count")); i++) yield return Com.Item(collection, i); }

    static void Check(string name, bool pass) { Results.Add(new { name, pass }); if (!pass) Failures++; Console.WriteLine((pass ? "OK " : "FAIL ") + name); }
    static void Grade(string name, int project, int question, bool expected, object doc)
    {
        var result = Grader.CheckQuestion(question - 1, Project(project).Tasks[question - 1], doc);
        bool pass = result.Passed == expected; Results.Add(new { name, pass, expected, actual = result.Passed, result.Message }); if (!pass) Failures++;
        Console.WriteLine((pass ? "OK " : "FAIL ") + name + ": " + result.Message);
    }
    static void WithCopy(dynamic app, int project, string name, Action<object> test)
    {
        dynamic doc = Copy(app, project, name);
        try { test((object)doc); }
        finally { doc.Close(0); Com.Release((object)doc); }
    }
    static object Gallery(dynamic app, string name)
    {
        foreach (dynamic template in Items((object)app.Templates))
        foreach (dynamic block in Items((object)template.BuildingBlockEntries))
            if (Com.Str(block.Name) == name && Com.Int(block.Type.Index) == 14) return block;
        throw new InvalidOperationException("Gallery not installed: " + name);
    }
    static void Insert(dynamic doc, object gallery, string where = "after-title")
    {
        dynamic range = doc.Content.Duplicate;
        if (where == "end") range = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
        else
        {
            range.Find.Text = "Project 2"; range.Find.Wrap = 0;
            if (!Com.True(range.Find.Execute())) throw new InvalidOperationException("Missing source title.");
            range = range.Paragraphs[1].Range.Duplicate;
            range.Collapse(where == "before-title" ? 1 : 0);
            if (where == "after-blank") range.Move(1, 1);
        }
        ((dynamic)gallery).Insert(range, true);
    }
    static void Run(dynamic app)
    {
        var sourceHashes = new[] { Project(1).TemplatePath, Project(2).TemplatePath }.ToDictionary(p => p, p => SHA256.HashData(File.ReadAllBytes(p)));
        WithCopy((object)app, 1, "wrap", obj =>
        {
            dynamic doc = obj, right = doc.Shapes["Picture 7"], left = doc.Shapes["Picture 8"];
            Grade("P1 Q8: starter Top and Bottom must not pass", 1, 8, false, obj);
            right.WrapFormat.Type = 0;
            Grade("P1 Q8: changing the right picture to Square passes", 1, 8, true, obj);
            right.WrapFormat.Type = 4;
            Grade("P1 Q8: left picture Square cannot hide incorrect right picture", 1, 8, false, obj);
            right.WrapFormat.Type = 0; left.WrapFormat.Type = 4;
            Grade("P1 Q8: only the right picture determines the result", 1, 8, true, obj);
            dynamic inline = right.ConvertToInlineShape();
            Grade("P1 Q8: right picture Inline is incorrect", 1, 8, false, obj);
            inline.Delete(); Grade("P1 Q8: missing right picture is incorrect", 1, 8, false, obj);
        });
        WithCopy((object)app, 2, "textbox", obj =>
        {
            dynamic doc = obj, box = doc.Shapes["Rectangle 216"];
            Grade("P2 Q5: empty original blue rectangle fails automatically", 2, 5, false, obj);
            box.TextFrame.TextRange.Text = "Anytime Account Access.";
            Grade("P2 Q5: original AutoShape with exact text and period passes", 2, 5, true, obj);
            box.Name = "Renamed original blue box";
            Grade("P2 Q5: renaming original box does not break its stable ID", 2, 5, true, obj);
            box.TextFrame.TextRange.Text = "Anytime Account Access";
            Grade("P2 Q5: missing final period fails", 2, 5, false, obj);
            box.TextFrame.TextRange.Text = "\"Anytime Account Access.\"";
            Grade("P2 Q5: typing delimiter quotes into box fails", 2, 5, false, obj);
            box.TextFrame.TextRange.Text = "Anytime Account Access."; box.Fill.ForeColor.RGB = 255;
            Grade("P2 Q5: changed blue background fails", 2, 5, false, obj);
            box.Fill.ForeColor.RGB = 6299648; box.TextFrame.TextRange.Text = "";
            dynamic other = doc.Shapes.AddTextbox(1, 30, 30, 200, 60); other.TextFrame.TextRange.Text = "Anytime Account Access."; other.Fill.ForeColor.RGB = 6299648;
            Grade("P2 Q5: a new blue textbox cannot replace the existing box", 2, 5, false, obj);
            doc.Content.InsertAfter("Anytime Account Access.");
            Grade("P2 Q5: correct text outside the required box fails", 2, 5, false, obj);
        });
        app.Templates.LoadBuildingBlocks(); object auto1 = Gallery(app, "Automatic Table 1"), auto2 = Gallery(app, "Automatic Table 2");
        WithCopy((object)app, 2, "toc-baseline", obj => Grade("P2 Q4: no TOC fails", 2, 4, false, obj));
        foreach (string where in new[] { "after-title", "after-blank", "end", "before-title" })
            WithCopy((object)app, 2, "toc-" + where, obj => { Insert((dynamic)obj, auto1, where); Grade("P2 Q4: Automatic Table 1 at " + where, 2, 4, where is "after-title" or "after-blank", obj); });
        WithCopy((object)app, 2, "toc-auto2", obj => { Insert((dynamic)obj, auto2); Grade("P2 Q4: Automatic Table 2 is not Table 1", 2, 4, false, obj); });
        WithCopy((object)app, 2, "toc-plain", obj =>
        {
            dynamic doc = obj, range = doc.Range(11, 11); doc.TablesOfContents.Add(range, true, 1, 3);
            Grade("P2 Q4: plain TOC field without gallery structure fails", 2, 4, false, obj);
        });
        WithCopy((object)app, 2, "toc-edits", obj =>
        {
            dynamic doc = obj; Insert(doc, auto1);
            doc.TablesOfContents[1].LowerHeadingLevel = 2;
            Grade("P2 Q4: incorrect heading levels fail", 2, 4, false, obj);
            doc.TablesOfContents[1].LowerHeadingLevel = 3;
            doc.TablesOfContents[1].IncludePageNumbers = false;
            Grade("P2 Q4: removing page numbers fails", 2, 4, false, obj);
        });
        WithCopy((object)app, 2, "toc-duplicate", obj => { Insert((dynamic)obj, auto1); Insert((dynamic)obj, auto1, "end"); Grade("P2 Q4: duplicate TOCs fail", 2, 4, false, obj); });
        WithCopy((object)app, 2, "ui-and-save", obj =>
        {
            dynamic doc = obj; Insert(doc, auto1); doc.Shapes["Rectangle 216"].TextFrame.TextRange.Text = "Anytime Account Access.";
            Ui(obj);
            doc.Save(); Grade("P2 Q4: saved actual Automatic Table 1 passes", 2, 4, true, obj); Grade("P2 Q5: saved original blue box passes", 2, 5, true, obj);
            doc.ExportAsFixedFormat(Path.Combine(Output, "project-2-correct.pdf"), 17);
            File.WriteAllText(Path.Combine(Output, "project-2-correct.xml"), Com.Str((object)doc.WordOpenXML));
        });
        Check("Original starter files remain unchanged", sourceHashes.All(pair => pair.Value.SequenceEqual(SHA256.HashData(File.ReadAllBytes(pair.Key)))));
    }
    static IEnumerable<Control> Controls(Control parent) { foreach (Control c in parent.Controls) { yield return c; foreach (var child in Controls(c)) yield return child; } }
    static void Ui(object document)
    {
        var exam = Project(2); string path = Com.Str((object)((dynamic)document).FullName);
        using var form = new StudyProjectForm(new[] { exam }, exam, true, launchOptions: new StudyLaunchOptions { LauncherFactory = () => new FixtureLauncher(document), ResumeDocuments = new Dictionary<string, string> { [exam.Id] = path } });
        form.Show(); Application.DoEvents();
        foreach (int question in new[] { 4, 5 })
        {
            Controls(form).OfType<Button>().Single(b => b.AccessibleName == "Câu " + question).PerformClick();
            if (question == 5) Check("Question UI clearly quotes exact text including final period", Controls(form).OfType<RichTextBox>().Single().Text.Contains("\"Anytime Account Access.\""));
            Controls(form).OfType<Button>().Single(b => b.AccessibleName == "Chấm câu này").PerformClick(); Application.DoEvents();
            var feedback = Controls(form).OfType<Label>().Single(b => b.AccessibleName == "Kết quả kiểm tra câu");
            Check("Actual practice button grades P2 Q" + question + " correctly without review", feedback.Visible && feedback.Text.Contains("Câu này đã làm đúng"));
            using var bitmap = new Bitmap(form.Width, form.Height); form.DrawToBitmap(bitmap, new Rectangle(Point.Empty, form.Size)); bitmap.Save(Path.Combine(Output, "ui-question-" + question + ".png"));
        }
        form.Close();
    }
    sealed class FixtureLauncher(object document) : IStudyApplicationLauncher
    {
        public void Open(Exam part, string folder, string path) { if (path != Com.Str((object)((dynamic)document).FullName)) throw new InvalidOperationException("Wrong fixture path."); }
        public object GetDocument(Exam part, string path) => document;
        public void Dispose() { }
    }
    static void WrapStarter(dynamic app)
    {
        var exam = Project(1);
        string original = Path.Combine(exam.ResourcesPath, "Word - Project 01.docx");
        byte[] originalHash = SHA256.HashData(File.ReadAllBytes(original));
        using (var source = ZipFile.OpenRead(original))
        using (var starter = ZipFile.OpenRead(exam.TemplatePath))
        {
            byte[] Bytes(ZipArchive zip, string name) { using var stream = zip.GetEntry(name).Open(); using var bytes = new MemoryStream(); stream.CopyTo(bytes); return bytes.ToArray(); }
            Check("Adapted starter keeps all image/data parts byte-for-byte", source.Entries.Select(e => e.FullName).Order().SequenceEqual(starter.Entries.Select(e => e.FullName).Order()) && source.Entries.Where(e => e.FullName != "word/document.xml").All(e => Bytes(source, e.FullName).SequenceEqual(Bytes(starter, e.FullName))));
            XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
            using var sourceBody = source.GetEntry("word/document.xml").Open(); using var starterBody = starter.GetEntry("word/document.xml").Open();
            var expected = XDocument.Load(sourceBody, LoadOptions.PreserveWhitespace); var actual = XDocument.Load(starterBody, LoadOptions.PreserveWhitespace);
            expected.Descendants(wp + "anchor").Single(e => (string)e.Element(wp + "docPr")?.Attribute("name") == "Picture 7").Element(wp + "wrapSquare").ReplaceWith(new XElement(wp + "wrapTopAndBottom"));
            Check("Only the right picture's initial wrap changes", XNode.DeepEquals(expected, actual));
        }
        using var session = new StudyPracticeSession(exam, new StudyLaunchOptions { LauncherFactory = () => new RecordingLauncher(), WorkspaceRoot = Path.Combine(Output, "wrap-workspaces") });
        session.Open(exam); var files = session.FilesFor(exam);
        dynamic doc = app.Documents.Open(files.Document, false, false, false);
        try
        {
            Check("New project opens with Top and Bottom on the right picture", Com.Int(doc.Shapes["Picture 7"].WrapFormat.Type) == 4);
            Grade("New project: Q8 fails before the required edit", 1, 8, false, (object)doc);
            doc.ExportAsFixedFormat(Path.Combine(Output, "project-1-prepared.pdf"), 17);
            doc.Shapes["Picture 7"].WrapFormat.Type = 0;
            Grade("New project: Q8 passes after changing to Square", 1, 8, true, (object)doc);
            doc.Save();
            using var resumed = new StudyPracticeSession(exam, new StudyLaunchOptions { LauncherFactory = () => new RecordingLauncher(), ResumeDocuments = new Dictionary<string, string> { [exam.Id] = files.Document } });
            resumed.Open(exam);
            Check("Resuming does not reset the student's completed Square edit", resumed.FilesFor(exam) == files && Com.Int(doc.Shapes["Picture 7"].WrapFormat.Type) == 0);
        }
        finally { doc.Close(0); Com.Release((object)doc); }
        session.ResetProject(exam); var reset = session.FilesFor(exam);
        doc = app.Documents.Open(reset.Document, false, false, false);
        try
        {
            Check("Reset project restores Top and Bottom in a fresh copy", reset != files && Com.Int(doc.Shapes["Picture 7"].WrapFormat.Type) == 4);
            Grade("Reset project: Q8 must be redone", 1, 8, false, (object)doc);
            doc.Shapes["Picture 7"].WrapFormat.Type = 0;
            Grade("Reset project: changing to Square passes again", 1, 8, true, (object)doc);
        }
        finally { doc.Close(0); Com.Release((object)doc); }
        Check("Original supplied resource remains unchanged", originalHash.SequenceEqual(SHA256.HashData(File.ReadAllBytes(original))));
    }
    sealed class RecordingLauncher : IStudyApplicationLauncher
    {
        public void Open(Exam part, string folder, string path) { }
        public void Dispose() { }
    }
}
