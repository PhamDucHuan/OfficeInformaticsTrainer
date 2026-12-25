using System.Text.Json;
using System.Xml.Linq;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;
using MosTrainer.UI;

internal static class Program
{
    static string Root, Output;
    static List<Exam> Bank;
    static readonly List<object> Results = new();
    static int Failed;
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
#if !NETFRAMEWORK
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
#endif
        Application.EnableVisualStyles();
        Root = Path.GetFullPath(args[0]);
        Output = Path.Combine(Root, "artifacts", "word-project34", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Output);
        Bank = ExamLoader.LoadAll(Path.Combine(Root, "MosTrainer", "Exams"), new List<string>());
        if (args.Contains("--layout-only"))
        {
            Layout(null);
            File.WriteAllText(Path.Combine(Output, "results.json"), JsonSerializer.Serialize(new { failures = Failed, results = Results }, new JsonSerializerOptions { WriteIndented = true }));
            Console.WriteLine($"DONE {Results.Count} checks; {Failed} failures. {Output}");
            return Failed == 0 ? 0 : 1;
        }
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        if (Com.Int(app.Documents.Count) != 0) throw new Exception("Tests require an owned, empty Word instance.");
        app.DisplayAlerts = 0;
        try
        {
            if (args.Contains("--probe")) Probe(app);
            else RunTests(app);
        }
        catch (Exception ex) { Failed++; Console.WriteLine(ex); }
        finally { app.Quit(0); Com.Release((object)app); }
        File.WriteAllText(Path.Combine(Output, "results.json"), JsonSerializer.Serialize(new { failures = Failed, results = Results }, new JsonSerializerOptions { WriteIndented = true }));
        Console.WriteLine($"DONE {Results.Count} checks; {Failed} failures. {Output}");
        return Failed == 0 ? 0 : 1;
    }
    static Exam Project(int number) => Bank.Single(e => e.Id == $"mos-2019-word-practice-{number:00}");
    static dynamic Open(dynamic app, int number, string suffix)
    {
        string copy = Path.Combine(Output, $"Project{number}-{suffix}.docx");
        File.Copy(Project(number).TemplatePath, copy);
        return app.Documents.Open(copy, false, false, false);
    }
    static object Find(dynamic doc, string text)
    {
        dynamic range = doc.Content.Duplicate;
        range.Find.ClearFormatting(); range.Find.Text = text; range.Find.Wrap = 0;
        if (!Com.True(range.Find.Execute())) throw new Exception("Missing text: " + text);
        return range;
    }
    static IEnumerable<object> Items(object collection)
    {
        for (int i = 1; i <= Com.Int(Com.Get(collection, "Count")); i++) yield return Com.Item(collection, i);
    }
    static void Probe(dynamic app)
    {
        dynamic doc = Open(app, 4, "probe");
        try
        {
            dynamic table = doc.Tables[1];
            table.Sort(true, "1", 2, 0, "4", 1, 0);
            Console.WriteLine("NATIVE SORT " + string.Join(" | ", Items((object)table.Rows).Skip(1).Select(r => Com.Str(((dynamic)r).Cells[1].Range.Text).Trim('\r','\a') + ":" + Com.Str(((dynamic)r).Cells[4].Range.Text).Trim('\r','\a'))));
            Console.WriteLine("SORT GRADE " + Grader.CheckQuestion(0, Project(4).Tasks[0], (object)doc).Message);
            dynamic model = doc.Shapes.Add3DModel(Path.Combine(Project(4).ResourcesPath, "3D Objects", "Glasses.obj"), false, true, 0, 0, 200, 100);
            Console.WriteLine("MODEL " + model.Name + " type=" + model.Type);
            dynamic inline = model.ConvertToInlineShape();
            Console.WriteLine("INLINE MODEL type=" + inline.Type);
            File.WriteAllText(Path.Combine(Output, "model.xml"), Com.Str((object)doc.WordOpenXML));
            doc.Save();
        }
        finally { doc.Close(0); Com.Release((object)doc); }
        doc = Open(app, 3, "probe");
        try
        {
            dynamic smart = Items((object)doc.InlineShapes).Concat(Items((object)doc.Shapes)).First(s => { try { return Com.True(((dynamic)s).HasSmartArt); } catch { return false; } });
            Console.WriteLine("SMART reverse=" + smart.SmartArt.Reverse + " layout=" + smart.SmartArt.Layout.Id);
            foreach (dynamic node in smart.SmartArt.AllNodes) Console.WriteLine("NODE " + node.TextFrame2.TextRange.Text + " left=" + node.Shapes[1].Left + " top=" + node.Shapes[1].Top);
            File.WriteAllText(Path.Combine(Output, "smart-original.xml"), Com.Str((object)doc.WordOpenXML));
            smart.SmartArt.Reverse = -1;
            File.WriteAllText(Path.Combine(Output, "smart-reversed.xml"), Com.Str((object)doc.WordOpenXML));
            doc.Bibliography.Sources.Add("<b:Source xmlns:b=\"http://schemas.openxmlformats.org/officeDocument/2006/bibliography\"><b:Tag>MOS</b:Tag><b:SourceType>Misc</b:SourceType></b:Source>");
            dynamic range = Find(doc, "MOS is the only justification"); range = range.Paragraphs[1].Range.Duplicate; range.End--; range.Collapse(0);
            doc.Fields.Add(range, -1, "CITATION MOS \\l 1033", true);
            File.WriteAllText(Path.Combine(Output, "citation.xml"), Com.Str((object)doc.WordOpenXML));
            foreach(dynamic source in doc.Bibliography.Sources) Console.WriteLine("SOURCE " + source.XML);
        }
        finally { doc.Close(0); Com.Release((object)doc); }
    }
    static void Record(string name, bool passed, string message = "")
    {
        Results.Add(new { name, passed, message }); if (!passed) Failed++;
        Console.WriteLine($"{(passed ? "OK" : "FAIL")} {name}: {message}");
    }
    static void Grade(string name, bool expected, int project, int question, object doc)
    {
        var result = Grader.CheckQuestion(question - 1, Project(project).Tasks[question - 1], doc);
        Record(name, result.Passed == expected, result.Message);
    }
    static object Smart(object document) => Items((object)((dynamic)document).InlineShapes).Concat(Items((object)((dynamic)document).Shapes))
        .Single(s => { try { return Com.True(((dynamic)s).HasSmartArt); } catch { return false; } });
    static object Picture(object document, string name)
    {
        dynamic doc = document;
        foreach (dynamic shape in doc.Shapes) if (Com.Str((object)shape.Name) == name) return shape;
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        var drawings = XDocument.Parse(Com.Str((object)doc.WordOpenXML)).Descendants(w + "body").Single().Descendants(wp + "inline").Where(e => !e.Ancestors(w + "txbxContent").Any()).ToList();
        int index = drawings.FindIndex(d => (string)d.Element(wp + "docPr")?.Attribute("name") == name);
        return Items((object)doc.InlineShapes).Where(s => Com.Int(((dynamic)s).Type) is 3 or 4 or >= 12).ElementAt(index);
    }
    static object Citation(object document, string text, int paragraph, string tag, bool middle = false)
    {
        dynamic doc = document, range = Find(doc, text);
        range = range.Paragraphs[1].Range.Duplicate; range.End--;
        if (middle) range.End = range.Start + 10;
        range.Collapse(0);
        return doc.Fields.Add(range, -1, "CITATION " + tag + " \\l 1033", true);
    }
    static void RunTests(dynamic app)
    {
        dynamic doc = Open(app, 3, "answers");
        try
        {
            Grade("P3 C4: absent citation", false, 3, 4, (object)doc);
            dynamic field = Citation((object)doc, "MOS is the only justification", 2, "MOS2");
            Grade("P3 C4: MOS2 is not MOS", false, 3, 4, (object)doc); field.Delete();
            field = Citation((object)doc, "MOS is an acronym", 1, "MOS");
            Grade("P3 C4: citation in first paragraph", false, 3, 4, (object)doc); field.Delete();
            field = Citation((object)doc, "MOS is the only justification", 2, "MOS", true);
            Grade("P3 C4: citation in middle of second paragraph", false, 3, 4, (object)doc); field.Delete();
            doc.Bibliography.Sources.Add("<b:Source xmlns:b=\"http://schemas.openxmlformats.org/officeDocument/2006/bibliography\"><b:Tag>MOS</b:Tag><b:SourceType>Misc</b:SourceType></b:Source>");
            field = Citation((object)doc, "MOS is the only justification", 2, "MOS");
            Grade("P3 C4: MOS placeholder at correct paragraph end", true, 3, 4, (object)doc);
            dynamic smart = Smart((object)doc);
            smart.SmartArt.Reverse = -1;
            Grade("P3 C5: right-to-left display", false, 3, 5, (object)doc);
            smart.SmartArt.Reverse = 0;
            Grade("P3 C5: rendered left-to-right Office versions", true, 3, 5, (object)doc);
            string original = Com.Str((object)smart.SmartArt.AllNodes[1].TextFrame2.TextRange.Text);
            smart.SmartArt.AllNodes[1].TextFrame2.TextRange.Text = "Office 2021";
            Grade("P3 C5: wrong version text", false, 3, 5, (object)doc);
            smart.SmartArt.AllNodes[1].TextFrame2.TextRange.Text = original;
            Layout((object)doc);
            doc.Save(); string path = Com.Str((object)doc.FullName); doc.Close(0); Com.Release((object)doc); doc = null;
            using var reader = new OfficeSubmissionReader();
            object saved = reader.Open(Project(3), path);
            Grade("P3 C4: saved, read-only submission", true, 3, 4, saved);
            Grade("P3 C5: saved, read-only submission", true, 3, 5, saved);
        }
        finally { if (doc != null) { doc.Close(0); Com.Release((object)doc); } }
        doc = Open(app, 3, "authored-source");
        try
        {
            doc.Bibliography.Sources.Add("<b:Source xmlns:b=\"http://schemas.openxmlformats.org/officeDocument/2006/bibliography\"><b:Tag>MOS</b:Tag><b:SourceType>Book</b:SourceType><b:Title>Filled source</b:Title></b:Source>");
            Citation((object)doc, "MOS is the only justification", 2, "MOS");
            Grade("P3 C4: authored source is not a placeholder", false, 3, 4, (object)doc);
        }
        finally { doc.Close(0); Com.Release((object)doc); }
        doc = Open(app, 4, "answers");
        try
        {
            dynamic table = doc.Tables[1];
            Grade("P4 C1: original unsorted table", false, 4, 1, (object)doc);
            table.Sort(true, "1", 2, 0, "4", 1, 0);
            Grade("P4 C1: actual Word Date + Number sort", true, 4, 1, (object)doc);
            table.Sort(true, "1", 2, 0, "4", 1, 1);
            Grade("P4 C1: descending scores in a date group", false, 4, 1, (object)doc);
            var rows = Items((object)table.Rows).Skip(1).Select(r => Items((object)((dynamic)r).Cells).Select(c => Com.Str((object)((dynamic)c).Range.Text).Trim('\r','\a')).ToArray()).ToList();
            var sorted = rows.OrderBy(r => DateTime.ParseExact(r[0], "dd/MM/yyyy", System.Globalization.CultureInfo.InvariantCulture)).ThenBy(r => int.Parse(r[3])).ToList();
            for (int row = 0; row < sorted.Count; row++) for (int col = 0; col < 4; col++) table.Cell(row + 2, col + 1).Range.Text = sorted[row][col];
            Grade("P4 C1: chronological day/month sort", true, 4, 1, (object)doc);
            string old = Com.Str((object)table.Cell(2, 4).Range.Text).Trim('\r','\a'); table.Cell(2, 4).Range.Text = "1";
            Grade("P4 C1: edited score cannot bypass sort", false, 4, 1, (object)doc); table.Cell(2, 4).Range.Text = old;
            Grade("P4 C4: original certificate has no Pencil Sketch", false, 4, 4, (object)doc);
            dynamic other = Picture((object)doc, "Picture 5"), certificate = Picture((object)doc, "Picture 7");
            other.Fill.PictureEffects.Insert(21);
            Grade("P4 C4: Pencil Sketch on other picture", false, 4, 4, (object)doc);
            certificate.Fill.PictureEffects.Insert(20);
            Grade("P4 C4: Pencil Grayscale is not Pencil Sketch", false, 4, 4, (object)doc);
            certificate.Fill.PictureEffects.Delete(1); certificate.Fill.PictureEffects.Insert(21);
            Grade("P4 C4: Pencil Sketch on certificate", true, 4, 4, (object)doc);
            Grade("P4 C3: picture is not a 3D model", false, 4, 3, (object)doc);
            dynamic model = doc.Shapes.Add3DModel(Path.Combine(Project(4).ResourcesPath, "3D Objects", "Glasses.obj"), false, true, 0, 0, 200, 100);
            Grade("P4 C3: correct Glasses but floating", false, 4, 3, (object)doc);
            dynamic inline = model.ConvertToInlineShape();
            Grade("P4 C3: actual Glasses in line with text", true, 4, 3, (object)doc);
            inline.Width = 240;
            Grade("P4 C3: resizing Glasses preserves identity", true, 4, 3, (object)doc);
            // Inserting another drawing must not disturb certificate identification.
            Grade("P4 C4: certificate effect after adding 3D model", true, 4, 4, (object)doc);
            doc.Save(); string path = Com.Str((object)doc.FullName); doc.Close(0); Com.Release((object)doc); doc = null;
            using var reader = new OfficeSubmissionReader(); object saved = reader.Open(Project(4), path);
            foreach (int q in new[] { 1, 3, 4 }) Grade($"P4 C{q}: saved, read-only submission", true, 4, q, saved);
        }
        finally { if (doc != null) { doc.Close(0); Com.Release((object)doc); } }
        doc = Open(app, 4, "wrong-model");
        try
        {
            string wrong = Path.Combine(Output, "Glasses.obj");
            File.WriteAllText(wrong, "o Glasses\nv 0 0 0\nv 1 0 0\nv 0 1 0\nv 0 0 1\nf 1 2 3\nf 1 2 4\nf 1 3 4\nf 2 3 4\n");
            dynamic model = doc.Shapes.Add3DModel(wrong, false, true, 0, 0, 200, 100); model.ConvertToInlineShape();
            Grade("P4 C3: different model renamed Glasses.obj", false, 4, 3, (object)doc);
            doc.Tables[1].Rows[2].Delete();
            Grade("P4 C1: deleting a source row", false, 4, 1, (object)doc);
        }
        finally { doc.Close(0); Com.Release((object)doc); }
    }
    static IEnumerable<Control> Controls(Control root)
    {
        foreach (Control c in root.Controls) { yield return c; foreach (var child in Controls(c)) yield return child; }
    }
    static void Layout(object document)
    {
        var project = Project(3); var launcher = new Launcher { Document = document };
        using var form = new StudyProjectForm(new[] { project }, project, true, launchOptions: new StudyLaunchOptions { LauncherFactory = () => launcher, WorkspaceRoot = Path.Combine(Output, "ui"), CheckpointRoot = Path.Combine(Output, "checkpoints") });
        form.Show(); Application.DoEvents();
        var question = Controls(form).OfType<Button>().Single(b => b.AccessibleName == "Câu 4"); question.PerformClick(); Application.DoEvents();
        var text = Controls(form).OfType<RichTextBox>().Single();
        var promptBefore = text.RectangleToScreen(text.ClientRectangle);
        var before = form.Bounds; var officeBefore = launcher.Bounds; int arrangeCalls = launcher.ArrangeCalls;
        var check = Controls(form).OfType<Button>().Single(b => b.AccessibleName == "Chấm câu này"); check.PerformClick(); Application.DoEvents();
        Record("UI: grading does not change task-panel bounds", before == form.Bounds);
        Record("UI: grading does not shrink the Office window", officeBefore == launcher.Bounds);
        Record("UI: grading does not rearrange the Office window", arrangeCalls == launcher.ArrangeCalls);
        var feedback = Controls(form).OfType<Label>().Single(c => c.AccessibleName == "Kết quả kiểm tra câu");
        Record("UI: grading feedback is visible within fixed panel", feedback.Visible && feedback.Height > 0 && form.RectangleToScreen(form.ClientRectangle).Contains(feedback.RectangleToScreen(feedback.ClientRectangle)));
        Record("UI: grading does not consume any prompt space", text.RectangleToScreen(text.ClientRectangle) == promptBefore);
        Record("UI: feedback is plain text in the existing status line", feedback.Parent.AccessibleName != "Vùng đề bài" && !Controls(form).OfType<TextBox>().Any(c => c.AccessibleName == "Kết quả kiểm tra câu") && feedback.AutoEllipsis);
        Record("UI: question remains visible with scrolling", text.Visible && text.Height >= text.Font.Height);
        CheckQuestionRegions(form, text, feedback, "first check");
        for (int pass = 0; pass < 3; pass++)
        {
            Controls(form).OfType<Button>().Single(b => b.AccessibleName == "Câu 5").PerformClick(); Application.DoEvents();
            check.PerformClick(); Application.DoEvents();
            question.PerformClick(); Application.DoEvents();
            check.PerformClick(); Application.DoEvents();
        }
        CheckQuestionRegions(form, text, feedback, "after switching and grading repeatedly");
        Controls(form).OfType<Button>().Single(b => b.Text == "Xem hướng dẫn").PerformClick(); Application.DoEvents();
        Record("UI: showing the guide keeps panel height", form.Bounds == before);
        using var bitmap = new Bitmap(form.Width, form.Height); form.DrawToBitmap(bitmap, new Rectangle(Point.Empty, form.Size)); bitmap.Save(Path.Combine(Output, "fixed-height.png"));
        var originalChecks = project.Tasks[3].Checks;
        try
        {
            project.Tasks[3].Checks = new List<JsonElement> { JsonSerializer.SerializeToElement(new { type = "manual.review", reason = string.Join(" ", Enumerable.Repeat("Thông báo đối chiếu dài vẫn phải nằm trong vùng kết quả, không được che nội dung đề.", 12)) }) };
            form.Width = Math.Min(1366, before.Width);
            var narrow = form.Bounds;
            var narrowPrompt = text.RectangleToScreen(text.ClientRectangle);
            check.PerformClick(); Application.DoEvents();
            CheckQuestionRegions(form, text, feedback, "with a long result in a narrow window");
            Record("UI: long result keeps window bounds", form.Bounds == narrow);
            Record("UI: long result preserves all prompt space", text.RectangleToScreen(text.ClientRectangle) == narrowPrompt && !feedback.Text.Contains("\n") && !feedback.Text.Contains("\r"));
            using var narrowBitmap = new Bitmap(form.Width, form.Height); form.DrawToBitmap(narrowBitmap, new Rectangle(Point.Empty, form.Size)); narrowBitmap.Save(Path.Combine(Output, "long-feedback.png"));
        }
        finally { project.Tasks[3].Checks = originalChecks; }
        form.Close();
    }
    static void CheckQuestionRegions(Form form, RichTextBox text, Label feedback, string state)
    {
        var title = Controls(form).OfType<Label>().Single(c => c.Text.StartsWith("Câu 4/"));
        var titleRect = title.RectangleToScreen(title.ClientRectangle);
        var textRect = text.RectangleToScreen(text.ClientRectangle);
        var feedbackRect = feedback.RectangleToScreen(feedback.ClientRectangle);
        Record("UI: title, prompt and feedback do not overlap " + state,
            !titleRect.IntersectsWith(textRect) && !titleRect.IntersectsWith(feedbackRect) && !textRect.IntersectsWith(feedbackRect),
            $"title={titleRect}; prompt={textRect}; feedback={feedbackRect}");
        Record("UI: prompt has at least two lines " + state, text.Height >= text.Font.Height * 2,
            $"prompt height={text.Height}; font height={text.Font.Height}");
    }
    sealed class Launcher : IStudyApplicationLauncher
    {
        public object Document; public Rectangle Bounds; public int ArrangeCalls;
        public IReadOnlyList<string> OpenDocumentPaths => Array.Empty<string>();
        public void Open(Exam part, string folder, string document) { }
        public void Arrange(Exam part, string document, Rectangle bounds, int dpi, bool activate) { Bounds = bounds; ArrangeCalls++; }
        public object GetDocument(Exam part, string document) => Document;
        public string DocumentFileName(string path) => Path.GetFileName(path);
        public void SaveDocuments(IReadOnlyDictionary<string, string> destinations) { }
        public void CloseDocuments() { }
        public void Dispose() { }
    }
}
