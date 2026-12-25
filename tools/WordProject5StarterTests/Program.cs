using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;

internal static class Program
{
    static string Root, Output;
    static int Failed;
    static readonly List<object> Results = new();
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        Root = Path.GetFullPath(args[0]);
        string folder = Path.Combine(Root, "MosTrainer/Exams/mos-2019/word/practice/project-05");
        string original = Path.Combine(folder, "Resources/Word - Project 05.docx");
        string starter = Path.Combine(folder, "Starter/Word - Project 05.docx");
        byte[] hash = SHA256.HashData(File.ReadAllBytes(original));
        WordPracticeStarter.CreatePurposeExercise(original, starter);
        if (args.Contains("--prepare")) { Console.WriteLine(starter); return 0; }
        Output = Path.Combine(Root, "artifacts/word-project5-starter", Guid.NewGuid().ToString("N")); Directory.CreateDirectory(Output);
        Check("Original resource remains byte-for-byte unchanged", hash.SequenceEqual(SHA256.HashData(File.ReadAllBytes(original))));
        using (var sourceZip = ZipFile.OpenRead(original))
        using (var starterZip = ZipFile.OpenRead(starter))
        {
            Check("All original package parts retained", sourceZip.Entries.Select(e => e.FullName).SequenceEqual(starterZip.Entries.Select(e => e.FullName)));
            var changed = sourceZip.Entries.Where(e => !Bytes(e).SequenceEqual(Bytes(starterZip.GetEntry(e.FullName)))).Select(e => e.FullName).ToList();
            Check("Only document and numbering parts changed", changed.Order().SequenceEqual(new[] { "word/document.xml", "word/numbering.xml" }));
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            var before = Xml(sourceZip, "word/document.xml"); var after = Xml(starterZip, "word/document.xml");
            foreach (var element in before.Descendants(w + "numId").Concat(after.Descendants(w + "numId"))) element.SetAttributeValue(w + "val", "normalised");
            var heading = after.Descendants(w + "p").Single(p => string.Concat(p.Descendants(w + "t").Select(t => t.Value)) == "founder information");
            Check("Founder heading explicitly disables inherited KeepWithNext", (string)heading.Element(w + "pPr").Element(w + "keepNext").Attribute(w + "val") == "0");
            heading.Element(w + "pPr").Element(w + "keepNext").Remove();
            after.Descendants(w + "t").Single(t => t.Value == "Signature by:").Value = "Signature by: (Signature1)";
            Check("All unrelated text, layout, images and formatting retained", XNode.DeepEquals(before, after));
        }
        var errors = new List<string>(); var bank = ExamLoader.LoadAll(Path.Combine(Root, "MosTrainer/Exams"), errors);
        var exam = bank.Single(e => e.Id == "mos-2019-word-practice-05");
        Check("Exam selects the adapted starter", errors.Count == 0 && Path.GetFullPath(exam.TemplatePath) == Path.GetFullPath(starter));
        var work = StudyWorkspace.Create(exam, outputRoot: Path.Combine(Output, "work"));
        Check("New attempt starts from adapted file", File.ReadAllBytes(work.Document).SequenceEqual(File.ReadAllBytes(starter)));
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        if (Com.Int(app.Documents.Count) != 0) throw new Exception("Requires an owned, empty Word instance.");
        app.DisplayAlerts = 0; dynamic doc = null;
        try
        {
            doc = app.Documents.Open(work.Document, false, false, false);
            for (int i = 0; i < exam.Tasks.Count; i++) GradeAt($"Unchanged starter does not pass question {i + 1}", false, i, exam, (object)doc);
            Check("Starter is 1,2,3 in both columns", Values((object)doc).SequenceEqual(new[] { 1, 2, 3, 1, 2, 3 }));
            Grade("Unchanged starter does not pass question 2", false, exam, (object)doc);
            doc.Repaginate(); int originalPages = Com.Int((object)doc.ComputeStatistics(2));
            doc.ExportAsFixedFormat(Path.Combine(Output, "starter.pdf"), 17);
            RenderPages((object)doc);
            dynamic right = doc.Tables[1].Cell(1, 2).Range.Duplicate; right.End--;
            // The two columns are table cells. Set the right-hand list's next
            // value explicitly, as with Set Numbering Value, without touching
            // the preceding cell's numbering or any paragraph text.
            right.ListFormat.ListTemplate.ListLevels[1].StartAt = 4;
            Check("Setting the second-column continuation to 4 produces 1 through 6", Values((object)doc).SequenceEqual(Enumerable.Range(1, 6)), string.Join(",", Values((object)doc)));
            Grade("Correct continuation passes question 2", true, exam, (object)doc);
            doc.Repaginate(); Check("Numbering edit preserves page count", Com.Int((object)doc.ComputeStatistics(2)) == originalPages);
            doc.Save(); string saved = Com.Str((object)doc.FullName); doc.Close(0); Com.Release((object)doc); doc = null;
            using (var reader = new OfficeSubmissionReader()) Grade("Saved answer also passes read-only grading", true, exam, reader.Open(exam, saved));
            using var session = new StudyPracticeSession(exam, new StudyLaunchOptions { WorkspaceRoot = Path.Combine(Output, "reset"), CheckpointRoot = Path.Combine(Output, "checkpoints"), LauncherFactory = () => new FakeLauncher() });
            session.Open(exam); var old = session.FilesFor(exam); File.Copy(saved, old.Document, true);
            session.ResetProject(exam); var fresh = session.FilesFor(exam);
            Check("Reset creates another copy of the incorrect starter", old.Document != fresh.Document && File.ReadAllBytes(fresh.Document).SequenceEqual(File.ReadAllBytes(starter)));
            doc = app.Documents.Open(fresh.Document, false, true, false);
            Check("Reset restores right column to 1,2,3", Values((object)doc).SequenceEqual(new[] { 1, 2, 3, 1, 2, 3 }));
            Grade("Reset answer does not pass before editing", false, exam, (object)doc);
            GradeAt("Reset also restores unsolved KeepWithNext", false, 3, exam, (object)doc);
            doc.Close(0); Com.Release((object)doc); doc = null;
            RequirementChecks((object)app, work.Document, exam);
        }
        catch (Exception ex) { Failed++; Console.WriteLine(ex); }
        finally { if (doc != null) { doc.Close(0); Com.Release((object)doc); } app.Quit(0); Com.Release((object)app); }
        File.WriteAllText(Path.Combine(Output, "results.json"), JsonSerializer.Serialize(new { failures = Failed, results = Results }, new JsonSerializerOptions { WriteIndented = true }));
        Console.WriteLine($"DONE {Results.Count} checks; {Failed} failures. {Output}"); return Failed == 0 ? 0 : 1;
    }
    static int[] Values(object document)
    {
        dynamic table = ((dynamic)document).Tables[1]; var values = new List<int>();
        for (int column = 1; column <= 2; column++) foreach (dynamic p in table.Cell(1, column).Range.Paragraphs) values.Add(Com.Int((object)p.Range.ListFormat.ListValue));
        return values.ToArray();
    }
    static void RenderPages(object document)
    {
        dynamic doc = document;
        doc.ActiveWindow.View.Type = 3;
        int count = Com.Int((object)doc.ComputeStatistics(2));
        for (int i = 1; i <= count; i++)
        {
            dynamic page = doc.ActiveWindow.Panes[1].Pages[i];
            byte[] data = (byte[])page.EnhMetaFileBits;
            using var stream = new MemoryStream(data);
            using var metafile = new System.Drawing.Imaging.Metafile(stream);
            using var bitmap = new Bitmap((int)Math.Ceiling(Com.Dbl((object)page.Width) * 2), (int)Math.Ceiling(Com.Dbl((object)page.Height) * 2));
            using (var graphics = Graphics.FromImage(bitmap)) { graphics.Clear(Color.White); graphics.DrawImage(metafile, new Rectangle(0, 0, bitmap.Width, bitmap.Height)); }
            bitmap.Save(Path.Combine(Output, $"page-{i}.png"));
        }
        Check("Every page rendered with Word's own layout", Directory.EnumerateFiles(Output, "page-*.png").Count() == count);
    }
    static XDocument Xml(ZipArchive zip, string name) { using var stream = zip.GetEntry(name).Open(); return XDocument.Load(stream, LoadOptions.PreserveWhitespace); }
    static byte[] Bytes(ZipArchiveEntry entry) { using var stream = entry.Open(); using var memory = new MemoryStream(); stream.CopyTo(memory); return memory.ToArray(); }
    static void Grade(string name, bool expected, Exam exam, object doc) { var result = Grader.CheckQuestion(1, exam.Tasks[1], doc); Check(name, result.Passed == expected, result.Message); }
    static void GradeAt(string name, bool? expected, int index, Exam exam, object doc) { var result = Grader.CheckQuestion(index, exam.Tasks[index], doc); Check(name, result.Passed == expected, result.Message); }
    static dynamic Find(dynamic doc, string text) { dynamic r = doc.Content.Duplicate; r.Find.ClearFormatting(); r.Find.Text = text; r.Find.Wrap = 0; if (!Com.True(r.Find.Execute())) throw new Exception("Missing " + text); return r; }
    static void RequirementChecks(object application, string file, Exam exam)
    {
        dynamic app = application;
        void Fixture(Action<object> action)
        {
            dynamic d = app.Documents.Open(file, false, false, false);
            try { action((object)d); } finally { d.Close(0); Com.Release((object)d); }
        }
        void Columns(dynamic d, string first = "Welcome to website", string last = "The website contains", float spacing = 28.8f)
        {
            int end = Com.Int(Find(d, last).Paragraphs[1].Range.End);
            d.Range(end, end).InsertBreak(3);
            int start = Com.Int(Find(d, first).Paragraphs[1].Range.Start);
            d.Range(start, start).InsertBreak(3);
            dynamic columns = Find(d, first).Sections[1].PageSetup.TextColumns;
            columns.SetCount(2); columns.EvenlySpaced = -1; columns.Spacing = spacing;
        }
        Fixture(value => {
            dynamic d = value;
            d.Content.ParagraphFormat.LineSpacingRule = 5; d.Content.ParagraphFormat.LineSpacing = 16.8f;
            GradeAt("Whole body 1.4 lines passes", true, 0, exam, value);
            Find(d, "Moreover, students").ParagraphFormat.LineSpacingRule = 0;
            GradeAt("One paragraph with wrong spacing fails", false, 0, exam, value);
        });
        Fixture(value => {
            dynamic d = value; Columns(d);
            GradeAt("Exactly four paragraphs in two columns passes", true, 2, exam, value);
            bool saved = Com.True(d.Saved); string xml = Com.Str(d.WordOpenXML);
            GradeAt("Repeated column grading passes", true, 2, exam, value);
            string afterXml = Com.Str(d.WordOpenXML);
            Check("Column grading leaves document unmodified", saved == Com.True(d.Saved) && XNode.DeepEquals(StableXml(xml), StableXml(afterXml)));
            d.SaveAs2(Path.Combine(Output, "columns-answer.docx"));
            Find(d, "Welcome to website").Sections[1].PageSetup.TextColumns.Spacing = 36f;
            GradeAt("Wrong column gap fails", false, 2, exam, value);
        });
        using (var reader = new OfficeSubmissionReader()) GradeAt("Saved columns pass read-only submission grading", true, 2, exam, reader.Open(exam, Path.Combine(Output, "columns-answer.docx")));
        Fixture(value => { dynamic d = value; Columns(d, last: "Moreover, students"); GradeAt("Only two of four paragraphs fails", false, 2, exam, value); });
        Fixture(value => { dynamic d = value; Columns(d, first: "Introduce about TinHocCanTho"); GradeAt("Columns including title fails", false, 2, exam, value); });
        Fixture(value => { dynamic d = value; foreach (dynamic s in d.Sections) { s.PageSetup.TextColumns.SetCount(2); s.PageSetup.TextColumns.Spacing = 28.8f; } GradeAt("Two columns on whole document fails", false, 2, exam, value); });
        Fixture(value => { dynamic d = value; Columns(d, last: "categories:"); GradeAt("Columns spilling into picture and Categories fails", false, 2, exam, value); });
        Fixture(value => { dynamic d = value; Find(d, "Founder Information").ParagraphFormat.KeepWithNext = -1; GradeAt("KeepWithNext on Founder heading passes", true, 3, exam, value); Find(d, "Founder Information").ParagraphFormat.KeepWithNext = 0; GradeAt("Same-page appearance without KeepWithNext fails", false, 3, exam, value); });
        Fixture(value => {
            dynamic d = value; dynamic prompt = Find(d, "Signature by:");
            int at = Com.Int(prompt.End); d.Range(at, at).InsertAfter(" (Signature1)");
            GradeAt("Typed placeholder imitation fails", false, 4, exam, value);
            d.Range(at, at + 13).Delete();
            d.Fields.Add(d.Range(at, at), -1, "CITATION Signature10", false);
            GradeAt("Signature10 must not match Signature1", false, 4, exam, value);
            foreach (dynamic field in d.Fields) field.Delete();
            at = Com.Int(Find(d, "Signature by:").End);
            d.Fields.Add(d.Range(at, at), -1, "CITATION Signature1", false);
            GradeAt("Real citation immediately after prompt passes", true, 4, exam, value);
            d.Bibliography.Sources.Add("<b:Source xmlns:b=\"http://schemas.openxmlformats.org/officeDocument/2006/bibliography\"><b:Tag>Signature1</b:Tag><b:SourceType>Book</b:SourceType><b:Title>Authored source</b:Title></b:Source>");
            GradeAt("An authored source is not a placeholder", false, 4, exam, value);
        });
        Fixture(value => {
            dynamic d = value; int at = Com.Int(Find(d, "Signature by:").End);
            d.Range(at, at).InsertAfter(" unrelated words ");
            at += 17; d.Fields.Add(d.Range(at, at), -1, "CITATION Signature1", false);
            GradeAt("Citation separated from prompt by other words fails", false, 4, exam, value);
        });
        Fixture(value => { dynamic d = value; foreach (dynamic c in d.Comments) c.Done = true; GradeAt("Resolve existing Founder comment passes", true, 5, exam, value); d.DeleteAllComments(); GradeAt("Deleting comment does not count as resolving", false, 5, exam, value); });
        Fixture(value => {
            dynamic d = value; d.Repaginate(); dynamic anchor = d.GoTo(1, 1, 2);
            dynamic shape = d.Shapes.AddShape(102, 100f, 600f, 240f, 80f, anchor);
            shape.RelativeVerticalPosition = 1; shape.Top = 600f;
            shape.TextFrame.TextRange.Text = "Congratulation!"; shape.WrapFormat.Type = 3;
            GradeAt("Horizontal Scroll in front of text fails", false, 6, exam, value);
            shape.WrapFormat.Type = 0;
            GradeAt("Square below body on page two passes automatically", true, 6, exam, value);
            shape.Top = 10f;
            GradeAt("Shape at top of page two fails", false, 6, exam, value);
            shape.Top = 820f;
            GradeAt("Shape extending beyond page two fails", false, 6, exam, value);
            shape.RelativeVerticalPosition = 0; shape.Top = 528f;
            GradeAt("Equivalent position relative to margin passes", true, 6, exam, value);
            shape.RelativeVerticalPosition = 1; shape.Top = -999997f;
            GradeAt("Bottom alignment relative to page passes", true, 6, exam, value);
            shape.Top = 600f;
            d.SaveAs2(Path.Combine(Output, "shape-answer.docx"));
            string xml = Com.Str(d.WordOpenXML); bool saved = Com.True(d.Saved);
            GradeAt("Repeated shape grading passes", true, 6, exam, value);
            Check("Shape grading preserves saved state and document content", saved == Com.True(d.Saved) && XNode.DeepEquals(StableXml(xml), StableXml(Com.Str(d.WordOpenXML))));
            shape.TextFrame.TextRange.Text = "Extra Congratulation!";
            GradeAt("Extra shape text fails", false, 6, exam, value);
            shape.TextFrame.TextRange.Text = "Congratulation!"; shape.AutoShapeType = 101;
            GradeAt("Vertical Scroll fails", false, 6, exam, value);
        });
        using (var reader = new OfficeSubmissionReader()) GradeAt("Saved shape passes read-only submission grading", true, 6, exam, reader.Open(exam, Path.Combine(Output, "shape-answer.docx")));
        Fixture(value => {
            dynamic d = value; dynamic anchor = d.Range(d.Content.End - 1, d.Content.End - 1);
            dynamic shape = d.Shapes.AddShape(102, 100f, 40f, 240f, 80f, anchor);
            shape.TextFrame.TextRange.Text = "Congratulation!"; shape.WrapFormat.Type = 0;
            shape.RelativeVerticalPosition = 2; shape.Top = 40f;
            GradeAt("Shape relative to final blank paragraph passes", true, 6, exam, value);
            shape.Top = -200f;
            GradeAt("Paragraph-relative shape moved above body fails", false, 6, exam, value);
        });
        Fixture(value => { dynamic d = value; dynamic shape = d.Shapes.AddShape(102, 100f, 400f, 240f, 80f, d.Range(0, 0)); shape.TextFrame.TextRange.Text = "Congratulation!"; shape.WrapFormat.Type = 0; GradeAt("Correct shape on page one fails", false, 6, exam, value); });
        Fixture(value => {
            dynamic d = value;
            foreach (dynamic s in d.Sections) foreach (dynamic collection in new object[] { s.Headers, s.Footers }) foreach (dynamic hf in collection) { while (Com.Int(hf.Shapes.Count) > 0) hf.Shapes[1].Delete(); hf.Range.Delete(); }
            GradeAt("Remove all headers footers watermarks passes", true, 7, exam, value);
            d.Sections[1].Footers[1].Range.Text = "Remaining footer";
            GradeAt("Remaining footer fails", false, 7, exam, value);
        });
    }
    static XDocument StableXml(string value)
    {
        var xml = XDocument.Parse(value);
        // Word regenerates IDs for empty note separators and edit-session IDs
        // on each WordOpenXML export, even without a grading call.
        foreach (var attr in xml.Descendants().Attributes().Where(a => a.Name.LocalName.StartsWith("rsid") || a.Name.LocalName == "paraId" || a.Name.LocalName == "textId").ToList()) attr.Remove();
        foreach (var element in xml.Descendants().Where(e => e.Name.LocalName == "rsids").ToList()) element.Remove();
        return xml;
    }
    static void Check(string name, bool passed, string message = "") { Results.Add(new { name, passed, message }); if (!passed) Failed++; Console.WriteLine($"{(passed ? "OK" : "FAIL")} {name}: {message}"); }
    sealed class FakeLauncher : IStudyApplicationLauncher
    {
        public void Open(Exam part, string folder, string document) { }
        public void Dispose() { }
    }
}
