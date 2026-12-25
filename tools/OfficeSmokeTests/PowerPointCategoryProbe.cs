using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using MosTrainer.Models;
using MosTrainer.Office;

internal static class PowerPointCategoryProbe
{
    public static void Run(string root)
    {
        Directory.CreateDirectory(Path.Combine(root, "artifacts", "ppt-fix-tests"));
        var exam = ExamLoader.LoadAll(Path.Combine(root, "MosTrainer", "Exams"), new List<string>()).Single(e => e.Id == "ppt-01");
        using var session = OfficeSession.Create(exam.App, exam.TemplatePath);
        session.Start();
        dynamic pres = session.Doc;
        dynamic slide = Com.Item(pres.Slides, 2);
        dynamic body = Com.Item(slide.Shapes.Placeholders, 2);
        var rows = new List<object>();
        string path = Path.Combine(Path.GetTempPath(), $"MosTrainer-probe-{Guid.NewGuid():N}.pptx");
        try
        {
            for (int type = 1; type <= 149; type++)
            {
                while (Com.Int(slide.TimeLine.MainSequence.Count) > 0) Com.Item(slide.TimeLine.MainSequence, 1).Delete();
                try
                {
                    dynamic effect = slide.TimeLine.MainSequence.AddEffect(body, type);
                    int actual = Com.Int(effect.EffectType), exit = Com.Int(effect.Exit);
                    pres.SaveCopyAs(path, 24, 0);
                    using var zip = ZipFile.OpenRead(path);
                    using var stream = zip.GetEntry("ppt/slides/slide2.xml").Open();
                    var classes = XDocument.Load(stream).Descendants().Where(n => n.Name.LocalName == "cTn" && n.Attribute("presetClass") != null).Select(n => (string)n.Attribute("presetClass")).Distinct().ToArray();
                    rows.Add(new { type, actual, exit, classes });
                }
                catch (Exception ex) { rows.Add(new { type, error = ex.Message }); }
            }
        }
        finally { File.Delete(path); }
        File.WriteAllText(Path.Combine(root, "artifacts", "ppt-fix-tests", "category-map.json"), JsonSerializer.Serialize(rows, new JsonSerializerOptions { WriteIndented = true }));
    }
}
