using System.Xml;
using System.Xml.Linq;

namespace MosTrainer.Grading;

internal static partial class Mos2016Checks
{
    // Inspect a practice export only. Never import it or change the user's Office settings.
    private static bool CheckRibbonExport(string folder, CheckArgs args)
    {
        string mode=args.Str("mode");
        string path=Path.Combine(folder,mode is "developer" or "quick" ? "Excel.exportedUI" : "Word.exportedUI");
        if (!File.Exists(path)) return false;
        try
        {
            using var reader=XmlReader.Create(path,new XmlReaderSettings
            {
                DtdProcessing=DtdProcessing.Prohibit, XmlResolver=null, MaxCharactersInDocument=2_000_000
            });
            var xml=XDocument.Load(reader);
            static string Attr(XElement e,string name) => (string)e.Attribute(name) ?? "";
            static string Id(XElement e) => (Attr(e,"idQ")+Attr(e,"idMso")).Split(':').Last();
            static bool Visible(XElement e) => Attr(e,"visible") is not ("false" or "0");
            var elements=xml.Descendants().Where(Visible).ToArray();
            if (mode=="developer") return elements.Any(e=>e.Name.LocalName=="tab" && Id(e)=="TabDeveloper" && Attr(e,"visible") is "true" or "1");
            if (mode is "qat" or "quick")
            {
                var commands=elements.Where(e=>e.Ancestors().Any(p=>p.Name.LocalName=="qat")).Select(Id).ToList();
                string[] wanted=mode=="quick" ? new[]{"FileNew","FileOpen"} :
                    args.Bool("basic")==true ? new[]{"FileSave","Undo","Redo"} : new[]{"FileSave","Undo","Redo","PrintPreviewAndPrint"};
                return wanted.All(id=>commands.Any(c=>c==id || c==id+"OrRepeat" || c==id+"Default" || c==id+"UsingBackstage"));
            }
            return elements.Any(e=>e.Name.LocalName=="tab" && Same(Attr(e,"label"),args.Str("title")) &&
                args.List("groups").All(label=>e.Elements().Any(group=>group.Name.LocalName=="group" && Visible(group) &&
                    Same(Attr(group,"label"),label) && group.Elements().Any(control=>Visible(control) && Id(control).Length>0))));
        }
        catch (XmlException) { return false; }
    }
}
