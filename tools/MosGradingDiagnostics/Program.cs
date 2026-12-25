using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.Encodings.Web;
using MosTrainer.Models;
using MosTrainer.Grading;
using MosTrainer.Office;

internal static class Program
{
    [DllImport("oleaut32.dll", PreserveSig=false)] static extern void GetActiveObject(ref Guid clsid, IntPtr reserved, [MarshalAs(UnmanagedType.IUnknown)] out object app);
    [STAThread] static int Main(string[] args)
    {
        Console.OutputEncoding=System.Text.Encoding.UTF8;
        string root=Path.GetFullPath(args[0]), id=args.Length>1?args[1]:"mos-2019-word-practice-01";
        var errors=new List<string>(); var exam=ExamLoader.LoadAll(Path.Combine(root,"MosTrainer","Exams"),errors).Single(e=>e.Id==id);
        var guid=Type.GetTypeFromProgID("Word.Application").GUID;GetActiveObject(ref guid,IntPtr.Zero,out object running);
        dynamic app=running;
        var reports=new List<object>();
        foreach(dynamic doc in app.Documents)
        {
            string path=Com.Str((object)doc.FullName);
            if(!path.Contains("MOS Trainer",StringComparison.OrdinalIgnoreCase)||!path.Contains(id,StringComparison.OrdinalIgnoreCase))continue;
            bool saved=Com.True((object)doc.Saved);
            var results=exam.Tasks.Select((task,i)=> {var r=Grader.CheckQuestion(i,task,(object)doc);return new{question=i+1,task.Text,r.Passed,r.Message};}).ToList();
            var paragraphs=new List<object>();
            foreach(dynamic p in doc.Content.Paragraphs)
            {
                string text=Com.Str((object)p.Range.Text);
                if(text.Contains("Banksianae")||Com.Int((object)p.Range.ListFormat.ListType)!=0)
                    paragraphs.Add(new{text,start=Com.Int((object)p.Range.Start),list=Com.Int((object)p.Range.ListFormat.ListType),left=Com.Dbl((object)p.Range.ParagraphFormat.LeftIndent),first=Com.Dbl((object)p.Range.ParagraphFormat.FirstLineIndent)});
            }
            var notes=new List<object>();foreach(dynamic note in doc.Footnotes){int at=Com.Int((object)note.Reference.Start);notes.Add(new{text=Com.Str((object)note.Range.Text),at,before=Com.Str((object)doc.Range(Math.Max(0,at-45),at).Text)});}
            var shapes=new List<object>();foreach(dynamic s in doc.Shapes)shapes.Add(new{name=Com.Str((object)s.Name),type=Com.Int((object)s.Type),anchor=Com.Int((object)s.Anchor.Start),wrap=Com.Int((object)s.WrapFormat.Type)});
            var inline=new List<object>();foreach(dynamic s in doc.InlineShapes){string xml="",error="";try{xml=Com.Str((object)s.Range.WordOpenXML);}catch(Exception ex){error=ex.Message;}inline.Add(new{type=Com.Int((object)s.Type),start=Com.Int((object)s.Range.Start),names=xml.Length>0?System.Xml.Linq.XDocument.Parse(xml).Descendants().Where(e=>e.Name.LocalName=="docPr").Select(e=>e.Attribute("name")?.Value).ToArray():Array.Empty<string>(),error});}
            reports.Add(new{path,saved,savedAfter=Com.True((object)doc.Saved),results,paragraphs,notes,shapes,inline});
            string output=Path.Combine(root,"artifacts","grading-repair");Directory.CreateDirectory(output);
            File.WriteAllText(Path.Combine(output,"current-word.xml"),Com.Str((object)doc.WordOpenXML));
        }
        string json=JsonSerializer.Serialize(reports,new JsonSerializerOptions{WriteIndented=true,Encoder=JavaScriptEncoder.UnsafeRelaxedJsonEscaping});
        Directory.CreateDirectory(Path.Combine(root,"artifacts","grading-repair"));File.WriteAllText(Path.Combine(root,"artifacts","grading-repair","current-word.json"),json);
        Console.WriteLine(json);
        // These are references to the user's live application: never Close, Quit, Save or Activate.
        return reports.Count>0?0:1;
    }
}
