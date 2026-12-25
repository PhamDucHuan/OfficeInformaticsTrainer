#nullable enable
using System.IO.Compression;
using System.Xml.Linq;

namespace MosTrainer.Office;

/// <summary>Builds an exercise starter while retaining the supplied source file.</summary>
public static class WordPracticeStarter
{
    public static void CreateSquareExercise(string source, string destination)
    {
        source = Path.GetFullPath(source);
        destination = Path.GetFullPath(destination);
        if (source.Equals(destination, StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("The adapted starter must have a separate path.");
        using var original = ZipFile.OpenRead(source);
        var entry = original.GetEntry("word/document.xml") ?? throw new InvalidDataException("Missing Word document body.");
        XDocument xml;
        using (var stream = entry.Open()) xml = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
        XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        var pictures = xml.Descendants(wp + "anchor").Where(e => (string?)e.Element(wp + "docPr")?.Attribute("name") == "Picture 7").ToList();
        if (pictures.Count != 1) throw new InvalidDataException("Expected the original right-hand Picture 7 exactly once.");
        var wraps = pictures[0].Elements().Where(e => e.Name.Namespace == wp && e.Name.LocalName.StartsWith("wrap", StringComparison.Ordinal)).ToList();
        if (wraps.Count != 1) throw new InvalidDataException("Cannot uniquely identify the picture wrapping.");
        // Keep the anchor, image, dimensions and position; only change the initial wrap.
        wraps[0].ReplaceWith(new XElement(wp + "wrapTopAndBottom"));
        WriteStarter(original, destination, new Dictionary<string, XDocument> { ["word/document.xml"] = xml });
    }

    public static void CreateContinueNumberingExercise(string source, string destination)
        => CreatePurposeExercise(source, destination);

    public static void CreatePurposeExercise(string source, string destination)
    {
        source = Path.GetFullPath(source);
        destination = Path.GetFullPath(destination);
        if (source.Equals(destination, StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("The adapted starter must have a separate path.");
        using var original = ZipFile.OpenRead(source);
        XDocument Read(string name)
        {
            using var stream = (original.GetEntry(name) ?? throw new InvalidDataException("Missing " + name)).Open();
            return XDocument.Load(stream, LoadOptions.PreserveWhitespace);
        }
        var document = Read("word/document.xml");
        var numbering = Read("word/numbering.xml");
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        string Text(XElement paragraph) => string.Concat(paragraph.Descendants(w + "t").Select(t => t.Value));
        var first = document.Descendants(w + "p").Single(p => Text(p) == "Informatics Technology");
        var table = first.Ancestors(w + "tbl").First();
        var cells = table.Elements(w + "tr").SelectMany(row => row.Elements(w + "tc")).ToList();
        if (cells.Count != 2) throw new InvalidDataException("Expected the two Categories columns.");
        var left = cells[0].Elements(w + "p").ToList();
        var right = cells[1].Elements(w + "p").ToList();
        if (!left.Select(Text).SequenceEqual(new[] { "Informatics Technology", "Fundamental", "Graphic" }) ||
            !right.Select(Text).SequenceEqual(new[] { "Multimedia", "Web Technologies", "Application Programming" }))
            throw new InvalidDataException("The original Categories list has changed.");
        var ids = left.Concat(right).Select(p => p.Element(w + "pPr")?.Element(w + "numPr")?.Element(w + "numId")).ToList();
        if (ids.Any(id => id?.Attribute(w + "val") == null) || ids.Select(id => (string?)id!.Attribute(w + "val")).Distinct().Count() != 1)
            throw new InvalidDataException("Expected one original numbering instance across all six items.");
        var root = numbering.Root ?? throw new InvalidDataException("Missing numbering root.");
        var current = root.Elements(w + "num").Single(num => (string?)num.Attribute(w + "numId") == (string?)ids[0]!.Attribute(w + "val"));
        int nextId = root.Elements(w + "num").Max(num => (int)num.Attribute(w + "numId")!) + 1;
        string currentAbstractId = (string?)current.Element(w + "abstractNumId")?.Attribute(w + "val") ?? throw new InvalidDataException("Missing list template.");
        var template = new XElement(root.Elements(w + "abstractNum").Single(num => (string?)num.Attribute(w + "abstractNumId") == currentAbstractId));
        int nextAbstractId = root.Elements(w + "abstractNum").Max(num => (int)num.Attribute(w + "abstractNumId")!) + 1;
        template.SetAttributeValue(w + "abstractNumId", nextAbstractId);
        template.Element(w + "nsid")?.SetAttributeValue(w + "val", Guid.NewGuid().ToString("N").Substring(0, 8).ToUpperInvariant());
        root.Elements(w + "num").First().AddBeforeSelf(template);
        root.Add(new XElement(w + "num", new XAttribute(w + "numId", nextId),
            new XElement(w + "abstractNumId", new XAttribute(w + "val", nextAbstractId))));
        // Keep every paragraph, run and formatting property. Only the right
        // column gets its own list instance, starting at 1 instead of 4.
        foreach (var id in ids.Skip(3)) id!.SetAttributeValue(w + "val", nextId);
        // Heading 1 inherits KeepWithNext from the source style. Override only
        // this heading so question 4 requires an actual paragraph-format edit.
        var heading = document.Descendants(w + "p").Single(p => Text(p).Equals("founder information", StringComparison.OrdinalIgnoreCase));
        var properties = heading.Element(w + "pPr") ?? throw new InvalidDataException("Missing Founder heading properties.");
        properties.Element(w + "keepNext")?.Remove();
        var keepNext = new XElement(w + "keepNext", new XAttribute(w + "val", "0"));
        var style = properties.Element(w + "pStyle");
        if (style != null) style.AddAfterSelf(keepNext); else properties.AddFirst(keepNext);
        // The supplied file contains a typed imitation, not a CITATION field.
        // Leave the insertion prompt without an apparent pre-filled answer.
        var signature = document.Descendants(w + "p").Single(p => Text(p) == "Signature by: (Signature1)");
        var signatureText = signature.Descendants(w + "t").Single();
        signatureText.Value = "Signature by:";
        WriteStarter(original, destination, new Dictionary<string, XDocument>
            { ["word/document.xml"] = document, ["word/numbering.xml"] = numbering });
    }

    private static void WriteStarter(ZipArchive original, string destination, IReadOnlyDictionary<string, XDocument> replacements)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(destination)!);
        string temporary = destination + ".preparing-" + Guid.NewGuid().ToString("N");
        try
        {
            using (var output = ZipFile.Open(temporary, ZipArchiveMode.Create))
            {
                foreach (var item in original.Entries)
                {
                    var copy = output.CreateEntry(item.FullName, CompressionLevel.Optimal);
                    copy.LastWriteTime = item.LastWriteTime;
#if !NETFRAMEWORK
                    copy.ExternalAttributes = item.ExternalAttributes;
#endif
                    using var stream = copy.Open();
                    if (replacements.TryGetValue(item.FullName, out var xml)) xml.Save(stream, SaveOptions.DisableFormatting);
                    else { using var input = item.Open(); input.CopyTo(stream); }
                }
            }
#if NETFRAMEWORK
            MosTrainer.Compatibility.RuntimeCompat.MoveOverwrite(temporary, destination);
#else
            File.Move(temporary, destination, true);
#endif
        }
        finally { if (File.Exists(temporary)) File.Delete(temporary); }
    }
}
