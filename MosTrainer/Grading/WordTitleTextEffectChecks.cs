using System.Xml.Linq;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class WordTitleTextEffectChecks
{
    private static readonly XNamespace Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace Effect = "http://schemas.microsoft.com/office/word/2010/wordml";
    private static readonly XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    public static CheckResult Check(dynamic doc, CheckArgs args)
    {
        string title = args.Str("text");
        try
        {
            var live = CheckShapeTitle((object)doc.Shapes, title);
            if (live != null) return live;
        }
        catch (Exception error) when (!Com.IsBusy(error))
        {
            // Some Word formats expose the textbox only in the document XML.
        }
        var package = XDocument.Parse(Com.Str((object)doc.WordOpenXML));
        var paragraphs = package.Descendants(Word + "body")
            .SelectMany(body => body.Descendants(Word + "p"))
            .Where(p => !p.Ancestors(Compatibility + "Fallback").Any());
        var titleRuns = paragraphs.Select(TextRuns)
            .FirstOrDefault(runs => string.Concat(runs.Select(RunText)).Trim().Equals(title, StringComparison.OrdinalIgnoreCase));
        if (titleRuns == null) return CheckResult.Fail($"Không tìm thấy tiêu đề {title} trong tài liệu.");

        var accent = package.Descendants(Drawing + "clrScheme").FirstOrDefault()?.Element(Drawing + "accent1");
        string rgb = (string)accent?.Element(Drawing + "srgbClr")?.Attribute("val")
            ?? (string)accent?.Element(Drawing + "sysClr")?.Attribute("lastClr");
        var styles = titleRuns.Select(run => run.Element(Word + "rPr")).ToArray();
        return Result(title, styles.All(style => HasAccentFill(style, rgb)), styles.All(HasShadow));
    }

    private static CheckResult CheckShapeTitle(object shapes, string title)
    {
        foreach (dynamic shape in MosRequirementChecks.Items(shapes))
        {
            if (Com.Int((object)shape.Type) == 6) // msoGroup
            {
                var match = CheckShapeTitle((object)shape.GroupItems, title);
                if (match != null) return match;
                continue;
            }
            dynamic frame = shape.TextFrame;
            if (!Com.True((object)frame.HasText)) continue;
            dynamic range = frame.TextRange;
            if (!Com.Str((object)range.Text).Trim().Equals(title, StringComparison.OrdinalIgnoreCase)) continue;
            dynamic font = range.Font;
            int theme = Com.Int((object)font.Fill.ForeColor.ObjectThemeColor);
            if (theme == 0) return null; // Compare direct RGB against the document theme in XML.
            return Result(title, theme == 5, Com.True((object)font.TextShadow.Visible) || Com.True((object)font.Shadow));
        }
        return null;
    }

    private static CheckResult Result(string title, bool accent, bool shadow)
    {
        if (!accent) return CheckResult.Fail($"Chữ {title} chưa có màu Fill: Blue, Accent 1.");
        return shadow ? CheckResult.Ok() : CheckResult.Fail($"Chữ {title} chưa có hiệu ứng Shadow.");
    }

    private static XElement[] TextRuns(XElement paragraph) => paragraph.Descendants(Word + "r")
        .Where(run => run.Ancestors(Word + "p").FirstOrDefault() == paragraph && !string.IsNullOrWhiteSpace(RunText(run)))
        .ToArray();

    private static string RunText(XElement run) => string.Concat(run.Elements(Word + "t").Select(text => text.Value));

    private static bool HasAccentFill(XElement style, string rgb)
    {
        var textFill = style?.Element(Effect + "textFill");
        if (textFill != null)
        {
            var fill = textFill.Element(Effect + "solidFill");
            string theme = (string)fill?.Element(Effect + "schemeClr")?.Attribute(Effect + "val");
            string color = (string)fill?.Element(Effect + "srgbClr")?.Attribute(Effect + "val");
            return theme != null ? theme == "accent1" : rgb != null && rgb.Equals(color, StringComparison.OrdinalIgnoreCase);
        }
        var fontColor = style?.Element(Word + "color");
        string fontTheme = (string)fontColor?.Attribute(Word + "themeColor");
        return fontTheme != null ? fontTheme == "accent1" : rgb != null && rgb.Equals((string)fontColor?.Attribute(Word + "val"), StringComparison.OrdinalIgnoreCase);
    }

    private static bool HasShadow(XElement style)
    {
        var shadow = style?.Element(Effect + "shadow");
        if (shadow != null) return (string)shadow.Descendants(Effect + "alpha").FirstOrDefault()?.Attribute(Effect + "val") != "0";
        var legacy = style?.Element(Word + "shadow");
        return legacy != null && (string)legacy.Attribute(Word + "val") is not ("0" or "false" or "off");
    }
}
