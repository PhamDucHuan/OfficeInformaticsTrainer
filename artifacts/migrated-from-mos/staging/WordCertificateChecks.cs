using System.Text.Json;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class WordCertificateChecks
{
    public static void Register(IDictionary<string, Grader.CheckFn> checks)
    {
        checks["word.logo_link_rule"] = LogoLink;
        checks["word.clear_format_rule"] = ClearFormat;
    }
    private static CheckResult LogoLink(dynamic doc, CheckArgs a)
    {
        var shapes = MosRequirementChecks.Targets((object)doc, a.Get("target").Value).ToList();
        if (shapes.Count != 1) return CheckResult.Fail("Không tìm thấy đúng logo góc trên bên phải.");
        dynamic shape = shapes[0];
        try
        {
            string address = Com.Str(shape.Hyperlink.Address);
            if (address.Equals(a.Str("address"), StringComparison.OrdinalIgnoreCase)) return CheckResult.Ok();
        }
        catch (Exception ex) when (!Com.IsBusy(ex)) { }
        // Inline pictures expose their hyperlink through the picture's Range.
        try { foreach (dynamic link in shape.Range.Hyperlinks) if (Com.Str(link.Address).Equals(a.Str("address"), StringComparison.OrdinalIgnoreCase)) return CheckResult.Ok(); }
        catch (Exception ex) when (!Com.IsBusy(ex)) { }
        return CheckResult.Fail("Chọn logo → Ctrl+K → nhập đúng URL Facebook trong đề.");
    }
    private static CheckResult ClearFormat(dynamic doc, CheckArgs a)
    {
        dynamic range = WordRequirementChecks.Find((object)doc, a.Str("text"));
        if (range == null) return CheckResult.Fail("Không tìm thấy awarded to.");
        dynamic style = range.Paragraphs[1].Style;
        foreach (string property in new[] { "Name", "Size", "Bold", "Italic", "Underline", "Color", "StrikeThrough", "DoubleStrikeThrough", "Superscript", "Subscript", "SmallCaps", "AllCaps", "Spacing", "Scaling", "Position" })
        {
            object want = Com.Get((object)style.Font, property);
            object actual = Com.Get((object)range.Font, property);
            if (Com.Str(actual) != Com.Str(want)) return CheckResult.Fail("awarded to vẫn còn định dạng riêng (" + property + "). Chọn cụm từ → Home → Clear All Formatting.");
        }
        if (Com.Int(range.HighlightColorIndex) != 0) return CheckResult.Fail("awarded to vẫn còn màu đánh dấu.");
        return CheckResult.Ok();
    }
}
