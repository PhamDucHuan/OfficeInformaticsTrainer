using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class WordShapePlacementChecks
{
    // End of the page means the space following the body content on that page.
    // Do not impose a particular size, distance from the margin or bottom third.
    internal static CheckResult Check(dynamic doc, CheckArgs a)
    {
        doc.Repaginate();
        var matches = MosRequirementChecks.Targets((object)doc, a.Get("target").Value).ToList();
        if (matches.Count != 1) return CheckResult.Fail("Cần một Shape Congratulation! trên trang 2.");
        dynamic shape = matches[0];
        int page = a.Int("page") ?? 2;
        dynamic anchor = shape.Anchor.Duplicate;
        if (WordRequirementChecks.PageAtStart((object)anchor) != page)
            return CheckResult.Fail($"Shape phải nằm trên trang {page}.");

        dynamic last = null;
        foreach (dynamic paragraph in doc.Content.Paragraphs)
        {
            if (string.IsNullOrWhiteSpace(Com.Str(paragraph.Range.Text))) continue;
            int end = Com.Int(paragraph.Range.End);
            while (end > Com.Int(paragraph.Range.Start) && string.IsNullOrWhiteSpace(Com.Str(doc.Range(end - 1, end).Text))) end--;
            if (end > Com.Int(paragraph.Range.Start)) last = doc.Range(end - 1, end);
        }
        if (last == null || WordRequirementChecks.PageAtStart((object)last) != page)
            return CheckResult.Fail($"Hãy đặt Shape sau phần nội dung cuối cùng của trang {page}.");

        dynamic setup = anchor.Sections[1].PageSetup;
        double pageHeight = Com.Dbl(setup.PageHeight), marginTop = Com.Dbl(setup.TopMargin), marginBottom = Com.Dbl(setup.BottomMargin);
        double height = Com.Dbl(shape.Height), origin, span;
        int relative = Com.Int(shape.RelativeVerticalPosition);
        switch (relative)
        {
            case 0: origin = marginTop; span = pageHeight - marginTop - marginBottom; break;
            case 1: origin = 0; span = pageHeight; break;
            case 2:
                dynamic paragraphStart = anchor.Paragraphs[1].Range.Duplicate;
                paragraphStart.Collapse(1);
                origin = Com.Dbl(paragraphStart.Information[6]); span = 0; break;
            case 3: origin = Com.Dbl(anchor.Information[6]); span = 0; break;
            case 4: origin = 0; span = marginTop; break;
            case 5: origin = pageHeight - marginBottom; span = marginBottom; break;
            default: return CheckResult.Fail("Chưa xác định được vị trí Shape. Trong More Layout Options, đặt Vertical relative to Page hoặc Paragraph.");
        }
        double offset = Com.Dbl(shape.Top);
        double top = offset switch
        {
            -999999 => origin, // wdShapeTop
            -999997 => origin + span - height, // wdShapeBottom
            -999995 => origin + (span - height) / 2, // wdShapeCenter
            _ => origin + offset
        };
        double percent = Com.Dbl(shape.TopRelative);
        if (percent >= 0 && percent <= 100 && span > 0) top = origin + span * percent / 100;
        double lastY = Com.Dbl(last.Information[6]);
        double lineHeight = Com.Dbl(last.Font.Size);
        if (lineHeight <= 0 || lineHeight > pageHeight) lineHeight = 12;
        if (origin < 0 || lastY < 0)
            return CheckResult.Fail("Word chưa cung cấp vị trí trang. Chuyển sang Print Layout rồi chấm lại câu này.");
        if (top + 2 < lastY + lineHeight)
            return CheckResult.Fail($"Shape chưa ở phần cuối trang {page}: hãy kéo hình xuống dưới nội dung Bibliography, tránh chồng lên văn bản.");
        if (top < 0 || top + height > pageHeight + 2)
            return CheckResult.Fail($"Shape đang vượt khỏi trang {page}. Hãy đưa toàn bộ hình vào phần trống cuối trang.");
        return CheckResult.Ok();
    }
}
