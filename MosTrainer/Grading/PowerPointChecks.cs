using MosTrainer.Office;

namespace MosTrainer.Grading;

/// <summary>
/// Các tiêu chí chấm cho PowerPoint. doc = PowerPoint.Presentation.
/// Slide được xác định bằng "slide_title" (khuyên dùng, vì học viên có thể chèn thêm slide)
/// hoặc "slide" (số thứ tự).
/// </summary>
internal static class PowerPointChecks
{
    private const int MsoPicture = 13;
    private const int MsoPlaceholder = 14;

    public static void Register(IDictionary<string, Grader.CheckFn> d)
    {
        d["ppt.slide_count"] = SlideCount;
        d["ppt.slide_at"] = SlideAt;
        d["ppt.transition"] = Transition;
        d["ppt.animation"] = Animation;
        d["ppt.hidden"] = Hidden;
        d["ppt.notes"] = Notes;
        d["ppt.table"] = Table;
        d["ppt.picture"] = Picture;
        d["ppt.text_on_slide"] = TextOnSlide;
    }

    // { "count": 5 } hoặc { "min": 5 }
    private static CheckResult SlideCount(dynamic pres, CheckArgs a)
    {
        int count = Com.Int(pres.Slides.Count);
        if (a.Int("count") is int exact && count != exact) return CheckResult.Fail($"Bài có {count} slide, yêu cầu {exact}.");
        if (a.Int("min") is int min && count < min) return CheckResult.Fail($"Bài có {count} slide, yêu cầu ít nhất {min}.");
        return CheckResult.Ok();
    }

    // { "index": 3, "title": "Lợi ích chứng chỉ MOS", "layout": 11, "layout_names": ["Title Only"] }
    // PpSlideLayout: 1 Title, 2 Title and Content, 11 Title Only, 12 Blank
    private static CheckResult SlideAt(dynamic pres, CheckArgs a)
    {
        int index = a.Int("index") ?? 1;
        int count = Com.Int(pres.Slides.Count);
        if (index < 1 || index > count) return CheckResult.Fail($"Bài có {count} slide, chỉ số slide {index} không hợp lệ.");

        dynamic slide = Com.Item(pres.Slides, index);
        string title = Title(slide);
        string wantTitle = a.Str("title");
        if (wantTitle != null && !title.Equals(wantTitle, StringComparison.OrdinalIgnoreCase))
            return CheckResult.Fail($"Slide {index} có tiêu đề \"{title}\", yêu cầu \"{wantTitle}\".");

        int? layout = a.Int("layout");
        var names = a.List("layout_names");
        if (layout == null && names.Count == 0) return CheckResult.Ok();

        int actualLayout = Com.Int(slide.Layout);
        string actualName = Com.Str(slide.CustomLayout.Name);
        bool ok = actualLayout == layout || names.Any(n => n.Equals(actualName, StringComparison.OrdinalIgnoreCase));
        return ok ? CheckResult.Ok() : CheckResult.Fail($"Slide {index} đang dùng bố cục \"{actualName}\".");
    }

    // { "all": true } hoặc { "slide_title": "..." }
    private static CheckResult Transition(dynamic pres, CheckArgs a)
    {
        if (a.Bool("all") == true)
        {
            if (Com.Int(pres.Slides.Count) == 0) return CheckResult.Fail("Bài chưa có slide để kiểm tra chuyển trang.");
            var missing = new List<int>();
            int i = 0;
            foreach (dynamic s in pres.Slides)
            {
                i++;
                if (!HasTransition(s)) missing.Add(i);
            }
            return missing.Count == 0
                ? CheckResult.Ok()
                : CheckResult.Fail($"Các slide chưa có hiệu ứng chuyển trang: {string.Join(", ", missing)}.");
        }

        dynamic slide = FindSlide(pres, a);
        if (slide == null) return NotFound(a);
        bool has = HasTransition(slide);
        return has ? CheckResult.Ok() : CheckResult.Fail($"{Capitalize(Label(a))} chưa có hiệu ứng chuyển trang.");
    }

    // category/target chỉ giới hạn hiệu ứng khi đề khai báo rõ yêu cầu.
    // { "slide_title": "...", "min": 1, "category": "entrance", "target": "content" }
    private static CheckResult Animation(dynamic pres, CheckArgs a)
    {
        dynamic slide = FindSlide(pres, a);
        if (slide == null) return NotFound(a);
        string category = a.Str("category")?.Trim().ToLowerInvariant();
        string target = a.Str("target")?.Trim().ToLowerInvariant();
        if (category != null && category is not ("entrance" or "exit" or "emphasis" or "motion_path"))
            return CheckResult.Fail($"Nhóm animation không hợp lệ: {category}.");
        if (target != null && target != "content" && target != "title")
            return CheckResult.Fail($"Đối tượng animation không hợp lệ: {target}.");
        int min = a.Int("min") ?? 1;
        if (min < 1) return CheckResult.Fail("Số animation tối thiểu phải lớn hơn 0.");
        string shapeName = a.Str("shape_name");
        int count = CountAnimations((object)slide.TimeLine.MainSequence, category, target, shapeName);
        foreach (dynamic sequence in slide.TimeLine.InteractiveSequences)
            count += CountAnimations((object)sequence, category, target, shapeName);
        string requirement = category == null ? "hiệu ứng động" : $"hiệu ứng thuộc nhóm {category}";
        if (target == "content") requirement += " trên khung nội dung";
        if (target == "title") requirement += " trên tiêu đề";
        if (shapeName != null) requirement += $" trên đối tượng \"{shapeName}\"";
        return count >= min
            ? CheckResult.Ok()
            : CheckResult.Fail($"{Capitalize(Label(a))} có {count} {requirement}, yêu cầu ít nhất {min}.");
    }

    private static int CountAnimations(dynamic sequence, string category, string target, string shapeName)
    {
        int count = 0;
        foreach (dynamic effect in sequence)
            if (AnimationCategory(effect, category) && AnimationTarget(effect.Shape, target, shapeName)) count++;
        return count;
    }

    private static bool AnimationTarget(dynamic shape, string target, string shapeName)
    {
        if (shapeName != null && !shapeName.Equals(Com.Str(shape.Name), StringComparison.OrdinalIgnoreCase)) return false;
        if (target == null) return true;
        if (Com.Int(shape.Type) != MsoPlaceholder) return false;
        int type = Com.Int(shape.PlaceholderFormat.Type);
        return target == "content" ? type is 2 or 6 or 7 or 17 : type is 1 or 3 or 5;
    }

    private static bool AnimationCategory(dynamic effect, string category)
    {
        if (category == null) return true;
        int type = Com.Int(effect.EffectType);
        bool exit = Com.True(effect.Exit);
        // MsoAnimEffect 52 (Shimmer) is Emphasis, although its neighbouring IDs
        // are Entrance. Verified against PowerPoint's OOXML presetClass for the
        // published non-media IDs; Exit is separate for shared effect types.
        return category switch
        {
            "entrance" => !exit && (type is >= 1 and <= 51 or 53),
            "exit" => exit,
            "emphasis" => !exit && (type is 52 or >= 54 and <= 82),
            "motion_path" => !exit && (type is >= 86 and <= 149),
            _ => false
        };
    }

    private static CheckResult Hidden(dynamic pres, CheckArgs a)
    {
        dynamic slide = FindSlide(pres, a);
        if (slide == null) return NotFound(a);
        bool hidden = Com.True(slide.SlideShowTransition.Hidden);
        bool want = a.Bool("value") ?? true;
        return hidden == want
            ? CheckResult.Ok()
            : CheckResult.Fail($"{Capitalize(Label(a))} {(want ? "chưa được ẩn" : "đang bị ẩn")}.");
    }

    // { "slide": 1, "text": "Chào mừng" }
    private static CheckResult Notes(dynamic pres, CheckArgs a)
    {
        dynamic slide = FindSlide(pres, a);
        if (slide == null) return NotFound(a);
        string text = a.Str("text");
        if (string.IsNullOrWhiteSpace(text)) return CheckResult.Fail("Tiêu chí Notes chưa có nội dung cần tìm.");
        foreach (dynamic sh in slide.NotesPage.Shapes)
        {
            if (Com.Int(sh.Type) != MsoPlaceholder || Com.Int(sh.PlaceholderFormat.Type) != 2) continue;
            if (!Com.True(sh.HasTextFrame)) continue;
            string t = Com.Str(sh.TextFrame.TextRange.Text);
            if (t.Contains(text, StringComparison.OrdinalIgnoreCase)) return CheckResult.Ok();
        }
        return CheckResult.Fail($"Ghi chú (Notes) của {Label(a)} chưa có \"{text}\".");
    }

    // { "slide_title": "Lịch học", "rows": 3, "cols": 2 }
    private static CheckResult Table(dynamic pres, CheckArgs a)
    {
        dynamic slide = FindSlide(pres, a);
        if (slide == null) return NotFound(a);
        int? rows = a.Int("rows"), cols = a.Int("cols");
        bool any = false;
        foreach (dynamic sh in slide.Shapes)
        {
            if (!Com.True(sh.HasTable)) continue;
            any = true;
            int r = Com.Int(sh.Table.Rows.Count), c = Com.Int(sh.Table.Columns.Count);
            if ((rows == null || rows == r) && (cols == null || cols == c)) return CheckResult.Ok();
        }
        return CheckResult.Fail(any
            ? $"Bảng trên {Label(a)} chưa đúng {rows} dòng × {cols} cột."
            : $"{Capitalize(Label(a))} chưa có bảng.");
    }

    // { "slide_title": "...", "min": 1 }
    private static CheckResult Picture(dynamic pres, CheckArgs a)
    {
        dynamic slide = FindSlide(pres, a);
        if (slide == null) return NotFound(a);
        int count = 0;
        foreach (dynamic sh in slide.Shapes)
        {
            int type = Com.Int(sh.Type);
            if (type == MsoPicture) count++;
            else if (type == MsoPlaceholder)
            {
                try { if (Com.Int(sh.PlaceholderFormat.ContainedType) == MsoPicture) count++; } catch { }
            }
        }
        int min = a.Int("min") ?? 1;
        return count >= min
            ? CheckResult.Ok()
            : CheckResult.Fail($"{Capitalize(Label(a))} có {count} hình ảnh, yêu cầu ít nhất {min}.");
    }

    // { "slide_title": "...", "text": "..." }
    private static CheckResult TextOnSlide(dynamic pres, CheckArgs a)
    {
        dynamic slide = FindSlide(pres, a);
        if (slide == null) return NotFound(a);
        string text = a.Str("text");
        foreach (dynamic sh in slide.Shapes)
        {
            if (!Com.True(sh.HasTextFrame)) continue;
            if (Com.Str(sh.TextFrame.TextRange.Text).Contains(text, StringComparison.OrdinalIgnoreCase)) return CheckResult.Ok();
        }
        return CheckResult.Fail($"{Capitalize(Label(a))} chưa có nội dung \"{text}\".");
    }

    // ---------- helpers ----------

    private static string Title(dynamic slide)
    {
        try
        {
            if (Com.True(slide.Shapes.HasTitle))
                return Clean(Com.Str(slide.Shapes.Title.TextFrame.TextRange.Text));
        }
        catch (Exception ex) when (!Com.IsBusy(ex)) { }
        return "";
    }

    private static dynamic FindSlide(dynamic pres, CheckArgs a)
    {
        string wanted = a.Str("slide_title");
        if (wanted != null)
        {
            if (string.IsNullOrWhiteSpace(wanted)) return null;
            wanted = Clean(wanted);
            var exact = new List<object>();
            var partial = new List<object>();
            foreach (dynamic s in pres.Slides)
            {
                string title = Title(s);
                if (title.Equals(wanted, StringComparison.OrdinalIgnoreCase)) exact.Add(s);
                else if (title.Contains(wanted, StringComparison.OrdinalIgnoreCase)) partial.Add(s);
            }
            if (exact.Count > 0) return exact.Count == 1 ? exact[0] : null;
            return partial.Count == 1 ? partial[0] : null;
        }

        int n = a.Int("slide") ?? 1;
        int count = Com.Int(pres.Slides.Count);
        return n >= 1 && n <= count ? Com.Item(pres.Slides, n) : null;
    }

    private static bool HasTransition(dynamic slide) => Com.Int(slide.SlideShowTransition.EntryEffect) != 0; // ppEffectNone

    private static string Label(CheckArgs a) =>
        a.Str("slide_title") is string t ? $"slide \"{t}\"" : $"slide {a.Int("slide") ?? 1}";

    private static CheckResult NotFound(CheckArgs a) => CheckResult.Fail($"Không tìm thấy {Label(a)}.");

    private static string Clean(string s) => (s ?? "").Replace('\r', ' ').Replace('\v', ' ').Trim();

    private static string Capitalize(string s) => s.Length == 0 ? s : char.ToUpper(s[0]) + s[1..];
}
