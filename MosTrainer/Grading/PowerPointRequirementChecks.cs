using System.Text.Json;
using System.Text.RegularExpressions;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class PowerPointRequirementChecks
{
    public static void Register(IDictionary<string, Grader.CheckFn> checks)
    {
        checks["ppt.transition_rule"] = Transition;
        checks["ppt.animation_rule"] = Animation;
        checks["ppt.smartart_rule"] = SmartArt;
        checks["ppt.section_rule"] = Section;
        checks["ppt.geometry_rule"] = Geometry;
        checks["ppt.comment_rule"] = Comment;
        checks["ppt.custom_show_rule"] = CustomShow;
        checks["ppt.table_rule"] = Table;
        checks["ppt.hyperlink_rule"] = Hyperlink;
        checks["ppt.master_rule"] = Master;
    }

    internal static IEnumerable<object> Slides(object presentation, CheckArgs a)
    {
        dynamic pres = presentation;
        var list = MosRequirementChecks.Items((object)pres.Slides).ToList();
        if (a.Int("slide_id") is int id) return list.Where(s => Com.Int((object)((dynamic)s).SlideID) == id);
        if (a.Bool("last") == true) return list.TakeLast(1);
        if (a.Int("slide") is int index) return list.Skip(index - 1).Take(index > 0 ? 1 : 0);
        if (a.Str("slide_title") is string title)
        {
            var exact = list.Where(s => Clean(Title(s)).Equals(Clean(title), StringComparison.OrdinalIgnoreCase)).ToList();
            if (exact.Count > 0) return exact;
            return list.Where(s => Clean(Title(s)).Contains(Clean(title), StringComparison.OrdinalIgnoreCase)).ToList();
        }
        return list;
    }

    internal static IEnumerable<object> Resolve(object presentation, CheckArgs a)
    {
        foreach (dynamic slide in Slides(presentation, a))
        {
            if (a.Str("kind") == "ppt.slide") { yield return slide; continue; }
            if (a.Bool("include_grouped") == true && a.Str("shape") == "picture" && a.Str("name") is string original)
            {
                foreach (dynamic picture in Pictures((object)slide.Shapes))
                    if (Com.Str((object)picture.Name).Equals(original, StringComparison.OrdinalIgnoreCase)) yield return picture;
                continue;
            }
            if (a.Str("position") == "top_right" && a.Str("shape") == "picture")
            {
                // Grouping the pictures in a later task must not hide the earlier Alt Text.
                double width = Com.Dbl((object)((dynamic)presentation).PageSetup.SlideWidth);
                var pictures = Pictures((object)slide.Shapes).Select(item =>
                {
                    dynamic picture = item;
                    double dx = width - Com.Dbl(picture.Left) - Com.Dbl(picture.Width);
                    double dy = Com.Dbl(picture.Top);
                    return (item, distance: Math.Sqrt(dx * dx + dy * dy));
                }).OrderBy(x => x.distance).ToList();
                foreach (var picture in pictures.TakeWhile(x => x.distance <= pictures[0].distance + 1))
                    yield return picture.item;
                continue;
            }
            foreach (dynamic shape in slide.Shapes)
            {
                if (a.Bool("arrows") == true && !(Com.Int(shape.Type) == 1 && Com.Int(shape.AutoShapeType) is >= 33 and <= 60)) continue;
                if (a.Bool("text_body") == true)
                {
                    if (!Com.True(shape.HasTextFrame) || string.IsNullOrWhiteSpace(Text((object)shape))) continue;
                    if (Com.Int(shape.Type) == 14 && Com.Int(shape.PlaceholderFormat.Type) is 1 or 3 or 5 or 13 or 14 or 15 or 16) continue;
                }
                if (a.Str("name") is string name && !Com.Str(shape.Name).Equals(name, StringComparison.OrdinalIgnoreCase)) continue;
                if (a.Str("contains") is string text && !Text((object)shape).Contains(text, StringComparison.OrdinalIgnoreCase)) continue;
                if (a.Str("shape") is string kind && !Kind((object)shape, kind)) continue;
                if (a.Int("auto_shape") is int auto && Com.Int(shape.AutoShapeType) != auto) continue;
                if (a.Str("kind") == "ppt.chart")
                {
                    if (Com.True(shape.HasChart)) yield return shape.Chart;
                }
                else if (a.Str("kind") == "ppt.table")
                {
                    if (Com.True(shape.HasTable)) yield return shape.Table;
                }
                else yield return shape;
            }
        }
    }

    private static IEnumerable<object> Pictures(object shapes)
    {
        foreach (dynamic item in MosRequirementChecks.Items(shapes))
        {
            if (Kind((object)item, "picture")) yield return item;
            else if (Com.Int(item.Type) == 6)
                foreach (var child in Pictures((object)item.GroupItems)) yield return child;
        }
    }

    internal static string Title(object slide)
    {
        dynamic s = slide;
        try { return Com.True(s.Shapes.HasTitle) ? Com.Str(s.Shapes.Title.TextFrame.TextRange.Text) : ""; }
        catch (Exception ex) when (!Com.IsBusy(ex)) { return ""; }
    }
    internal static string Text(object shape)
    {
        dynamic s = shape;
        if (Com.True(s.HasTextFrame)) return Com.Str(s.TextFrame.TextRange.Text);
        if (Com.True(s.HasSmartArt)) return string.Join("\n", MosRequirementChecks.Items((object)s.SmartArt.AllNodes).Select(n => Com.Str(((dynamic)n).TextFrame2.TextRange.Text)));
        return "";
    }
    private static bool Kind(object shape, string kind)
    {
        dynamic s = shape;
        int type = Com.Int(s.Type);
        return kind switch
        {
            "picture" => type is 11 or 13 || type == 14 && Com.Int(s.PlaceholderFormat.ContainedType) is 11 or 13,
            "group" => type == 6,
            "smartart" => Com.True(s.HasSmartArt),
            "chart" => Com.True(s.HasChart),
            "table" => Com.True(s.HasTable),
            "model3d" => type is 30 or 31 || type == 14 && Com.Int((object)s.PlaceholderFormat.ContainedType) is 30 or 31,
            "video" => type == 16 && Com.Int(s.MediaType) == 3,
            "audio" => type == 16 && Com.Int(s.MediaType) == 2,
            "text" => Com.True(s.HasTextFrame) && !string.IsNullOrWhiteSpace(Text(shape)),
            "star" => type == 1 && Com.Int((object)s.AutoShapeType) is >= 91 and <= 96 or >= 147 and <= 150,
            _ => true
        };
    }
    private static string Clean(string text) => Regex.Replace(text ?? "", @"\s+", " ").Trim();
    private static List<object> Shapes(object pres, CheckArgs a) => MosRequirementChecks.Targets(pres, a.Get("target") ?? JsonSerializer.SerializeToElement(new { kind = "ppt.shape", slide = a.Int("slide"), slide_title = a.Str("slide_title"), shape = a.Str("shape"), last = a.Bool("last") })).ToList();

    private static CheckResult Transition(dynamic pres, CheckArgs a)
    {
        var slides = Slides((object)pres, a).ToList();
        if (slides.Count == 0) return CheckResult.Fail("Không có slide để kiểm tra chuyển tiếp.");
        foreach (dynamic slide in slides)
        {
            dynamic transition = slide.SlideShowTransition;
            if (a.List("effects").Count > 0 && !a.List("effects").Select(int.Parse).Contains(Com.Int((object)transition.EntryEffect))) return CheckResult.Fail("Hiệu ứng chuyển tiếp chưa thuộc đúng nhóm yêu cầu.");
            if (a.Int("effect") is int effect && Com.Int(transition.EntryEffect) != effect) return CheckResult.Fail("Hiệu ứng hoặc biến thể chuyển tiếp chưa đúng.");
            if (a.Dbl("duration") is double duration && Math.Abs(Com.Dbl(transition.Duration) - duration) > 0.05) return CheckResult.Fail("Thời lượng chuyển tiếp chưa đúng.");
            if (a.Dbl("advance_min") is double min && (!Com.True(transition.AdvanceOnTime) || Com.Dbl(transition.AdvanceTime) < min)) return CheckResult.Fail("Chưa lưu đủ thời gian chuyển slide.");
            if (a.Bool("manual") == true && (!Com.True(transition.AdvanceOnClick) || Com.True(transition.AdvanceOnTime))) return CheckResult.Fail("Slide chưa chuyển thủ công theo yêu cầu.");
        }
        return CheckResult.Ok();
    }

    private static CheckResult Animation(dynamic pres, CheckArgs a)
    {
        var shapes = Shapes((object)pres, a);
        if (shapes.Count == 0) return CheckResult.Fail("Không tìm thấy đúng đối tượng cần tạo hoạt ảnh.");
        if (shapes.Count > 1 && a.Bool("all") != true) return CheckResult.Review("Cần xác định duy nhất đối tượng có hoạt ảnh.");
        foreach (dynamic shape in shapes)
        {
            dynamic slide = shape.Parent;
            var effects = MosRequirementChecks.Items((object)slide.TimeLine.MainSequence).ToList();
            foreach (dynamic sequence in slide.TimeLine.InteractiveSequences) effects.AddRange(MosRequirementChecks.Items((object)sequence));
            bool found = false;
            foreach (dynamic effect in effects)
            {
                if (Com.Int(effect.Shape.Id) != Com.Int(shape.Id)) continue;
                if (a.Int("effect") is int id && Com.Int(effect.EffectType) != id) continue;
                if (a.Bool("entrance") == true && (Com.True(effect.Exit) || !(Com.Int(effect.EffectType) is >= 1 and <= 51 or 53))) continue;
                if (a.Int("direction") is int direction && Direction(Com.Int(effect.EffectType), Com.Int(effect.EffectParameters.Direction)) != Direction(Com.Int(effect.EffectType), direction)) continue;
                if (a.Dbl("duration") is double duration && Math.Abs(Com.Dbl(effect.Timing.Duration) - duration) > 0.05) continue;
                if (a.Int("trigger") is int trigger && Com.Int(effect.Timing.TriggerType) != trigger) continue;
                found = true; break;
            }
            if (!found) return CheckResult.Fail("Chưa có hiệu ứng đúng loại, hướng, thời lượng và đúng đối tượng.");
            if (a.Bool("all_effects") == true)
                foreach (dynamic effect in effects)
                {
                    if (Com.Int(effect.Shape.Id) != Com.Int(shape.Id) || Com.True(effect.Exit)) continue;
                    if (!(Com.Int(effect.EffectType) is >= 1 and <= 51 or 53)) continue;
                    if (a.Int("direction") is int direction && Direction(Com.Int(effect.EffectType), Com.Int(effect.EffectParameters.Direction)) != Direction(Com.Int(effect.EffectType), direction) || a.Int("effect") is int effectId && Com.Int(effect.EffectType) != effectId)
                        return CheckResult.Fail("Còn mục danh sách có hiệu ứng hoặc hướng chưa đúng.");
                }
        }
        return CheckResult.Ok();
    }

    // PowerPoint normalizes Fly's TopLeft/BottomRight aliases to UpLeft/DownRight.
    private static int Direction(int effect, int value) => effect == 2 ? value switch { 10 => 1, 11 => 3, 12 => 6, 13 => 7, 14 => 8, 15 => 9, _ => value } : value;

    private static CheckResult SmartArt(dynamic pres, CheckArgs a)
    {
        var shapes = Shapes((object)pres, a).Where(s => Com.True(((dynamic)s).HasSmartArt)).ToList();
        if (a.Str("layout") is string layout)
        {
            var ids = a.List("layout_ids");
            shapes = shapes.Where(shape =>
            {
                dynamic actual = ((dynamic)shape).SmartArt.Layout;
                return Clean(Com.Str((object)actual.Name)).Replace(" ", "").Equals(Clean(layout).Replace(" ", ""), StringComparison.OrdinalIgnoreCase)
                    || ids.Contains(Com.Str((object)actual.Id));
            }).ToList();
            if (shapes.Count == 0) return CheckResult.Fail("Chưa có SmartArt đúng bố cục " + layout + ".");
        }
        if (shapes.Count != 1) return shapes.Count == 0 ? CheckResult.Fail("Chưa có đúng đồ họa SmartArt.") : CheckResult.Review("Có nhiều SmartArt; cần xác định đối tượng đích.");
        dynamic smart = ((dynamic)shapes[0]).SmartArt;
        var nodes = MosRequirementChecks.Items((object)smart.AllNodes).ToList();
        if (a.Int("count") is int count && nodes.Count != count) return CheckResult.Fail("Số hình/nút SmartArt chưa đúng.");
        var texts = nodes.Select(n => Clean(Com.Str(((dynamic)n).TextFrame2.TextRange.Text))).ToList();
        foreach (string text in a.List("text")) if (!texts.Any(t => t.Equals(Clean(text), StringComparison.OrdinalIgnoreCase))) return CheckResult.Fail("SmartArt chưa có nội dung " + text + ".");
        if (a.List("order").Count > 0)
        {
            var order = a.List("order"); int last = -1;
            foreach (string text in order)
            {
                int index = texts.FindIndex(t => t.Equals(Clean(text), StringComparison.OrdinalIgnoreCase));
                if (index <= last) return CheckResult.Fail("Thứ tự các nút SmartArt chưa đúng.");
                last = index;
            }
        }
        return CheckResult.Ok();
    }

    private static CheckResult Section(dynamic pres, CheckArgs a)
    {
        dynamic sections = pres.SectionProperties;
        for (int index = 1; index <= Com.Int(sections.Count); index++)
        {
            if (!Com.Str(sections.Name(index)).Equals(a.Str("name"), StringComparison.OrdinalIgnoreCase)) continue;
            if (a.Int("first") is int first && Com.Int(sections.FirstSlide(index)) != first) return CheckResult.Fail("Section chưa bắt đầu đúng slide.");
            if (a.Int("count") is int count && Com.Int(sections.SlidesCount(index)) != count) return CheckResult.Fail("Section chưa chứa đúng số slide.");
            if (a.Str("absent_name") is string absent)
                for (int other = 1; other <= Com.Int(sections.Count); other++) if (Com.Str(sections.Name(other)).Equals(absent, StringComparison.OrdinalIgnoreCase)) return CheckResult.Fail("Section cũ vẫn chưa đổi tên.");
            return CheckResult.Ok();
        }
        return CheckResult.Fail("Chưa có Section đúng tên.");
    }

    private static CheckResult Geometry(dynamic pres, CheckArgs a)
    {
        var shapes = Shapes((object)pres, a);
        var members = a.List("picture_names");
        if (members.Count > 0)
        {
            // A decorative group already exists behind the four instructor portraits.
            shapes = shapes.Where(group =>
            {
                var names = Pictures((object)((dynamic)group).GroupItems)
                    .Select(pic => Com.Str((object)((dynamic)pic).Name));
                return new HashSet<string>(names, StringComparer.OrdinalIgnoreCase).SetEquals(members);
            }).ToList();
        }
        if (shapes.Count < (a.Int("min") ?? 1)) return CheckResult.Fail("Chưa đủ số hình cần kiểm tra.");
        if (a.Int("count") is int count && shapes.Count != count) return CheckResult.Fail("Số đối tượng chưa đúng yêu cầu.");
        var properties = a.List("equal");
        foreach (string property in properties)
        {
            var values = shapes.Select(s => Com.Dbl(MosRequirementChecks.Read(s, property))).ToList();
            if (values.Max() - values.Min() > 1) return CheckResult.Fail("Các đối tượng chưa được căn chỉnh/cân kích thước theo " + property + ".");
        }
        foreach (dynamic shape in shapes)
        {
            if (a.Int("group_pictures") is int pictures)
            {
                if (Com.Int(shape.Type) != 6 || MosRequirementChecks.Items((object)shape.GroupItems).Count(s => Kind(s, "picture")) != pictures) return CheckResult.Fail("Chưa nhóm đủ số hình ảnh được yêu cầu.");
            }
            if (a.Bool("right_slide_edge") == true && Math.Abs(Com.Dbl(shape.Left)+Com.Dbl(shape.Width)-Com.Dbl(pres.PageSetup.SlideWidth))>1) return CheckResult.Fail("Cạnh phải ảnh chưa trùng cạnh phải slide.");
            if (a.Dbl("right_edge") is double edge && Math.Abs(Com.Dbl(shape.Left) + Com.Dbl(shape.Width) - edge) > 1) return CheckResult.Fail("Cạnh phải hình chưa trùng vị trí yêu cầu.");
            if (a.Get("preserve_left") is JsonElement lefts)
            {
                string name = Com.Str(shape.Name);
                if (!lefts.TryGetProperty(name, out var expected)) return CheckResult.Review("Không còn nhận diện được hình theo bản mẫu.");
                if (Math.Abs(Com.Dbl(shape.Left) - expected.GetDouble()) > 1) return CheckResult.Fail("Vị trí ngang của hình đã bị thay đổi.");
            }
        }
        return CheckResult.Ok();
    }

    private static CheckResult Comment(dynamic pres, CheckArgs a)
    {
        var comments = Slides((object)pres, a).SelectMany(s => MosRequirementChecks.Items((object)((dynamic)s).Comments)).ToList();
        comments = comments.Where(c => a.Str("text") == null || Com.Str(((dynamic)c).Text).Contains(a.Str("text"), StringComparison.OrdinalIgnoreCase)).ToList();
        if (a.Str("author") is string author) comments = comments.Where(c => Com.Str(((dynamic)c).Author).Equals(author, StringComparison.OrdinalIgnoreCase)).ToList();
        return a.Bool("absent") == true ? comments.Count == 0 ? CheckResult.Ok() : CheckResult.Fail("Bình luận cần xóa vẫn còn.")
            : comments.Count > 0 ? CheckResult.Ok() : CheckResult.Fail("Chưa có bình luận đúng nội dung trên slide yêu cầu.");
    }

    private static CheckResult CustomShow(dynamic pres, CheckArgs a)
    {
        var expected = a.Get("slides").Value.EnumerateArray().Select(x => x.GetInt32()).ToList();
        foreach (dynamic show in pres.SlideShowSettings.NamedSlideShows)
        {
            if (!Com.Str(show.Name).Equals(a.Str("name"), StringComparison.OrdinalIgnoreCase)) continue;
            int[] ids = ((Array)show.SlideIDs).Cast<object>().Select(Com.Int).SkipWhile(id => id == 0).ToArray();
            var actual = ids.Select(id => Com.Int((object)pres.Slides.FindBySlideID(id).SlideIndex)).ToList();
            return actual.SequenceEqual(expected) ? CheckResult.Ok() : CheckResult.Fail("Custom Show chưa dùng đúng các slide và thứ tự.");
        }
        return CheckResult.Fail("Chưa có Custom Show đúng tên.");
    }

    private static CheckResult Table(dynamic pres, CheckArgs a)
    {
        var tables = Slides((object)pres, a).SelectMany(s => MosRequirementChecks.Items((object)((dynamic)s).Shapes)).Where(s => Com.True(((dynamic)s).HasTable)).ToList();
        if (tables.Count != 1) return tables.Count == 0 ? CheckResult.Fail("Chưa có bảng trên slide yêu cầu.") : CheckResult.Review("Cần xác định đúng bảng trên slide.");
        dynamic table = ((dynamic)tables[0]).Table;
        if (a.Int("rows") is int rows && Com.Int(table.Rows.Count) != rows) return CheckResult.Fail("Số hàng bảng chưa đúng.");
        if (a.Int("cols") is int cols && Com.Int(table.Columns.Count) != cols) return CheckResult.Fail("Số cột bảng chưa đúng.");
        if (a.Str("not_contains") is string removed)
            for (int row = 1; row <= Com.Int(table.Rows.Count); row++)
                for (int column = 1; column <= Com.Int(table.Columns.Count); column++)
                    if (Clean(Com.Str(table.Cell(row, column).Shape.TextFrame.TextRange.Text)).Equals(Clean(removed), StringComparison.OrdinalIgnoreCase)) return CheckResult.Fail("Nội dung hàng/cột cần xóa vẫn còn.");
        foreach (string expected in a.List("text"))
        {
            bool found = false;
            for (int row = 1; row <= Com.Int(table.Rows.Count); row++)
                for (int column = 1; column <= Com.Int(table.Columns.Count); column++)
                    found |= Clean(Com.Str(table.Cell(row, column).Shape.TextFrame.TextRange.Text)).Equals(Clean(expected), StringComparison.OrdinalIgnoreCase);
            if (!found) return CheckResult.Fail("Bảng chưa có dữ liệu " + expected + ".");
        }
        return CheckResult.Ok();
    }

    private static CheckResult Hyperlink(dynamic pres, CheckArgs a)
    {
        // PowerPoint appends "/" to a host-only URL.
        string address = a.Str("address");
        bool Matches(string actual) => actual.Equals(address, StringComparison.OrdinalIgnoreCase) ||
            (Uri.TryCreate(address, UriKind.Absolute, out var url) && url.AbsolutePath == "/" &&
             url.Query.Length == 0 && url.Fragment.Length == 0 && actual.Equals(address + "/", StringComparison.OrdinalIgnoreCase));
        foreach (dynamic slide in Slides((object)pres, a))
            foreach (dynamic shape in slide.Shapes)
            {
                if (!Text((object)shape).Contains(a.Str("text"), StringComparison.OrdinalIgnoreCase)) continue;
                if (Com.True(shape.HasTextFrame))
                    foreach (dynamic run in shape.TextFrame.TextRange.Runs())
                        if (Com.Str(run.Text).Contains(a.Str("text"), StringComparison.OrdinalIgnoreCase) && Matches(Com.Str((object)run.ActionSettings[1].Hyperlink.Address))) return CheckResult.Ok();
                if (Matches(Com.Str((object)shape.ActionSettings[1].Hyperlink.Address))) return CheckResult.Ok();
            }
        return CheckResult.Fail("Văn bản chưa có Hyperlink đúng địa chỉ.");
    }

    private static CheckResult Master(dynamic pres, CheckArgs a)
    {
        if (a.Str("layout_name") is string layout)
        {
            foreach (dynamic item in pres.SlideMaster.CustomLayouts)
            {
                if (!Com.Str(item.Name).Equals(layout, StringComparison.OrdinalIgnoreCase)) continue;
                bool picture = false, text = false;
                foreach (dynamic shape in item.Shapes.Placeholders)
                {
                    int type = Com.Int(shape.PlaceholderFormat.Type);
                    if (type == 18 && Com.Dbl(shape.Left) < Com.Dbl(pres.PageSetup.SlideWidth) / 2) picture = true;
                    if (type is 2 or 7 && Com.Dbl(shape.Left) >= Com.Dbl(pres.PageSetup.SlideWidth) / 2) text = true;
                }
                return picture && text ? CheckResult.Ok() : CheckResult.Fail("Placeholder ảnh/trữ chưa nằm đúng hai phía.");
            }
            return CheckResult.Fail("Chưa có Slide Layout đúng tên.");
        }
        return CheckResult.Review("Yêu cầu Master cần đối chiếu thêm với mẫu nguồn.");
    }
}
