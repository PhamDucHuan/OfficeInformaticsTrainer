using System.Text;
using System.Text.Json;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.Office;

// Integration tests call the production OfficeSession and Grader on temporary
// copies of the shipped exams. No production criteria or student history is changed.
internal static class Program
{
    private static readonly List<TestRow> Rows = new();
    private static readonly List<string> Errors = new();
    private static readonly Dictionary<string, string> Versions = new();
    private static string _output;
    private static List<Exam> _exams;

    [STAThread]
    private static int Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        string root = Path.GetFullPath(args.Length > 0 ? args[0] : ".");
        if (args.Contains("--ppt-category-map")) { PowerPointCategoryProbe.Run(root); return 0; }
        bool wordOnly = args.Skip(1).Contains("--word-only");
        bool excelOnly = args.Skip(1).Contains("--excel-only");
        bool pptOnly = args.Skip(1).Contains("--ppt-only");
        if (new[] { wordOnly, excelOnly, pptOnly }.Count(x => x) > 1)
            throw new ArgumentException("Chỉ chọn một cờ --word-only, --excel-only hoặc --ppt-only.");
        _output = Path.Combine(root, "artifacts", wordOnly ? "word-fix-tests" : excelOnly ? "excel-fix-tests" : pptOnly ? "ppt-fix-tests" : "office-tests");
        Directory.CreateDirectory(_output);
        _exams = ExamLoader.LoadAll(Path.Combine(root, "MosTrainer", "Exams"), Errors);
        if (!excelOnly && !pptOnly) Run("word-01", TestWord);
        if (!wordOnly && !excelOnly)
        {
            Run("ppt-01", TestPowerPoint);
        }
        if (!wordOnly && !pptOnly) Run("excel-01", TestExcel);
        WriteReport();
        int mismatches = Rows.Count(r => r.Actual != r.Expected);
        Console.WriteLine($"DONE: {Rows.Count} observations, {mismatches} mismatches, {Errors.Count} infrastructure errors.");
        Console.WriteLine(_output);
        return Errors.Count > 0 ? 2 : mismatches > 0 ? 1 : 0;
    }

    private static void Run(string id, Action<Exam, OfficeSession> test)
    {
        Console.WriteLine($"START {id}");
        try
        {
            var exam = _exams.Single(e => e.Id == id);
            using var session = OfficeSession.Create(exam.App, exam.TemplatePath);
            session.Start();
            session.Ping();
            Versions[id] = Com.Str(session.Doc.Application.Version);
            test(exam, session);
        }
        catch (Exception ex)
        {
            Errors.Add($"{id}: {ex}");
            Console.WriteLine($"ERROR {id}: {ex.Message}");
        }
        WriteReport();
    }

    private static void Record(Exam exam, object doc, int taskIndex, string scenario, bool expected, string evidence = "")
    {
        var r = Grader.GradeTask(taskIndex, exam.Tasks[taskIndex], doc);
        Rows.Add(new(exam.Id, taskIndex + 1, r.Task.Title, scenario, expected, r.Passed, r.Messages.ToArray(), evidence));
        Console.WriteLine($"{(expected == r.Passed ? "OK" : "MISMATCH")} {exam.Id}/C{taskIndex + 1}: {scenario}; expected={expected}; actual={r.Passed}; {string.Join(" | ", r.Messages)}");
        WriteReport();
    }

    private static void RecordAll(Exam exam, object doc, string scenario, bool expected)
    {
        for (int i = 0; i < exam.Tasks.Count; i++) Record(exam, doc, i, scenario, expected);
        var rs = Grader.GradeAll(exam, doc);
        Console.WriteLine($"SCORE {exam.Id} {scenario}: {rs.Count(r => r.Passed)}/{rs.Count}, {Grader.Score(rs)}/1000");
    }

    private static void RecordCheck(object doc, string scenario, string json, bool expected)
    {
        var task = new ExamTask { Title = scenario, Checks = new() { JsonSerializer.Deserialize<JsonElement>(json) } };
        string app = task.Checks[0].GetProperty("type").GetString().Split('.')[0];
        var exam = new Exam { Id = app + "-regression", Tasks = new() { task } };
        Record(exam, doc, 0, scenario, expected);
    }

    private static void TestWord(Exam exam, OfficeSession session)
    {
        dynamic doc = session.Doc;
        RecordAll(exam, (object)doc, "File mẫu chưa làm bài", false);

        Paragraph(doc, "TRUNG TÂM TIN HỌC CẦN THƠ").Range.Style = -63;
        foreach (string title in new[] { "Giới thiệu", "Lịch khai giảng", "Liên hệ" })
            Paragraph(doc, title).Range.Style = -2;
        dynamic text = doc.Content;
        if (!Com.True(text.Find.Execute("Microsoft Office Specialist"))) throw new Exception("Cannot find Word test phrase");
        text.Font.Bold = -1;
        text.Font.Italic = -1;
        int start = Com.Int(Paragraph(doc, "Khóa học\tNgày khai giảng\tHọc phí").Range.Start);
        int end = Com.Int(Paragraph(doc, "MOS PowerPoint\t18/11/2026\t1.200.000").Range.End);
        doc.Range(start, end).ConvertToTable(1);
        dynamic ps = Com.Item(doc.Sections, 1).PageSetup;
        ps.TopMargin = 2 * 28.3465;
        ps.BottomMargin = 2 * 28.3465;
        ps.LeftMargin = 3 * 28.3465;
        ps.RightMargin = 2 * 28.3465;
        PageField(doc, "footer", 1);
        dynamic prop = Com.Item(doc.BuiltInDocumentProperties, "Title");
        prop.Value = "Bản tin MOS tháng 11";
        RecordAll(exam, (object)doc, "Hoàn thành đầy đủ yêu cầu", true);

        ClearPages(doc);
        Record(exam, (object)doc, 5, "Không có số trang", false, PageEvidence(doc));
        PageField(doc, "header", 1);
        Record(exam, (object)doc, 5, "PAGE field chỉ nằm ở header", false, PageEvidence(doc));
        ClearPages(doc);
        Com.Item(Com.Item(doc.Sections, 1).Footers, 1).Range.Text = "1";
        Record(exam, (object)doc, 5, "Gõ số 1 bằng tay ở footer", false, PageEvidence(doc));
        PageField(doc, "footer", 1);
        Record(exam, (object)doc, 5, "PAGE đơn giản căn giữa footer (bố cục Plain Number 2)", true, PageEvidence(doc));
        PageField(doc, "footer", 0);
        Record(exam, (object)doc, 5, "PAGE ở footer căn trái, sai bố cục Plain Number 2", false, PageEvidence(doc));
        PageField(doc, "footer", 2);
        Record(exam, (object)doc, 5, "PAGE ở footer căn phải, sai bố cục Plain Number 2", false, PageEvidence(doc));
        PageField(doc, "footer", 1);
        Com.Item(Com.Item(doc.Sections, 1).Footers, 1).Range.InsertBefore("Trang ");
        Record(exam, (object)doc, 5, "Footer có thêm chữ Trang trước số, sai kiểu Plain Number 2", false, PageEvidence(doc));

        // Optional requirements must not become mandatory for older exams.
        RecordCheck((object)doc, "Đề chỉ yêu cầu footer: cho phép chữ Trang trước số", """{"type":"word.page_number","part":"footer"}""", true);
        PageField(doc, "footer", 0);
        RecordCheck((object)doc, "Đề chỉ yêu cầu footer: cho phép căn trái", """{"type":"word.page_number","part":"footer"}""", true);
        RecordCheck((object)doc, "Chỉ yêu cầu dòng số đơn giản, không yêu cầu căn giữa", """{"type":"word.page_number","part":"footer","plain":true}""", true);
        PageField(doc, "footer", 1);
        Com.Item(Com.Item(doc.Sections, 1).Footers, 1).Range.InsertBefore("Trang ");
        RecordCheck((object)doc, "Chỉ yêu cầu căn giữa, không yêu cầu dòng số đơn giản", """{"type":"word.page_number","part":"footer","alignment":"center"}""", true);
        RecordCheck((object)doc, "Yêu cầu plain phải loại chữ Trang dù căn giữa", """{"type":"word.page_number","part":"footer","plain":true}""", false);
        RecordCheck((object)doc, "Căn lề không hợp lệ phải báo tiêu chí sai", """{"type":"word.page_number","part":"footer","alignment":"unknown"}""", false);

        ClearPages(doc);
        dynamic bodyBox = doc.Shapes.AddTextbox(1, 10, 10, 120, 50, doc.Range(0, 0));
        dynamic boxRange = bodyBox.TextFrame.TextRange;
        boxRange.Text = "BODY_ONLY ";
        dynamic insertion = boxRange.Duplicate;
        insertion.Collapse(0);
        insertion.Fields.Add(insertion, 33);
        if (Com.Int(bodyBox.Anchor.StoryType) != 1) throw new Exception("Test textbox is not anchored in document body");
        RecordCheck((object)doc, "PAGE trong textbox thân bài không phải footer", """{"type":"word.page_number","part":"footer"}""", false);
        RecordCheck((object)doc, "PAGE trong textbox thân bài không phải header", """{"type":"word.page_number","part":"header"}""", false);
        RecordCheck((object)doc, "Chữ trong textbox thân bài không phải nội dung header", """{"type":"word.header_footer_text","part":"header","text":"BODY_ONLY"}""", false);
        bodyBox.Delete();

        dynamic header = Com.Item(Com.Item(doc.Sections, 1).Headers, 1);
        dynamic headerBox = header.Shapes.AddTextbox(1, 10, 10, 120, 50, header.Range);
        dynamic headerText = headerBox.TextFrame.TextRange;
        headerText.Text = "HEADER_ONLY ";
        insertion = headerText.Duplicate;
        insertion.Collapse(0);
        insertion.Fields.Add(insertion, 33);
        if (Com.Int(headerBox.Anchor.StoryType) != 7) throw new Exception("Test header textbox has wrong anchor story");
        RecordCheck((object)doc, "PAGE trong textbox header được nhận là header", """{"type":"word.page_number","part":"header"}""", true);
        RecordCheck((object)doc, "PAGE trong textbox header không được nhận là footer", """{"type":"word.page_number","part":"footer"}""", false);
        RecordCheck((object)doc, "Nhận chữ trong textbox header", """{"type":"word.header_footer_text","part":"header","text":"HEADER_ONLY"}""", true);
        RecordCheck((object)doc, "Không nhận textbox header thành nội dung footer", """{"type":"word.header_footer_text","part":"footer","text":"HEADER_ONLY"}""", false);
        headerBox.Delete();

        dynamic footer = Com.Item(Com.Item(doc.Sections, 1).Footers, 1);
        dynamic footerBox = footer.Shapes.AddTextbox(1, 10, 10, 120, 50, footer.Range);
        insertion = footerBox.TextFrame.TextRange;
        insertion.Fields.Add(insertion, 33);
        if (Com.Int(footerBox.Anchor.StoryType) != 9) throw new Exception("Test footer textbox has wrong anchor story");
        RecordCheck((object)doc, "PAGE trong textbox footer được nhận là footer", """{"type":"word.page_number","part":"footer"}""", true);
        RecordCheck((object)doc, "PAGE trong textbox footer không được nhận là header", """{"type":"word.page_number","part":"header"}""", false);
        footerBox.Delete();

        dynamic mixedText = doc.Content;
        if (!Com.True(mixedText.Find.Execute("Microsoft Office Specialist"))) throw new Exception("Cannot find formatting test phrase");
        mixedText.Font.Bold = 0;
        mixedText.Font.Italic = 0;
        mixedText.Font.Underline = 0;
        dynamic firstWord = doc.Range(Com.Int(mixedText.Start), Com.Int(mixedText.Start) + "Microsoft".Length);
        firstWord.Font.Bold = -1;
        firstWord.Font.Italic = -1;
        firstWord.Font.Underline = 1;
        RecordCheck((object)doc, "In đậm hỗn hợp không đạt yêu cầu toàn bộ không đậm", """{"type":"word.text_format","text":"Microsoft Office Specialist","bold":false}""", false);
        RecordCheck((object)doc, "In nghiêng hỗn hợp không đạt yêu cầu toàn bộ không nghiêng", """{"type":"word.text_format","text":"Microsoft Office Specialist","italic":false}""", false);
        RecordCheck((object)doc, "Gạch chân hỗn hợp không đạt yêu cầu toàn bộ gạch chân", """{"type":"word.text_format","text":"Microsoft Office Specialist","underline":true}""", false);
        mixedText.Font.Bold = 0;
        mixedText.Font.Italic = 0;
        mixedText.Font.Underline = 0;
        RecordCheck((object)doc, "Định dạng đồng nhất không đậm/không nghiêng/không gạch chân vẫn đạt", """{"type":"word.text_format","text":"Microsoft Office Specialist","bold":false,"italic":false,"underline":false}""", true);
        mixedText.Font.Bold = -1;
        mixedText.Font.Italic = -1;
        mixedText.Font.Underline = 1;
        RecordCheck((object)doc, "Định dạng đồng nhất đậm/nghiêng/gạch chân vẫn đạt", """{"type":"word.text_format","text":"Microsoft Office Specialist","bold":true,"italic":true,"underline":true}""", true);

        int last = Com.Int(doc.Content.End) - 1;
        doc.Range(last, last).InsertBreak(2); // wdSectionBreakNextPage
        dynamic second = Com.Item(doc.Sections, 2).PageSetup;
        second.LeftMargin = 4 * 28.3465;
        Record(exam, (object)doc, 4, "Lề đúng section 1 nhưng sai section 2 không đạt yêu cầu toàn tài liệu", false);
        RecordCheck((object)doc, "Đề chỉ yêu cầu section 1: lề đúng vẫn đạt", """{"type":"word.margins","section":1,"left":3}""", true);
        RecordCheck((object)doc, "Đề yêu cầu section 2: lề sai phải trượt", """{"type":"word.margins","section":2,"left":3}""", false);
        Com.Item(doc.Sections, 1).PageSetup.Orientation = 0;
        second.Orientation = 1;
        RecordCheck((object)doc, "Hướng trang toàn tài liệu không đạt khi section 2 nằm ngang", """{"type":"word.orientation","value":"portrait"}""", false);
        RecordCheck((object)doc, "Đề chỉ yêu cầu section 1 hướng dọc vẫn đạt", """{"type":"word.orientation","section":1,"value":"portrait"}""", true);
        RecordCheck((object)doc, "Đề chỉ yêu cầu section 2 hướng ngang vẫn đạt", """{"type":"word.orientation","section":2,"value":"landscape"}""", true);
    }

    private static dynamic Paragraph(dynamic doc, string wanted)
    {
        foreach (dynamic p in doc.Paragraphs)
            if (Com.Str(p.Range.Text).TrimEnd('\r', '\a').Equals(wanted, StringComparison.Ordinal)) return p;
        throw new Exception("Cannot find paragraph: " + wanted);
    }

    private static void ClearPages(dynamic doc)
    {
        dynamic section = Com.Item(doc.Sections, 1);
        Com.Item(section.Headers, 1).Range.Text = "";
        Com.Item(section.Footers, 1).Range.Text = "";
    }

    private static void PageField(dynamic doc, string part, int alignment)
    {
        ClearPages(doc);
        dynamic section = Com.Item(doc.Sections, 1);
        dynamic item = part == "header" ? Com.Item(section.Headers, 1) : Com.Item(section.Footers, 1);
        dynamic range = item.Range.Duplicate;
        range.Collapse(1); // wdCollapseStart
        range.Fields.Add(range, 33); // wdFieldPage
        item.Range.ParagraphFormat.Alignment = alignment;
    }

    private static string PageEvidence(dynamic doc)
    {
        dynamic section = Com.Item(doc.Sections, 1);
        dynamic header = Com.Item(section.Headers, 1).Range;
        dynamic footer = Com.Item(section.Footers, 1).Range;
        return $"HeaderFields={Com.Int(header.Fields.Count)}; FooterFields={Com.Int(footer.Fields.Count)}; FooterAlignment={Com.Int(footer.ParagraphFormat.Alignment)}; FooterText={Com.Str(footer.Text).Trim()}";
    }

    private static void TestPowerPoint(Exam exam, OfficeSession session)
    {
        dynamic pres = session.Doc;
        RecordAll(exam, (object)pres, "File mẫu chưa làm bài", false);
        dynamic added = pres.Slides.Add(3, 11); // ppLayoutTitleOnly
        added.Shapes.Title.TextFrame.TextRange.Text = "Lợi ích chứng chỉ MOS";
        dynamic contentSlide = Slide(pres, "Nội dung khóa học");
        dynamic body = Com.Item(contentSlide.Shapes.Placeholders, 2);
        contentSlide.TimeLine.MainSequence.AddEffect(body, 1); // msoAnimEffectAppear
        Slide(pres, "Lịch học").Shapes.AddTable(3, 2, 100, 150, 600, 180);
        foreach (dynamic s in pres.Slides) s.SlideShowTransition.EntryEffect = 1793; // ppEffectFade
        Slide(pres, "Liên hệ").SlideShowTransition.Hidden = -1;
        bool notesSet = false;
        foreach (dynamic shape in Com.Item(pres.Slides, 1).NotesPage.Shapes)
        {
            if (Com.Int(shape.Type) == 14 && Com.Int(shape.PlaceholderFormat.Type) == 2)
            {
                shape.TextFrame.TextRange.Text = "Chào mừng các bạn học viên";
                notesSet = true;
            }
        }
        if (!notesSet) throw new Exception("Notes body placeholder not found");
        RecordAll(exam, (object)pres, "Hoàn thành đầy đủ yêu cầu", true);

        ClearAnimation(contentSlide);
        Record(exam, (object)pres, 1, "Không có animation trên slide yêu cầu", false, AnimationEvidence(contentSlide));
        dynamic effect = contentSlide.TimeLine.MainSequence.AddEffect(body, 1);
        Record(exam, (object)pres, 1, "Entrance Appear trên đúng khung nội dung", true, AnimationEvidence(contentSlide));
        effect.Exit = -1;
        Record(exam, (object)pres, 1, "Exit trên đúng khung nội dung, sai nhóm Entrance", false, AnimationEvidence(contentSlide));
        ClearAnimation(contentSlide);
        contentSlide.TimeLine.MainSequence.AddEffect(contentSlide.Shapes.Title, 1);
        Record(exam, (object)pres, 1, "Entrance trên tiêu đề, sai khung nội dung", false, AnimationEvidence(contentSlide));
        ClearAnimation(contentSlide);
        dynamic rectangle = contentSlide.Shapes.AddShape(1, 50, 500, 120, 30);
        contentSlide.TimeLine.MainSequence.AddEffect(rectangle, 1);
        Record(exam, (object)pres, 1, "Entrance trên hình chữ nhật, sai khung nội dung", false, AnimationEvidence(contentSlide));
        ClearAnimation(contentSlide);
        dynamic otherSlide = Slide(pres, "Lịch học");
        otherSlide.TimeLine.MainSequence.AddEffect(otherSlide.Shapes.Title, 1);
        Record(exam, (object)pres, 1, "Entrance chỉ có trên slide khác", false, AnimationEvidence(contentSlide));

        foreach (int type in new[] { 10, 2, 48 })
        {
            ClearAnimation(contentSlide);
            contentSlide.TimeLine.MainSequence.AddEffect(body, type);
            Record(exam, (object)pres, 1, $"Entrance khác Appear, EffectType={type}", true, AnimationEvidence(contentSlide));
        }
        foreach (int type in new[] { 61, 52, 86 })
        {
            ClearAnimation(contentSlide);
            contentSlide.TimeLine.MainSequence.AddEffect(body, type);
            Record(exam, (object)pres, 1, $"Emphasis/Motion Path không phải Entrance, EffectType={type}", false, AnimationEvidence(contentSlide));
        }
        RecordCheck((object)pres, "Đề chỉ yêu cầu có animation vẫn chấp nhận Motion Path", """{"type":"ppt.animation","slide_title":"Nội dung khóa học"}""", true);
        RecordCheck((object)pres, "Chỉ yêu cầu đúng khung nội dung, không yêu cầu nhóm hiệu ứng", """{"type":"ppt.animation","slide_title":"Nội dung khóa học","target":"content"}""", true);
        ClearAnimation(contentSlide);
        contentSlide.TimeLine.MainSequence.AddEffect(body, 61);
        contentSlide.TimeLine.MainSequence.AddEffect(contentSlide.Shapes.Title, 1);
        Record(exam, (object)pres, 1, "Entrance ở tiêu đề và Emphasis ở nội dung không được ghép thành đạt", false, AnimationEvidence(contentSlide));
        RecordCheck((object)pres, "Chỉ yêu cầu nhóm Entrance, không giới hạn đối tượng", """{"type":"ppt.animation","slide_title":"Nội dung khóa học","category":"entrance"}""", true);
        RecordCheck((object)pres, "Nhóm animation không hợp lệ phải báo sai", """{"type":"ppt.animation","slide":2,"category":"unknown"}""", false);
        RecordCheck((object)pres, "Đối tượng animation không hợp lệ phải báo sai", """{"type":"ppt.animation","slide":2,"target":"unknown"}""", false);
        ClearAnimation(contentSlide);
        contentSlide.TimeLine.MainSequence.AddEffect(body, 1);
        contentSlide.TimeLine.MainSequence.AddEffect(contentSlide.Shapes.Title, 1);
        RecordCheck((object)pres, "min chỉ đếm các hiệu ứng trên đúng khung nội dung", """{"type":"ppt.animation","slide":2,"category":"entrance","target":"content","min":2}""", false);
        contentSlide.TimeLine.MainSequence.AddEffect(body, 10);
        RecordCheck((object)pres, "Đủ hai Entrance trên đúng khung nội dung", """{"type":"ppt.animation","slide":2,"category":"entrance","target":"content","min":2}""", true);
        string bodyName = Com.Str(body.Name);
        RecordCheck((object)pres, "Có thể giới hạn animation theo tên đối tượng", JsonSerializer.Serialize(new { type = "ppt.animation", slide = 2, category = "entrance", shape_name = bodyName }), true);
        RecordCheck((object)pres, "Tên đối tượng không tồn tại phải báo sai", """{"type":"ppt.animation","slide":2,"category":"entrance","shape_name":"missing"}""", false);
        RecordCheck((object)pres, "Có Entrance trên tiêu đề khi đề yêu cầu title", """{"type":"ppt.animation","slide":2,"category":"entrance","target":"title"}""", true);
        RecordCheck((object)pres, "min=0 không được tự động đạt", """{"type":"ppt.animation","slide":2,"min":0}""", false);
        foreach (var (category, type, exit) in new[] { ("exit", 1, -1), ("emphasis", 52, 0), ("motion_path", 86, 0) })
        {
            ClearAnimation(contentSlide);
            dynamic categoryEffect = contentSlide.TimeLine.MainSequence.AddEffect(body, type);
            if (exit == -1) categoryEffect.Exit = exit;
            RecordCheck((object)pres, $"Nhận đúng nhóm {category} khi đề khai báo", JsonSerializer.Serialize(new { type = "ppt.animation", slide = 2, category, target = "content" }), true);
        }
        ClearAnimation(contentSlide);
        dynamic triggered = contentSlide.TimeLine.InteractiveSequences.Add();
        dynamic triggerEffect = triggered.AddEffect(body, 1, 0, 4);
        triggerEffect.Timing.TriggerType = 4; // msoAnimTriggerOnShapeClick
        triggerEffect.Timing.TriggerShape = rectangle;
        string beforeName = Com.Str(pres.FullName);
        int beforeSaved = Com.Int(pres.Saved);
        Record(exam, (object)pres, 1, "Entrance kích hoạt bằng Trigger vẫn đúng yêu cầu", true);
        if (Com.Str(pres.FullName) != beforeName || Com.Int(pres.Saved) != beforeSaved)
            throw new Exception("Grading changed the presentation path or Saved state");
        triggerEffect.Delete();

        ClearAnimation(contentSlide);
        dynamic prefix = Com.Item(pres.Slides, 1);
        string originalTitle = Com.Str(prefix.Shapes.Title.TextFrame.TextRange.Text);
        prefix.Shapes.Title.TextFrame.TextRange.Text = "Nội dung khóa học bổ sung";
        prefix.TimeLine.MainSequence.AddEffect(Com.Item(prefix.Shapes.Placeholders, 2), 1);
        Record(exam, (object)pres, 1, "Ưu tiên đúng tiêu đề, không nhận animation của slide có tiêu đề dài hơn", false);
        RecordCheck((object)pres, "Tiêu đề tìm kiếm khớp nhiều slide phải báo không xác định", """{"type":"ppt.animation","slide_title":"Nội dung"}""", false);
        prefix.Shapes.Title.TextFrame.TextRange.Text = originalTitle;

        dynamic first = Com.Item(pres.Slides, 1);
        foreach (dynamic sh in first.NotesPage.Shapes)
            if (Com.Int(sh.Type) == 14 && Com.Int(sh.PlaceholderFormat.Type) == 2) sh.TextFrame.TextRange.Text = "";
        dynamic wrongNotes = first.NotesPage.Shapes.AddTextbox(1, 10, 10, 400, 40);
        wrongNotes.TextFrame.TextRange.Text = "Chào mừng các bạn học viên";
        Record(exam, (object)pres, 5, "Chữ nằm ngoài vùng ghi chú người trình bày không được nhận là Notes", false);
        RecordCheck((object)pres, "Tiêu chí Notes thiếu nội dung phải báo sai", """{"type":"ppt.notes","slide":1,"text":""}""", false);
        foreach (dynamic sh in first.NotesPage.Shapes)
            if (Com.Int(sh.Type) == 14 && Com.Int(sh.PlaceholderFormat.Type) == 2) sh.TextFrame.TextRange.Text = "Nội dung khác";
        Record(exam, (object)pres, 5, "Có Notes nhưng sai nội dung vẫn không đạt", false);
        RecordCheck((object)pres, "Chỉ số slide 0 phải báo sai", """{"type":"ppt.slide_at","index":0}""", false);
        while (Com.Int(pres.Slides.Count) > 0) Com.Item(pres.Slides, 1).Delete();
        RecordCheck((object)pres, "Không có slide không được đạt Transition cho tất cả", """{"type":"ppt.transition","all":true}""", false);
    }

    private static dynamic Slide(dynamic pres, string title)
    {
        foreach (dynamic slide in pres.Slides)
            if (Com.True(slide.Shapes.HasTitle) && Com.Str(slide.Shapes.Title.TextFrame.TextRange.Text) == title) return slide;
        throw new Exception("Cannot find slide: " + title);
    }

    private static void ClearAnimation(dynamic slide)
    {
        dynamic sequence = slide.TimeLine.MainSequence;
        while (Com.Int(sequence.Count) > 0) Com.Item(sequence, 1).Delete();
    }

    private static string AnimationEvidence(dynamic slide)
    {
        dynamic sequence = slide.TimeLine.MainSequence;
        var parts = new List<string> { $"MainSequence.Count={Com.Int(sequence.Count)}" };
        foreach (dynamic effect in sequence)
            parts.Add($"EffectType={Com.Int(effect.EffectType)}; Exit={Com.Int(effect.Exit)}; Shape={Com.Str(effect.Shape.Name)}; PlaceholderType={(Com.Int(effect.Shape.Type) == 14 ? Com.Int(effect.Shape.PlaceholderFormat.Type) : 0)}");
        return string.Join(" | ", parts);
    }

    private static void TestExcel(Exam exam, OfficeSession session)
    {
        dynamic wb = session.Doc;
        RecordAll(exam, (object)wb, "File mẫu chưa làm bài", false);
        CompleteExcel((object)wb);
        dynamic ws = Com.Item(wb.Worksheets, 1);
        dynamic table = Com.Item(ws.ListObjects, 1);
        dynamic chart = Com.Item(ws.ChartObjects(), 1).Chart;
        dynamic series = Com.Item(chart.SeriesCollection(), 1);
        RecordAll(exam, (object)wb, "Hoàn thành đầy đủ yêu cầu", true);

        // Excel can refill a calculated Table column automatically; use the normal
        // worksheet state (as before the Table task) for an isolated incorrect cell.
        table.Unlist();
        ws.Range["E6"].Formula = "=1";
        if (Com.Dbl(ws.Range["E4"].Value2) != 30000000 || Com.Dbl(ws.Range["E11"].Value2) != 28000000 || Com.Dbl(ws.Range["E6"].Value2) != 1)
            throw new Exception("Revenue test must change only the middle cell");
        Record(exam, (object)wb, 1, "Công thức sai ở giữa vùng E4:E11 dù hai ô đầu/cuối đúng", false);
        ws.Range["E6"].Formula = "=C6*D6";
        table = ws.ListObjects.Add(1, ws.Range["A3:E11"], Type.Missing, 1);
        table.TableStyle = "TableStyleMedium4";
        ws.Range["E12"].Formula = "=261600000+N(\"SUM(\")";
        Record(exam, (object)wb, 2, "Tổng đúng nhưng chữ SUM chỉ nằm trong chuỗi, không gọi hàm SUM", false);
        ws.Range["H40"].Formula = "=DSUM(A3:E11,\"Doanh thu\",G40:G41)";
        RecordCheck((object)wb, "DSUM không phải hàm SUM", """{"type":"excel.formula_contains","cell":"H40","text":"SUM("}""", false);
        ws.Range["H41"].NumberFormat = "@";
        ws.Range["H41"].Value2 = "=SUM(1,2)";
        RecordCheck((object)wb, "Văn bản giống công thức không được nhận là công thức SUM", """{"type":"excel.formula_contains","cell":"H41","text":"SUM("}""", false);
        ws.Range["H42"].Formula = "=SUM(1,2)";
        ws.Range["H43"].Formula = "=SUM(3,4)";
        RecordCheck((object)wb, "formula_contains hỗ trợ mảng ô khi tất cả đều gọi SUM", """{"type":"excel.formula_contains","cell":["H42","H43"],"text":"SUM("}""", true);
        ws.Range["H43"].Formula = "=7";
        RecordCheck((object)wb, "formula_contains kiểm tra đủ mọi ô trong mảng", """{"type":"excel.formula_contains","cell":["H42","H43"],"text":"SUM("}""", false);
        ws.Range["E12"].Formula = "=sum( E4:E11 )";
        Record(exam, (object)wb, 2, "Hàm SUM hợp lệ có khoảng trắng vẫn đạt", true);

        ws.Range["D4:E12"].NumberFormat = "#,##0.00";
        Record(exam, (object)wb, 3, "Có 2 số thập phân phải trượt yêu cầu 0 số thập phân", false);
        RecordCheck((object)wb, "Đề chỉ yêu cầu contains vẫn chấp nhận #,##0.00", """{"type":"excel.number_format","cell":"D4","contains":"#,##0"}""", true);
        ws.Range["D4:E12"].NumberFormat = "#,##0";
        ws.Range["D7"].NumberFormat = "General";
        Record(exam, (object)wb, 3, "Một ô D7 sai định dạng trong vùng D4:E12 phải trượt", false);
        ws.Range["D4:E12"].NumberFormat = "#,##0%";
        Record(exam, (object)wb, 3, "Kiểu phần trăm không phải kiểu Number theo đề", false);
        ws.Range["D4:E12"].NumberFormat = "\"#,##0\"";
        Record(exam, (object)wb, 3, "Chuỗi ký tự #,##0 không phải định dạng số", false);
        ws.Range["D4:E12"].NumberFormat = "#,##0,";
        Record(exam, (object)wb, 3, "Định dạng chia giá trị cho 1000 không phải Number nguyên theo đề", false);
        ws.Range["D4:E12"].NumberFormat = "$#,##0";
        Record(exam, (object)wb, 3, "Định dạng tiền tệ không phải Number theo đề", false);
        ws.Range["D4:E12"].NumberFormat = "#,##0;[Red](#,##0)";
        Record(exam, (object)wb, 3, "Number 0 số lẻ với kiểu số âm khác vẫn hợp lệ", true);
        ws.Range["D4:E12"].NumberFormat = "#,##0";
        ws.Range["H20"].NumberFormat = "#,##0";
        ws.Range["H21"].NumberFormat = "#,##0.00";
        RecordCheck((object)wb, "Kiểm tra từng ô cho range có định dạng khác nhau nhưng đều thỏa contains", """{"type":"excel.number_format","cell":"H20:H21","contains":"#,##0"}""", true);

        ws.Range["G20:G24"].Merge();
        ws.Range["G20"].HorizontalAlignment = -4108;
        RecordCheck((object)wb, "Gộp 5 ô theo cột không được nhận nhầm 5 ô theo hàng", """{"type":"excel.merged","range":"G20:K20","center":true}""", false);
        ws.Range["G20:G24"].UnMerge();
        ws.Range["G20:K20"].Merge();
        ws.Range["G20"].HorizontalAlignment = -4108;
        RecordCheck((object)wb, "Gộp đúng vùng và căn giữa vẫn đạt", """{"type":"excel.merged","range":"G20:K20","center":true}""", true);
        ws.Range["G20"].HorizontalAlignment = -4131;
        RecordCheck((object)wb, "Đề không yêu cầu center vẫn cho phép gộp căn trái", """{"type":"excel.merged","range":"G20:K20"}""", true);
        RecordCheck((object)wb, "Đề yêu cầu center phải loại gộp căn trái", """{"type":"excel.merged","range":"G20:K20","center":true}""", false);

        ws.Range["G26:H26"].Font.Bold = false;
        ws.Range["G26"].Font.Bold = true;
        RecordCheck((object)wb, "Font đậm không đồng nhất không đạt yêu cầu bỏ đậm toàn vùng", """{"type":"excel.font","cell":"G26:H26","bold":false}""", false);
        ws.Range["G27:H27"].Font.Italic = false;
        ws.Range["G27"].Font.Italic = true;
        RecordCheck((object)wb, "Font nghiêng không đồng nhất không đạt yêu cầu bỏ nghiêng toàn vùng", """{"type":"excel.font","cell":"G27:H27","italic":false}""", false);
        ws.Range["G26:H26"].Font.Bold = false;
        RecordCheck((object)wb, "Font đồng nhất bỏ đậm vẫn đạt", """{"type":"excel.font","cell":"G26:H26","bold":false}""", true);

        table.Resize(ws.Range["A3:D11"]);
        Record(exam, (object)wb, 4, "Table đúng style nhưng sai vùng A3:E11 phải trượt", false);
        RecordCheck((object)wb, "Đề chỉ yêu cầu style không ép vùng Table", """{"type":"excel.table","sheet":1,"style":"TableStyleMedium4"}""", true);
        table.Resize(ws.Range["A3:E11"]);
        table.ShowHeaders = false;
        Record(exam, (object)wb, 4, "Ẩn tiêu đề Table không đạt yêu cầu có tiêu đề", false);
        RecordCheck((object)wb, "Yêu cầu tiêu đề Table được kiểm tra độc lập với range", """{"type":"excel.table","sheet":1,"headers":true}""", false);
        table.ShowHeaders = true;
        dynamic extraTable = ws.ListObjects.Add(1, ws.Range["G30:H32"], Type.Missing, 1);
        extraTable.TableStyle = "TableStyleMedium2";
        RecordCheck((object)wb, "min_count=2 phải có đủ 2 Table đúng style yêu cầu", """{"type":"excel.table","sheet":1,"min_count":2,"style":"TableStyleMedium4"}""", false);
        RecordCheck((object)wb, "Đề chỉ yêu cầu 2 Table không ép style", """{"type":"excel.table","sheet":1,"min_count":2}""", true);

        // Showing Table headers can insert a row. Start the chart cases from a
        // clean completed workbook so Table mutations cannot shift their data.
        session.Restart();
        wb = session.Doc;
        CompleteExcel((object)wb);
        ws = Com.Item(wb.Worksheets, 1);
        chart = Com.Item(ws.ChartObjects(), 1).Chart;
        series = Com.Item(chart.SeriesCollection(), 1);
        series.Values = ws.Range["D4:D11"];
        Record(exam, (object)wb, 5, "Biểu đồ đúng loại/tiêu đề nhưng dùng Học phí thay Doanh thu", false);
        RecordCheck((object)wb, "Đề chỉ yêu cầu loại biểu đồ không ép nguồn dữ liệu", """{"type":"excel.chart","sheet":1,"chart_type":51}""", true);
        series.Values = ws.Range["E4:E11"];
        series.XValues = ws.Range["C4:C11"];
        Record(exam, (object)wb, 5, "Biểu đồ sai nhãn Khóa học phải trượt", false);
        series.XValues = ws.Range["B4:B11"];
        chart.ChartTitle.Text = "Sai " + "Doanh thu theo khóa học";
        Record(exam, (object)wb, 5, "Tiêu đề có thêm chữ không đạt yêu cầu tiêu đề chính xác", false);
        RecordCheck((object)wb, "title_contains vẫn chấp nhận tiêu đề dài hơn", """{"type":"excel.chart","chart_type":51,"title_contains":"Doanh thu theo khóa học"}""", true);
        chart.ChartTitle.Text = "Doanh thu theo khóa học";
        dynamic extraSeries = chart.SeriesCollection().NewSeries();
        extraSeries.Values = ws.Range["D4:D11"];
        extraSeries.XValues = ws.Range["B4:B11"];
        Record(exam, (object)wb, 5, "Biểu đồ có thêm chuỗi dữ liệu Học phí không đúng đề", false);
        extraSeries.Delete();
        wb.Application.Calculate();
        chart.Refresh();
        Record(exam, (object)wb, 5, "Biểu đồ đủ loại, tên, nhãn và doanh thu đúng vẫn đạt", true, ChartEvidence((object)chart, (object)ws));

        RecordCheck((object)wb, "cell_value thiếu ô phải báo sai cấu hình", """{"type":"excel.cell_value","value":1}""", false);
        RecordCheck((object)wb, "number_format thiếu ô phải báo sai cấu hình", """{"type":"excel.number_format","contains":"0"}""", false);
        RecordCheck((object)wb, "font thiếu ô phải báo sai cấu hình", """{"type":"excel.font","bold":true}""", false);

        dynamic other = wb.Worksheets.Add(Type.Missing, ws);
        other.Name = "Khac";
        chart = chart.Location(2, "Khac");
        RecordCheck((object)wb, "Biểu đồ ở sheet khác không thỏa sheet được yêu cầu", """{"type":"excel.chart","sheet":1,"chart_type":51}""", false);
        RecordCheck((object)wb, "Không khai báo sheet thì biểu đồ ở sheet khác vẫn được tìm thấy", """{"type":"excel.chart","chart_type":51}""", true);
        other.Activate();
        Record(exam, (object)wb, 6, "Chấm Freeze Panes đúng khi người dùng đang ở sheet khác", true);
        if (Com.Str(wb.ActiveSheet.Name) != "Khac") throw new Exception("Freeze Panes grading changed active sheet");
    }

    private static void CompleteExcel(object workbook)
    {
        dynamic wb = workbook;
        dynamic ws = Com.Item(wb.Worksheets, 1);
        ws.Range["A1:E1"].Merge();
        ws.Range["A1:E1"].HorizontalAlignment = -4108;
        for (int i = 4; i <= 11; i++) ws.Range[$"E{i}"].Formula = $"=C{i}*D{i}";
        ws.Range["E12"].Formula = "=SUM(E4:E11)";
        ws.Range["D4:E12"].NumberFormat = "#,##0";
        dynamic table = ws.ListObjects.Add(1, ws.Range["A3:E11"], Type.Missing, 1);
        table.TableStyle = "TableStyleMedium4";
        dynamic chart = ws.ChartObjects().Add(360, 20, 500, 300).Chart;
        chart.ChartType = 51;
        dynamic series = chart.SeriesCollection().NewSeries();
        series.Name = "Doanh thu";
        series.Values = ws.Range["E4:E11"];
        series.XValues = ws.Range["B4:B11"];
        chart.HasTitle = true;
        chart.ChartTitle.Text = "Doanh thu theo khóa học";
        ws.Activate();
        dynamic window = wb.Application.ActiveWindow;
        window.FreezePanes = false;
        window.SplitRow = 3;
        window.SplitColumn = 0;
        window.FreezePanes = true;
        wb.Application.Calculate();
    }

    private static string ChartEvidence(object chartObject, object worksheet)
    {
        dynamic chart = chartObject, ws = worksheet;
        static string ShowValues(object value) => value is Array array ? string.Join(",", array.Cast<object>()) : value?.ToString() ?? "null";
        var evidence = new List<string> { $"SeriesCount={Com.Int(chart.SeriesCollection().Count)}", "ExpectedValues=" + ShowValues((object)ws.Range["E4:E11"].Value2), "ExpectedCategories=" + ShowValues((object)ws.Range["B4:B11"].Value2) };
        foreach (dynamic series in chart.SeriesCollection())
            evidence.Add("Formula=" + Com.Str(series.Formula) + "; Values=" + ShowValues((object)series.Values) + "; Categories=" + ShowValues((object)series.XValues));
        return string.Join(" | ", evidence);
    }

    private static void WriteReport()
    {
        var report = new
        {
            Timestamp = DateTimeOffset.Now,
            Runtime = Environment.Version.ToString(),
            OfficeVersions = Versions,
            Observations = Rows.Count,
            Matched = Rows.Count(r => r.Expected == r.Actual),
            Mismatches = Rows.Count(r => r.Expected != r.Actual),
            InfrastructureErrors = Errors,
            Results = Rows
        };
        File.WriteAllText(Path.Combine(_output, "results.json"), JsonSerializer.Serialize(report, new JsonSerializerOptions { WriteIndented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }), new UTF8Encoding(true));
        var lines = new List<string> { "MOS TRAINER — KẾT QUẢ KIỂM THỬ OFFICE THẬT", $"Thời điểm: {DateTimeOffset.Now:yyyy-MM-dd HH:mm:ss zzz}", "Nạp đề exam.json và bộ chấm đang build; không thay đổi đề trong quá trình chạy.", "Các ca *-regression dùng tiêu chí JSON riêng để kiểm tra tính tương thích và lỗi của từng môn.", "Kỳ vọng dựa trên nội dung yêu cầu của đề/ca thử; Actual là kết quả Grader trả về.", "" };
        foreach (var version in Versions) lines.Add($"Office {version.Key}: {version.Value}");
        foreach (var group in Rows.GroupBy(r => new { r.Exam, r.Scenario }))
        {
            lines.Add("");
            lines.Add($"{group.Key.Exam} — {group.Key.Scenario}");
            foreach (var r in group)
            {
                lines.Add($"  C{r.Task} {r.Title}: kỳ vọng {(r.Expected ? "ĐẠT" : "SAI")}, thực tế {(r.Actual ? "ĐẠT" : "SAI")} — {(r.Expected == r.Actual ? "KHỚP" : "LỆCH")}");
                if (r.Messages.Length > 0) lines.Add("    " + string.Join(" | ", r.Messages));
                if (r.Evidence.Length > 0) lines.Add("    " + r.Evidence);
            }
        }
        lines.Add($"\nTổng: {Rows.Count} lượt chấm, {Rows.Count(r => r.Expected == r.Actual)} khớp kỳ vọng, {Rows.Count(r => r.Expected != r.Actual)} lệch kỳ vọng, {Errors.Count} lỗi chạy kiểm thử.");
        lines.AddRange(Errors);
        File.WriteAllLines(Path.Combine(_output, "ket-qua-kiem-thu.txt"), lines, new UTF8Encoding(true));
    }

    private record TestRow(string Exam, int Task, string Title, string Scenario, bool Expected, bool Actual, string[] Messages, string Evidence);
}
