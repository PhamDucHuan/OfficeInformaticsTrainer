using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using MosTrainer.Grading;
using MosTrainer.Models;
using MosTrainer.UI;

internal static class Program
{
    private static readonly List<object> Results = new();
    private static int _failed;

    [STAThread]
    private static int Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        string root = Path.GetFullPath(args.Length == 0 ? "." : args[0]);
        string output = Path.Combine(root, "artifacts", "program-split-tests");
        Directory.CreateDirectory(output);
        string source = Path.Combine(root, "MosTrainer", "Exams", "word-01");
        string fixture = Path.Combine(output, "fixtures");
        WriteExam(fixture, "legacy-mos", null, "MOS_MARKER", source, officeVersion: null);
        WriteExam(fixture, "basic-word", " CNTT-BASIC ", "BASIC_MARKER", source);
        WriteExam(fixture, "advanced-word", " CNTT-ADVANCED ", "ADVANCED_MARKER", source);
        var markers = new Dictionary<string, string>
        {
            [ExamPrograms.Mos] = "MOS_MARKER",
            [ExamPrograms.Basic] = "BASIC_MARKER",
            [ExamPrograms.Advanced] = "ADVANCED_MARKER"
        };
        var errors = new List<string>();
        var exams = ExamLoader.LoadAll(fixture, errors);
        Check("Mixed bank loads all three groups", exams.Count == 3 && errors.Count == 0);
        Check("Legacy exam without program remains MOS", exams.Single(e => e.Id == "legacy-mos").ProgramKey == ExamPrograms.Mos);
        Check("Legacy exam without version remains Office 365", exams.Single(e => e.Id == "legacy-mos").OfficeVersionKey == OfficeVersions.Office365);
        Check("Basic program is normalized", exams.Single(e => e.Id == "basic-word").ProgramKey == ExamPrograms.Basic);
        Check("Advanced program is normalized", exams.Single(e => e.Id == "advanced-word").ProgramKey == ExamPrograms.Advanced);
        string invalid = Path.Combine(output, "invalid-fixture");
        WriteExam(invalid, "invalid", "unknown", "INVALID", source);
        errors.Clear();
        Check("Unknown program is rejected", ExamLoader.LoadAll(invalid, errors).Count == 0 && errors.Count == 1);
        Check("MOS retains legacy history path", ResultStore.FilePath == ResultStore.PathForProgram(ExamPrograms.Mos));
        Check("Basic results use a separate file", !ResultStore.PathForProgram(ExamPrograms.Basic).Equals(ResultStore.FilePath, StringComparison.OrdinalIgnoreCase));
        Check("All three history files are distinct", markers.Keys.Select(ResultStore.PathForProgram).Distinct(StringComparer.OrdinalIgnoreCase).Count() == 3);
        Check("Advanced history has the expected filename", Path.GetFileName(ResultStore.PathForProgram(" CNTT-ADVANCED ")) == "ket-qua-cntt-nang-cao.csv");

        foreach (var size in new[] { new Size(1000, 680), new Size(1180, 760) })
        foreach (var program in markers.Keys)
        {
            using var form = new MainForm(fixture, program);
            form.Show(); form.MinimumSize = Size.Empty; form.Size = size; Application.DoEvents();
            var controls = All(form).ToList();
            var tiles = controls.Where(c => c.GetType().Name == "ExamTile").ToList();
            string expected = markers[program];
            Check($"{program}/{size}: no exam leaks across groups", tiles.Count == 1 && tiles[0].AccessibleName.Contains(expected) && !markers.Where(m => m.Key != program).Any(m => tiles.Any(c => c.AccessibleName.Contains(m.Value))));
            Check($"{program}/{size}: heading identifies group", controls.OfType<Label>().Any(l => l.Text == "Thi " + ExamPrograms.Display(program)));
            Check($"{program}/{size}: all three group entries are visible", controls.OfType<Button>().Count(b => b.Text.StartsWith("▦") && b.Visible) == 3);
            Check($"{program}/{size}: group labels fit", controls.OfType<Button>().Where(b => b.Text.StartsWith("▦")).All(b => b.GetPreferredSize(Size.Empty).Width <= b.Width));
            Check($"{program}/{size}: exam start is available", controls.OfType<Button>().Single(b => b.AccessibleName == "Làm bài").Enabled);
            var name = controls.OfType<TextBox>().Single(t => t.AccessibleName == "Họ tên học viên");
            name.Text = "KIỂM THỬ PHÂN NHÓM";
            foreach (var target in markers.Keys.Where(p => p != program))
            {
                controls.OfType<Button>().Single(b => b.Text == "▦   Thi " + ExamPrograms.Display(target)).PerformClick();
                Application.DoEvents();
                var switched = All(form).Where(c => c.GetType().Name == "ExamTile").ToList();
                Check($"{program}/{size}: switch to {target} selects its own exam and retains student", switched.Count == 1 && switched[0].AccessibleName.Contains(markers[target]) && name.Text == "KIỂM THỬ PHÂN NHÓM");
            }
        }
        foreach (var program in new[] { ExamPrograms.Basic, ExamPrograms.Advanced })
        {
            using var form = new MainForm(Path.Combine(root, "MosTrainer", "Exams"), program);
            form.Show(); Application.DoEvents();
            var controls = All(form).ToList();
            var sets = controls.Where(c => c.GetType().Name == "ExamTile").Select(c => (Exam)c.GetType().GetProperty("Exam").GetValue(c)).ToList();
            Check($"{program} bank shows combined sets with its required sections", sets.Count == (program == ExamPrograms.Basic ? 5 : 24) && sets.All(e => e.IsCombined && e.Sections.Select(s => s.AppKey).SequenceEqual(CnttExamStructure.RequiredApps(program))));
            var start = controls.OfType<Button>().Single(b => b.AccessibleName == "Làm bài");
            Check($"{program} bank does not expose MOS-only filters or exams", sets.All(e => e.ProgramKey == program) && controls.OfType<ComboBox>().Where(c => c.AccessibleName == "Phiên bản Office").All(c => !c.Visible) && controls.OfType<Button>().Where(b => b.Tag is string app && app == "word").All(b => !b.Visible));
        }
        foreach (var program in new[] { ExamPrograms.Basic, ExamPrograms.Advanced })
        {
            using var history = new HistoryForm(Path.Combine(output, "no-history.csv"), program);
            history.Show(); Application.DoEvents();
            Check($"{program} history is labelled separately", All(history).Any(c => c.Text == "Kết quả thi " + ExamPrograms.Display(program)));
        }
        CheckOfficeVersions(root, output, source);
        File.WriteAllText(Path.Combine(output, "results.json"), JsonSerializer.Serialize(new { Timestamp = DateTimeOffset.Now, Total = Results.Count, Failures = _failed, Results }, new JsonSerializerOptions { WriteIndented = true }), Encoding.UTF8);
        Console.WriteLine($"DONE {Results.Count} checks, {_failed} failures.");
        return _failed == 0 ? 0 : 1;
    }

    private static void CheckOfficeVersions(string root, string output, string source)
    {
        string fixture = Path.Combine(output, "version-fixtures");
        WriteExam(fixture, "word-365", "mos", "WORD_365", source, officeVersion: null);
        WriteExam(fixture, "word-2019", "mos", "WORD_2019", source, " Office-2019 ");
        WriteExam(fixture, "excel-2016", "mos", "EXCEL_2016", Path.Combine(root, "MosTrainer", "Exams", "excel-01"), "2016");
        WriteExam(fixture, "basic-2019", "cntt-basic", "BASIC_2019", source, "2019");
        var errors = new List<string>();
        var exams = ExamLoader.LoadAll(fixture, errors);
        Check("Versions: mixed bank loads", exams.Count == 4 && errors.Count == 0);
        Check("Versions: Office 2019 is normalized", exams.Single(e => e.Id == "word-2019").OfficeVersionKey == OfficeVersions.Office2019);
        string invalid = Path.Combine(output, "invalid-version-fixture");
        WriteExam(invalid, "unknown-office", "mos", "UNKNOWN", source, "unknown");
        errors.Clear();
        Check("Versions: invalid MOS version is reported", ExamLoader.LoadAll(invalid, errors).Count == 0 && errors.Count == 1);

        foreach (var size in new[] { new Size(1000, 680), new Size(1180, 760) })
        {
            using var form = new MainForm(fixture);
            form.Show(); form.MinimumSize = Size.Empty; form.Size = size; Application.DoEvents();
            var controls = All(form).ToList();
            var versions = controls.OfType<ComboBox>().Single(c => c.AccessibleName == "Phiên bản Office");
            var name = controls.OfType<TextBox>().Single(t => t.AccessibleName == "Họ tên học viên");
            var start = controls.OfType<Button>().Single(b => b.AccessibleName == "Làm bài");
            name.Text = "KIỂM THỬ PHIÊN BẢN";
            Check($"Versions/{size}: three choices default to 365", versions.Visible && versions.Items.Count == 3 && (string)versions.SelectedValue == OfficeVersions.Office365);
            Check($"Versions/{size}: 365 has only its own exam", HasOnly("WORD_365"));
            controls.OfType<Button>().Single(b => (string)b.Tag == "word").PerformClick();
            versions.SelectedValue = OfficeVersions.Office2019; Application.DoEvents();
            Check($"Versions/{size}: Word 2019 does not show Word 365", HasOnly("WORD_2019") && start.Enabled);
            versions.SelectedValue = OfficeVersions.Office2016; Application.DoEvents();
            Check($"Versions/{size}: missing Word 2016 cannot start Excel 2016", !Tiles().Any() && !start.Visible && !start.Enabled && All(form).Any(c => c.Text.StartsWith("Chưa có bài thi MOS · Office 2016 cho Word")));
            controls.OfType<Button>().Single(b => (string)b.Tag == "excel").PerformClick(); Application.DoEvents();
            Check($"Versions/{size}: application filter finds Excel 2016", HasOnly("EXCEL_2016") && start.Enabled);
            versions.SelectedValue = OfficeVersions.Office365; Application.DoEvents();
            Check($"Versions/{size}: changing version retains application filter", !Tiles().Any() && !start.Enabled);
            controls.OfType<Button>().Single(b => (string)b.Tag == "all").PerformClick(); Application.DoEvents();
            Check($"Versions/{size}: all restores Office 365", HasOnly("WORD_365") && name.Text == "KIỂM THỬ PHIÊN BẢN");
            versions.SelectedValue = OfficeVersions.Office2019; Application.DoEvents();
            controls.OfType<Button>().Single(b => b.Text == "▦   Thi CNTT cơ bản").PerformClick(); Application.DoEvents();
            Check($"Versions/{size}: CNTT ignores the MOS version selector", !versions.Visible && HasOnly("BASIC_2019"));
            controls.OfType<Button>().Single(b => b.Text == "▦   Thi MOS").PerformClick(); Application.DoEvents();
            Check($"Versions/{size}: returning to MOS retains selected version", versions.Visible && (string)versions.SelectedValue == OfficeVersions.Office2019 && HasOnly("WORD_2019"));

            List<Control> Tiles() => All(form).Where(c => c.GetType().Name == "ExamTile").ToList();
            bool HasOnly(string marker) => Tiles().Count == 1 && Tiles()[0].AccessibleName.Contains(marker);
        }

        errors.Clear();
        var shipped = ExamLoader.LoadAll(Path.Combine(root, "MosTrainer", "Exams"), errors);
        Check("Versions: Office 365 retains its three original exams", errors.Count == 0 && shipped.Count(e => e.ProgramKey == ExamPrograms.Mos && e.OfficeVersionKey == OfficeVersions.Office365) == 3);
        using var production = new MainForm(Path.Combine(root, "MosTrainer", "Exams"));
        production.Show(); Application.DoEvents();
        var selector = All(production).OfType<ComboBox>().Single(c => c.AccessibleName == "Phiên bản Office");
        string previewFolder = Path.Combine(root, "artifacts", "mos-versions");
        Directory.CreateDirectory(previewFolder);
        foreach (string version in OfficeVersions.All)
        {
            selector.SelectedValue = version; Application.DoEvents();
            var tiles = All(production).Where(c => c.GetType().Name == "ExamTile").ToList();
            int expected = version == OfficeVersions.Office365 ? 3 : version == OfficeVersions.Office2019 ? shipped.Count(e => e.OfficeVersionKey == version && e.Category == ExamCollections.Practice) : 0;
            Check($"Versions: shipped Office {version} shows the expected bank", expected > 0 ? tiles.Count == expected : tiles.Count == 0 && All(production).Any(c => c.Text.StartsWith("Chưa có bài thi MOS · Office " + version)) && !All(production).OfType<Button>().Single(b => b.AccessibleName == "Làm bài").Enabled);
            using var preview = new Bitmap(production.Width, production.Height);
            production.DrawToBitmap(preview, new Rectangle(Point.Empty, production.Size));
            preview.Save(Path.Combine(previewFolder, $"mos-office-{version}.png"), System.Drawing.Imaging.ImageFormat.Png);
        }
    }

    private static void WriteExam(string root, string id, string program, string title, string source, string officeVersion = OfficeVersions.Office365)
    {
        string directory = Path.Combine(root, id);
        Directory.CreateDirectory(directory);
        var json = JsonNode.Parse(File.ReadAllText(Path.Combine(source, "exam.json"))).AsObject();
        json["id"] = id;
        json["title"] = title;
        if (program == null) json.Remove("program"); else json["program"] = program;
        if (officeVersion == null) json.Remove("officeVersion"); else json["officeVersion"] = officeVersion;
        File.WriteAllText(Path.Combine(directory, "exam.json"), json.ToJsonString(), Encoding.UTF8);
        string template = json["template"].GetValue<string>();
        File.Copy(Path.Combine(source, template), Path.Combine(directory, template), true);
    }

    private static IEnumerable<Control> All(Control parent)
    {
        foreach (Control child in parent.Controls)
        {
            yield return child;
            foreach (var nested in All(child)) yield return nested;
        }
    }

    private static void Check(string name, bool pass)
    {
        Results.Add(new { name, pass });
        if (!pass) _failed++;
        Console.WriteLine($"{(pass ? "OK" : "FAIL")} {name}");
    }
}
