using System.Text.Json;
using System.Collections.Concurrent;
using System.Diagnostics;
using MosTrainer.Models;
using MosTrainer.Office;

namespace MosTrainer.Grading;

public record CheckResult(bool Passed, string Message)
{
    public bool RequiresReview { get; init; }
    public static CheckResult Ok() => new(true, "");
    public static CheckResult Fail(string message) => new(false, message);
    public static CheckResult Review(string message) => new(false, message) { RequiresReview = true };
}

public class TaskResult
{
    public int Index { get; init; }
    public ExamTask Task { get; init; }
    public string ProjectId { get; set; } = "";
    public int ProjectNumber { get; set; }
    public int LocalIndex { get; set; } = -1;
    public bool Passed { get; set; }
    public bool RequiresReview { get; set; }
    public bool HasAutomaticFailure { get; set; }
    public int AutomaticallyChecked { get; set; }
    public int AutomaticPassed { get; set; }
    public List<string> Messages { get; } = new();
}

public record QuestionCheckResult(bool? Passed, string Message, TaskResult Result);
public sealed record CriterionTimingSnapshot(string Type, long Count, TimeSpan Total, TimeSpan Maximum, long SlowCount);

/// <summary>Đọc tham số của một tiêu chí trong exam.json.</summary>
public class CheckArgs
{
    private readonly JsonElement _e;

    public CheckArgs(JsonElement e)
    {
        _e = e;
    }

    public string Type => Str("type") ?? "";

    public bool Has(string name) => Get(name) != null;

    public JsonElement? Get(string name) =>
        _e.ValueKind == JsonValueKind.Object && _e.TryGetProperty(name, out var v) && v.ValueKind != JsonValueKind.Null
            ? v
            : null;

    public string Str(string name, string def = null)
    {
        var v = Get(name);
        if (v == null) return def;
        return v.Value.ValueKind == JsonValueKind.String ? v.Value.GetString() : v.Value.ToString();
    }

    public int? Int(string name) => Get(name) is { ValueKind: JsonValueKind.Number } v ? v.GetInt32() : null;

    public double? Dbl(string name) => Get(name) is { ValueKind: JsonValueKind.Number } v ? v.GetDouble() : null;

    public bool? Bool(string name) => Get(name)?.ValueKind switch
    {
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        _ => null
    };

    /// <summary>Chấp nhận cả "A1" lẫn ["A1", "B2"].</summary>
    public List<string> List(string name)
    {
        var v = Get(name);
        if (v == null) return new List<string>();
        if (v.Value.ValueKind == JsonValueKind.Array)
            return v.Value.EnumerateArray().Select(x => x.ValueKind == JsonValueKind.String ? x.GetString() : x.ToString()).ToList();
        return new List<string> { Str(name) };
    }

    /// <summary>Số → int (chỉ số), chuỗi → string (tên). Dùng cho "sheet".</summary>
    public object Key(string name, object def)
    {
        var v = Get(name);
        if (v == null) return def;
        return v.Value.ValueKind == JsonValueKind.Number ? v.Value.GetInt32() : v.Value.GetString();
    }
}

public static class Grader
{
    public delegate CheckResult CheckFn(dynamic doc, CheckArgs a);

    public const int MaxScore = 1000;
    public const int PassScore = 700;
    public static TimeSpan SlowCriterionThreshold { get; } = TimeSpan.FromMilliseconds(250);

    private static readonly Dictionary<string, CheckFn> Checks = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, CriterionTiming> Timings = new(StringComparer.OrdinalIgnoreCase);

    static Grader()
    {
        WordChecks.Register(Checks);
        ExcelChecks.Register(Checks);
        PowerPointChecks.Register(Checks);
        MosRequirementChecks.Register(Checks);
        Mos2016Checks.Register(Checks);
    }

    public static IEnumerable<string> KnownChecks => Checks.Keys.OrderBy(k => k);
    public static IReadOnlyList<CriterionTimingSnapshot> TimingSnapshot() =>
        Timings.Select(pair => pair.Value.Snapshot(pair.Key)).OrderByDescending(item => item.Maximum).ToArray();

    public static bool NeedsDocument(ExamTask task) => task.Checks.Any(e => new CheckArgs(e).Type != "manual.review");

    public static QuestionCheckResult CheckQuestion(int index, ExamTask task, object doc)
    {
        if (task.Checks.Count == 0)
            return new(null, "Chưa có tiêu chí chấm tự động cho câu này. Hãy đối chiếu bài làm với yêu cầu và hình mẫu.", null);
        var result = GradeTask(index, task, doc);
        if (result.RequiresReview && !result.HasAutomaticFailure)
            return new(null, (result.AutomaticPassed > 0 ? $"Đạt {result.AutomaticPassed} tiêu chí tự động. " : "") + "Cần đối chiếu thêm: " + string.Join(" · ", result.Messages), result);
        return new(result.Passed, result.Passed ? "✔ Câu này đã làm đúng." : "✘ Chưa đúng: " + string.Join(" · ", result.Messages), result);
    }

    /// <summary>Chấm một câu. Ném lại lỗi "Office đang bận" để giao diện báo người dùng.</summary>
    public static TaskResult GradeTask(int index, ExamTask task, object doc)
    {
        var result = new TaskResult { Index = index, Task = task, Passed = task.Checks.Count > 0 };
        if (task.Checks.Count == 0) result.Messages.Add("Câu này chưa có tiêu chí chấm.");

        foreach (var element in task.Checks)
        {
            var args = new CheckArgs(element);
            CheckResult r;
            if (!Checks.TryGetValue(args.Type, out var fn))
            {
                r = CheckResult.Fail($"Loại tiêu chí không hợp lệ: \"{args.Type}\".");
            }
            else
            {
                var stopwatch = Stopwatch.StartNew();
                try
                {
                    r = Com.RetryBusy(() => fn(doc, args));
                }
                catch (Exception ex) when (!Com.IsBusy(ex))
                {
                    r = args.Bool("mosRequirement") == true
                        ? CheckResult.Review("Không kiểm tra được bằng Office: " + Root(ex).Message)
                        : CheckResult.Fail("Không kiểm tra được: " + Root(ex).Message);
                }
                finally
                {
                    stopwatch.Stop();
                    var timing = Timings.GetOrAdd(args.Type, _ => new CriterionTiming());
                    timing.Record(args.Type, stopwatch.Elapsed, SlowCriterionThreshold);
                }
            }

            if (!r.Passed)
            {
                result.Passed = false;
                if (!string.IsNullOrEmpty(r.Message)) result.Messages.Add(r.Message);
            }
            if (r.RequiresReview) result.RequiresReview = true;
            else
            {
                result.AutomaticallyChecked++;
                if (r.Passed) result.AutomaticPassed++;
                if (!r.Passed) result.HasAutomaticFailure = true;
            }
        }

        return result;
    }

    public static List<TaskResult> GradeAll(Exam exam, object doc)
    {
        if (exam.StudyOnly && !(exam.ProgramKey == ExamPrograms.Mos && exam.OfficeVersionKey == OfficeVersions.Office2016 && exam.Tasks.Any(NeedsDocument))) throw new InvalidOperationException("Bộ đề này dùng để tự luyện theo hướng dẫn, chưa hỗ trợ chấm điểm tự động.");
        return exam.Tasks.Select((t, i) => GradeTask(i, t, doc)).ToList();
    }

    public static int Score(IReadOnlyCollection<TaskResult> results) =>
        results.Count == 0 ? 0 : (int)Math.Round((double)MaxScore * results.Count(r => r.Passed) / results.Count);

    private static Exception Root(Exception ex)
    {
        while (ex.InnerException != null) ex = ex.InnerException;
        return ex;
    }

    private sealed class CriterionTiming
    {
        private readonly object _gate = new();
        private long _count, _totalTicks, _maximumTicks, _slowCount;

        public void Record(string type, TimeSpan elapsed, TimeSpan threshold)
        {
            lock (_gate)
            {
                _count++;
                _totalTicks += elapsed.Ticks;
                _maximumTicks = Math.Max(_maximumTicks, elapsed.Ticks);
                if (elapsed >= threshold)
                {
                    _slowCount++;
                    Trace.TraceWarning($"Slow grading criterion '{type}': {elapsed.TotalMilliseconds:0} ms ({threshold.TotalMilliseconds:0} ms threshold).");
                }
            }
        }

        public CriterionTimingSnapshot Snapshot(string type)
        {
            lock (_gate) return new(type, _count, TimeSpan.FromTicks(_totalTicks), TimeSpan.FromTicks(_maximumTicks), _slowCount);
        }
    }
}
