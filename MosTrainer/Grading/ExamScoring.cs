using MosTrainer.Models;

namespace MosTrainer.Grading;

public sealed record ExamScore(int Score, int Maximum, int Threshold, int Correct, int Pending, int Total, bool? Passed)
{
    public string Verdict => Passed == true ? "Đạt" : Passed == false ? "Không đạt" : "Cần đối chiếu";
}

public static class ExamScoring
{
    public static int Maximum(Exam exam) => exam.ProgramKey == ExamPrograms.Mos && exam.Category == ExamCollections.Practice && !exam.IsMosMock ? 100 : 1000;
    public static bool IsPending(TaskResult result) => result.RequiresReview && !result.HasAutomaticFailure && !result.Passed;
    public static ExamScore Evaluate(Exam exam, IReadOnlyCollection<TaskResult> results)
    {
        int maximum = Maximum(exam), total = Math.Max(exam.QuestionCount, results.Count), correct = results.Count(r => r.Passed), pending = results.Count(IsPending);
        int score = total == 0 ? 0 : (int)Math.Round((decimal)correct * maximum / total, MidpointRounding.AwayFromZero);
        // Compare the actual ratio: rounding 69.95% to 70 must not turn a failed exam into a pass.
        bool? passed = total == 0 ? false : correct * 10L >= total * 7L ? true : (correct + pending) * 10L < total * 7L ? false : null;
        return new(score, maximum, maximum * 7 / 10, correct, pending, total, passed);
    }
}
