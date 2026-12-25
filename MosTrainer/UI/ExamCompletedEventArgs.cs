using MosTrainer.Grading;
using MosTrainer.Models;

namespace MosTrainer.UI;

public sealed class ExamCompletedEventArgs : EventArgs
{
    public Exam Exam { get; }
    public string Student { get; }
    public List<TaskResult> Results { get; }
    public TimeSpan Elapsed { get; }

    public ExamCompletedEventArgs(Exam exam, string student, List<TaskResult> results, TimeSpan elapsed)
    {
        Exam = exam;
        Student = student;
        Results = results;
        Elapsed = elapsed;
    }
}
