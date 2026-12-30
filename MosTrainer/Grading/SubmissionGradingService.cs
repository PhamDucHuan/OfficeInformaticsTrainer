using MosTrainer.Office;

namespace MosTrainer.Grading;

public static class SubmissionGradingService
{
    public static Task<List<TaskResult>> GradeAsync(StudySubmission submission, Action<int, int> progress = null)
    {
        if (submission == null) throw new ArgumentNullException(nameof(submission));
        var completion = new TaskCompletionSource<List<TaskResult>>(TaskCreationOptions.RunContinuationsAsynchronously);
        var worker = new Thread(() =>
        {
            try { completion.TrySetResult(submission.Grade(progress)); }
            catch (Exception error) { completion.TrySetException(error); }
        })
        {
            IsBackground = true,
            Name = "MOS submission grading"
        };
        worker.SetApartmentState(ApartmentState.STA);
        try { worker.Start(); }
        catch (Exception error) { completion.TrySetException(error); }
        return completion.Task;
    }
}
