using System.Net;
using System.Text.Json;
using MosTrainer.Grading;
using MosTrainer.Models;

namespace MosTrainer.Accounts;

public enum ScoreSyncState { Sent, Queued, Failed }

public sealed partial class AccountClient
{
    // Only score metadata is queued. No credentials, files, answers from documents or question text.
    private sealed class PendingScore
    {
        public PendingScore() { }
        public string AttemptId { get; set; }
        public string Permission { get; set; }
        public string ExamId { get; set; }
        public string Title { get; set; }
        public string Office { get; set; }
        public bool Training { get; set; }
        public long Finished { get; set; }
        public int Duration { get; set; }
        public int Maximum { get; set; }
        public string Answers { get; set; }
    }

    public async Task<ScoreSyncState> SubmitScoreAsync(Exam exam, IReadOnlyCollection<TaskResult> results,
        TimeSpan elapsed, bool training)
    {
        var owner = Profile;
        if (owner == null || !owner.Allows(exam) || results.Count == 0 || results.Count != exam.QuestionCount)
            return ScoreSyncState.Failed;
        var score = new PendingScore
        {
            AttemptId = Guid.NewGuid().ToString("N"),
            Permission = AccountProfile.Permission(exam.ProgramKey, exam.App),
            ExamId = exam.Id, Title = exam.NumberedTitle, Office = exam.OfficeVersionKey,
            Training = training, Finished = DateTimeOffset.UtcNow.ToUnixTimeSeconds(),
            Duration = Math.Max(0, (int)elapsed.TotalSeconds), Maximum = ExamScoring.Maximum(exam),
            Answers = new string(results.Select(r => r.Passed ? '1' : ExamScoring.IsPending(r) ? '?' : '0').ToArray())
        };

        // Persist before the first await, including when a student immediately closes the result screen.
        string path = null;
        try
        {
            Directory.CreateDirectory(owner.ScoreFolder);
            string target = Path.Combine(owner.ScoreFolder, score.AttemptId + ".json");
            File.WriteAllText(target + ".tmp", JsonSerializer.Serialize(score));
            File.Move(target + ".tmp", target);
            path = target;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { }

        if (!await TrySendScore(owner, score, path).ConfigureAwait(false))
            return path == null ? ScoreSyncState.Failed : ScoreSyncState.Queued;

        _ = RetryScoresAsync();
        return ScoreSyncState.Sent;
    }

    private readonly SemaphoreSlim _retryLock = new(1, 1);

    public async Task RetryScoresAsync()
    {
        var owner = Profile;
        if (owner == null || !_retryLock.Wait(0)) return;
        try
        {
            if (!Directory.Exists(owner.ScoreFolder)) return;
            foreach (string file in Directory.EnumerateFiles(owner.ScoreFolder, "*.json"))
            {
                if (Profile?.Id != owner.Id) return;
                try
                {
                    if (!Guid.TryParseExact(Path.GetFileNameWithoutExtension(file), "N", out _) ||
                        new FileInfo(file).Length > 16384) continue;
                    var score = JsonSerializer.Deserialize<PendingScore>(File.ReadAllText(file));
                    if (score == null || score.AttemptId != Path.GetFileNameWithoutExtension(file) ||
                        !owner.Permissions.Contains(score.Permission)) continue;
                    if (!await TrySendScore(owner, score, file).ConfigureAwait(false)) return;
                }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException or JsonException) { }
            }
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { }
        finally { _retryLock.Release(); }
    }

    private async Task<bool> TrySendScore(AccountProfile owner, PendingScore score, string path)
    {
        var endpoint = _endpoint;
        var token = _token;
        if (Profile?.Id != owner.Id || token == null) return false;
        try
        {
            var response = await Send(new
            {
                action = "submit_score", attemptId = score.AttemptId, permission = score.Permission,
                examId = score.ExamId, title = score.Title, office = score.Office, training = score.Training,
                finished = score.Finished, duration = score.Duration, maximum = score.Maximum, answers = score.Answers
            }, endpoint, token).ConfigureAwait(false);
            if (response.Status != HttpStatusCode.OK || response.Body.AttemptId != score.AttemptId) return false;
            if (path != null) File.Delete(path);
            return true;
        }
        catch (Exception e) when (e is System.Net.Http.HttpRequestException or OperationCanceledException
            or InvalidOperationException or UnauthorizedAccessException or IOException)
        {
            // A lost reply can be retried with the same ID, without creating another attempt.
            return false;
        }
    }
}
