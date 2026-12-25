using System.Text;
using MosTrainer.Models;

namespace MosTrainer.Grading;

/// <summary>Lưu lịch sử điểm theo nhóm thi vào Documents\MOS Trainer (mở được bằng Excel).</summary>
public static class ResultStore
{
    public static string FilePath => PathForProgram(ExamPrograms.Mos);

    public static string PathForProgram(string program)
    {
        if (!ExamPrograms.IsKnown(program)) throw new ArgumentException("Nhóm thi không hợp lệ.", nameof(program));
        return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "MOS Trainer",
            ExamPrograms.Normalize(program) switch
            {
                ExamPrograms.Basic => "ket-qua-cntt-co-ban.csv",
                ExamPrograms.Advanced => "ket-qua-cntt-nang-cao.csv",
                _ => "ket-qua.csv"
            });
    }

    public static void Save(Exam exam, string student, bool training, List<TaskResult> results, TimeSpan elapsed, string historyPath = null)
    {
        if (exam.StudyOnly && results.Count != exam.QuestionCount) throw new InvalidOperationException("Chưa chấm đủ toàn bộ câu của bài nộp.");
        string path = historyPath ?? PathForProgram(exam.ProgramKey);
        Directory.CreateDirectory(Path.GetDirectoryName(path));
        var sb = new StringBuilder();
        if (!File.Exists(path))
            sb.AppendLine("Thời điểm,Học viên,Môn,Dự án,Chế độ,Điểm,Kết quả,Thời gian làm bài,Chi tiết");

        var score = ExamScoring.Evaluate(exam, results);
        string detail = string.Join(" ", results.Select(r => (exam.IsMosMock ? $"P{r.ProjectNumber}.C{r.LocalIndex + 1}" : $"C{r.Index + 1}") + $":{(r.Passed ? "Đ" : ExamScoring.IsPending(r) ? "?" : "S")}"));
        string[] fields =
        {
            DateTime.Now.ToString("yyyy-MM-dd HH:mm"),
            student,
            exam.AppDisplay,
            exam.Title,
            training ? "Luyện tập" : "Thi thử",
            $"{score.Score} / {score.Maximum}",
            score.Verdict,
            $"{(int)elapsed.TotalMinutes:00}:{elapsed.Seconds:00}",
            detail
        };
        sb.AppendLine(string.Join(",", fields.Select(Escape)));

        // UTF-8 có BOM để Excel đọc đúng tiếng Việt (BOM chỉ được ghi khi file mới)
        File.AppendAllText(path, sb.ToString(), new UTF8Encoding(true));
    }

    private static string Escape(string s) => "\"" + (s ?? "").Replace("\"", "\"\"") + "\"";
}
