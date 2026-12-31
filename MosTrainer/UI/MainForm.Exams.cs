using MosTrainer.Models;
using MosTrainer.Office;

namespace MosTrainer.UI;

public partial class MainForm
{
    private async void OpenSample()
    {
        var selected = _selected;
        if (selected == null || selected.QuestionCount == 0 || !await CheckAccountAccess(selected) || selected != _selected) return;
        var projects = _selected.IsMosMock ? _selected.MosProjects.ToList() : _selected.IsCombined
            ? _selected.Sections.Select((section, index) => section.ToStudyExam(_selected, index)).ToList()
            : new List<Exam> { _selected };
        var first = projects.FirstOrDefault(part => part.Tasks.Count > 0) ?? projects[0];
        using var sample = new StudyProjectForm(projects, first, true, _selected.IsCombined ? _selected : null, previewOnly: true, mockExam: _selected.IsMosMock ? _selected : null, englishQuestions: _englishMosQuestions);
        sample.ShowDialog(this);
    }

    private void UpdateModeInfo() => _modeInfo.Text = _selected?.StudyOnly == true && _selected.OfficeVersionKey == OfficeVersions.Office2016 && !_selected.Tasks.Any(MosTrainer.Grading.Grader.NeedsDocument)
        ? L("Tự đối chiếu từng câu với đề gốc trong Tài nguyên.", "Review each task against the original in Resources.")
        : _selected?.StudyOnly == true
        ? (_training.Checked ? L("Bấm Làm bài, dùng Chấm câu này trên thanh đề.", "Select Start, then Check question on the exam toolbar.") : L("Tự làm trước; kết thúc để xem hướng dẫn.", "Complete the exam, then view the guidance."))
        : (_training.Checked ? L("Bấm Làm bài để mở Office và chấm từng câu.", "Select Start to open Office and check individual questions.") : L("Đếm ngược thời gian, xem điểm sau khi nộp.", "Take a timed exam and view your score after submitting."));

    private async void StartExam(bool startFresh)
    {
        var selected = _selected;
        if (selected == null || !await CheckAccountAccess(selected) || selected != _selected) return;
        if (_selected.IsMosMock)
        {
            var projects = _selected.MosProjects;
            string savedProject = startFresh ? "" : StudyPracticeSession.SavedProjectId(_selected, _studyLaunchOptions);
            var first = projects.FirstOrDefault(p => p.Id == savedProject) ?? projects[0];
            using var mock = new StudyProjectForm(projects, first, _training.Checked, launchOptions: _studyLaunchOptions, startFresh: startFresh, mockExam: _selected, englishQuestions: _englishMosQuestions);
            Hide();
            try { mock.ShowDialog(); }
            finally { Show(); Activate(); UpdateProjectChoices(); if (mock.SavedProjectFolder.Length > 0) _pageNote.Text = L("Đã lưu các project của bài thi. Chọn Mở lại bài cũ để tiếp tục hoặc Làm bài mới từ đầu.", "Exam projects saved. Resume the saved exam or start a new attempt."); }
            if (mock.Submission != null) GradeSubmission(mock.Submission, mock.EnglishQuestions);
            return;
        }
        if (_selected.IsCombined)
        {
            var parts = _selected.Sections.Select((section, index) => section.ToStudyExam(_selected, index)).ToList();
            var first = parts.FirstOrDefault(part => part.Tasks.Count > 0) ?? parts[0];
            using var combined = new StudyProjectForm(parts, first, _training.Checked, _selected, _studyLaunchOptions, startFresh: startFresh);
            Hide();
            try { combined.ShowDialog(); }
            finally { Show(); Activate(); UpdateProjectChoices(); if (combined.SavedProjectFolder.Length > 0) _pageNote.Text = L("Đã lưu project. Chọn Mở lại bài cũ để tiếp tục hoặc Làm bài mới từ file mẫu.", "Project saved. Resume it or start a new attempt from the template."); }
            if (combined.Submission != null) GradeSubmission(combined.Submission);
            return;
        }
        if (_selected.StudyOnly || _selected.ProgramKey == ExamPrograms.Mos)
        {
            var projects = _selected.StudyOnly ? _exams.Where(e => e.StudyOnly && e.ProgramKey == _selected.ProgramKey &&
                e.OfficeVersionKey == _selected.OfficeVersionKey && e.App == _selected.App && e.Category == _selected.Category)
                .OrderBy(e => e.ProjectNumber).ToList() : new List<Exam> { _selected };
            using var study = new StudyProjectForm(projects, _selected, _training.Checked, launchOptions: _studyLaunchOptions, startFresh: startFresh, englishQuestions: _englishMosQuestions);
            Hide();
            try { study.ShowDialog(); }
            finally { Show(); Activate(); UpdateProjectChoices(); if (study.SavedProjectFolder.Length > 0) _pageNote.Text = L("Đã lưu project. Chọn Mở lại bài cũ để tiếp tục hoặc Làm bài mới từ file mẫu.", "Project saved. Resume it or start a new attempt from the template."); }
            if (study.Submission != null) GradeSubmission(study.Submission, study.EnglishQuestions);
            return;
        }
        string student = _name.Text.Trim();
        if (student.Length == 0)
        {
            MessageBox.Show(this, L("Vui lòng nhập họ tên học viên.", "Enter the student's full name."), L("Bắt đầu làm bài", "Start exam"), MessageBoxButtons.OK, MessageBoxIcon.Information);
            _name.Focus();
            return;
        }
        OfficeSession session = null;
        UseWaitCursor = true;
        _start.Enabled = false;
        try { session = OfficeSession.Create(_selected.App, _selected.TemplatePath); session.Start(); }
        catch (Exception ex)
        {
            session?.Dispose();
            MessageBox.Show(this, L("Không mở được Microsoft Office:", "Could not open Microsoft Office:") + Environment.NewLine + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }
        finally { UseWaitCursor = false; _start.Enabled = true; }
        bool training = _training.Checked;
        var bar = new TaskBarForm(_selected, session, training, student, _accounts?.Profile.HistoryPath(_selected.ProgramKey) ?? _studyLaunchOptions.HistoryPath);
        ExamCompletedEventArgs completed = null;
        bar.ExamCompleted += (_, result) => completed = result;
        bar.FormClosed += (_, _) =>
        {
            session.Dispose();
            Show();
            if (completed != null) ShowSubmittedResult(completed.Exam, completed.Student, completed.Results, completed.Elapsed, training);
            Activate();
        };
        Hide();
        bar.Show();
    }
}
