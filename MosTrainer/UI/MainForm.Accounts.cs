using System.Net.Http;
using MosTrainer.Accounts;
using MosTrainer.Models;

namespace MosTrainer.UI;

public partial class MainForm
{
    private readonly AccountClient _accounts;
    private bool _checkingAccess;
    internal bool SignOutRequested { get; private set; }

    private bool CanSee(string program, string app = "all") => _accounts == null || _accounts.Profile.Allows(program, app);
    private bool CanSee(Exam exam) => _accounts == null || _accounts.Profile.Allows(exam);

    private void RefreshPermissions()
    {
        _mosBank = MosMockExams.ForCatalog(_exams.Where(e => e.ProgramKey == ExamPrograms.Mos && CanSee(e)));
        _mosSubjects.Bind(_mosBank, OpenSubject);
        foreach (var entry in _programNav) entry.Value.Visible = CanSee(entry.Key);
        if (CanSee(_program))
        {
            SelectProgram(_program);
            return;
        }
        var first = new[] { ExamPrograms.Mos, ExamPrograms.Basic, ExamPrograms.Advanced }.FirstOrDefault(program => CanSee(program));
        SelectProgram(first ?? ExamPrograms.Mos);
    }

    private async Task<bool> CheckAccountAccess(Exam exam)
    {
        if (_accounts == null) return true;
        if (_checkingAccess) return false;
        _checkingAccess = true;
        Enabled = false;
        UseWaitCursor = true;
        try
        {
            var access = await _accounts.Authorize(exam);
            if (access == AccessResult.Allowed) return true;
            MessageBox.Show(this, access == AccessResult.Expired
                ? L("Phiên đăng nhập đã hết hạn hoặc tài khoản đã bị khóa. Vui lòng đăng nhập lại.", "Your session has expired or your account has been locked. Sign in again.")
                : L("Tài khoản chưa được cấp quyền cho phần thi này.", "Your account does not have access to this exam."), L("Quyền làm bài", "Exam access"), MessageBoxButtons.OK, MessageBoxIcon.Information);
            if (access == AccessResult.Expired)
            {
                SignOutRequested = true;
                Close();
            }
            else RefreshPermissions();
        }
        catch (HttpRequestException) { MessageBox.Show(this, L("Chưa kết nối được dịch vụ tài khoản để kiểm tra quyền. Thử lại hoặc liên hệ quản trị viên.", "Could not verify your access. Try again or contact your administrator."), L("Quyền làm bài", "Exam access")); }
        catch (TaskCanceledException) { MessageBox.Show(this, L("Máy chủ tài khoản phản hồi quá chậm. Thử lại.", "The account server took too long to respond. Try again."), L("Quyền làm bài", "Exam access")); }
        catch (InvalidOperationException error) { MessageBox.Show(this, error.Message, L("Quyền làm bài", "Exam access")); }
        finally
        {
            _checkingAccess = false;
            if (!IsDisposed) { Enabled = true; UseWaitCursor = false; }
        }
        return false;
    }
}
