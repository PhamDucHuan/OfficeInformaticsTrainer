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
                ? "Phiên đăng nhập đã hết hạn hoặc tài khoản đã bị khóa. Vui lòng đăng nhập lại."
                : "Tài khoản chưa được cấp quyền cho phần thi này.", "Quyền làm bài", MessageBoxButtons.OK, MessageBoxIcon.Information);
            if (access == AccessResult.Expired)
            {
                SignOutRequested = true;
                Close();
            }
            else RefreshPermissions();
        }
        catch (HttpRequestException) { MessageBox.Show(this, "Không kết nối được Webadmin để kiểm tra quyền.", "Quyền làm bài"); }
        catch (TaskCanceledException) { MessageBox.Show(this, "Máy chủ tài khoản phản hồi quá chậm. Thử lại.", "Quyền làm bài"); }
        catch (InvalidOperationException error) { MessageBox.Show(this, error.Message, "Quyền làm bài"); }
        finally
        {
            _checkingAccess = false;
            if (!IsDisposed) { Enabled = true; UseWaitCursor = false; }
        }
        return false;
    }
}
