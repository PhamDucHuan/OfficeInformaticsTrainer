using System.Net.Http;
using MosTrainer.Accounts;

namespace MosTrainer.UI;

internal sealed class LoginForm : Form
{
    private readonly AccountClient _client;
    private readonly TextBox _username = new() { MaxLength = 40, Dock = DockStyle.Fill, AccessibleName = L("Tên đăng nhập", "Username") };
    private readonly TextBox _password = new() { UseSystemPasswordChar = true, Dock = DockStyle.Fill, AccessibleName = L("Mật khẩu", "Password") };
    private readonly Button _login = Theme.Button(L("Đăng nhập", "Sign in"), true);
    private readonly Label _message = Theme.Label("", 9, color: Theme.Fail);
    private readonly ComboBox _language;
    private bool _busy;

    public LoginForm(AccountClient client)
    {
        _client = client;
        Theme.Configure(this, "MOS Trainer", new Size(440, 450), new Size(380, 430));
        MaximizeBox = false;
        var content = new TableLayoutPanel { BackColor = Theme.Surface, Dock = DockStyle.Fill, AutoScroll = true, ColumnCount = 1, Padding = new Padding(28, 20, 28, 14) };
        content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        void Row(Control control, int height)
        {
            int row = content.RowCount++;
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
            content.Controls.Add(control, 0, row);
        }
        var logo = MosVisuals.Logo(220, 60);
        Row(logo, 65);
        var heading = Theme.Label("", 19, true);
        var usernameLabel = Theme.Label("", 10);
        var passwordLabel = Theme.Label("", 10);
        _language = UiLanguage.CreateSelector((sender, _) =>
        {
            if (UiLanguage.TrySelect((ComboBox)sender)) ApplyLanguage();
        });
        Row(_language, 36);
        Row(heading, 44);
        Row(usernameLabel, 24);
        Row(_username, 36);
        Row(passwordLabel, 24);
        Row(_password, 36);
        _message.AutoSize = false;
        _message.Dock = DockStyle.Fill;
        Row(_message, 57);
        _login.Dock = DockStyle.Fill;
        Row(_login, 42);
        Controls.Add(content);
        AcceptButton = _login;
        ActiveControl = _username;
        _login.Click += async (_, _) => await SignIn();
        FormClosing += (_, e) => { if (_busy) e.Cancel = true; };
        void ApplyLanguage()
        {
            Text = L("Đăng nhập · MOS Trainer", "Sign in · MOS Trainer");
            heading.Text = L("Đăng nhập học viên", "Student sign-in");
            usernameLabel.Text = _username.AccessibleName = L("Tên đăng nhập", "Username");
            passwordLabel.Text = _password.AccessibleName = L("Mật khẩu", "Password");
            _login.Text = L("Đăng nhập", "Sign in");
            _message.Text = "";
        }
        ApplyLanguage();
        ResumeLayout(true);
    }

    private async Task SignIn()
    {
        if (_busy) return;
        if (string.IsNullOrWhiteSpace(_username.Text) || _password.Text.Length == 0)
        {
            _message.Text = L("Nhập tên đăng nhập và mật khẩu do quản trị viên cấp.", "Enter the username and password provided by your administrator.");
            return;
        }
        _busy = true;
        _login.Enabled = _language.Enabled = false;
        _message.Text = L("Đang đăng nhập…", "Signing in…");
        try
        {
            await _client.Login(_username.Text.Trim(), _password.Text);
            _password.Clear();
            _busy = false;
            DialogResult = DialogResult.OK;
        }
        catch (HttpRequestException) { _message.Text = L("Chưa kết nối được dịch vụ tài khoản. Thử lại hoặc liên hệ quản trị viên.", "Could not reach the account service. Try again or contact your administrator."); }
        catch (TaskCanceledException) { _message.Text = L("Máy chủ tài khoản chưa phản hồi. Thử lại.", "The account server did not respond. Try again."); }
        catch (InvalidOperationException error) { _message.Text = error.Message; }
        finally
        {
            _busy = false;
            _login.Enabled = _language.Enabled = true;
        }
    }
}
