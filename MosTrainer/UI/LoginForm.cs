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
        Theme.Configure(this, "MOS Trainer", new Size(784, 524), new Size(396, 498));
        MaximizeBox = false;
        var banner = new WorkspaceBanner(true) { Dock = DockStyle.Left, Width = 310, Text = "MOS Trainer" };
        var content = new TableLayoutPanel { BackColor = Theme.Surface, Dock = DockStyle.Fill, AutoScroll = true, ColumnCount = 1, Padding = new Padding(32, 24, 32, 14) };
        content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        void Row(Control control, int height)
        {
            int row = content.RowCount++;
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
            content.Controls.Add(control, 0, row);
        }
        var toolbar = new Panel { Dock = DockStyle.Fill, Margin = Padding.Empty };
        var logo = MosVisuals.Logo(190, 52);
        logo.Dock = DockStyle.Fill;
        var heading = Theme.Label("", 18, true);
        var usernameLabel = Theme.Label("", 10, true);
        var passwordLabel = Theme.Label("", 10, true);
        var reveal = new CheckBox { AutoSize = true, Margin = new Padding(0,8,0,0), Cursor = Cursors.Hand };
        _language = UiLanguage.CreateSelector((sender, _) =>
        {
            if (UiLanguage.TrySelect((ComboBox)sender)) ApplyLanguage();
        });
        var selector = new Panel { Dock = DockStyle.Right, Width = 132, Padding = new Padding(6,14,0,0) };
        _language.Dock = DockStyle.Top;
        selector.Controls.Add(_language);
        toolbar.Controls.Add(logo);
        toolbar.Controls.Add(selector);
        Row(toolbar, 54);
        heading.Margin = new Padding(0, 22, 0, 0);
        Row(heading, 78);
        Row(usernameLabel, 25);
        var username = new InputFrame(_username, "user") { Dock = DockStyle.Fill, Margin = new Padding(0,0,0,16) };
        var password = new InputFrame(_password, "lock") { Dock = DockStyle.Fill, Margin = Padding.Empty };
        Row(username, 60);
        Row(passwordLabel, 25);
        Row(password, 44);
        reveal.CheckedChanged += (_,_) => _password.UseSystemPasswordChar = !reveal.Checked;
        Row(reveal,36);
        _message.AutoSize = false;
        _message.Dock = DockStyle.Fill;
        Row(_message, 51);
        _login.Dock = DockStyle.Fill;
        _login.Margin = Padding.Empty;
        _login.Font = Theme.TextFont(10, FontStyle.Bold);
        Row(_login, 46);
        content.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        content.RowCount++;
        Controls.Add(content);
        Controls.Add(banner);
        void Fit() => banner.Visible = ClientSize.Width >= UiScale.Pixels(this, 705);
        ClientSizeChanged += (_,_) => Fit();
        Shown += (_,_) => { Fit(); _username.Focus(); };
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
            reveal.Text = L("Hiện mật khẩu","Show password");
            banner.SetCaption("TIN HỌC CẦN THƠ", L("Ôn luyện và thi thử Microsoft Office","Microsoft Office practice and mock exams"));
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
            _message.ForeColor = Theme.Fail;
            if (string.IsNullOrWhiteSpace(_username.Text)) _username.Focus(); else _password.Focus();
            _message.Text = L("Nhập tên đăng nhập và mật khẩu do quản trị viên cấp.", "Enter the username and password provided by your administrator.");
            return;
        }
        _busy = true;
        _message.ForeColor = Theme.Muted;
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
            _message.ForeColor = Theme.Fail;
            _login.Enabled = _language.Enabled = true;
        }
    }
}
