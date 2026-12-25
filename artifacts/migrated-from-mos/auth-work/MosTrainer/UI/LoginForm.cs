using System.Net.Http;
using MosTrainer.Accounts;

namespace MosTrainer.UI;

internal sealed class LoginForm : Form
{
    private readonly AccountClient _client;
    private readonly TextBox _username = new() { MaxLength = 40, Dock = DockStyle.Fill, AccessibleName = "Tên đăng nhập" };
    private readonly TextBox _password = new() { UseSystemPasswordChar = true, Dock = DockStyle.Fill, AccessibleName = "Mật khẩu" };
    private readonly TextBox _server = new() { Dock = DockStyle.Fill, AccessibleName = "Địa chỉ Webadmin" };
    private readonly Button _login = Theme.Button("Đăng nhập", true);
    private readonly Label _message = Theme.Label("", 9, color: Theme.Fail);
    private bool _busy;

    public LoginForm(AccountClient client)
    {
        _client = client;
        Theme.Configure(this, "Đăng nhập · MOS Trainer", new Size(480, 520), new Size(400, 490));
        MaximizeBox = false;
        var content = new TableLayoutPanel { BackColor = Color.White, Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(28, 20, 28, 14) };
        content.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        void Row(Control control, int height)
        {
            int row = content.RowCount++;
            content.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
            content.Controls.Add(control, 0, row);
        }
        var logo = MosVisuals.Logo(220, 60);
        Row(logo, 65);
        Row(Theme.Label("Đăng nhập học viên", 19, true), 44);
        Row(Theme.Label("Tên đăng nhập", 10), 24);
        Row(_username, 36);
        Row(Theme.Label("Mật khẩu", 10), 24);
        Row(_password, 36);
        Row(Theme.Label("Địa chỉ Webadmin", 10), 24);
        _server.Text = AccountClient.LastServer();
        Row(_server, 36);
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
        ResumeLayout(true);
    }

    private async Task SignIn()
    {
        if (_busy) return;
        if (string.IsNullOrWhiteSpace(_username.Text) || _password.Text.Length == 0)
        {
            _message.Text = "Nhập tên đăng nhập và mật khẩu do quản trị viên cấp.";
            return;
        }
        _busy = true;
        _login.Enabled = false;
        _message.Text = "Đang kết nối Webadmin…";
        try
        {
            await _client.Login(_server.Text, _username.Text.Trim(), _password.Text);
            _password.Clear();
            _busy = false;
            DialogResult = DialogResult.OK;
        }
        catch (HttpRequestException) { _message.Text = "Không kết nối được Webadmin. Kiểm tra địa chỉ và mở máy chủ tài khoản."; }
        catch (TaskCanceledException) { _message.Text = "Máy chủ tài khoản chưa phản hồi. Thử lại."; }
        catch (InvalidOperationException error) { _message.Text = error.Message; }
        finally
        {
            _busy = false;
            _login.Enabled = true;
        }
    }
}
