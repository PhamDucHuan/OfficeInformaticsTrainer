from pathlib import Path

root = Path('D:/UNITY/APPMOSTrainer')

def replace(relative, edits):
    path = root / relative
    content = path.read_text('utf-8-sig')
    for old, new in edits:
        if content.count(old) != 1:
            raise ValueError(f'{relative}: expected exactly one match for {old!r}')
        content = content.replace(old, new)
    path.write_text(content, 'utf-8')

replace('MosTrainer/Accounts/AccountClient.cs', [
    ('public const string DefaultServer = "http://127.0.0.1:8765/";', '''private const string DefaultEndpoint = "http://127.0.0.1:8765/api.php";
    public const string EndpointFileName = "account-api.txt";'''),
    ('    private static readonly string ServerConfig =', '    private static readonly string PreviousServerConfig ='),
    ('    private Uri _endpoint;', '    private readonly string _configurationDirectory;\n    private Uri _endpoint;'),
    ('''    public static string LastServer()
    {
        try { return File.Exists(ServerConfig) ? File.ReadAllText(ServerConfig).Trim() : DefaultServer; }
        catch (IOException) { return DefaultServer; }
        catch (UnauthorizedAccessException) { return DefaultServer; }
    }

    private static Uri Endpoint(string server)
    {
        if (!Uri.TryCreate(server.Trim(), UriKind.Absolute, out var uri) ||
            (uri.Scheme != Uri.UriSchemeHttps && (uri.Scheme != Uri.UriSchemeHttp || !uri.IsLoopback)) ||
            uri.UserInfo.Length > 0 || uri.Query.Length > 0 || uri.Fragment.Length > 0)
            throw new InvalidOperationException("Nhập địa chỉ Webadmin. Dùng HTTPS khi máy chủ ở máy khác.");
        return uri.AbsolutePath.EndsWith("/api.php", StringComparison.OrdinalIgnoreCase)
            ? uri : new Uri(uri.AbsoluteUri.TrimEnd('/') + "/api.php");
    }

    public async Task Login(string server, string username, string password, bool rememberServer = true)
    {
        _endpoint = Endpoint(server);''', '''    public AccountClient() : this(AppContext.BaseDirectory) { }

    public AccountClient(string configurationDirectory)
    {
        _configurationDirectory = configurationDirectory;
    }

    private Uri ReadEndpoint()
    {
        string path = Path.Combine(_configurationDirectory, EndpointFileName);
        try
        {
            if (File.Exists(path)) return ParseEndpoint(File.ReadAllText(path));
            if (File.Exists(PreviousServerConfig))
            {
                // Older installs remembered a base address. Keep those installs working on upgrade.
                string server = File.ReadAllText(PreviousServerConfig).Trim().TrimEnd('/');
                return ParseEndpoint(server.EndsWith("/api.php", StringComparison.OrdinalIgnoreCase) ? server : server + "/api.php");
            }
            return ParseEndpoint(DefaultEndpoint);
        }
        catch (IOException) { throw new InvalidOperationException("Không đọc được cấu hình đăng nhập. Liên hệ quản trị viên."); }
        catch (UnauthorizedAccessException) { throw new InvalidOperationException("Không đọc được cấu hình đăng nhập. Liên hệ quản trị viên."); }
    }

    private static Uri ParseEndpoint(string address)
    {
        if (!Uri.TryCreate(address.Trim(), UriKind.Absolute, out var uri) ||
            (uri.Scheme != Uri.UriSchemeHttps && (uri.Scheme != Uri.UriSchemeHttp || !uri.IsLoopback)) ||
            uri.UserInfo.Length > 0 || uri.Query.Length > 0 || uri.Fragment.Length > 0 || uri.AbsolutePath == "/")
            throw new InvalidOperationException("Cấu hình đăng nhập chưa hợp lệ. Liên hệ quản trị viên.");
        return uri;
    }

    public async Task Login(string username, string password)
    {
        _endpoint = ReadEndpoint();'''),
    ('''        if (!rememberServer) return;
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(ServerConfig));
            File.WriteAllText(ServerConfig, server.Trim());
        }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
''', ''),
    ('Địa chỉ máy chủ không trả về API Webadmin. Kiểm tra địa chỉ và trạng thái máy chủ.', 'Dịch vụ tài khoản trả về phản hồi không hợp lệ. Liên hệ quản trị viên.'),
])

replace('MosTrainer/UI/LoginForm.cs', [
    ('    private readonly TextBox _server = new() { Dock = DockStyle.Fill, AccessibleName = "Địa chỉ Webadmin" };\n', ''),
    ('new Size(480, 520), new Size(400, 490)', 'new Size(440, 400), new Size(380, 380)'),
    ('''        Row(Theme.Label("Địa chỉ Webadmin", 10), 24);
        _server.Text = AccountClient.LastServer();
        Row(_server, 36);
''', ''),
    ('Đang kết nối Webadmin…', 'Đang đăng nhập…'),
    ('await _client.Login(_server.Text, _username.Text.Trim(), _password.Text);', 'await _client.Login(_username.Text.Trim(), _password.Text);'),
    ('Không kết nối được Webadmin. Kiểm tra địa chỉ và mở máy chủ tài khoản.', 'Chưa kết nối được dịch vụ tài khoản. Thử lại hoặc liên hệ quản trị viên.'),
])

replace('MosTrainer/UI/MainForm.Accounts.cs', [
    ('Không kết nối được Webadmin để kiểm tra quyền.', 'Chưa kết nối được dịch vụ tài khoản để kiểm tra quyền. Thử lại hoặc liên hệ quản trị viên.'),
])

replace('MosTrainer.Legacy/README-Windows8.txt', [
    ('''5. Mở MosTrainer.exe, nhập tài khoản học viên và địa chỉ Webadmin.
   Cùng máy mặc định là http://127.0.0.1:8765/. Máy học viên không cần .NET SDK.''', '''5. Mở MosTrainer.exe và đăng nhập bằng tên tài khoản, mật khẩu được cấp.
   Quản trị viên cấu hình sẵn điểm kết nối nếu dùng máy chủ riêng. Xem Webadmin\\README.md.'''),
])

replace('Webadmin/README.md', [
    ('4. Mở bản MOS Trainer mới. Đăng nhập bằng tài khoản học viên và giữ địa chỉ `http://127.0.0.1:8765/` trên cùng máy. Nếu dùng máy chủ khác, nhập địa chỉ HTTPS của Webadmin.', '4. Mở MOS Trainer trên cùng máy và đăng nhập bằng tên tài khoản, mật khẩu học viên. Ứng dụng tự kết nối dịch vụ tài khoản.'),
    ('Cấu hình máy chủ PHP với HTTPS và đặt thư mục gốc web trỏ vào `Webadmin/public`. Chuyển header `Authorization` cho PHP nếu máy chủ dùng FastCGI. Tệp `api.php` phục vụ ứng dụng Windows cùng địa chỉ với Webadmin. Đặt `MOS_DATA_DIR` thành đường dẫn lưu trữ riêng mà tài khoản chạy PHP có quyền ghi, hoặc dùng thư mục `Webadmin/storage` mặc định. Sao lưu `accounts.sqlite` định kỳ.', '''Dùng hai địa chỉ cho máy chủ PHP. Địa chỉ quản trị trỏ vào `Webadmin/public` và dành cho quản trị viên. Địa chỉ dịch vụ học viên dùng HTTPS và trỏ vào `Webadmin/student-api`, thư mục chỉ chứa điểm kết nối `api.php`. Cả hai cần cùng trỏ `MOS_DATA_DIR` về một thư mục dữ liệu có quyền ghi. Nếu dùng FastCGI, chuyển header `Authorization` cho PHP.

Trước khi phát bản học viên, quản trị viên tạo tệp `account-api.txt` cạnh `MosTrainer.exe`. Tệp chứa một dòng là URL đầy đủ của **dịch vụ đăng nhập học viên**, ví dụ `https://dangnhap.example.edu/api.php`. Có thể đóng gói bản học viên kèm cấu hình bằng `python tools/package_legacy.py --student-only --account-api https://dangnhap.example.edu/api.php` từ thư mục mã nguồn. Địa chỉ trong ví dụ cần được thay bằng địa chỉ dịch vụ đang vận hành. Phát thư mục hoặc ZIP `MosTrainer_HocVien` đã cấu hình cho lớp.

Trên cùng máy, ứng dụng mặc định dùng dịch vụ do `Start-Webadmin.cmd` mở. Bản nâng cấp cũng nhận cấu hình kết nối đã lưu từ phiên bản cũ khi chưa có `account-api.txt`. Học viên chỉ nhìn thấy tên đăng nhập và mật khẩu.'''),
])

folder = root / 'Webadmin/student-api'
folder.mkdir(exist_ok=True)
(folder / 'api.php').write_text("<?php\ndeclare(strict_types=1);\n\nrequire dirname(__DIR__) . '/public/api.php';\n", 'utf-8')
(folder / '.htaccess').write_text('Options -Indexes\nSetEnvIf Authorization "(.+)" HTTP_AUTHORIZATION=$1\n', 'utf-8')
