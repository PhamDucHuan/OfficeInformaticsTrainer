using System.Globalization;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using MosTrainer.Models;
using MosTrainer.Office;

namespace MosTrainer.Accounts;

public sealed class AccountProfile
{
    public string Id { get; set; }
    public string Username { get; set; }
    public string Name { get; set; }
    public string[] Permissions { get; set; } = Array.Empty<string>();

    public bool Allows(string program, string app = "all")
    {
        if (program != ExamPrograms.Mos) return Permissions.Contains(program);
        if (app == "all") return Allows(program, "word") || Allows(program, "excel") || Allows(program, "powerpoint");
        return Permissions.Contains(Permission(program, app));
    }

    public bool Allows(Exam exam) => Allows(exam.ProgramKey, exam.App);

    internal static string Permission(string program, string app)
        => program == ExamPrograms.Mos ? "mos-" + (app == "ppt" ? "powerpoint" : app) : program;

    public StudyLaunchOptions StudyOptions()
    {
        var root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MosTrainer", "Accounts", Id);
        return new StudyLaunchOptions
        {
            WorkspaceRoot = Path.Combine(root, "Work"),
            CheckpointRoot = Path.Combine(root, "SavedProjects"),
            HistoryPath = Path.Combine(root, "history.tsv")
        };
    }
}

public sealed class AccountClient : IDisposable
{
    public const string DefaultServer = "http://127.0.0.1:8765/";
    private static readonly Regex AccountId = new(@"\A[a-f0-9]{32}-[1-9][0-9]*\z", RegexOptions.CultureInvariant);
    private static readonly JsonSerializerOptions JsonOptions = new() { PropertyNameCaseInsensitive = true };
    private static readonly string ServerConfig = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MosTrainer", "account-server.txt");
    private readonly HttpClient _http = new(new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false }) { Timeout = TimeSpan.FromSeconds(12), MaxResponseContentBufferSize = 65536 };
    private Uri _endpoint;
    private string _token;
    public AccountProfile Profile { get; private set; }

    public static string LastServer()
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

    public async Task Login(string server, string username, string password)
    {
        _endpoint = Endpoint(server);
        var result = await Send(new { action = "login", username, password }).ConfigureAwait(false);
        if (result.Status != HttpStatusCode.OK || string.IsNullOrWhiteSpace(result.Body.Token))
            throw new InvalidOperationException(result.Body.Error ?? "Không đăng nhập được.");
        Profile = ReadProfile(result.Body.Account);
        _token = result.Body.Token;
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(ServerConfig));
            File.WriteAllText(ServerConfig, server.Trim());
        }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }

    public async Task<AccessResult> Authorize(Exam exam)
    {
        var result = await Send(new { action = "authorize", permission = AccountProfile.Permission(exam.ProgramKey, exam.App) }).ConfigureAwait(false);
        if (result.Status == HttpStatusCode.Unauthorized) return AccessResult.Expired;
        if (result.Status == HttpStatusCode.Forbidden && result.Body.Account != null)
        {
            UpdateProfile(result.Body.Account);
            return AccessResult.Denied;
        }
        if (result.Status != HttpStatusCode.OK) throw new InvalidOperationException(result.Body.Error ?? "Máy chủ không xác nhận được quyền làm bài.");
        UpdateProfile(result.Body.Account);
        return Profile.Allows(exam) ? AccessResult.Allowed : AccessResult.Denied;
    }

    private static AccountProfile ReadProfile(AccountProfile profile)
    {
        if (profile == null || !AccountId.IsMatch(profile.Id ?? "") || string.IsNullOrWhiteSpace(profile.Name) || profile.Permissions == null)
            throw new InvalidOperationException("Máy chủ trả về thông tin tài khoản không hợp lệ.");
        return profile;
    }

    private void UpdateProfile(AccountProfile profile)
    {
        if (ReadProfile(profile).Id != Profile.Id) throw new InvalidOperationException("Phiên đăng nhập không còn khớp với tài khoản hiện tại.");
        Profile = profile;
    }

    public async Task Logout()
    {
        if (_token == null) return;
        try { await Send(new { action = "logout" }).ConfigureAwait(false); }
        catch (HttpRequestException) { }
        catch (TaskCanceledException) { }
        catch (InvalidOperationException) { }
        finally { _token = null; Profile = null; }
    }

    private async Task<(HttpStatusCode Status, ApiReply Body)> Send(object data)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, _endpoint)
        {
            Content = new StringContent(JsonSerializer.Serialize(data), Encoding.UTF8, "application/json")
        };
        if (_token != null) request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", _token);
        using var response = await _http.SendAsync(request).ConfigureAwait(false);
        try
        {
            var reply = JsonSerializer.Deserialize<ApiReply>(await response.Content.ReadAsStringAsync().ConfigureAwait(false), JsonOptions);
            return (response.StatusCode, reply ?? new ApiReply());
        }
        catch (JsonException)
        {
            throw new InvalidOperationException("Địa chỉ máy chủ không trả về API Webadmin. Kiểm tra địa chỉ và trạng thái máy chủ.");
        }
    }

    public void Dispose() => _http.Dispose();

    private sealed class ApiReply
    {
        public string Token { get; set; }
        public AccountProfile Account { get; set; }
        public string Error { get; set; }
    }
}

public enum AccessResult { Allowed, Denied, Expired }
