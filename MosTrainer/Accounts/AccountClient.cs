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

    internal string ScoreFolder => Path.Combine(DataRoot, "PendingScores");
    private string DataRoot => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MosTrainer", "Accounts", Id);

    public string HistoryPath(string program) => Path.Combine(DataRoot, "history-" + ExamPrograms.Normalize(program) + ".csv");

    public StudyLaunchOptions StudyOptions()
    {
        return new StudyLaunchOptions
        {
            WorkspaceRoot = Path.Combine(DataRoot, "Work"),
            Mos2016Folder = () => Mos2016FolderSettings.Folder,
            CheckpointRoot = Path.Combine(DataRoot, "SavedProjects")
        };
    }
}

public sealed partial class AccountClient : IDisposable
{
    private const string DefaultEndpoint = "http://127.0.0.1:8765/api.php";
    public const string EndpointFileName = "account-api.txt";
    private static readonly Regex AccountId = new(@"\A[a-f0-9]{32}-[1-9][0-9]*\z", RegexOptions.CultureInvariant);
    private static readonly JsonSerializerOptions JsonOptions = new() { PropertyNameCaseInsensitive = true };
    private static readonly string PreviousServerConfig = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MosTrainer", "account-server.txt");
    private readonly HttpClient _http = new(new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false }) { Timeout = TimeSpan.FromSeconds(12), MaxResponseContentBufferSize = 65536 };
    private readonly string _configurationDirectory;
    private Uri _endpoint;
    private string _token;
    public AccountProfile Profile { get; private set; }

    public AccountClient() : this(AppContext.BaseDirectory) { }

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
        _endpoint = ReadEndpoint();
        var result = await Send(new { action = "login", username, password }).ConfigureAwait(false);
        if (result.Status != HttpStatusCode.OK || string.IsNullOrWhiteSpace(result.Body.Token))
            throw new InvalidOperationException(result.Body.Error ?? "Không đăng nhập được.");
        Profile = ReadProfile(result.Body.Account);
        _token = result.Body.Token;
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

    private Task<(HttpStatusCode Status, ApiReply Body)> Send(object data) => Send(data, _endpoint, _token);

    private async Task<(HttpStatusCode Status, ApiReply Body)> Send(object data, Uri endpoint, string token)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, endpoint)
        {
            Content = new StringContent(JsonSerializer.Serialize(data), Encoding.UTF8, "application/json")
        };
        if (token != null) request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        using var response = await _http.SendAsync(request).ConfigureAwait(false);
        try
        {
            var reply = JsonSerializer.Deserialize<ApiReply>(await response.Content.ReadAsStringAsync().ConfigureAwait(false), JsonOptions);
            return (response.StatusCode, reply ?? new ApiReply());
        }
        catch (JsonException)
        {
            throw new InvalidOperationException("Dịch vụ tài khoản trả về phản hồi không hợp lệ. Liên hệ quản trị viên.");
        }
    }

    public void Dispose() => _http.Dispose();

    private sealed class ApiReply
    {
        public ApiReply() { }
        public string AttemptId { get; set; }
        public string Token { get; set; }
        public AccountProfile Account { get; set; }
        public string Error { get; set; }
    }
}

public enum AccessResult { Allowed, Denied, Expired }
