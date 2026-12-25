from pathlib import Path

root = Path('D:/UNITY/APPMOSTrainer')

def update(relative, transform):
    path = root / relative
    path.write_text(transform(path.read_text('utf-8-sig')), 'utf-8')

def pack(text):
    text = text.replace('import zipfile\n', 'import zipfile\nfrom urllib.parse import urlsplit\n')
    start = text.index('parser.add_argument(')
    end = text.index('assert SOURCE.is_dir()', start)
    text = text[:start] + '''parser.add_argument('--destination', type=Path, help='Output folder inside this workspace.')
parser.add_argument('--student-only', action='store_true', help='Create the learner package without Webadmin.')
parser.add_argument('--account-api', help='Full learner login API URL to write alongside the app.')
options = parser.parse_args()
if options.account_api:
    endpoint = urlsplit(options.account_api)
    local = endpoint.hostname in ('localhost', '127.0.0.1', '::1')
    if (not endpoint.hostname or not (endpoint.scheme == 'https' or endpoint.scheme == 'http' and local)
            or endpoint.username or endpoint.password or endpoint.query or endpoint.fragment or endpoint.path in ('', '/')):
        parser.error('--account-api must be a full HTTPS learner API URL, or a local HTTP API URL.')
SOURCE = ROOT / 'MosTrainer.Legacy/bin/Release/net461'
package_name = 'MosTrainer_HocVien' if options.student_only else 'MosTrainer_Windows8_8.1'
DEST = (ROOT / (options.destination or ROOT/'dist'/package_name)).resolve()
ARCHIVE = ROOT / 'dist' / (package_name + '.zip')
''' + text[end:]
    start = text.index("shutil.copy2(ROOT/'MosTrainer.Legacy/README-Windows8.txt'")
    end = text.index('assets = ', start)
    text = text[:start] + '''if options.account_api:
    (DEST/'account-api.txt').write_text(options.account_api + '\\n', encoding='utf-8')

if options.student_only:
    (DEST/'HUONG-DAN.txt').write_text(
        'Giải nén toàn bộ thư mục, mở MosTrainer.exe và nhập tên đăng nhập cùng mật khẩu được cấp.\\n'
        'Nếu chưa có tài khoản hoặc không kết nối được, liên hệ quản trị viên.\\n', encoding='utf-8')
else:
    shutil.copy2(ROOT/'MosTrainer.Legacy/README-Windows8.txt', DEST/'HUONG-DAN.txt')
    # Never bundle the database or setup secrets.
    webadmin = ROOT/'Webadmin'
    for name in ['README.md', 'Start-Webadmin.cmd', 'setup.php', '.htaccess', '.gitignore',
                 'app/accounts.php', 'app/.htaccess', 'storage/.htaccess', 'student-api/api.php', 'student-api/.htaccess',
                 'public/index.php', 'public/api.php', 'public/admin.css', 'public/logo.png', 'public/.htaccess']:
        target = DEST/'Webadmin'/name
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(webadmin/name, target)

''' + text[end:]
    text = text.replace("p.relative_to(DEST).parts[:2] == ('Webadmin', 'storage') and p.name != '.htaccess'",
        "p.relative_to(DEST).parts[:2] == ('Webadmin', 'storage') and p.name != '.htaccess'\n    or options.student_only and p.relative_to(DEST).parts[0] == 'Webadmin'")
    return text.replace("(ROOT/'artifacts/legacy-package.json').write_text", "(ROOT/'artifacts'/('student-package.json' if options.student_only else 'legacy-package.json')).write_text")

update('tools/package_legacy.py', pack)

def desktop_test(text):
    start = text.index('        using var account = new AccountClient();')
    end = text.index('        Check(account.Profile.Permissions', start)
    text = text[:start] + '''        string configuration = Path.Combine(Path.GetTempPath(), "MosLoginTest-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(configuration);
        string endpointFile = Path.Combine(configuration, AccountClient.EndpointFileName);
        File.WriteAllText(endpointFile, args[1]);
        using var account = new AccountClient(configuration);
        VerifyLoginForm(account);
''' + text[end:]
    text = text.replace('using var other = new AccountClient();', 'using var other = new AccountClient(configuration);').replace('other.Login(args[1], "mixed.user", Environment.GetEnvironmentVariable("MOS_TEST_PASSWORD"), rememberServer: false)', 'other.Login("mixed.user", Environment.GetEnvironmentVariable("MOS_TEST_PASSWORD"))')
    text = text.replace('        Console.WriteLine($"{checks} desktop checks passed.");', '''        File.Delete(endpointFile);
        Directory.Delete(configuration);
        Console.WriteLine($"{checks} desktop checks passed.");''')
    marker = '    private static IEnumerable<Control> All(Control root)'
    text = text.replace(marker, '''    private static void VerifyLoginForm(AccountClient account)
    {
        var loginType = typeof(MainForm).Assembly.GetType("MosTrainer.UI.LoginForm");
        using var form = (Form)Activator.CreateInstance(loginType, account);
        var fields = All(form).OfType<TextBox>().ToList();
        Check(fields.Count == 2 && fields.Any(f => f.AccessibleName == "Tên đăng nhập") &&
            fields.Any(f => f.AccessibleName == "Mật khẩu" && f.UseSystemPasswordChar), "Login form contains only username and masked password");
        Check(!All(form).Any(c => c.Text.IndexOf("Webadmin", StringComparison.OrdinalIgnoreCase) >= 0), "Login form does not expose the admin site");
        using var timeout = new System.Windows.Forms.Timer { Interval = 5000 };
        timeout.Tick += (_, _) => { timeout.Stop(); form.Close(); };
        form.Shown += (_, _) =>
        {
            fields.Single(f => f.AccessibleName == "Tên đăng nhập").Text = "word.only";
            fields.Single(f => f.AccessibleName == "Mật khẩu").Text = Environment.GetEnvironmentVariable("MOS_TEST_PASSWORD");
            ((Button)form.AcceptButton).PerformClick();
            timeout.Start();
        };
        Check(form.ShowDialog() == DialogResult.OK, "Student signs in through the preconfigured learner endpoint");
    }

''' + marker)
    return text

update('tools/AccountUiTests/Program.cs', desktop_test)

def web_test(text):
    text = text.replace('    address = f\'http://127.0.0.1:{port}/\'', '''    with socket.socket() as sock:
        sock.bind(('127.0.0.1', 0))
        student_port = sock.getsockname()[1]
    address = f'http://127.0.0.1:{port}/'
    student_address = f'http://127.0.0.1:{student_port}/' ''')
    text = text.replace('    try:\n        browser', '''    student_server = subprocess.Popen([php, '-S', f'127.0.0.1:{student_port}', '-t', str(web / 'student-api')], env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        browser''', 1)
    text = text.replace("Request(address + 'api.php'", "Request(student_address + 'api.php'")
    text = text.replace("        check(api('authorize', permission='mos-word')[0] == 401, 'API requires login')", '''        for attempt in range(30):
            try:
                response = urlopen(student_address, timeout=2)
                raise AssertionError('Learner address serves a page')
            except HTTPError as error:
                check(error.code == 404, 'Learner service does not host the admin UI')
                break
            except OSError:
                time.sleep(0.1)
        else:
            raise RuntimeError('Learner PHP server did not start')
        check(api('authorize', permission='mos-word')[0] == 401, 'API requires login')''')
    text = text.replace('str(project), address]', "str(project), student_address + 'api.php']")
    text = text.replace('        server.terminate()\n        server.wait(timeout=10)', '        student_server.terminate()\n        student_server.wait(timeout=10)\n        server.terminate()\n        server.wait(timeout=10)')
    return text

update('tools/AccountUiTests/test_webadmin.py', web_test)
