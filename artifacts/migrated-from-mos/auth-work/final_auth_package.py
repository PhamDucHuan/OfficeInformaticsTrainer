from pathlib import Path
import shutil

root = Path('D:/UNITY/APPMOSTrainer')
source = Path(__file__).parent
client = root / 'MosTrainer/Accounts/AccountClient.cs'
text = client.read_text('utf-8')
text = text.replace('public async Task Login(string server, string username, string password)',
                    'public async Task Login(string server, string username, string password, bool rememberServer = true)')
text = text.replace('        _token = result.Body.Token;\n        try', '        _token = result.Body.Token;\n        if (!rememberServer) return;\n        try')
client.write_text(text, 'utf-8')

test = root / 'tools/AccountUiTests/Program.cs'
test.write_text(test.read_text('utf-8').replace('GetEnvironmentVariable("MOS_TEST_PASSWORD"))', 'GetEnvironmentVariable("MOS_TEST_PASSWORD"), rememberServer: false)'), 'utf-8')
shutil.copy2(source / 'test_webadmin.py', root / 'tools/AccountUiTests/test_webadmin.py')

pack = root / 'tools/package_legacy.py'
text = pack.read_text('utf-8')
marker = "shutil.copy2(ROOT/'MosTrainer.Legacy/README-Windows8.txt', DEST/'HUONG-DAN.txt')"
assert text.count(marker) == 1
text = text.replace(marker, marker + "\n\n# Ship PHP source and the server launcher. Never bundle the SQLite database.\nwebadmin = ROOT/'Webadmin'\nfor name in ['README.md', 'Start-Webadmin.cmd', 'setup.php', '.htaccess', '.gitignore',\n             'app/accounts.php', 'app/.htaccess', 'storage/.htaccess',\n             'public/index.php', 'public/api.php', 'public/admin.css', 'public/logo.png', 'public/.htaccess']:\n    target = DEST/'Webadmin'/name\n    target.parent.mkdir(parents=True, exist_ok=True)\n    shutil.copy2(webadmin/name, target)")
text = text.replace("files = sorted(p for p in DEST.rglob('*') if p.is_file())", "files = sorted(p for p in DEST.rglob('*') if p.is_file() and not (\n    p.relative_to(DEST).parts[:2] == ('Webadmin', 'storage') and p.name != '.htaccess'))")
pack.write_text(text, 'utf-8')

manual = root / 'MosTrainer.Legacy/README-Windows8.txt'
text = manual.read_text('utf-8-sig')
text = text.replace('3. Mở MosTrainer.exe. Máy học viên không cần .NET 8 hoặc .NET SDK.', '''3. Máy quản trị mở Webadmin\\Start-Webadmin.cmd và xem Webadmin\\README.md.
4. Quản trị viên tạo tài khoản học viên và cấp quyền cho từng phần thi.
5. Mở MosTrainer.exe, nhập tài khoản học viên và địa chỉ Webadmin.
   Cùng máy mặc định là http://127.0.0.1:8765/. Máy học viên không cần .NET SDK.''')
manual.write_text(text, 'utf-8')
