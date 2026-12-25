from pathlib import Path
from contextlib import closing
from http.cookiejar import CookieJar
from urllib.parse import urlencode
from urllib.request import Request, build_opener, HTTPCookieProcessor
from zipfile import ZipFile, ZIP_DEFLATED
import json
import os
import re
import secrets
import socket
import sqlite3
import subprocess
import tempfile
import time

php = r'D:\xampp\php\php.exe'
workspace = Path(__file__).resolve().parents[1]
web = Path(r'D:\UNITY\APPMOSTrainer\Webadmin')
output = workspace / 'Webadmin-ban-giao'
output.mkdir(exist_ok=True)
password = secrets.token_urlsafe(24)

def php_hash(value):
    return subprocess.check_output([php, '-r', 'echo password_hash(stream_get_contents(STDIN), PASSWORD_DEFAULT);'], input=value.encode()).decode()

seed = json.dumps({'username': 'admin', 'name': 'Quản trị viên', 'password_hash': php_hash(password)}, ensure_ascii=False, indent=2) + '\n'

with tempfile.TemporaryDirectory(prefix='mos-first-admin-') as tmp:
    folder = Path(tmp)
    env = {**os.environ, 'MOS_DATA_DIR': str(folder)}
    subprocess.check_output([php, str(web/'setup.php')], env=env)
    with closing(sqlite3.connect(folder/'accounts.sqlite')) as db, db:
        db.execute("INSERT INTO accounts (username,name,password_hash,role,permissions) VALUES (?,?,?,'student',?)",
                   ['learner-test', 'Existing learner', php_hash(secrets.token_urlsafe(24)), '["mos-word"]'])
    sample = folder/'first-admin.json'
    sample.write_text(seed, 'utf-8')
    with socket.socket() as sock:
        sock.bind(('127.0.0.1', 0))
        port = sock.getsockname()[1]
    server = subprocess.Popen([php, '-d', f'session.save_path={folder}', '-S', f'127.0.0.1:{port}', '-t', str(web/'public')], env=env,
                              stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    url = f'http://127.0.0.1:{port}/'
    try:
        browser = build_opener(HTTPCookieProcessor(CookieJar()))
        for _ in range(30):
            try:
                form = browser.open(url, timeout=2).read().decode()
                break
            except OSError:
                time.sleep(0.1)
        else:
            raise RuntimeError('PHP server failed to start')

        assert 'Đăng nhập quản trị' in form and 'Tạo quản trị viên' not in form
        assert not sample.exists()
        csrf = re.search(r'name="csrf" value="([a-f0-9]+)"', form)[1]
        data = urlencode({'action':'login', 'csrf':csrf, 'username':'admin', 'password':password}).encode()
        signed_in = browser.open(url, data, timeout=5).read().decode()
        assert 'Tài khoản học viên' in signed_in, re.findall(r'<p role="alert"[^>]*>(.*?)</p>', signed_in)
        print('OK: the generated admin signs in normally without a setup code')

        second_seed = json.dumps({'username':'admin','name':'Unwanted replacement','password_hash':php_hash('Only-for-test-2026!')})
        sample.write_text(second_seed, 'utf-8')
        assert 'Tài khoản học viên' in browser.open(url, timeout=5).read().decode()
        assert not sample.exists()
        with closing(sqlite3.connect(folder/'accounts.sqlite')) as db:
            assert db.execute("SELECT name,password_hash FROM accounts WHERE username='admin'").fetchone() == ('Quản trị viên', json.loads(seed)['password_hash'])
            assert db.execute("SELECT permissions FROM accounts WHERE username='learner-test'").fetchone() == ('["mos-word"]',)
            assert not db.execute("SELECT value FROM settings WHERE key='setup'").fetchone()
        print('OK: existing student permissions and admin credentials are preserved')
    finally:
        server.terminate()
        server.wait(timeout=10)

archive = output / 'Webadmin-co-san-admin.zip'
with ZipFile(archive, 'w', ZIP_DEFLATED) as bundle:
    bundle.write(web/'app/accounts.php', 'app/accounts.php')
    bundle.write(web/'storage/.htaccess', 'storage/.htaccess')
    bundle.writestr('storage/first-admin.json', seed)
with ZipFile(archive) as bundle:
    assert bundle.testzip() is None
    assert all(password.encode() not in bundle.read(name) for name in bundle.namelist())
    assert not any(name.endswith('.sqlite') for name in bundle.namelist())

access = output / 'Thong-tin-dang-nhap-admin.txt'
access.write_text('Trang quản trị: https://phamduchuan.name.vn/Webadmin/public/\n'
                  'Tên đăng nhập: admin\n'
                  f'Mật khẩu: {password}\n'
                  '\nDùng sau khi giải nén Webadmin-co-san-admin.zip vào thư mục Webadmin trên hosting.\n'
                  'Đổi mật khẩu trong mục Đổi mật khẩu sau lần đăng nhập đầu tiên.\n', 'utf-8-sig')
print('OK: patch contains one admin seed hash and no credentials or database in plaintext')
print(archive)
print(access)
