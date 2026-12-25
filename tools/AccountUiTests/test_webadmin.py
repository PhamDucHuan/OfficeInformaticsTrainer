"""Run browser-form and API integration checks against a temporary PHP server/database."""
from pathlib import Path
from http.cookiejar import CookieJar
import json
import os
import re
import socket
import subprocess
import tempfile
import time
from urllib.error import HTTPError
from urllib.parse import urlencode
from urllib.request import Request, build_opener, HTTPCookieProcessor, urlopen

php = r'D:\xampp\php\php.exe'
project = Path(r'D:\UNITY\APPMOSTrainer')
web = project / 'Webadmin'
check_count = 0

def check(condition, label):
    global check_count
    assert condition, label
    check_count += 1
    print('OK', label, flush=True)

with tempfile.TemporaryDirectory(prefix='mos-auth-test-') as temp:
    env = {**os.environ, 'MOS_DATA_DIR': temp}
    setup = subprocess.check_output([php, str(web / 'setup.php')], env=env)
    admin_password = re.search(rb'(?m)^M.*?: ([a-f0-9]{32})\r?$', setup)[1].decode()
    with socket.socket() as sock:
        sock.bind(('127.0.0.1', 0))
        port = sock.getsockname()[1]
    with socket.socket() as sock:
        sock.bind(('127.0.0.1', 0))
        student_port = sock.getsockname()[1]
    address = f'http://127.0.0.1:{port}/'
    student_address = f'http://127.0.0.1:{student_port}/' 
    server = subprocess.Popen([php, '-S', f'127.0.0.1:{port}', '-t', str(web / 'public')], env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    student_server = subprocess.Popen([php, '-S', f'127.0.0.1:{student_port}', '-t', str(web / 'student-api')], env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        browser = build_opener(HTTPCookieProcessor(CookieJar()))
        for _ in range(30):
            try:
                setup_page = browser.open(address, timeout=2).read().decode()
                break
            except OSError:
                time.sleep(0.1)
        else:
            raise RuntimeError('PHP server did not start')

        def submit(page, action, data, csrf=True):
            form = browser.open(address + page).read().decode()
            token = re.search(r'name="csrf" value="([a-f0-9]+)"', form)[1]
            return browser.open(address + page, urlencode([('action', action), ('csrf', token if csrf else 'invalid'), *data]).encode()).read().decode()

        def api(action, token=None, **kwargs):
            headers = {'Content-Type': 'application/json'}
            if token:
                headers['Authorization'] = 'Bearer ' + token
            request = Request(student_address + 'api.php', json.dumps({'action': action, **kwargs}).encode(), headers)
            try:
                response = urlopen(request)
            except HTTPError as error:
                response = error
            with response:
                return response.status, json.load(response)

        check('Đăng nhập quản trị' in setup_page and 'Mã thiết lập' not in setup_page, 'admin page opens directly to login')
        check('Vui lòng đăng nhập quản trị' in submit('', 'setup', [('username', 'otheradmin')]), 'public account-setup action is unavailable')
        for attempt in range(30):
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
        check(api('authorize', permission='mos-word')[0] == 401, 'API requires login')
        student_password = 'Demo-student-42!'
        check('Tài khoản học viên' in submit('', 'login', [('username', 'admin'), ('password', admin_password)]), 'pre-created admin logs in with username and password')
        check(api('login', username='admin', password=admin_password)[0] == 401, 'admin role cannot sign in as student')
        form = [('username', 'word.only'), ('name', 'Học viên Word'), ('password', student_password), ('active', 'on'), ('permissions[]', 'mos-word')]
        check('Phiên biểu mẫu' in submit('?new=1', 'create', form, csrf=False), 'admin form rejects invalid CSRF token')
        check('word.only' in submit('?new=1', 'create', form), 'admin can create student with one MOS subject')
        check('đã được sử dụng' in submit('?new=1', 'create', form), 'duplicate username rejected')
        check(api('login', username='word.only', password='incorrect')[0] == 401, 'wrong password rejected')
        status, body = api('login', username='word.only', password=student_password)
        check(status == 200 and body['account']['permissions'] == ['mos-word'], 'Word student login returns assigned permission')
        token = body['token']
        student_id = body['account']['id'].rsplit('-', 1)[1]
        for permission in ['cntt-basic', 'cntt-advanced', 'mos-excel', 'mos-powerpoint']:
            check(api('authorize', token, permission=permission)[0] == 403, f'Word account denied {permission}')
        for _ in range(30):
            assert api('authorize', token, permission='mos-word')[0] == 200
        check(True, '30 repeated opens with no attempt quota')
        second = [('username', 'mixed.user'), ('name', 'Học viên B'), ('password', student_password), ('active', 'on'), ('permissions[]', 'mos-powerpoint')]
        submit('?new=1', 'create', second)
        check(api('login', username='mixed.user', password=student_password)[1]['account']['id'] != body['account']['id'], 'students have separate storage identities')

        # Optional desktop integration against the same real API, before changing permissions.
        if os.environ.get('MOS_UI_TEST'):
            subprocess.run([os.environ['MOS_UI_TEST'], str(project), student_address + 'api.php'], env={**env, 'MOS_TEST_PASSWORD': student_password}, check=True)

        editable = [('id', student_id), ('name', 'Học viên Word')]
        changed = editable + [('active', 'on'), ('permissions[]', 'cntt-basic'), ('permissions[]', 'cntt-advanced'), ('permissions[]', 'mos-excel')]
        check('Đã lưu' in submit('?edit=' + student_id, 'update', changed), 'admin saves independent permission changes')
        for permission in ['cntt-basic', 'cntt-advanced', 'mos-excel']:
            check(api('authorize', token, permission=permission)[0] == 200, f'student can open newly granted {permission}')
        check(api('authorize', token, permission='mos-word')[0] == 403, 'active session sees revoked permission immediately on next open')
        submit('?edit=' + student_id, 'update', changed + [('password', 'Password-reset-43!')])
        check(api('profile', token)[0] == 401, 'password reset revokes previous session')
        token = api('login', username='word.only', password='Password-reset-43!')[1]['token']
        check(api('logout', token)[0] == 200 and api('profile', token)[0] == 401, 'logout invalidates session')
        token = api('login', username='word.only', password='Password-reset-43!')[1]['token']
        submit('?edit=' + student_id, 'update', editable)
        check(api('profile', token)[0] == 401, 'locking an account revokes active session')
        check(api('login', username='word.only', password='Password-reset-43!')[0] == 401, 'locked account cannot log in')
        submit('', 'logout', [])
        check('Đăng nhập quản trị' in browser.open(address).read().decode(), 'admin logout clears web session')
        check('Tài khoản học viên' in submit('', 'login', [('username', 'admin'), ('password', admin_password)]), 'existing admin can sign in again')
        try:
            urlopen(address + 'storage/accounts.sqlite')
            raise AssertionError('private database was reachable')
        except HTTPError as error:
            check(error.code == 404, 'database outside web root')
        print(f'{check_count} web checks passed.')
    finally:
        student_server.terminate()
        student_server.wait(timeout=10)
        server.terminate()
        server.wait(timeout=10)
