"""End-to-end fixture. Uses a fresh temporary PHP tree and SQLite database only."""
import argparse
import http.cookiejar
import json
import os
from pathlib import Path
import re
import secrets
import shutil
import socket
import sqlite3
import subprocess
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid

ROOT = Path(__file__).resolve().parents[1]


def run(folder, args):
    public = folder / "public"
    shutil.copytree(ROOT / "Webadmin/public", public)
    shutil.copytree(ROOT / "Webadmin/app", folder / "app")
    (public / "offline.php").write_text("""<?php
    if (isset($_SERVER['HTTP_AUTHORIZATION'])) { http_response_code(503); echo '{}'; exit; }
    require __DIR__ . '/api.php';
    """, encoding="utf-8")
    password = secrets.token_urlsafe(18)
    env = dict(os.environ, MOS_DATA_DIR=str(folder / "database"), MOS_FIXTURE_PASSWORD=password)
    seed = """
    require 'app/accounts.php';
    $hash = hash_password(getenv('MOS_FIXTURE_PASSWORD'));
    create_first_admin(db(), 'test.admin', 'Quản trị viên', $hash);
    foreach (['word.user' => 'Nguyễn Minh Anh', 'excel.user' => 'Trần Kim Ngân'] as $username => $name) {
        query("INSERT INTO accounts(username,name,password_hash,role,permissions)
              VALUES(?,?,?,'student',?)", [$username,$name,$hash,json_encode(['mos-'.explode('.', $username)[0]])]);
    }
    query("INSERT INTO accounts(username,name,password_hash,role,permissions) VALUES(?,?,?,'student',?)",
          ['all.user','Kiểm thử danh mục',$hash,json_encode(array_keys(PERMISSIONS))]);
    """
    subprocess.run([args.php], input=("<?php "+seed).encode(), env=env, cwd=folder, check=True)
    with socket.socket() as sock:
        sock.bind(("127.0.0.1", 0))
        addr = "127.0.0.1:" + str(sock.getsockname()[1])
    base = "http://" + addr
    with (folder / "php.log").open("wb") as log:
        server = subprocess.Popen([args.php, "-d", "session.save_path=" + str(folder), "-S", addr, "-t", str(public)],
                                  env=env, stdout=log, stderr=log, cwd=folder,
                                  creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        try:
            browser = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()))
            def page(path, post=None):
                data = urllib.parse.urlencode(post).encode() if post else None
                with browser.open(base + path, data, timeout=5) as reply:
                    return reply.read().decode()

            def api(payload, token=None, status=200):
                headers = {"Content-Type":"application/json"}
                if token:
                    headers["Authorization"] = "Bearer " + token
                try:
                    response = browser.open(urllib.request.Request(base + "/api.php", json.dumps(payload).encode(), headers), timeout=5)
                except urllib.error.HTTPError as error:
                    response = error
                with response:
                    assert response.status == status, (status, response.status)
                    return json.load(response)

            for _ in range(60):
                try:
                    login = page("/?scores=1")
                    break
                except urllib.error.URLError:
                    time.sleep(.1)
            else:
                raise RuntimeError("PHP did not start")
            assert "Đăng nhập quản trị" in login and "score-stats" not in login
            csrf = re.search(r'name="csrf" value="([^"]+)"', login)[1]
            accounts = page("/", dict(action="login", username="test.admin", password=password, csrf=csrf))
            assert "Xem điểm" in accounts and "Chưa nhận được điểm" in page("/?scores=1")
            for student_id in (2, 3, 4):
                assert f'href="?scores=1&amp;student={student_id}"' in accounts
            if args.desktop:
                subprocess.run(["dotnet", "run", "--project", "tools/ScoreSyncTests", "-c", "Release",
                                "-p:NuGetAudit=false", "--", str(folder), base, str(ROOT / "MosTrainer/Exams")],
                               cwd=ROOT, env=env, timeout=120, check=True)
                expected = json.loads((folder / "expected.json").read_text("utf-8"))
                with sqlite3.connect(folder / "database/accounts.sqlite") as db:
                    actual = db.execute("SELECT exam_id,score,maximum,verdict FROM exam_scores WHERE account_id=4 ORDER BY id").fetchall()
                db.close()
                assert len(actual) == len(expected)
                for row, grade in zip(actual, expected):
                    verdict = {True:"pass", False:"fail", None:"pending"}[grade["Passed"]]
                    assert row == (grade["Id"], grade["Score"], grade["Maximum"], verdict), row
                print("OK", len(actual), "real catalog entries scored with synthetic results")
                html = page("/?scores=1&student=2")
                assert "2 lượt nộp" in html and "62 / 100" in html and "75 / 100" in html and "1 cần đối chiếu" in html
            def signin(user):
                return api(dict(action="login", username=user, password=password))["token"]
            token = signin("excel.user")
            report = dict(action="submit_score", permission="mos-excel", title="Bảng tính <doanh thu>",
                          examId="excel-1", office="2019", finished=int(time.time()), duration=3725,
                          training=False, maximum=1000, answers="1111111000", attemptId=uuid.uuid4().hex)
            api(report, status=401)
            api(dict(report, permission="mos-word"), token, 403)
            api(dict(report, answers=""), token, 422)
            api(dict(report, answers="12345"), token, 422)
            api(dict(report, maximum=9999), token, 422)
            for _ in range(2):
                receipt = api(dict(report, account_id=2, score=1000), token)
                assert receipt["attemptId"] == report["attemptId"]
            html = page("/?scores=1&student=3")
            assert "1 lượt nộp" in html and "700 / 1000" in html and "01:02:05" in html
            assert "&lt;doanh thu&gt;" in html and "<doanh thu>" not in html and "word.user" not in html
            assert "700 / 1000" in page("/?scores=1&q="+urllib.parse.quote("NGÂN"))
            assert "Không tìm thấy lượt" in page("/?scores=1&student=3&subject=mos-word")
            for i in range(21):
                api(dict(report, title="Đề thi thử Excel số " + str(i + 1), answers="11100000",
                         attemptId=uuid.uuid4().hex), token)
            html = page("/?scores=1&verdict=fail&subject=mos-excel")
            assert "21 lượt nộp" in html and "Trang sau" in html and html.count('class="score-value"') == 20
            assert "Trang trước" in page("/?scores=1&verdict=fail&subject=mos-excel&page=2")
            # Follow the actual student-specific links, including pagination and an empty record.
            personal = page("/?scores=1&student=3")
            assert 'name="student" value="3"' in personal and "22 lượt nộp" in personal
            next_page = re.search(r'href="([^"]+)">Trang sau</a>', personal)[1].replace("&amp;", "&")
            assert next_page.startswith("?scores=1&student=3&")
            last = page("/" + next_page)
            assert last.count('class="score-value"') == 2 and "word.user" not in last
            empty = page("/?scores=1&student=2&subject=mos-excel")
            assert "0 lượt nộp" in empty and "excel.user" not in empty and 'class="score-value"' not in empty
            assert 'href="?scores=1&amp;student=2">Xóa lọc' in empty
            api(dict(action="logout"), token)
            api(report, token, 401)
            with sqlite3.connect(folder / "database/accounts.sqlite") as db:
                assert db.execute("SELECT count(*) FROM exam_scores WHERE account_id=3").fetchone()[0] == 22
            db.close()
            print("OK admin session, score ownership, validation, rounding, retry, filters, paging and logout")
            if args.browser:
                subprocess.run(["node", str(args.browser.resolve()), base], check=True, cwd=ROOT, env=env, timeout=90)
        finally:
            server.terminate()
            server.wait(timeout=10)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--php", default="php")
    parser.add_argument("--desktop", action="store_true")
    parser.add_argument("--browser", type=Path)
    with tempfile.TemporaryDirectory() as temp:
        run(Path(temp), parser.parse_args())
