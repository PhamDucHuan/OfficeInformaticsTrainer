"""Package the complete Framework build; no installer or user data is included."""
from pathlib import Path
from datetime import datetime
import argparse
import hashlib
import json
import shutil
import zipfile
from urllib.parse import urlsplit

ROOT = Path(__file__).resolve().parents[1]
parser = argparse.ArgumentParser(description=__doc__)
parser.add_argument('--destination', type=Path, help='Output folder inside this workspace.')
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
assert SOURCE.is_dir() and (SOURCE/'MosTrainer.exe').is_file()
assert DEST.resolve().is_relative_to(ROOT) and ARCHIVE.resolve().is_relative_to(ROOT)
DEST.mkdir(parents=True, exist_ok=True)

sources = [p for p in SOURCE.rglob('*') if p.is_file() and p.suffix.lower() != '.pdb' and not p.name.startswith('~$')]
for path in sources:
    target = DEST / path.relative_to(SOURCE)
    target.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(path, target)
if options.account_api:
    (DEST/'account-api.txt').write_text(options.account_api + '\n', encoding='utf-8')

if options.student_only:
    (DEST/'HUONG-DAN.txt').write_text(
        'Giải nén toàn bộ thư mục, mở MosTrainer.exe và nhập tên đăng nhập cùng mật khẩu được cấp.\n'
        'Nếu chưa có tài khoản hoặc không kết nối được, liên hệ quản trị viên.\n', encoding='utf-8')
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

assets = json.loads((ROOT/'MosTrainer.Legacy/obj/project.assets.json').read_text('utf-8-sig'))
notices = []
runtime = next(iter(assets['targets'].values()))
for package, data in sorted(runtime.items()):
    if not any(Path(p).name in {f.name for f in sources} for p in data.get('runtime',{})):
        continue
    library = assets['libraries'].get(package,{})
    notices.append('\n\n===== '+package+' =====\n')
    for cache in assets.get('packageFolders',{}):
        directory = Path(cache)/library.get('path','')
        for name in ['LICENSE.TXT','LICENSE.txt','LICENSE.md','LICENSE','THIRD-PARTY-NOTICES.TXT','ThirdPartyNotices.txt']:
            candidate = directory/name
            if candidate.is_file():
                notices.append(candidate.read_text('utf-8-sig',errors='replace'))
        if directory.is_dir():
            break
(DEST/'THIRD-PARTY-NOTICES.txt').write_text('Runtime library licenses\n'+''.join(notices),encoding='utf-8')

files = sorted(p for p in DEST.rglob('*') if p.is_file() and not (
    p.relative_to(DEST).parts[:2] == ('Webadmin', 'storage') and p.name != '.htaccess'
    or options.student_only and p.relative_to(DEST).parts[0] == 'Webadmin'))
required = {'MosTrainer.exe','MosTrainer.exe.config','System.Text.Json.dll','HUONG-DAN.txt'}
assert required.issubset({p.name for p in files})
forbidden_names = {'accounts.sqlite', 'accounts.sqlite-shm', 'accounts.sqlite-wal', 'first-admin.json'}
assert forbidden_names.isdisjoint({p.name for p in files}), 'Secret or local database file would be packaged'
assert len(list((DEST/'Exams/mos-2019').rglob('exam.json'))) == 66
assert not any(p.name.endswith('.runtimeconfig.json') or p.name == 'hostfxr.dll' for p in files)
assert max(len(str(Path('C:/MosTrainer')/p.relative_to(DEST))) for p in files) < 260
with zipfile.ZipFile(ARCHIVE,'w',compression=zipfile.ZIP_DEFLATED,compresslevel=6) as archive:
    for path in files:
        archive.write(path,Path(DEST.name)/path.relative_to(DEST))
with zipfile.ZipFile(ARCHIVE) as archive:
    assert archive.testzip() is None
with ARCHIVE.open('rb') as stream:
    checksum = hashlib.sha256()
    for block in iter(lambda: stream.read(1024 * 1024), b''):
        checksum.update(block)
summary = {'created':datetime.now().isoformat(timespec='seconds'),'folder':str(DEST),'zip':str(ARCHIVE),'files':len(files),'bytes':ARCHIVE.stat().st_size,'sha256':checksum.hexdigest(),'target':'.NET Framework 4.6.1 / AnyCPU','os_tested':'development host only; Windows 8 / 8.1 not directly tested'}
(ROOT/'artifacts'/('student-package.json' if options.student_only else 'legacy-package.json')).write_text(json.dumps(summary,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps(summary,ensure_ascii=False,indent=2))
