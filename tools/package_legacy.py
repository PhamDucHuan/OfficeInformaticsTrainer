"""Allowlisted package inputs shared by the release builder and verifier."""
from pathlib import Path, PurePosixPath
import json
import subprocess
from urllib.parse import urlsplit

ROOT = Path(__file__).resolve().parents[1]
PACKAGES = {"student": "MosTrainer_HocVien", "admin": "Webadmin"}
ADMIN = set("""
README.md Start-Webadmin.cmd setup.php .htaccess
app/accounts.php app/scores.php app/scoreboard.php app/.htaccess storage/.htaccess student-api/api.php student-api/.htaccess
public/index.php public/api.php public/admin.css public/theme.css public/logo.png public/.htaccess
""".split())
RUNTIME = set("""
MosTrainer.exe MosTrainer.exe.config Microsoft.Bcl.AsyncInterfaces.dll System.Buffers.dll
System.Memory.dll System.Numerics.Vectors.dll System.Runtime.CompilerServices.Unsafe.dll
System.Text.Encodings.Web.dll System.Text.Json.dll System.Threading.Tasks.Extensions.dll
System.ValueTuple.dll
""".split())
STUDENT = RUNTIME | {"HUONG-DAN.txt", "THIRD-PARTY-NOTICES.txt"}
EXTENSIONS = set("""
.png .xlsx .docx .pdf .jpg .pptx .gif .wmf .rar .lnk .xltx .csv .wmv .mp3
.ttf .thmx .jpeg .xps .obj .doc
""".split())
# Access exercise data, unrelated to the live account database.
ACCESS_FIXTURE = "Exams/cntt-advanced/de-13/Resources/06.12.2018 (De 6) DuLieuImport.accdb"


def require(condition, message):
    if not condition:
        raise ValueError(message)


def check_endpoint(url):
    endpoint = urlsplit(url)
    local = endpoint.hostname in ("localhost", "127.0.0.1", "::1")
    require(endpoint.hostname and (endpoint.scheme == "https" or endpoint.scheme == "http" and local)
            and endpoint.username is None and endpoint.password is None and not endpoint.query
            and not endpoint.fragment and endpoint.path not in ("", "/")
            and "\\" not in url and not any(c.isspace() or ord(c) < 32 for c in url),
            "Expected an HTTPS learner API URL or local HTTP URL without credentials or query")
    return (url + "\n").encode()


def allowed(role, path):
    if role == "admin":
        return path in ADMIN
    if path in STUDENT or path == "account-api.txt":
        return True
    parts = path.split("/")
    if (parts[0] != "Exams" or "\\" in path or ":" in path or len("C:/MosTrainer/" + path) >= 260
            or any(not p or p.startswith((".", "~$")) or p.endswith((" ", "."))
                   or p.lower() in {"storage", "webadmin", "account-api.txt", "first-admin.json"}
                   for p in parts)):
        return False
    return (path == ACCESS_FIXTURE or parts[-1] in {"exam.json", "Thi_Windows.txt", "Notepad.txt", "MOAC.txt", "Q4Data.txt"}
            or path in {"Exams/mos-2016/word/practice/project-65/Resources/Research.txt",
                        "Exams/mos-2016/word/practice/project-65/Resources/5CamKet.rtf"}
            or path == "Exams/mos-2019/question-languages.json"
            or PurePosixPath(path).suffix.lower() in EXTENSIONS)


def notices(assets_path):
    assets = json.loads(assets_path.read_text("utf-8-sig"))
    result = ["Runtime library licenses\n"]
    for package, data in sorted(next(iter(assets["targets"].values())).items()):
        if not any(Path(p).name in RUNTIME for p in data.get("runtime", {})):
            continue
        result.append("\n\n===== " + package + " =====\n")
        for cache in assets["packageFolders"]:
            directory = Path(cache) / assets["libraries"][package]["path"]
            if directory.is_dir():
                for name in ["LICENSE.TXT", "LICENSE.md", "LICENSE", "THIRD-PARTY-NOTICES.TXT", "ThirdPartyNotices.txt"]:
                    if (directory / name).is_file():
                        result.append((directory / name).read_text("utf-8-sig", errors="replace"))
                break
    return "".join(result).encode()


def inputs(work, endpoint):
    output = work / "bin/MosTrainer.Legacy/release"
    student = {name: output / name for name in RUNTIME}
    student["HUONG-DAN.txt"] = ROOT / "MosTrainer.Legacy/README-Windows8.txt"
    student["THIRD-PARTY-NOTICES.txt"] = notices(work / "obj/MosTrainer.Legacy/project.assets.json")
    if endpoint is not None:
        student["account-api.txt"] = check_endpoint(endpoint)

    tracked = subprocess.check_output(
        ["git", "ls-files", "-z", "--", "MosTrainer/Exams/"], cwd=ROOT).decode("utf-8")
    for entry in filter(None, tracked.split("\0")):
        path = entry.removeprefix("MosTrainer/")
        if path.endswith("/.DS_Store"):
            continue
        require(allowed("student", path), f"Unexpected exam resource: {path}")
        student[path] = output / path
    actual = {f.relative_to(output).as_posix() for f in (output / "Exams").rglob("*")
              if f.is_file() and f.name != ".DS_Store" and not f.name.startswith("~$")}
    require(actual == {p for p in student if p.startswith("Exams/")}, "Untracked or missing exam resources")
    return {"student": student, "admin": {name: ROOT / "Webadmin" / name for name in ADMIN}}


if __name__ == "__main__":
    # Backwards-compatible entry point for existing student package commands.
    import sys
    from release import main
    main(["build", *sys.argv[1:]])
