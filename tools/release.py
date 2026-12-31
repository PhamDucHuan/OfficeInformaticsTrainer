"""Build, verify and select versioned MosTrainer releases on Windows."""
import argparse
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from uuid import uuid4
import zipfile

from package_legacy import ADMIN, PACKAGES, ROOT, STUDENT, allowed, check_endpoint, inputs, require

DIST = ROOT / "dist"
SIGN = ROOT / "tools/sign-release.ps1"
MANIFEST = "manifest.json"


def version_name(value):
    require(re.fullmatch(r"\d{1,5}\.\d{1,5}\.\d{1,5}(?:-[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*)?",
                         value, re.ASCII) and len(value) <= 64, "Expected version X.Y.Z[-suffix]")
    return value


def file_info(path):
    with path.open("rb") as stream:
        return {"path": path.name, "bytes": path.stat().st_size,
                "sha256": hashlib.file_digest(stream, "sha256").hexdigest()}


def regular(path):
    require(path.resolve() == path and path.is_file(), f"Missing file or unexpected link: {path}")


def inventory(path, role):
    prefix = PACKAGES[role] + "/"
    files = []
    names = set()
    with zipfile.ZipFile(path) as archive:
        for entry in archive.infolist():
            name = entry.filename.removeprefix(prefix)
            require(entry.filename.startswith(prefix) and allowed(role, name)
                    and name.casefold() not in names and (entry.external_attr >> 28) != 10,
                    f"Forbidden or duplicate {role} entry: {entry.filename}")
            names.add(name.casefold())
            with archive.open(entry) as stream:
                if name == "account-api.txt":
                    data = stream.read(4097)
                    require(len(data) <= 4096 and check_endpoint(data.decode().rstrip("\n")) == data,
                            "Invalid account endpoint")
                    digest = hashlib.sha256(data)
                else:
                    digest = hashlib.file_digest(stream, "sha256")
            files.append({"path": entry.filename, "bytes": entry.file_size, "sha256": digest.hexdigest()})
        required = ADMIN if role == "admin" else STUDENT
        # Older Webadmin archives have no score endpoints or scoreboard.
        if role == "admin":
            for controller, dependency in (("public/api.php", "app/scores.php"),
                                           ("public/index.php", "app/scoreboard.php")):
                if dependency not in names and controller in names:
                    with archive.open(prefix + controller) as source:
                        if not any(dependency.encode() in line for line in source):
                            required = required - {dependency}
        # Releases made before the shared palette used a self-contained admin.css.
        if role == "admin" and "public/theme.css" not in names and "public/admin.css" in names:
            with archive.open(prefix + "public/admin.css") as css:
                if not any(b"theme.css" in line.lower() for line in css):
                    required = required - {"public/theme.css"}
    require(all(p.casefold() in names for p in required), f"Incomplete {role} package")
    if role == "student":
        require(sum(n.startswith("exams/mos-2019/") and n.endswith("/exam.json")
                    for n in names) == 66, "Incomplete MOS 2019 bank")
    return {**file_info(path), "files": files}


def powershell(script, *args, env=None):
    return subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive",
                           "-ExecutionPolicy", "Bypass", "-File", str(script), *args],
                          cwd=ROOT, check=True, env=env)


def write_json(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def package(stage, version, sources, signing):
    stage.mkdir()
    signer = None
    if signing:
        powershell(SIGN, "Exe", sources["student"]["MosTrainer.exe"], "-Receipt", stage.parent / "signer.txt")
        signer = (stage.parent / "signer.txt").read_text("ascii").strip()
        require(re.fullmatch("[A-F0-9]{40}", signer), "Invalid signer thumbprint")
    packages = {}
    for role, items in sources.items():
        if role == "student":
            for app, count in (("word", 67), ("excel", 40), ("powerpoint", 3)):
                for number in range(1, count + 1):
                    exam = f"Exams/mos-2016/{app}/practice/project-{number:02}/exam.json"
                    require(exam in items, f"Incomplete MOS 2016 bank: missing {exam}")
        path = stage / (PACKAGES[role] + ".zip")
        with zipfile.ZipFile(path, "x", zipfile.ZIP_DEFLATED, compresslevel=3) as archive:
            for name, source in sorted(items.items()):
                require(allowed(role, name), f"Forbidden {role} input: {name}")
                member = PACKAGES[role] + "/" + name
                if isinstance(source, bytes):
                    archive.writestr(member, source)
                else:
                    regular(source)
                    archive.write(source, member)
        packages[role] = inventory(path, role)
        if signer:
            powershell(SIGN, "Sign", path, signer)
            packages[role]["signature"] = file_info(path.with_suffix(".zip.p7s"))
    manifest = {"version": version, "createdUtc": datetime.now(timezone.utc).isoformat(),
                "signerThumbprint": signer, "packages": packages}
    write_json(stage / MANIFEST, manifest)
    if signer:
        powershell(SIGN, "Sign", stage / MANIFEST, signer)


def verify(folder, version, pin=None, *, student_only=False):
    require(folder.resolve() == folder, "Unexpected link in release path")
    regular(folder / MANIFEST)
    manifest = json.loads((folder / MANIFEST).read_text("utf-8"))
    roles = ["student"] if student_only else PACKAGES
    require(manifest["version"] == version and set(manifest["packages"]) == set(roles),
            "Version or package set mismatch")
    signer = manifest["signerThumbprint"]
    expected = {MANIFEST}
    if pin:
        require(signer == pin.upper(), "Required release signer missing or changed")
    if signer is not None:
        require(re.fullmatch("[A-F0-9]{40}", signer), "Invalid signing identity")
        regular(folder / (MANIFEST + ".p7s"))
        powershell(SIGN, "Verify", folder / MANIFEST, signer)
        expected.add(MANIFEST + ".p7s")
    for role in roles:
        path = folder / (PACKAGES[role] + ".zip")
        regular(path)
        expected.add(path.name)
        actual = inventory(path, role)
        if signer:
            signature = path.with_suffix(".zip.p7s")
            regular(signature)
            expected.add(signature.name)
            powershell(SIGN, "Verify", path, signer)
            actual["signature"] = file_info(signature)
        require(actual == manifest["packages"][role], f"Integrity check failed: {role}")
    require({p.name for p in folder.iterdir()} == expected, "Unexpected files in release")
    return signer


def select(dist, folder, version, signer):
    # This pointer is the only mutable release state. Never unpack into a live installation.
    pointer = {"version": version, "directory": folder.relative_to(dist).as_posix(),
               "manifestSha256": file_info(folder / MANIFEST)["sha256"], "signerThumbprint": signer}
    pending = dist / f".current-{uuid4().hex}.tmp"
    try:
        write_json(pending, pointer)
        pending.replace(dist / "current.json")
    finally:
        pending.unlink(missing_ok=True)


def publish(stage, target, version, pin, preview=False):
    # Files moved out of TemporaryDirectory on Windows retain its private ACL.
    # Create the final files next to the target so they inherit distribution permissions.
    target.parent.mkdir(parents=True, exist_ok=True)
    pending = target.parent / (".pending-" + uuid4().hex)
    pending.mkdir()
    try:
        for item in stage.iterdir():
            regular(item)
            shutil.copyfile(item, pending / item.name)
        signer = verify(pending, version, pin, student_only=preview)
        pending.rename(target)
        return signer
    finally:
        if pending.exists():
            shutil.rmtree(pending)


def rollback(dist, version, pin=None):
    folder = dist / "releases" / version_name(version)
    pointer = dist / "current.json"
    if pointer.exists() and not pin:
        pin = json.loads(pointer.read_text("utf-8"))["signerThumbprint"]
    signer = verify(folder, version, pin)
    select(dist, folder, version, signer)


def check_repository():
    tracked = subprocess.check_output(["git", "ls-files", "-z"], cwd=ROOT).decode("utf-8")
    forbidden = re.compile(r"(^|/)(bin|obj|Webadmin-ban-giao)/|\.(zip|pfx|p12|key|sqlite(-.*)?)$|(^|/)first-admin\.json$", re.I)
    unexpected = [name for name in tracked.split("\0") if forbidden.search(name)]
    require(not unexpected, f"Remove build outputs or private files from Git: {unexpected}")


def build(dist, version, endpoint, pin, preview=None):
    check_repository()
    dist.mkdir(exist_ok=True)
    require(dist.resolve() == dist, "Unexpected link in dist")
    target = dist / "releases" / version if version else None
    if version:
        require(target.resolve() == target and not target.exists(), "Release exists or path is linked")
    env = {k: v for k, v in os.environ.items() if not k.startswith(("MOS_SIGN_", "MOS_BUILD_"))}
    with tempfile.TemporaryDirectory(prefix=".build-", dir=dist) as scratch:
        work = Path(scratch)
        env["MOS_BUILD_ROOT"] = str(work)
        if version:
            env["MOS_BUILD_VERSION"] = version
        powershell("build.ps1", env=env)
        powershell("test.ps1", env=env)
        if env.get("GITHUB_ACTIONS") == "true":
            powershell("tools/test-signing.ps1", env=env)
        if not version:
            return
        stage = work / "package"
        sources = inputs(work, endpoint)
        signing = bool(pin or os.getenv("MOS_SIGN_PFX_BASE64") or os.getenv("MOS_SIGN_PASSWORD"))
        package(stage, version, {"student": sources["student"]} if preview else sources, signing)
        if preview:
            publish(stage, preview, version, pin, preview=True)
            print(f"Student preview: {preview}")
            return
        signer = publish(stage, target, version, pin)
        select(dist, target, version, signer)
        print(f"Published {target} (signer: {signer or 'unsigned'})")


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="action", required=True)
    commands.add_parser("check")
    for action in ("verify", "rollback"):
        commands.add_parser(action).add_argument("--version", required=True, type=version_name)
    release = commands.add_parser("build")
    release.add_argument("--version", type=version_name)
    release.add_argument("--account-api")
    release.add_argument("--student-only", action="store_true")
    release.add_argument("--destination", type=Path)
    args = parser.parse_args(argv)
    pin = os.getenv("MOS_SIGN_THUMBPRINT") or None
    if args.action == "check":
        build(DIST, None, None, None)
    elif args.action == "build":
        now = datetime.now(timezone.utc)
        version = args.version or f"{now.year}.{now.month}.{now.day}-local.t{now:%H%M%S}"
        preview = None
        if args.student_only:
            preview = (args.destination or DIST / "previews" / version).resolve()
            require(preview.is_relative_to(DIST) and not preview.is_relative_to(DIST / "releases")
                    and not preview.exists(), "Expected a new preview folder inside dist")
        elif args.destination:
            parser.error("--destination is for --student-only previews")
        if args.account_api is not None:
            check_endpoint(args.account_api)
        build(DIST, version, args.account_api, pin, preview)
    elif args.action == "verify":
        verify(DIST / "releases" / args.version, args.version, pin)
        print(f"Release {args.version} verified")
    else:
        rollback(DIST, args.version, pin)
        print(f"Selected release {args.version}")


if __name__ == "__main__":
    try:
        main()
    except (ValueError, KeyError, OSError, subprocess.CalledProcessError, zipfile.BadZipFile) as error:
        sys.exit(f"Release failed: {error}")
